import {
  AnalysisResult,
  AnalysisScope,
  EnabledRuleToggles,
  FixAction,
  FormatIssue,
  FormatPreset,
  ParsedDocument,
} from "../lib/types";
import { DEFAULT_PRESETS } from "../lib/presets";
import { parseDocx } from "../lib/docx/docxParser";
import { applyDocxFixes } from "../lib/docx/docxFixer";
import { analyzeDocument } from "../lib/rules/ruleEngine";
import { exportReportAsMarkdown } from "../lib/rules/reportExporter";

declare const chrome: {
  runtime: {
    getURL: (path: string) => string;
    sendMessage: (
      msg: unknown,
      cb: (resp: Record<string, unknown>) => void
    ) => void;
    lastError?: { message: string };
  };
  storage: {
    local: {
      get: (keys: string[]) => Promise<Record<string, unknown>>;
      set: (items: Record<string, unknown>) => Promise<void>;
    };
  };
  tabs?: {
    onActivated?: { addListener: (cb: () => void) => void };
    onUpdated?: {
      addListener: (
        cb: (_tabId: number, changeInfo: { status?: string }) => void
      ) => void;
    };
  };
};

interface ActiveTabInfo {
  tabId: number;
  url: string;
  title: string;
  docId: string | null;
  isGoogleDoc: boolean;
}

interface BridgeConfig {
  bridgeUrl: string;
  bridgeToken: string;
}

const STORAGE_PRESET_KEY = "checkdocsExtPresetV1";
const STORAGE_BRIDGE_KEY = "checkdocsExtBridgeV1";
const STORAGE_IGNORE_KEY = "checkdocsExtIgnoredV1";

const ACTION_ORDER: Record<FixAction["type"], number> = {
  fix_page_setup: 1,
  fix_page_background: 2,
  fix_image_in_heading: 3,
  set_paragraph_style: 4,
  replace_em_dash: 5,
  fix_manual_spaces: 6,
  fix_manual_line_breaks: 7,
  fix_figure_table_number: 8,
  fix_caption_style_split: 9,
  set_font_family: 10,
  set_font_size: 11,
  set_font_style: 12,
  set_font_color: 13,
  set_alignment: 14,
  set_line_spacing: 15,
  set_paragraph_spacing: 16,
  set_indent: 17,
  set_keep_with_next: 18,
  set_widow_control: 19,
  set_page_break_before: 20,
  fix_table_settings: 21,
};

const PRIORITY_LABELS: Record<number, string> = {
  1: "#1 Style",
  2: '#2 Gạch "—"',
  3: "#3 Ảnh H",
  4: "#4 Số Fig/Tbl",
  5: "#5 Cấp H",
  6: "#6 Font",
  7: "#7 Size",
};

const TOGGLE_META: [keyof EnabledRuleToggles, string][] = [
  ["missingHeadingStyle", "#1 Thiếu style Heading"],
  ["aiEmDash", '#2 Dấu gạch dài "—" / "–" (AI)'],
  ["imageInHeading", "#3 Ảnh dính style Heading"],
  ["figureTableNumbering", "#4 Sai số Figure / Table"],
  ["wrongHeadingLevel", "#5 Sai cấp độ Heading"],
  ["wrongFontFamily", "#6 Sai font chữ"],
  ["wrongFontSize", "#7 Sai kích thước chữ (pt)"],
  ["wrongFontStyle", "Kiểu chữ (Bold / Italic / Uppercase)"],
  ["wrongAlignment", "Căn lề đoạn văn"],
  ["wrongFontColor", "Màu chữ đen (#000000)"],
  ["wrongLineSpacing", "Giãn dòng (Line Spacing)"],
  ["wrongParagraphSpacing", "Khoảng cách Before / After"],
  ["wrongIndent", "Thụt đầu dòng & Hanging Indent"],
  ["pageSetup", "Bố cục trang A4 & Lề 3-2-2-2 cm"],
  ["headingKeepWithNext", "Keep with next / Keep lines together"],
  ["chapterPageBreak", "Page Break Before cho Chapter"],
  ["tableSettings", "Repeat Header Rows & CantSplit bảng"],
  ["manualSpaceAlignment", "Nhiều dấu cách liên tiếp"],
  ["manualLineBreak", "Ngắt dòng thủ công (Shift+Enter)"],
];

// State
let activeTab: ActiveTabInfo | null = null;
let sourceKind: "gdocs" | "local" = "gdocs";
let currentDocId: string | null = null;
let currentDocTitle = "";
let currentBuffer: ArrayBuffer | null = null;
let parsedDoc: ParsedDocument | null = null;
let analysis: AnalysisResult | null = null;

let preset: FormatPreset = JSON.parse(JSON.stringify(DEFAULT_PRESETS[0]));
let bridge: BridgeConfig = { bridgeUrl: "", bridgeToken: "" };
let ignoredByDoc: Record<string, string[]> = {};

let scope: AnalysisScope = {
  mode: "full",
  selectedOutlineIds: [],
  rangeStartBlock: null,
  rangeEndBlock: null,
  includePageSetup: true,
};
let activePriorityFilter: number | null = null;
let busy = false;

const $ = <T extends HTMLElement = HTMLElement>(id: string): T =>
  document.getElementById(id) as T;

function sendBg<T = Record<string, unknown>>(
  message: Record<string, unknown>
): Promise<T> {
  return new Promise((resolve, reject) => {
    chrome.runtime.sendMessage(message, (resp) => {
      if (chrome.runtime.lastError) {
        reject(new Error(chrome.runtime.lastError.message));
        return;
      }
      if (!resp || !resp.ok) {
        reject(
          new Error(
            (resp && typeof resp.error === "string" ? resp.error : "") ||
              "Yêu cầu thất bại."
          )
        );
        return;
      }
      resolve(resp as T);
    });
  });
}

function base64ToArrayBuffer(b64: string): ArrayBuffer {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }
  return bytes.buffer;
}

function escapeHtml(s: string): string {
  return String(s || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function highlightDash(s: string): string {
  return escapeHtml(s).replace(/([—–])/g, "<mark>$1</mark>");
}

function showToast(msg: string): void {
  const el = $("toast");
  el.textContent = msg;
  el.classList.add("show");
  setTimeout(() => {
    if (el.textContent === msg) el.classList.remove("show");
  }, 3400);
}

function setLoading(isLoading: boolean, text = "Đang xử lý..."): void {
  busy = isLoading;
  $("loadingText").textContent = text;
  $("loadingBanner").classList.toggle("show", isLoading);
  ($("btnScanFull") as HTMLButtonElement).disabled = isLoading;
  ($("btnScanSel") as HTMLButtonElement).disabled = isLoading;
  ($("btnFixAll") as HTMLButtonElement).disabled = isLoading;
}

function getDocStorageKey(): string {
  return currentDocId || currentDocTitle || "local-doc";
}

function makeIgnoreKey(iss: FormatIssue): string {
  return `${iss.ruleId}|${iss.blockIndex}|${iss.snippet.slice(0, 40)}`;
}

function getIgnoredSet(): Set<string> {
  return new Set(ignoredByDoc[getDocStorageKey()] || []);
}

async function persistIgnored(): Promise<void> {
  await chrome.storage.local.set({ [STORAGE_IGNORE_KEY]: ignoredByDoc });
}

function updateBridgeBadge(): void {
  const badge = $("bridgeBadge");
  if (bridge.bridgeUrl.trim()) {
    badge.textContent = "Live Fix: Bật";
    badge.className = "bridge-badge bridge-on";
  } else {
    badge.textContent = "Chưa nối Live Fix";
    badge.className = "bridge-badge bridge-off";
  }
}

async function refreshActiveTab(): Promise<void> {
  try {
    const res = await sendBg<{ data: ActiveTabInfo | null }>({
      type: "GET_ACTIVE_TAB",
    });
    activeTab = res.data;
    const titleEl = $("activeDocTitle");
    if (activeTab && activeTab.isGoogleDoc) {
      titleEl.textContent = `📄 ${activeTab.title}`;
      titleEl.title = activeTab.title;
    } else {
      titleEl.textContent = "Chưa mở Google Docs (hoặc dùng Nạp .docx)";
      titleEl.title = "";
    }
  } catch {
    $("activeDocTitle").textContent = "Không đọc được tab hiện tại";
  }
}

function switchTab(tab: "check" | "outline" | "rules" | "connect"): void {
  document.querySelectorAll(".tab-btn").forEach((btn) => {
    btn.classList.toggle("active", btn.getAttribute("data-tab") === tab);
  });
  $("viewCheck").classList.toggle("hidden", tab !== "check");
  $("viewOutline").classList.toggle("hidden", tab !== "outline");
  $("viewRules").classList.toggle("hidden", tab !== "rules");
  $("viewConnect").classList.toggle("hidden", tab !== "connect");
}

function computeEffectiveAnalysis(): AnalysisResult | null {
  if (!parsedDoc) return null;
  let effectiveScope = scope;

  // Apply "Skip first page / cover page" (skip blocks before first Chapter/Heading/Abstract)
  const skipCover = ($("chkSkipCover") as HTMLInputElement).checked;
  if (skipCover && scope.mode === "full") {
    const firstContentBlock = parsedDoc.blocks.find(
      (b) =>
        b.partPath === "word/document.xml" &&
        (b.componentType === "chapter_title" ||
          b.componentType === "abstract_title" ||
          b.componentType === "toc_title" ||
          b.componentType === "heading_1")
    );
    if (firstContentBlock && firstContentBlock.blockIndex > 0) {
      const lastIdx =
        parsedDoc.blocks.length > 0
          ? parsedDoc.blocks[parsedDoc.blocks.length - 1].blockIndex
          : 0;
      effectiveScope = {
        mode: "range",
        selectedOutlineIds: [],
        rangeStartBlock: firstContentBlock.blockIndex,
        rangeEndBlock: lastIdx,
        includePageSetup: true,
      };
    }
  }

  return analyzeDocument(parsedDoc, preset, effectiveScope);
}

function runReanalysis(): void {
  analysis = computeEffectiveAnalysis();
  renderAll();
}

async function scanActiveGoogleDoc(nextScopeMode: "full" | "selection"): Promise<void> {
  setLoading(true, "Đang đọc tài liệu Google Docs...");
  try {
    const res = await sendBg<{
      docId: string;
      title: string;
      base64: string;
    }>({ type: "FETCH_ACTIVE_GDOCS_DOCX" });

    sourceKind = "gdocs";
    currentDocId = res.docId;
    currentDocTitle = res.title;
    currentBuffer = base64ToArrayBuffer(res.base64);
    parsedDoc = await parseDocx(currentBuffer, `${res.title}.docx`);

    if (nextScopeMode === "full") {
      $("selectionBox").classList.add("hidden");
      scope = {
        mode: "full",
        selectedOutlineIds: [],
        rangeStartBlock: null,
        rangeEndBlock: null,
        includePageSetup: true,
      };
      activePriorityFilter = null;
      runReanalysis();
      showToast(`Đã quét xong "${res.title}"!`);
    } else {
      $("selectionBox").classList.remove("hidden");
      await captureAndApplySelection();
    }
  } catch (err) {
    showToast(err instanceof Error ? err.message : String(err));
  } finally {
    setLoading(false);
  }
}

async function captureAndApplySelection(): Promise<void> {
  const textarea = $<HTMLTextAreaElement>("selectionTextarea");
  if (!textarea.value.trim()) {
    try {
      const selRes = await sendBg<{ text: string }>({
        type: "CAPTURE_GDOCS_SELECTION",
      });
      if (selRes.text && selRes.text.trim()) {
        textarea.value = selRes.text.trim();
      }
    } catch {
      // User can paste manually
    }
  }
  if (textarea.value.trim()) {
    applySelectionTextToScope(textarea.value.trim());
  } else {
    showToast(
      "Bôi đen đoạn trên Google Docs (hoặc bấm Ctrl/Cmd+C rồi dán vào ô) và bấm 'Quét khối này'."
    );
  }
}

function applySelectionTextToScope(rawText: string): void {
  if (!parsedDoc) return;
  const lines = rawText
    .split(/\r?\n/)
    .map((l) => l.replace(/\s+/g, " ").trim().toLowerCase())
    .filter((l) => l.length >= 3);

  if (lines.length === 0) {
    showToast("Vui lòng nhập hoặc bôi đen ít nhất 3 ký tự.");
    return;
  }

  const mainBlocks = parsedDoc.blocks.filter(
    (b) => b.partPath === "word/document.xml" && b.text.trim().length > 0
  );
  const firstNeedle = lines[0].slice(0, 55);
  const lastNeedle = lines[lines.length - 1].slice(0, 55);

  const startB = mainBlocks.find((b) =>
    b.text.replace(/\s+/g, " ").toLowerCase().includes(firstNeedle)
  );

  if (!startB) {
    showToast("Không tìm thấy đoạn văn khớp trong tài liệu hiện tại.");
    return;
  }

  let endB = startB;
  if (lines.length > 1) {
    const foundEnd = mainBlocks.find(
      (b) =>
        b.blockIndex >= startB.blockIndex &&
        b.text.replace(/\s+/g, " ").toLowerCase().includes(lastNeedle)
    );
    if (foundEnd) endB = foundEnd;
  }

  scope = {
    mode: "range",
    selectedOutlineIds: [],
    rangeStartBlock: startB.blockIndex,
    rangeEndBlock: endB.blockIndex,
    includePageSetup: false,
  };
  activePriorityFilter = null;
  runReanalysis();
  showToast(
    `Đã quét khối từ Đoạn #${startB.blockIndex + 1} đến #${endB.blockIndex + 1}!`
  );
}

function getActiveIssues(): FormatIssue[] {
  if (!analysis) return [];
  const ignored = getIgnoredSet();
  return analysis.issues.filter((iss) => !ignored.has(makeIgnoreKey(iss)));
}

function getFilteredIssues(): FormatIssue[] {
  const active = getActiveIssues();
  const cat = ($("catFilter") as HTMLSelectElement).value;
  return active.filter((iss) => {
    if (activePriorityFilter !== null && iss.priorityBadge !== activePriorityFilter) {
      return false;
    }
    if (cat !== "all" && iss.category !== cat) return false;
    return true;
  });
}

function renderAll(): void {
  if (!parsedDoc || !analysis) return;

  const activeIssues = getActiveIssues();
  const ignoredCount = analysis.issues.length - activeIssues.length;

  // Score recalculation excluding ignored issues
  const errCnt = activeIssues.filter((i) => i.severity === "error").length;
  const warnCnt = activeIssues.filter((i) => i.severity === "warning").length;
  const infoCnt = activeIssues.filter((i) => i.severity === "info").length;

  const score =
    activeIssues.length === 0
      ? 100
      : Math.max(
          0,
          Math.min(
            99,
            Math.round(
              100 -
                ((errCnt * 3 + warnCnt * 1.2 + infoCnt * 0.4) /
                  Math.max(18, parsedDoc.stats.paragraphCount * 2.2)) *
                  100
            )
          )
        );

  const pill = $("scorePill");
  pill.textContent = `${score}/100`;
  pill.className = `score-pill ${
    score >= 90 ? "score-ok" : score >= 65 ? "score-warn" : "score-bad"
  }`;

  // Scope Notice
  const notice = $("scopeNotice");
  if (scope.mode === "range" && scope.rangeStartBlock !== null) {
    notice.classList.remove("hidden");
    const lo = Math.min(
      scope.rangeStartBlock,
      scope.rangeEndBlock ?? scope.rangeStartBlock
    );
    const hi = Math.max(
      scope.rangeStartBlock,
      scope.rangeEndBlock ?? scope.rangeStartBlock
    );
    notice.textContent = `Phạm vi: Quét khối từ Đoạn #${lo + 1} → #${hi + 1}`;
  } else if (scope.mode === "outline" && scope.selectedOutlineIds.length > 0) {
    notice.classList.remove("hidden");
    const node = parsedDoc.outline.find(
      (o) => o.id === scope.selectedOutlineIds[0]
    );
    notice.textContent = `Phạm vi mục: ${node ? node.title : "Mục đã chọn"}`;
  } else {
    notice.classList.add("hidden");
  }

  $("summaryBar").classList.remove("hidden");
  $("prioritySection").classList.remove("hidden");
  $("controlsSection").classList.remove("hidden");

  $("cntErr").textContent = `${errCnt} Lỗi`;
  $("cntWarn").textContent = `${warnCnt} Cảnh báo`;
  $("cntInfo").textContent = `${infoCnt} Gợi ý`;
  $("docStats").textContent = `${parsedDoc.stats.paragraphCount} đoạn • ${parsedDoc.stats.imageCount} ảnh • ${parsedDoc.stats.tableCount} bảng`;

  const ignoredBar = $("ignoredBar");
  if (ignoredCount > 0) {
    ignoredBar.classList.remove("hidden");
    $("ignoredCountText").textContent = `Đang ẩn ${ignoredCount} lỗi đã bỏ qua`;
  } else {
    ignoredBar.classList.add("hidden");
  }

  renderPriorityChips(activeIssues);
  renderIssues();
  renderOutline(activeIssues);
}

function renderPriorityChips(activeIssues: FormatIssue[]): void {
  const wrap = $("priorityChips");
  let html = "";
  for (let p = 1; p <= 7; p++) {
    const cnt = activeIssues.filter((i) => i.priorityBadge === p).length;
    const cls = `p-chip${
      activePriorityFilter === p ? " active" : cnt > 0 ? " has-err" : ""
    }`;
    html += `<div class="${cls}">
      <button class="p-chip-main" data-prio="${p}">
        ${PRIORITY_LABELS[p]} <span class="p-count">${cnt}</span>
      </button>
      ${
        cnt > 0
          ? `<button class="p-fix-btn" data-fix-prio="${p}" title="Fix nhanh nhóm này">⚡</button>`
          : ""
      }
    </div>`;
  }
  wrap.innerHTML = html;

  wrap.querySelectorAll<HTMLButtonElement>("[data-prio]").forEach((btn) => {
    btn.onclick = () => {
      const p = Number(btn.dataset.prio);
      activePriorityFilter = activePriorityFilter === p ? null : p;
      renderAll();
    };
  });
  wrap.querySelectorAll<HTMLButtonElement>("[data-fix-prio]").forEach((btn) => {
    btn.onclick = () => {
      const p = Number(btn.dataset.fixPrio);
      const targets = getActiveIssues().filter(
        (i) => i.priorityBadge === p && i.autoFixable && i.fixAction
      );
      executeFixes(targets, PRIORITY_LABELS[p]);
    };
  });
}

function isWordOnlyInLiveMode(iss: FormatIssue): boolean {
  return Boolean(
    sourceKind === "gdocs" &&
      bridge.bridgeUrl.trim() &&
      iss.fixAction &&
      GDOCS_WORD_ONLY_FIXES.has(iss.fixAction.type)
  );
}

function renderIssues(): void {
  const list = getFilteredIssues();
  const isLive = Boolean(sourceKind === "gdocs" && bridge.bridgeUrl.trim());
  const fixable = list.filter(
    (i) => i.autoFixable && i.fixAction && (!isLive || !isWordOnlyInLiveMode(i))
  );
  const btnFixAll = $<HTMLButtonElement>("btnFixAll");
  btnFixAll.textContent = isLive
    ? `Fix trực tiếp lên Docs (${fixable.length} lỗi)`
    : `Fix tất cả trên .docx (${fixable.length} lỗi)`;
  btnFixAll.disabled = busy || fixable.length === 0;

  const container = $("issueList");
  if (list.length === 0) {
    container.innerHTML = `<div class="state-box">
      <div class="state-icon">✅</div>
      <div class="state-title">${
        getActiveIssues().length === 0
          ? "Tài liệu đã đạt chuẩn 100%!"
          : "Không có lỗi khớp bộ lọc"
      }</div>
      <div class="state-desc">${
        getActiveIssues().length === 0
          ? "Toàn bộ phạm vi kiểm tra đã tuân thủ quy chuẩn báo cáo đồ án."
          : "Hãy đổi bộ lọc để xem các lỗi khác."
      }</div>
    </div>`;
    return;
  }

  const groupByPara = ($("chkGroupByPara") as HTMLInputElement).checked;
  if (!groupByPara) {
    container.innerHTML = list.map((iss) => renderSingleIssueCard(iss)).join("");
  } else {
    // Group issues by blockIndex
    const groups = new Map<number, FormatIssue[]>();
    for (const iss of list) {
      const arr = groups.get(iss.blockIndex) || [];
      arr.push(iss);
      groups.set(iss.blockIndex, arr);
    }
    let html = "";
    groups.forEach((items) => {
      if (items.length === 1) {
        html += renderSingleIssueCard(items[0]);
      } else {
        html += renderGroupedIssueCard(items);
      }
    });
    container.innerHTML = html;
  }

  // Bind card actions
  container.querySelectorAll<HTMLButtonElement>("[data-locate]").forEach((btn) => {
    btn.onclick = () => locateSnippet(btn.dataset.locate || "");
  });
  container.querySelectorAll<HTMLButtonElement>("[data-fix-id]").forEach((btn) => {
    btn.onclick = () => {
      const iss = list.find((i) => i.id === btn.dataset.fixId);
      if (iss) executeFixes([iss], iss.title);
    };
  });
  container
    .querySelectorAll<HTMLButtonElement>("[data-fix-block]")
    .forEach((btn) => {
      btn.onclick = () => {
        const bIdx = Number(btn.dataset.fixBlock);
        const targets = list.filter(
          (i) => i.blockIndex === bIdx && i.autoFixable && i.fixAction
        );
        executeFixes(targets, `${targets.length} lỗi trên cùng đoạn`);
      };
    });
  container
    .querySelectorAll<HTMLButtonElement>("[data-ignore-id]")
    .forEach((btn) => {
      btn.onclick = async () => {
        const iss = list.find((i) => i.id === btn.dataset.ignoreId);
        if (!iss) return;
        const docKey = getDocStorageKey();
        const cur = new Set(ignoredByDoc[docKey] || []);
        cur.add(makeIgnoreKey(iss));
        ignoredByDoc[docKey] = Array.from(cur);
        await persistIgnored();
        renderAll();
      };
    });
}

function renderSingleIssueCard(iss: FormatIssue): string {
  const sevCls =
    iss.severity === "error"
      ? "sev-error"
      : iss.severity === "warning"
      ? "sev-warning"
      : "sev-info";
  const sevTxt =
    iss.severity === "error"
      ? "Lỗi"
      : iss.severity === "warning"
      ? "Cảnh báo"
      : "Gợi ý";

  return `<div class="issue-card">
    <div class="issue-meta">
      <span class="sev-tag ${sevCls}">${sevTxt}</span>
      ${iss.priorityBadge ? `<span class="prio-tag">#${iss.priorityBadge}</span>` : ""}
      <span class="loc-text" title="${escapeHtml(iss.locationLabel)}">${escapeHtml(
        iss.locationLabel
      )}</span>
    </div>
    <div class="issue-title">${escapeHtml(iss.title)}</div>
    <div class="issue-snippet">“${highlightDash(iss.snippet)}”</div>
    <div class="diff-grid">
      <div class="diff-box diff-cur">
        <div class="diff-lbl">Hiện tại</div>
        <div class="diff-val" title="${escapeHtml(iss.currentValue)}">${escapeHtml(
          iss.currentValue
        )}</div>
      </div>
      <div class="diff-box diff-exp">
        <div class="diff-lbl">Quy chuẩn</div>
        <div class="diff-val" title="${escapeHtml(iss.expectedValue)}">${escapeHtml(
          iss.expectedValue
        )}</div>
      </div>
    </div>
    <div class="issue-actions">
      <div style="display:flex;gap:4px;">
        ${
          iss.blockIndex >= 0 && sourceKind === "gdocs"
            ? `<button class="btn btn-sm" data-locate="${escapeHtml(
                iss.snippet
              )}">Đi tới</button>`
            : ""
        }
        <button class="btn btn-sm" data-ignore-id="${iss.id}" style="color:#64748b;">Bỏ qua</button>
      </div>
      ${
        iss.autoFixable && iss.fixAction
          ? isWordOnlyInLiveMode(iss)
            ? `<button class="btn btn-sm" data-fix-id="${iss.id}" title="Google Docs không hỗ trợ thuộc tính này — bấm để sửa sẵn vào bản tải .docx" style="color:#92400e;background:#fffbeb;border-color:#fde68a;">Sửa vào .docx</button>`
            : `<button class="btn btn-primary btn-sm" data-fix-id="${iss.id}">Fix lỗi này</button>`
          : ""
      }
    </div>
  </div>`;
}

function renderGroupedIssueCard(items: FormatIssue[]): string {
  const first = items[0];
  const hasErr = items.some((i) => i.severity === "error");
  const sevCls = hasErr ? "sev-error" : "sev-warning";

  const subHtml = items
    .map(
      (iss) => `<div class="sub-issue">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:4px;margin-bottom:3px;">
        <div style="font-weight:700;font-size:11px;color:#0f172a;">
          ${iss.priorityBadge ? `<span class="prio-tag">#${iss.priorityBadge}</span> ` : ""}${escapeHtml(
            iss.title
          )}
        </div>
        <div style="display:flex;gap:3px;flex-shrink:0;">
          <button class="btn btn-sm" data-ignore-id="${iss.id}" style="padding:2px 5px;font-size:10px;color:#64748b;">Ẩn</button>
          ${
            iss.autoFixable && iss.fixAction
              ? `<button class="btn btn-soft btn-sm" data-fix-id="${iss.id}" style="padding:2px 6px;font-size:10px;">Fix</button>`
              : ""
          }
        </div>
      </div>
      <div style="font-size:10.5px;color:#64748b;">
        <span style="color:#b91c1c;">${escapeHtml(iss.currentValue)}</span> →
        <span style="color:#047857;font-weight:600;">${escapeHtml(iss.expectedValue)}</span>
      </div>
    </div>`
    )
    .join("");

  return `<div class="issue-card">
    <div class="issue-meta">
      <span class="sev-tag ${sevCls}">${items.length} lỗi cùng đoạn</span>
      <span class="loc-text" title="${escapeHtml(first.locationLabel)}">${escapeHtml(
        first.locationLabel
      )}</span>
    </div>
    <div class="issue-snippet">“${highlightDash(first.snippet)}”</div>
    ${subHtml}
    <div class="issue-actions" style="margin-top:7px;">
      ${
        first.blockIndex >= 0 && sourceKind === "gdocs"
          ? `<button class="btn btn-sm" data-locate="${escapeHtml(
              first.snippet
            )}">Đi tới đoạn</button>`
          : "<span></span>"
      }
      <button class="btn btn-primary btn-sm" data-fix-block="${
        first.blockIndex
      }">Fix hết đoạn (${items.length})</button>
    </div>
  </div>`;
}

function renderOutline(activeIssues: FormatIssue[]): void {
  const container = $("outlineList");
  if (!parsedDoc || parsedDoc.outline.length === 0) {
    container.innerHTML = `<div class="state-box"><div class="state-desc">Chưa phát hiện tiêu đề / chương nào.</div></div>`;
    return;
  }

  let html = "";
  for (const node of parsedDoc.outline) {
    const cnt = activeIssues.filter(
      (i) =>
        i.blockIndex >= node.startBlockIndex &&
        i.blockIndex <= node.endBlockIndex
    ).length;
    const pad = Math.min(node.level, 4) * 10;
    html += `<div class="outline-item lvl-${node.level}" style="margin-left:${pad}px;">
      <span class="outline-title" title="${escapeHtml(node.title)}">${escapeHtml(
        node.title
      )}</span>
      ${cnt > 0 ? `<span class="stat-badge sb-err">${cnt}</span>` : ""}
      <button class="btn btn-sm" data-outline-jump="${escapeHtml(
        node.title
      )}" style="padding:2px 6px;font-size:10px;">Đi tới</button>
      <button class="btn btn-soft btn-sm" data-outline-scan="${
        node.id
      }" style="padding:2px 6px;font-size:10px;">Quét</button>
    </div>`;
  }
  container.innerHTML = html;

  container
    .querySelectorAll<HTMLButtonElement>("[data-outline-jump]")
    .forEach((btn) => {
      btn.onclick = () => locateSnippet(btn.dataset.outlineJump || "");
    });
  container
    .querySelectorAll<HTMLButtonElement>("[data-outline-scan]")
    .forEach((btn) => {
      btn.onclick = () => {
        const id = btn.dataset.outlineScan || "";
        scope = {
          mode: "outline",
          selectedOutlineIds: [id],
          rangeStartBlock: null,
          rangeEndBlock: null,
          includePageSetup: false,
        };
        activePriorityFilter = null;
        runReanalysis();
        switchTab("check");
      };
    });
}

async function locateSnippet(snippet: string): Promise<void> {
  if (sourceKind !== "gdocs") {
    showToast("Tính năng nhảy tới đoạn chỉ áp dụng cho tab Google Docs.");
    return;
  }
  try {
    await sendBg({ type: "LOCATE_IN_GDOCS", snippet });
  } catch (err) {
    showToast(err instanceof Error ? err.message : String(err));
  }
}

function compileBridgePayloadActions(
  issues: FormatIssue[]
): Record<string, unknown>[] {
  if (!parsedDoc) return [];
  const mainBlocks = parsedDoc.blocks.filter(
    (b) => b.partPath === "word/document.xml"
  );

  // Compute occurrence index for every block's trimmed text & image-in-heading ordinal
  const occByBlock = new Map<number, number>();
  const textCounts = new Map<string, number>();
  const imgOrdByBlock = new Map<number, number>();
  let imgInHeadingCount = 0;

  for (const b of mainBlocks) {
    const norm = b.text.replace(/\s+/g, " ").trim();
    if (norm) {
      const c = textCounts.get(norm) || 0;
      occByBlock.set(b.blockIndex, c);
      textCounts.set(norm, c + 1);
    }
    if (b.hasImage && b.headingLevel !== null) {
      imgOrdByBlock.set(b.blockIndex, imgInHeadingCount++);
    }
  }

  return issues
    .filter((i) => i.autoFixable && i.fixAction)
    .map((iss) => {
      const act = iss.fixAction!;
      const block = parsedDoc!.blocks[iss.blockIndex];
      return {
        type: act.type,
        matchText: block ? block.text.trim() : "",
        occurrenceIndex: occByBlock.get(iss.blockIndex) ?? 0,
        imageOrdinal: imgOrdByBlock.get(iss.blockIndex) ?? 0,
        inTable: Boolean(block && block.inTable),
        tableIndex: block ? block.tableIndex : null,
        rowIndex: block ? block.tableRowIndex : null,
        colIndex: block ? block.tableColIndex : null,
        payload: act.payload || {},
      };
    });
}

const GDOCS_WORD_ONLY_FIXES = new Set<FixAction["type"]>([
  "fix_table_settings",
  "set_keep_with_next",
  "set_widow_control",
  "set_page_break_before",
  "fix_page_background",
]);

async function executeFixes(
  issues: FormatIssue[],
  label: string
): Promise<void> {
  if (!currentBuffer || issues.length === 0) return;

  const actions = issues
    .filter((i) => i.autoFixable && i.fixAction)
    .map((i) => i.fixAction!)
    .sort((a, b) => (ACTION_ORDER[a.type] ?? 50) - (ACTION_ORDER[b.type] ?? 50));

  if (actions.length === 0) return;

  setLoading(true, `Đang sửa: ${label}...`);
  try {
    // 1. If connected to Apps Script Bridge & active source is Google Docs -> fix LIVE on Google Docs!
    if (sourceKind === "gdocs" && currentDocId && bridge.bridgeUrl.trim()) {
      const liveIssues = issues.filter(
        (i) =>
          i.autoFixable &&
          i.fixAction &&
          !GDOCS_WORD_ONLY_FIXES.has(i.fixAction.type)
      );
      const wordOnlyCount = issues.length - liveIssues.length;

      if (liveIssues.length === 0) {
        currentBuffer = await applyDocxFixes(currentBuffer, actions, preset);
        parsedDoc = await parseDocx(currentBuffer, `${currentDocTitle}.docx`);
        runReanalysis();
        showToast(
          "Lỗi này là thiết lập riêng của Word (Google Docs API không hỗ trợ) — đã áp dụng vào bản tải .docx!"
        );
        return;
      }

      const bridgeActions = compileBridgePayloadActions(liveIssues);
      const bridgeRes = await sendBg<{ data?: { appliedCount?: number } }>({
        type: "CALL_APPS_SCRIPT_BRIDGE",
        bridgeUrl: bridge.bridgeUrl.trim(),
        payload: {
          token: bridge.bridgeToken.trim(),
          docId: currentDocId,
          actions: bridgeActions,
          pageSetup: preset.pageSetup,
        },
      });

      const applied = bridgeRes.data?.appliedCount ?? 0;

      // Re-fetch freshly updated Google Doc so Side Panel reflects live truth!
      const fresh = await sendBg<{
        docId: string;
        title: string;
        base64: string;
      }>({ type: "FETCH_ACTIVE_GDOCS_DOCX" });
      currentBuffer = base64ToArrayBuffer(fresh.base64);
      parsedDoc = await parseDocx(currentBuffer, `${fresh.title}.docx`);
      runReanalysis();

      if (applied === 0) {
        showToast(
          "Bridge chưa tìm khớp đoạn để sửa — hãy bấm 'Quét Full tài liệu' rồi thử lại."
        );
      } else if (wordOnlyCount > 0) {
        showToast(
          `Đã sửa trực tiếp ${applied} thao tác trên Google Docs (${wordOnlyCount} mục chỉ áp dụng khi xuất .docx).`
        );
      } else {
        showToast(`Đã sửa trực tiếp trên Google Docs (${applied} thao tác)!`);
      }
      return;
    }

    // 2. Otherwise fix on the in-memory .docx buffer (so user can download fixed .docx immediately)
    const seenPage = new Set<string>();
    const deduped = actions.filter((a) => {
      if (a.type === "fix_page_setup") {
        const k = `p-${a.sectionIndex ?? 0}`;
        if (seenPage.has(k)) return false;
        seenPage.add(k);
      }
      return true;
    });

    currentBuffer = await applyDocxFixes(currentBuffer, deduped, preset);
    parsedDoc = await parseDocx(currentBuffer, `${currentDocTitle}.docx`);
    runReanalysis();
    showToast(
      sourceKind === "gdocs"
        ? `Đã sửa trên bản .docx tạm (bấm 'Tải .docx' hoặc nối Bridge ở tab Kết nối để sửa thẳng Google Docs).`
        : `Đã sửa thành công: ${label}!`
    );
  } catch (err) {
    showToast(`Lỗi khi sửa: ${err instanceof Error ? err.message : String(err)}`);
  } finally {
    setLoading(false);
  }
}

function renderRulesForm(): void {
  $<HTMLInputElement>("setFont").value = preset.pageSetup.defaultFont;
  $<HTMLInputElement>("setBodyPt").value = String(
    preset.pageSetup.defaultFontSizePt
  );
  $<HTMLInputElement>("setLineSp").value = String(
    preset.pageSetup.defaultLineSpacing
  );
  $<HTMLInputElement>("setMarL").value = String(preset.pageSetup.marginLeftCm);
  $<HTMLInputElement>("setMarR").value = String(preset.pageSetup.marginRightCm);
  $<HTMLInputElement>("setMarT").value = String(preset.pageSetup.marginTopCm);
  $<HTMLInputElement>("setMarB").value = String(preset.pageSetup.marginBottomCm);

  $("toggleList").innerHTML = TOGGLE_META.map(
    ([key, label]) => `<label class="toggle-item">
      <input type="checkbox" id="tg_${key}" ${preset.toggles[key] ? "checked" : ""} />
      <span>${escapeHtml(label)}</span>
    </label>`
  ).join("");
}

async function saveRulesFromForm(): Promise<void> {
  const font = $<HTMLInputElement>("setFont").value.trim() || "Times New Roman";
  const bodyPt = Number($<HTMLInputElement>("setBodyPt").value) || 13;
  const lineSp = Number($<HTMLInputElement>("setLineSp").value) || 1.5;

  preset.pageSetup.defaultFont = font;
  preset.pageSetup.defaultFontSizePt = bodyPt;
  preset.pageSetup.defaultLineSpacing = lineSp;
  preset.pageSetup.marginLeftCm = Number($<HTMLInputElement>("setMarL").value) || 3;
  preset.pageSetup.marginRightCm = Number($<HTMLInputElement>("setMarR").value) || 2;
  preset.pageSetup.marginTopCm = Number($<HTMLInputElement>("setMarT").value) || 2;
  preset.pageSetup.marginBottomCm = Number($<HTMLInputElement>("setMarB").value) || 2;

  // Apply font & body size across relevant component rules
  Object.values(preset.components).forEach((c) => {
    if (c.id !== "code_block" && c.id !== "inline_code" && c.id !== "equation") {
      c.fontFamily = font;
    }
  });
  preset.components.body_text.fontSizePt = bodyPt;
  preset.components.body_text.lineSpacing = lineSp;
  preset.components.bullet_list.fontSizePt = bodyPt;
  preset.components.numbered_list.fontSizePt = bodyPt;
  preset.components.abstract_content.fontSizePt = bodyPt;

  for (const [key] of TOGGLE_META) {
    const cb = $<HTMLInputElement>(`tg_${key}`);
    if (cb) preset.toggles[key] = cb.checked;
  }

  await chrome.storage.local.set({ [STORAGE_PRESET_KEY]: preset });
  runReanalysis();
  switchTab("check");
  showToast("Đã lưu bộ quy chuẩn và quét lại!");
}

async function init(): Promise<void> {
  // Load saved state
  try {
    const stored = await chrome.storage.local.get([
      STORAGE_PRESET_KEY,
      STORAGE_BRIDGE_KEY,
      STORAGE_IGNORE_KEY,
    ]);
    if (stored[STORAGE_PRESET_KEY]) {
      preset = stored[STORAGE_PRESET_KEY] as FormatPreset;
    }
    if (stored[STORAGE_BRIDGE_KEY]) {
      bridge = stored[STORAGE_BRIDGE_KEY] as BridgeConfig;
    }
    if (stored[STORAGE_IGNORE_KEY]) {
      ignoredByDoc = stored[STORAGE_IGNORE_KEY] as Record<string, string[]>;
    }
  } catch {
    // ignore
  }

  $<HTMLInputElement>("bridgeUrlInput").value = bridge.bridgeUrl || "";
  $<HTMLInputElement>("bridgeTokenInput").value = bridge.bridgeToken || "";
  updateBridgeBadge();
  renderRulesForm();
  await refreshActiveTab();

  // Tabs
  document.querySelectorAll<HTMLButtonElement>(".tab-btn").forEach((btn) => {
    btn.onclick = () =>
      switchTab(btn.dataset.tab as "check" | "outline" | "rules" | "connect");
  });
  $("bridgeBadge").onclick = () => switchTab("connect");
  $("btnRefreshTab").onclick = () => refreshActiveTab();

  // Scan buttons
  $("btnScanFull").onclick = () => scanActiveGoogleDoc("full");
  $("btnScanSel").onclick = () => {
    if (parsedDoc) {
      $("selectionBox").classList.toggle("hidden");
      if (!$("selectionBox").classList.contains("hidden")) {
        captureAndApplySelection();
      }
    } else {
      scanActiveGoogleDoc("selection");
    }
  };
  $("btnGrabSel").onclick = async () => {
    $<HTMLTextAreaElement>("selectionTextarea").value = "";
    await captureAndApplySelection();
  };
  $("btnRunSelScan").onclick = async () => {
    const txt = $<HTMLTextAreaElement>("selectionTextarea").value.trim();
    if (!parsedDoc) {
      await scanActiveGoogleDoc("selection");
    } else {
      applySelectionTextToScope(txt);
    }
  };

  // Local .docx fallback
  $<HTMLInputElement>("localDocxInput").onchange = async (e) => {
    const file = (e.target as HTMLInputElement).files?.[0];
    if (!file) return;
    setLoading(true, `Đang đọc ${file.name}...`);
    try {
      sourceKind = "local";
      currentDocId = null;
      currentDocTitle = file.name.replace(/\.docx$/i, "");
      currentBuffer = await file.arrayBuffer();
      parsedDoc = await parseDocx(currentBuffer, file.name);
      scope = {
        mode: "full",
        selectedOutlineIds: [],
        rangeStartBlock: null,
        rangeEndBlock: null,
        includePageSetup: true,
      };
      $("activeDocTitle").textContent = `📁 ${file.name}`;
      runReanalysis();
      showToast(`Đã nạp file cục bộ ${file.name}!`);
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err));
    } finally {
      setLoading(false);
      (e.target as HTMLInputElement).value = "";
    }
  };

  // Filters & options
  $("catFilter").onchange = () => renderIssues();
  $("chkGroupByPara").onchange = () => renderIssues();
  $("chkSkipCover").onchange = () => runReanalysis();

  // Fix All
  $("btnFixAll").onclick = () => {
    const isLive = Boolean(sourceKind === "gdocs" && bridge.bridgeUrl.trim());
    const targets = getFilteredIssues().filter(
      (i) =>
        i.autoFixable && i.fixAction && (!isLive || !isWordOnlyInLiveMode(i))
    );
    executeFixes(targets, `${targets.length} lỗi`);
  };

  // Restore ignored
  $("btnRestoreIgnored").onclick = async () => {
    delete ignoredByDoc[getDocStorageKey()];
    await persistIgnored();
    renderAll();
    showToast("Đã khôi phục tất cả lỗi bị ẩn.");
  };

  // Download fixed .docx
  $("btnDownloadDocx").onclick = () => {
    if (!currentBuffer) return;
    const blob = new Blob([currentBuffer], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${currentDocTitle || "report"}_ChuanHoa.docx`;
    a.click();
    URL.revokeObjectURL(url);
  };

  // Export Markdown report
  $("btnExportMd").onclick = () => {
    if (!parsedDoc || !analysis) return;
    const md = exportReportAsMarkdown(parsedDoc, analysis, preset);
    const blob = new Blob([md], { type: "text/markdown;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `AuditReport_${currentDocTitle || "report"}.md`;
    a.click();
    URL.revokeObjectURL(url);
  };

  // Preset quick buttons
  document.querySelectorAll<HTMLButtonElement>(".preset-btn").forEach((btn) => {
    btn.onclick = async () => {
      const id = btn.dataset.preset;
      const found = DEFAULT_PRESETS.find((p) => p.id === id);
      if (!found) return;
      preset = JSON.parse(JSON.stringify(found));
      await chrome.storage.local.set({ [STORAGE_PRESET_KEY]: preset });
      renderRulesForm();
      runReanalysis();
      showToast(`Đã nạp Preset: ${found.name}`);
    };
  });
  $("btnSaveRules").onclick = () => saveRulesFromForm();

  // Bridge Connect tab
  $("btnCopyCodeGs").onclick = async () => {
    try {
      const resp = await fetch(chrome.runtime.getURL("sidepanel/Code.gs.txt"));
      const codeText = await resp.text();
      await navigator.clipboard.writeText(codeText);
      showToast("Đã copy toàn bộ mã Code.gs! Dán vào script.google.com và Deploy.");
    } catch {
      showToast("Không copy được tự động — hãy mở file apps-script/Code.gs trong repo.");
    }
  };

  $("btnSaveBridge").onclick = async () => {
    bridge = {
      bridgeUrl: $<HTMLInputElement>("bridgeUrlInput").value.trim(),
      bridgeToken: $<HTMLInputElement>("bridgeTokenInput").value.trim(),
    };
    await chrome.storage.local.set({ [STORAGE_BRIDGE_KEY]: bridge });
    updateBridgeBadge();
    renderIssues();
    showToast("Đã lưu cấu hình Apps Script Bridge!");
  };

  $("btnPingBridge").onclick = async () => {
    const url = $<HTMLInputElement>("bridgeUrlInput").value.trim();
    const token = $<HTMLInputElement>("bridgeTokenInput").value.trim();
    if (!url) {
      showToast("Vui lòng dán URL Apps Script Web App (/exec) trước.");
      return;
    }
    setLoading(true, "Đang kiểm tra kết nối Bridge...");
    try {
      await sendBg({
        type: "CALL_APPS_SCRIPT_BRIDGE",
        bridgeUrl: url,
        payload: { ping: true, token },
      });
      bridge = { bridgeUrl: url, bridgeToken: token };
      await chrome.storage.local.set({ [STORAGE_BRIDGE_KEY]: bridge });
      updateBridgeBadge();
      renderIssues();
      showToast("Kết nối Bridge thành công! Bấm Fix sẽ sửa thẳng Google Docs.");
    } catch (err) {
      showToast(err instanceof Error ? err.message : String(err));
    } finally {
      setLoading(false);
    }
  };

  // Watch Chrome tab switches so active doc indicator stays live
  chrome.tabs?.onActivated?.addListener(() => {
    refreshActiveTab();
  });
  chrome.tabs?.onUpdated?.addListener((_id, info) => {
    if (info.status === "complete") refreshActiveTab();
  });

  // Auto-scan immediately if already on a Google Docs tab!
  if (activeTab && activeTab.isGoogleDoc) {
    scanActiveGoogleDoc("full");
  }
}

document.addEventListener("DOMContentLoaded", init);
