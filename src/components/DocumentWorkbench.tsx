"use client";

import React, { useMemo, useRef, useState } from "react";
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  Eye,
  EyeOff,
  FileCheck2,
  Filter,
  Image as ImageIcon,
  Info,
  Layers,
  ListTree,
  Search,
  Sparkles,
  Table as TableIcon,
  Target,
  Wand2,
  Zap,
  Crosshair,
  X,
} from "lucide-react";
import {
  AnalysisResult,
  AnalysisScope,
  FixAction,
  FormatIssue,
  FormatPreset,
  IssueCategory,
  ParagraphBlock,
  ParsedDocument,
} from "@/lib/types";
import { PRIORITY_ERROR_META } from "@/lib/presets";

interface DocumentWorkbenchProps {
  doc: ParsedDocument;
  analysis: AnalysisResult;
  preset: FormatPreset;
  scope: AnalysisScope;
  ignoredIds: Set<string>;
  isFixing: boolean;
  onScopeChange: (scope: AnalysisScope) => void;
  onApplyFixes: (actions: FixAction[], label: string) => void;
  onToggleIgnore: (issueId: string) => void;
  onClearIgnored: () => void;
}

const CATEGORY_TABS: { key: "all" | IssueCategory; label: string }[] = [
  { key: "all", label: "Tất cả" },
  { key: "priority", label: "7 Lỗi ưu tiên" },
  { key: "typography", label: "Font & Căn lề" },
  { key: "spacing", label: "Giãn dòng & Lề đoạn" },
  { key: "layout", label: "Bố cục trang" },
  { key: "numbering", label: "Đánh số" },
  { key: "word_setup", label: "Word Setup" },
];

function highlightEmDash(text: string): React.ReactNode {
  if (!/[—–]/.test(text)) return text;
  const parts = text.split(/([—–])/g);
  return parts.map((part, idx) =>
    part === "—" || part === "–" ? (
      <mark
        key={idx}
        className="rounded bg-rose-200 px-1 font-bold text-rose-900"
      >
        {part}
      </mark>
    ) : (
      <React.Fragment key={idx}>{part}</React.Fragment>
    )
  );
}

export function DocumentWorkbench({
  doc,
  analysis,
  preset,
  scope,
  ignoredIds,
  isFixing,
  onScopeChange,
  onApplyFixes,
  onToggleIgnore,
  onClearIgnored,
}: DocumentWorkbenchProps) {
  const [categoryFilter, setCategoryFilter] = useState<"all" | IssueCategory>(
    "all"
  );
  const [priorityFilter, setPriorityFilter] = useState<number | null>(null);
  const [searchQuery, setSearchQuery] = useState("");
  const [selectedBlockIndex, setSelectedBlockIndex] = useState<number | null>(
    null
  );
  const [onlyShowIssueBlocks, setOnlyShowIssueBlocks] = useState(false);
  const [pasteLookupText, setPasteLookupText] = useState("");
  const [pasteLookupMsg, setPasteLookupMsg] = useState<string | null>(null);

  const blockRefs = useRef<Record<number, HTMLDivElement | null>>({});

  // Visible issues (excluding ignored)
  const activeIssues = useMemo(
    () => analysis.issues.filter((i) => !ignoredIds.has(i.id)),
    [analysis.issues, ignoredIds]
  );

  // Map blockIndex -> issues on that block
  const issuesByBlock = useMemo(() => {
    const map = new Map<number, FormatIssue[]>();
    for (const iss of activeIssues) {
      const list = map.get(iss.blockIndex) || [];
      list.push(iss);
      map.set(iss.blockIndex, list);
    }
    return map;
  }, [activeIssues]);

  // Outline issue counts
  const outlineIssueCounts = useMemo(() => {
    const counts = new Map<string, number>();
    for (const node of doc.outline) {
      let c = 0;
      for (const iss of activeIssues) {
        if (
          iss.blockIndex >= node.startBlockIndex &&
          iss.blockIndex <= node.endBlockIndex
        ) {
          c++;
        }
      }
      counts.set(node.id, c);
    }
    return counts;
  }, [doc.outline, activeIssues]);

  // Filtered issue list for Right Column
  const filteredIssues = useMemo(() => {
    return activeIssues.filter((iss) => {
      if (priorityFilter !== null && iss.priorityBadge !== priorityFilter) {
        return false;
      }
      if (categoryFilter !== "all" && iss.category !== categoryFilter) {
        return false;
      }
      if (selectedBlockIndex !== null && iss.blockIndex !== selectedBlockIndex) {
        return false;
      }
      if (searchQuery.trim()) {
        const q = searchQuery.toLowerCase();
        const hay =
          `${iss.title} ${iss.description} ${iss.snippet} ${iss.locationLabel}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [
    activeIssues,
    priorityFilter,
    categoryFilter,
    selectedBlockIndex,
    searchQuery,
  ]);

  const fixableFiltered = useMemo(
    () =>
      filteredIssues
        .filter((i) => i.autoFixable && i.fixAction)
        .map((i) => i.fixAction!),
    [filteredIssues]
  );

  // Main document blocks for Center Preview
  const mainBlocks = useMemo(
    () =>
      doc.blocks.filter(
        (b) =>
          b.partPath === "word/document.xml" &&
          (b.text.trim().length > 0 || b.hasImage)
      ),
    [doc.blocks]
  );

  // Compute which blocks are inside active scope for dimming out-of-scope blocks
  const activeScopeSet = useMemo(() => {
    if (scope.mode === "full") return null;
    const s = new Set<number>();
    if (scope.mode === "outline") {
      const sel = new Set(scope.selectedOutlineIds);
      for (const node of doc.outline) {
        if (sel.has(node.id)) {
          for (let i = node.startBlockIndex; i <= node.endBlockIndex; i++) {
            s.add(i);
          }
        }
      }
    } else if (scope.mode === "range") {
      if (scope.rangeStartBlock !== null && scope.rangeEndBlock !== null) {
        const lo = Math.min(scope.rangeStartBlock, scope.rangeEndBlock);
        const hi = Math.max(scope.rangeStartBlock, scope.rangeEndBlock);
        for (let i = lo; i <= hi; i++) s.add(i);
      } else if (scope.rangeStartBlock !== null) {
        s.add(scope.rangeStartBlock);
      }
    }
    return s;
  }, [doc.outline, scope]);

  const visiblePreviewBlocks = useMemo(() => {
    if (!onlyShowIssueBlocks) return mainBlocks;
    return mainBlocks.filter((b) => (issuesByBlock.get(b.blockIndex)?.length || 0) > 0);
  }, [mainBlocks, onlyShowIssueBlocks, issuesByBlock]);

  const jumpToBlock = (blockIndex: number) => {
    if (blockIndex < 0) return;
    setSelectedBlockIndex(blockIndex);
    const el = blockRefs.current[blockIndex];
    if (el) {
      el.scrollIntoView({ behavior: "smooth", block: "center" });
    }
  };

  const handleBlockClick = (b: ParagraphBlock) => {
    if (scope.mode === "range") {
      // Interactive range picker: 1st click sets start, 2nd click sets end, 3rd click starts new range
      if (scope.rangeStartBlock === null || scope.rangeEndBlock !== null) {
        onScopeChange({
          ...scope,
          rangeStartBlock: b.blockIndex,
          rangeEndBlock: null,
        });
      } else {
        onScopeChange({
          ...scope,
          rangeEndBlock: b.blockIndex,
        });
      }
      return;
    }

    // Normal mode: filter issues to this block (click again to clear)
    setSelectedBlockIndex((prev) =>
      prev === b.blockIndex ? null : b.blockIndex
    );
  };

  const handleFindPastedBlock = () => {
    const query = pasteLookupText.trim();
    if (!query) return;
    const lines = query
      .split(/\r?\n/)
      .map((l) => l.trim().toLowerCase())
      .filter((l) => l.length >= 4);

    if (lines.length === 0) {
      setPasteLookupMsg("Vui lòng dán ít nhất 4 ký tự để tìm khối.");
      return;
    }

    const firstNeedle = lines[0].slice(0, 60);
    const lastNeedle = lines[lines.length - 1].slice(0, 60);

    const startBlock = mainBlocks.find((b) =>
      b.text.toLowerCase().includes(firstNeedle)
    );
    if (!startBlock) {
      setPasteLookupMsg("Không tìm thấy đoạn văn khớp trong tài liệu.");
      return;
    }

    let endBlock = startBlock;
    if (lines.length > 1) {
      const foundEnd = mainBlocks.find(
        (b) =>
          b.blockIndex >= startBlock.blockIndex &&
          b.text.toLowerCase().includes(lastNeedle)
      );
      if (foundEnd) endBlock = foundEnd;
    }

    onScopeChange({
      ...scope,
      mode: "range",
      rangeStartBlock: startBlock.blockIndex,
      rangeEndBlock: endBlock.blockIndex,
    });
    setPasteLookupMsg(
      `Đã khoanh vùng từ Đoạn #${startBlock.blockIndex + 1} đến Đoạn #${endBlock.blockIndex + 1}.`
    );
    const el = blockRefs.current[startBlock.blockIndex];
    if (el) el.scrollIntoView({ behavior: "smooth", block: "center" });
  };

  const toggleOutlineId = (id: string) => {
    const exists = scope.selectedOutlineIds.includes(id);
    const nextIds = exists
      ? scope.selectedOutlineIds.filter((x) => x !== id)
      : [...scope.selectedOutlineIds, id];
    onScopeChange({
      ...scope,
      mode: "outline",
      selectedOutlineIds: nextIds,
    });
  };

  const handleFixPriorityGroup = (priorityNum: number) => {
    const actions = activeIssues
      .filter(
        (i) => i.priorityBadge === priorityNum && i.autoFixable && i.fixAction
      )
      .map((i) => i.fixAction!);
    if (actions.length === 0) return;
    onApplyFixes(
      actions,
      `Fix ${actions.length} lỗi ${PRIORITY_ERROR_META[priorityNum].shortLabel}`
    );
  };

  const pageIssues = activeIssues.filter((i) => i.blockIndex === -1);
  const ps = doc.pageSetups[0];

  const scoreColor =
    analysis.score >= 90
      ? "text-emerald-600 bg-emerald-50 border-emerald-200"
      : analysis.score >= 65
      ? "text-amber-600 bg-amber-50 border-amber-200"
      : "text-rose-600 bg-rose-50 border-rose-200";

  return (
    <div className="flex flex-col h-[calc(100vh-57px)] overflow-hidden">
      {/* TOP SUMMARY & 7 PRIORITY CHIPS BAR */}
      <div className="border-b border-slate-200 bg-white px-4 py-2.5 shrink-0">
        <div className="flex flex-wrap items-center justify-between gap-3 mb-2">
          {/* Score + Counts */}
          <div className="flex flex-wrap items-center gap-3">
            <div
              className={`inline-flex items-center gap-2 rounded-xl border px-3 py-1.5 ${scoreColor}`}
            >
              <FileCheck2 className="h-4 w-4" />
              <span className="text-xs font-medium">Điểm chuẩn hóa:</span>
              <span className="text-base font-bold">{analysis.score}/100</span>
            </div>

            <div className="flex items-center gap-2 text-xs">
              <span className="inline-flex items-center gap-1 rounded-lg bg-rose-50 px-2.5 py-1 font-semibold text-rose-700 border border-rose-100">
                <AlertCircle className="h-3.5 w-3.5" />
                {activeIssues.filter((i) => i.severity === "error").length} Lỗi
              </span>
              <span className="inline-flex items-center gap-1 rounded-lg bg-amber-50 px-2.5 py-1 font-semibold text-amber-700 border border-amber-100">
                <AlertTriangle className="h-3.5 w-3.5" />
                {activeIssues.filter((i) => i.severity === "warning").length}{" "}
                Cảnh báo
              </span>
              <span className="inline-flex items-center gap-1 rounded-lg bg-sky-50 px-2.5 py-1 font-semibold text-sky-700 border border-sky-100">
                <Info className="h-3.5 w-3.5" />
                {activeIssues.filter((i) => i.severity === "info").length} Gợi ý
              </span>
            </div>

            <span className="hidden xl:inline text-xs text-slate-400">
              {doc.stats.wordCount.toLocaleString()} từ •{" "}
              {doc.stats.paragraphCount} đoạn • {doc.stats.headingCount} tiêu đề
              • {doc.stats.imageCount} ảnh • {doc.stats.tableCount} bảng
            </span>
          </div>

          {/* Fix All CTA */}
          <div className="flex items-center gap-2">
            {ignoredIds.size > 0 && (
              <button
                onClick={onClearIgnored}
                className="text-xs font-medium text-slate-500 hover:text-slate-800 underline cursor-pointer"
              >
                Hiện lại {ignoredIds.size} lỗi đã bỏ qua
              </button>
            )}
            <button
              disabled={isFixing || fixableFiltered.length === 0}
              onClick={() =>
                onApplyFixes(
                  fixableFiltered,
                  `Fix ${fixableFiltered.length} lỗi đang hiển thị`
                )
              }
              className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 px-4 py-1.5 text-xs font-semibold text-white shadow-sm hover:bg-indigo-700 disabled:opacity-40 transition cursor-pointer"
            >
              <Sparkles className="h-3.5 w-3.5" />
              {isFixing
                ? "Đang sửa..."
                : `Fix tất cả (${fixableFiltered.length} lỗi)`}
            </button>
          </div>
        </div>

        {/* 7 Practical Priority Quick Chips */}
        <div className="flex items-center gap-1.5 overflow-x-auto pb-0.5 custom-scroll">
          <span className="text-[11px] font-semibold text-slate-400 uppercase tracking-wider shrink-0 mr-1">
            7 Lỗi ưu tiên:
          </span>
          {([1, 2, 3, 4, 5, 6, 7] as const).map((num) => {
            const count = activeIssues.filter(
              (i) => i.priorityBadge === num
            ).length;
            const isActive = priorityFilter === num;
            return (
              <div
                key={num}
                className={`inline-flex items-center rounded-lg border text-xs shrink-0 transition ${
                  isActive
                    ? "border-indigo-500 bg-indigo-50 text-indigo-800"
                    : count > 0
                    ? "border-rose-200 bg-rose-50/70 text-rose-800"
                    : "border-slate-200 bg-slate-50 text-slate-400"
                }`}
              >
                <button
                  onClick={() =>
                    setPriorityFilter((prev) => (prev === num ? null : num))
                  }
                  className="px-2 py-1 font-medium flex items-center gap-1.5 cursor-pointer"
                  title={PRIORITY_ERROR_META[num].title}
                >
                  <span>{PRIORITY_ERROR_META[num].shortLabel}</span>
                  <span
                    className={`rounded-full px-1.5 text-[10px] font-bold ${
                      count > 0
                        ? "bg-rose-600 text-white"
                        : "bg-emerald-100 text-emerald-700"
                    }`}
                  >
                    {count}
                  </span>
                </button>
                {count > 0 && (
                  <button
                    disabled={isFixing}
                    onClick={() => handleFixPriorityGroup(num)}
                    title={`Auto-fix tất cả ${count} lỗi ${PRIORITY_ERROR_META[num].shortLabel}`}
                    className="border-l border-rose-200 px-1.5 py-1 text-rose-700 hover:bg-rose-100 rounded-r-lg cursor-pointer"
                  >
                    <Zap className="h-3 w-3" />
                  </button>
                )}
              </div>
            );
          })}
          {priorityFilter !== null && (
            <button
              onClick={() => setPriorityFilter(null)}
              className="text-xs text-indigo-600 hover:underline ml-1 shrink-0 cursor-pointer"
            >
              Xóa lọc
            </button>
          )}
        </div>
      </div>

      {/* 3-PANE WORKBENCH */}
      <div className="flex-1 grid grid-cols-1 lg:grid-cols-12 min-h-0 overflow-hidden">
        {/* LEFT PANE: Scope Selector & Outline */}
        <aside className="lg:col-span-3 xl:col-span-2 border-r border-slate-200 bg-slate-50/70 flex flex-col min-h-0">
          <div className="p-3 border-b border-slate-200 bg-white">
            <div className="flex items-center gap-1.5 text-xs font-bold text-slate-800 mb-2">
              <Target className="h-3.5 w-3.5 text-indigo-600" />
              Phạm vi Quét (Scope)
            </div>
            <div className="grid grid-cols-3 gap-1 rounded-lg bg-slate-100 p-0.5 text-[11px] font-semibold">
              <button
                onClick={() =>
                  onScopeChange({ ...scope, mode: "full", includePageSetup: true })
                }
                className={`rounded-md py-1.5 transition cursor-pointer ${
                  scope.mode === "full"
                    ? "bg-white text-indigo-700 shadow-xs"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Full
              </button>
              <button
                onClick={() =>
                  onScopeChange({
                    ...scope,
                    mode: "outline",
                    selectedOutlineIds:
                      scope.selectedOutlineIds.length > 0
                        ? scope.selectedOutlineIds
                        : doc.outline.slice(0, 1).map((n) => n.id),
                  })
                }
                className={`rounded-md py-1.5 transition cursor-pointer ${
                  scope.mode === "outline"
                    ? "bg-white text-indigo-700 shadow-xs"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Chương/Mục
              </button>
              <button
                onClick={() =>
                  onScopeChange({
                    ...scope,
                    mode: "range",
                  })
                }
                className={`rounded-md py-1.5 transition cursor-pointer ${
                  scope.mode === "range"
                    ? "bg-white text-indigo-700 shadow-xs"
                    : "text-slate-600 hover:text-slate-900"
                }`}
              >
                Quét khối
              </button>
            </div>
          </div>

          {/* Range Mode Helper */}
          {scope.mode === "range" && (
            <div className="p-3 border-b border-indigo-200 bg-indigo-50/70 space-y-2">
              <p className="text-[11px] text-indigo-900 leading-snug">
                <strong>Cách 1:</strong> Click 1 đoạn làm{" "}
                <span className="underline">điểm đầu</span> và 1 đoạn làm{" "}
                <span className="underline">điểm cuối</span> trên khung Preview
                ở giữa.
              </p>
              <div className="text-[11px] font-semibold text-indigo-800 bg-white rounded-md px-2 py-1 border border-indigo-200">
                {scope.rangeStartBlock !== null
                  ? `Đang chọn: Đoạn #${Math.min(scope.rangeStartBlock, scope.rangeEndBlock ?? scope.rangeStartBlock) + 1} → #${Math.max(scope.rangeStartBlock, scope.rangeEndBlock ?? scope.rangeStartBlock) + 1}`
                  : "Chưa chọn dải đoạn nào"}
              </div>
              <div className="pt-1 border-t border-indigo-200/70">
                <label className="block text-[11px] font-medium text-indigo-900 mb-1">
                  Cách 2: Dán đoạn copy từ Docs/Word để tìm khối:
                </label>
                <textarea
                  rows={2}
                  value={pasteLookupText}
                  onChange={(e) => setPasteLookupText(e.target.value)}
                  placeholder="Dán 1 phần nội dung cần check..."
                  className="w-full rounded-md border border-indigo-200 bg-white p-1.5 text-xs focus:outline-none focus:ring-1 focus:ring-indigo-500"
                />
                <button
                  onClick={handleFindPastedBlock}
                  className="mt-1 w-full rounded-md bg-indigo-600 py-1 text-[11px] font-semibold text-white hover:bg-indigo-700 cursor-pointer"
                >
                  Khoanh vùng khối này
                </button>
                {pasteLookupMsg && (
                  <p className="mt-1 text-[11px] text-indigo-800">
                    {pasteLookupMsg}
                  </p>
                )}
              </div>
            </div>
          )}

          {/* Outline Tree */}
          <div className="flex-1 overflow-y-auto custom-scroll p-3">
            <div className="flex items-center justify-between mb-2">
              <span className="flex items-center gap-1.5 text-[11px] font-bold uppercase tracking-wider text-slate-500">
                <ListTree className="h-3.5 w-3.5" />
                Cấu trúc Tài liệu ({doc.outline.length})
              </span>
              {scope.mode === "outline" && doc.outline.length > 0 && (
                <button
                  onClick={() =>
                    onScopeChange({
                      ...scope,
                      selectedOutlineIds:
                        scope.selectedOutlineIds.length === doc.outline.length
                          ? []
                          : doc.outline.map((n) => n.id),
                    })
                  }
                  className="text-[11px] font-medium text-indigo-600 hover:underline cursor-pointer"
                >
                  {scope.selectedOutlineIds.length === doc.outline.length
                    ? "Bỏ hết"
                    : "Chọn hết"}
                </button>
              )}
            </div>

            {doc.outline.length === 0 ? (
              <p className="text-xs text-slate-400 italic">
                Chưa phát hiện tiêu đề / chương nào.
              </p>
            ) : (
              <div className="space-y-1">
                {doc.outline.map((node) => {
                  const cnt = outlineIssueCounts.get(node.id) || 0;
                  const checked = scope.selectedOutlineIds.includes(node.id);
                  return (
                    <div
                      key={node.id}
                      style={{ paddingLeft: `${Math.min(node.level, 4) * 10}px` }}
                      className="flex items-center gap-1.5 rounded-lg px-1.5 py-1 hover:bg-white transition"
                    >
                      {scope.mode === "outline" && (
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleOutlineId(node.id)}
                          className="h-3.5 w-3.5 rounded border-slate-300 text-indigo-600 shrink-0 cursor-pointer"
                        />
                      )}
                      <button
                        onClick={() => {
                          if (scope.mode === "outline") {
                            toggleOutlineId(node.id);
                          }
                          jumpToBlock(node.startBlockIndex);
                        }}
                        className="flex-1 text-left text-xs text-slate-700 hover:text-indigo-700 truncate cursor-pointer"
                        title={node.title}
                      >
                        <span
                          className={
                            node.level === 0 ? "font-bold text-slate-900" : ""
                          }
                        >
                          {node.title}
                        </span>
                      </button>
                      {cnt > 0 && (
                        <span className="shrink-0 rounded-full bg-rose-100 px-1.5 py-0.5 text-[10px] font-bold text-rose-700">
                          {cnt}
                        </span>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </div>

          {/* Page Setup Mini Card */}
          {ps && (
            <div className="p-3 border-t border-slate-200 bg-white">
              <div className="flex items-center justify-between mb-1">
                <span className="text-[11px] font-bold text-slate-700">
                  Bố cục trang
                </span>
                {pageIssues.length === 0 ? (
                  <span className="inline-flex items-center gap-1 text-[10px] font-semibold text-emerald-700 bg-emerald-50 px-1.5 py-0.5 rounded">
                    <CheckCircle2 className="h-3 w-3" /> Chuẩn
                  </span>
                ) : (
                  <button
                    disabled={isFixing}
                    onClick={() =>
                      onApplyFixes(
                        pageIssues
                          .filter((i) => i.fixAction)
                          .map((i) => i.fixAction!),
                        "Chuẩn hóa bố cục trang A4 & Lề"
                      )
                    }
                    className="inline-flex items-center gap-1 text-[10px] font-semibold text-white bg-indigo-600 hover:bg-indigo-700 px-2 py-0.5 rounded cursor-pointer"
                  >
                    <Wand2 className="h-2.5 w-2.5" /> Fix A4
                  </button>
                )}
              </div>
              <div className="text-[11px] text-slate-500 space-y-0.5">
                <div>
                  Khổ: <strong>{ps.widthCm} × {ps.heightCm} cm</strong> (
                  {ps.orientation})
                </div>
                <div>
                  Lề: L {ps.marginLeftCm} • R {ps.marginRightCm} • T{" "}
                  {ps.marginTopCm} • B {ps.marginBottomCm} cm
                </div>
              </div>
            </div>
          )}
        </aside>

        {/* CENTER PANE: Interactive Document Preview */}
        <section className="lg:col-span-5 xl:col-span-6 flex flex-col min-h-0 bg-slate-100/70 border-r border-slate-200">
          <div className="flex items-center justify-between border-b border-slate-200 bg-white px-4 py-2 shrink-0">
            <div className="flex items-center gap-2">
              <Layers className="h-4 w-4 text-slate-500" />
              <span className="text-xs font-bold text-slate-800">
                Xem trước Tài liệu ({visiblePreviewBlocks.length} đoạn)
              </span>
              {selectedBlockIndex !== null && (
                <button
                  onClick={() => setSelectedBlockIndex(null)}
                  className="inline-flex items-center gap-1 rounded-full bg-indigo-100 px-2 py-0.5 text-[11px] font-semibold text-indigo-800 cursor-pointer"
                >
                  Đang lọc: Đoạn #{selectedBlockIndex + 1}
                  <X className="h-3 w-3" />
                </button>
              )}
            </div>
            <button
              onClick={() => setOnlyShowIssueBlocks((v) => !v)}
              className={`inline-flex items-center gap-1.5 rounded-lg border px-2.5 py-1 text-xs font-medium transition cursor-pointer ${
                onlyShowIssueBlocks
                  ? "border-rose-300 bg-rose-50 text-rose-700"
                  : "border-slate-200 bg-white text-slate-600 hover:bg-slate-50"
              }`}
            >
              {onlyShowIssueBlocks ? (
                <Eye className="h-3.5 w-3.5" />
              ) : (
                <EyeOff className="h-3.5 w-3.5" />
              )}
              {onlyShowIssueBlocks ? "Chỉ hiện đoạn lỗi" : "Hiện tất cả đoạn"}
            </button>
          </div>

          {/* Paper Canvas */}
          <div className="flex-1 overflow-y-auto custom-scroll p-4 sm:p-6">
            <div className="mx-auto max-w-3xl rounded-xl bg-white shadow-sm border border-slate-200 px-6 py-8 space-y-2.5">
              {visiblePreviewBlocks.length === 0 ? (
                <div className="text-center py-12 text-slate-500">
                  <CheckCircle2 className="h-10 w-10 text-emerald-500 mx-auto mb-2" />
                  <p className="text-sm font-medium">
                    Không có đoạn nào bị lỗi trong phạm vi này!
                  </p>
                </div>
              ) : (
                visiblePreviewBlocks.map((b) => {
                  const blockIssues = issuesByBlock.get(b.blockIndex) || [];
                  const hasError = blockIssues.some(
                    (i) => i.severity === "error"
                  );
                  const hasWarn = blockIssues.some(
                    (i) => i.severity === "warning"
                  );
                  const isSelected = selectedBlockIndex === b.blockIndex;
                  const inScope =
                    activeScopeSet === null || activeScopeSet.has(b.blockIndex);
                  const isRangeBoundary =
                    scope.mode === "range" &&
                    (scope.rangeStartBlock === b.blockIndex ||
                      scope.rangeEndBlock === b.blockIndex);

                  const alignClass =
                    b.alignment === "center"
                      ? "text-center"
                      : b.alignment === "right"
                      ? "text-right"
                      : b.alignment === "justify"
                      ? "text-justify"
                      : "text-left";

                  const sizeClass =
                    b.componentType === "report_title"
                      ? "text-xl"
                      : b.componentType === "chapter_title" ||
                        b.componentType === "subtitle"
                      ? "text-lg"
                      : b.componentType === "heading_1"
                      ? "text-base"
                      : b.componentType === "heading_2"
                      ? "text-[15px]"
                      : b.componentType === "figure_caption" ||
                        b.componentType === "table_caption" ||
                        b.componentType === "table_header" ||
                        b.componentType === "table_content"
                      ? "text-xs"
                      : "text-sm";

                  return (
                    <div
                      key={b.blockIndex}
                      ref={(el) => {
                        blockRefs.current[b.blockIndex] = el;
                      }}
                      onClick={() => handleBlockClick(b)}
                      className={`group relative rounded-lg border px-3.5 py-2.5 transition cursor-pointer ${
                        !inScope
                          ? "opacity-40 border-transparent bg-slate-50/50"
                          : isRangeBoundary
                          ? "border-indigo-500 bg-indigo-50/70 ring-2 ring-indigo-300"
                          : isSelected
                          ? "border-indigo-500 bg-indigo-50/40 ring-2 ring-indigo-200"
                          : hasError
                          ? "border-rose-200 bg-rose-50/40 hover:border-rose-300"
                          : hasWarn
                          ? "border-amber-200 bg-amber-50/30 hover:border-amber-300"
                          : blockIssues.length > 0
                          ? "border-sky-200 bg-sky-50/30 hover:border-sky-300"
                          : "border-transparent hover:border-slate-200 hover:bg-slate-50/60"
                      }`}
                    >
                      {/* Top Meta Strip */}
                      <div className="flex flex-wrap items-center justify-between gap-2 mb-1">
                        <div className="flex items-center gap-1.5 text-[10px]">
                          <span className="font-mono text-slate-400">
                            #{b.blockIndex + 1}
                          </span>
                          <span className="rounded bg-slate-100 px-1.5 py-0.5 font-semibold text-slate-600">
                            {b.componentLabel.split(" (")[0]}
                          </span>
                          {b.inTable && (
                            <span className="inline-flex items-center gap-0.5 rounded bg-violet-50 px-1.5 py-0.5 font-medium text-violet-700">
                              <TableIcon className="h-2.5 w-2.5" />
                              Bảng {(b.tableIndex ?? 0) + 1}
                            </span>
                          )}
                          <span className="text-slate-400">
                            {b.fontFamily} • {b.fontSizePt}pt
                            {b.lineSpacing ? ` • LS ${b.lineSpacing}` : ""}
                          </span>
                        </div>

                        {blockIssues.length > 0 && inScope && (
                          <span
                            className={`rounded-full px-2 py-0.5 text-[10px] font-bold ${
                              hasError
                                ? "bg-rose-600 text-white"
                                : hasWarn
                                ? "bg-amber-500 text-white"
                                : "bg-sky-600 text-white"
                            }`}
                          >
                            {blockIssues.length} lỗi
                          </span>
                        )}
                      </div>

                      {/* Image Indicator */}
                      {b.hasImage && (
                        <div
                          className={`my-1.5 inline-flex items-center gap-2 rounded-lg border px-3 py-2 text-xs font-medium ${
                            b.headingLevel !== null
                              ? "border-rose-300 bg-rose-100 text-rose-800"
                              : "border-slate-200 bg-slate-50 text-slate-600"
                          }`}
                        >
                          <ImageIcon className="h-4 w-4" />
                          <span>
                            [Hình ảnh nhúng trong tài liệu]
                            {b.headingLevel !== null
                              ? ` — ĐANG DÍNH STYLE HEADING ${b.headingLevel}!`
                              : ""}
                          </span>
                        </div>
                      )}

                      {/* Paragraph Text */}
                      {b.text.trim() && (
                        <p
                          className={`${alignClass} ${sizeClass} leading-relaxed text-slate-800 break-words ${
                            b.bold ? "font-bold" : ""
                          } ${b.italic ? "italic" : ""}`}
                          style={{
                            fontFamily: b.fontFamily
                              .toLowerCase()
                              .includes("times")
                              ? "Georgia, 'Times New Roman', serif"
                              : b.fontFamily.toLowerCase().includes("consolas")
                              ? "ui-monospace, SFMono-Regular, monospace"
                              : undefined,
                          }}
                        >
                          {highlightEmDash(b.text)}
                        </p>
                      )}
                    </div>
                  );
                })
              )}
            </div>
          </div>
        </section>

        {/* RIGHT PANE: Issue List & Auto-Fix Actions */}
        <aside className="lg:col-span-4 xl:col-span-4 flex flex-col min-h-0 bg-white">
          {/* Filters */}
          <div className="p-3 border-b border-slate-200 space-y-2.5 shrink-0">
            <div className="relative">
              <Search className="h-3.5 w-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Tìm lỗi theo từ khóa, đoạn văn, vị trí..."
                className="w-full rounded-lg border border-slate-200 bg-slate-50 pl-8 pr-3 py-1.5 text-xs focus:bg-white focus:border-indigo-400 focus:outline-none"
              />
            </div>

            <div className="flex items-center gap-1 overflow-x-auto pb-0.5 custom-scroll">
              <Filter className="h-3.5 w-3.5 text-slate-400 shrink-0 mr-0.5" />
              {CATEGORY_TABS.map((t) => {
                const count =
                  t.key === "all"
                    ? activeIssues.length
                    : activeIssues.filter((i) => i.category === t.key).length;
                const active = categoryFilter === t.key;
                return (
                  <button
                    key={t.key}
                    onClick={() => setCategoryFilter(t.key)}
                    className={`shrink-0 rounded-md px-2 py-1 text-[11px] font-semibold transition cursor-pointer ${
                      active
                        ? "bg-indigo-600 text-white"
                        : "bg-slate-100 text-slate-600 hover:bg-slate-200"
                    }`}
                  >
                    {t.label} ({count})
                  </button>
                );
              })}
            </div>
          </div>

          {/* Issue Cards List */}
          <div className="flex-1 overflow-y-auto custom-scroll p-3 space-y-2.5">
            {filteredIssues.length === 0 ? (
              <div className="flex flex-col items-center justify-center py-14 text-center px-4">
                <CheckCircle2 className="h-12 w-12 text-emerald-500 mb-3" />
                <h3 className="text-sm font-bold text-slate-900 mb-1">
                  {activeIssues.length === 0
                    ? "Tuyệt vời! Tài liệu đã đạt chuẩn!"
                    : "Không có lỗi nào khớp bộ lọc"}
                </h3>
                <p className="text-xs text-slate-500">
                  {activeIssues.length === 0
                    ? `Toàn bộ phạm vi kiểm tra đã tuân thủ "${preset.name}". Bạn có thể tải về file .docx đã chuẩn hóa ở thanh trên.`
                    : "Thử bỏ bộ lọc hoặc chuyển sang tab Tất cả để xem các lỗi còn lại."}
                </p>
              </div>
            ) : (
              filteredIssues.map((iss) => {
                const sevBadge =
                  iss.severity === "error"
                    ? "bg-rose-100 text-rose-700 border-rose-200"
                    : iss.severity === "warning"
                    ? "bg-amber-100 text-amber-800 border-amber-200"
                    : "bg-sky-100 text-sky-700 border-sky-200";

                return (
                  <div
                    key={iss.id}
                    className="rounded-xl border border-slate-200 bg-white p-3.5 shadow-2xs hover:border-indigo-300 transition"
                  >
                    {/* Header badges */}
                    <div className="flex items-start justify-between gap-2 mb-1.5">
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span
                          className={`inline-flex items-center rounded-md border px-1.5 py-0.5 text-[10px] font-bold uppercase ${sevBadge}`}
                        >
                          {iss.severity === "error"
                            ? "Lỗi"
                            : iss.severity === "warning"
                            ? "Cảnh báo"
                            : "Gợi ý"}
                        </span>
                        {iss.priorityBadge && (
                          <span className="inline-flex items-center rounded-md bg-rose-600 px-1.5 py-0.5 text-[10px] font-bold text-white">
                            Ưu tiên #{iss.priorityBadge}
                          </span>
                        )}
                        <span className="text-[11px] font-medium text-slate-500">
                          {iss.locationLabel}
                        </span>
                      </div>
                    </div>

                    {/* Title & Description */}
                    <h4 className="text-xs font-bold text-slate-900 leading-snug mb-1">
                      {iss.title}
                    </h4>
                    <p className="text-[11px] text-slate-600 leading-relaxed mb-2">
                      {iss.description}
                    </p>

                    {/* Snippet */}
                    <div className="rounded-lg bg-slate-50 border border-slate-200/80 px-2.5 py-1.5 text-[11px] text-slate-700 mb-2 font-serif italic line-clamp-2">
                      &ldquo;{highlightEmDash(iss.snippet)}&rdquo;
                    </div>

                    {/* Current -> Expected Diff */}
                    <div className="grid grid-cols-2 gap-1.5 text-[11px] mb-3">
                      <div className="rounded-md bg-rose-50/80 border border-rose-100 px-2 py-1">
                        <div className="text-[10px] font-semibold text-rose-500 uppercase">
                          Hiện tại
                        </div>
                        <div className="font-medium text-rose-900 truncate" title={iss.currentValue}>
                          {iss.currentValue}
                        </div>
                      </div>
                      <div className="rounded-md bg-emerald-50/80 border border-emerald-100 px-2 py-1">
                        <div className="text-[10px] font-semibold text-emerald-600 uppercase">
                          Chuẩn quy định
                        </div>
                        <div className="font-medium text-emerald-900 truncate" title={iss.expectedValue}>
                          {iss.expectedValue}
                        </div>
                      </div>
                    </div>

                    {/* Actions */}
                    <div className="flex items-center justify-between gap-2 pt-2 border-t border-slate-100">
                      <div className="flex items-center gap-1.5">
                        {iss.blockIndex >= 0 && (
                          <button
                            onClick={() => jumpToBlock(iss.blockIndex)}
                            className="inline-flex items-center gap-1 rounded-lg border border-slate-200 px-2 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
                          >
                            <Crosshair className="h-3 w-3" />
                            Xem đoạn
                          </button>
                        )}
                        <button
                          onClick={() => onToggleIgnore(iss.id)}
                          className="rounded-lg px-2 py-1 text-[11px] font-medium text-slate-400 hover:text-slate-700 hover:bg-slate-100 cursor-pointer"
                        >
                          Bỏ qua
                        </button>
                      </div>

                      {iss.autoFixable && iss.fixAction && (
                        <button
                          disabled={isFixing}
                          onClick={() =>
                            onApplyFixes([iss.fixAction!], `Fix: ${iss.title}`)
                          }
                          className="inline-flex items-center gap-1 rounded-lg bg-indigo-600 px-3 py-1 text-[11px] font-semibold text-white hover:bg-indigo-700 disabled:opacity-40 transition cursor-pointer"
                        >
                          <Wand2 className="h-3 w-3" />
                          Fix lỗi này
                        </button>
                      )}
                    </div>
                  </div>
                );
              })
            )}
          </div>
        </aside>
      </div>
    </div>
  );
}
