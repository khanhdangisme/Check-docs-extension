"use client";

import React, { useEffect, useMemo, useState } from "react";
import {
  CheckCircle2,
  Download,
  FileCode2,
  FileText,
  FolderOpen,
  RotateCcw,
  SlidersHorizontal,
  Undo2,
} from "lucide-react";
import {
  AnalysisScope,
  FixAction,
  FormatPreset,
  ParsedDocument,
} from "@/lib/types";
import { DEFAULT_PRESETS } from "@/lib/presets";
import { parseDocx } from "@/lib/docx/docxParser";
import { applyDocxFixes } from "@/lib/docx/docxFixer";
import { generateSampleReportDocx } from "@/lib/docx/sampleGenerator";
import { analyzeDocument } from "@/lib/rules/ruleEngine";
import { exportReportAsMarkdown } from "@/lib/rules/reportExporter";
import { UploadLanding } from "@/components/UploadLanding";
import { DocumentWorkbench } from "@/components/DocumentWorkbench";
import { PresetEditorModal } from "@/components/PresetEditorModal";

const STORAGE_KEY = "checkdocs-datn-presets-v1";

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

export default function HomePage() {
  const [presets, setPresets] = useState<FormatPreset[]>(DEFAULT_PRESETS);
  const [activePresetId, setActivePresetId] = useState<string>(
    DEFAULT_PRESETS[0].id
  );
  const [showPresetModal, setShowPresetModal] = useState(false);

  const [fileName, setFileName] = useState<string>("");
  const [originalBuffer, setOriginalBuffer] = useState<ArrayBuffer | null>(
    null
  );
  const [currentBuffer, setCurrentBuffer] = useState<ArrayBuffer | null>(null);
  const [history, setHistory] = useState<ArrayBuffer[]>([]);
  const [parsedDoc, setParsedDoc] = useState<ParsedDocument | null>(null);

  const [scope, setScope] = useState<AnalysisScope>({
    mode: "full",
    selectedOutlineIds: [],
    rangeStartBlock: null,
    rangeEndBlock: null,
    includePageSetup: true,
  });
  const [ignoredIds, setIgnoredIds] = useState<Set<string>>(new Set());

  const [isLoading, setIsLoading] = useState(false);
  const [isFixing, setIsFixing] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [toastMsg, setToastMsg] = useState<string | null>(null);

  // Load saved custom presets from localStorage on client mount
  useEffect(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved) as FormatPreset[];
        if (Array.isArray(parsed) && parsed.length > 0) {
          setPresets(parsed);
        }
      }
    } catch {
      // ignore storage errors
    }
  }, []);

  const showToast = (msg: string) => {
    setToastMsg(msg);
    setTimeout(() => {
      setToastMsg((curr) => (curr === msg ? null : curr));
    }, 3600);
  };

  const activePreset = useMemo(
    () => presets.find((p) => p.id === activePresetId) || presets[0],
    [presets, activePresetId]
  );

  const analysis = useMemo(() => {
    if (!parsedDoc) return null;
    return analyzeDocument(parsedDoc, activePreset, scope);
  }, [parsedDoc, activePreset, scope]);

  const loadBuffer = async (buf: ArrayBuffer, name: string) => {
    setIsLoading(true);
    setErrorMsg(null);
    try {
      const parsed = await parseDocx(buf, name);
      setFileName(name);
      setOriginalBuffer(buf);
      setCurrentBuffer(buf);
      setHistory([]);
      setParsedDoc(parsed);
      setIgnoredIds(new Set());
      setScope({
        mode: "full",
        selectedOutlineIds: [],
        rangeStartBlock: null,
        rangeEndBlock: null,
        includePageSetup: true,
      });
    } catch (err) {
      setErrorMsg(
        err instanceof Error
          ? err.message
          : "Không thể đọc file .docx. Vui lòng kiểm tra lại file."
      );
    } finally {
      setIsLoading(false);
    }
  };

  const handleFileSelected = async (file: File) => {
    if (!file.name.toLowerCase().endsWith(".docx")) {
      setErrorMsg("Vui lòng chọn file có định dạng .docx (Microsoft Word).");
      return;
    }
    const buf = await file.arrayBuffer();
    await loadBuffer(buf, file.name);
  };

  const handleLoadSample = async () => {
    setIsLoading(true);
    setErrorMsg(null);
    try {
      const sampleBuf = await generateSampleReportDocx();
      await loadBuffer(sampleBuf, "BaoCao_DATN_Mau_CoLoi.docx");
      showToast("Đã nạp file báo cáo đồ án mẫu có sẵn đầy đủ lỗi để test!");
    } catch {
      setErrorMsg("Không thể tạo file mẫu.");
      setIsLoading(false);
    }
  };

  const handleApplyFixes = async (actions: FixAction[], label: string) => {
    if (!currentBuffer || actions.length === 0) return;
    setIsFixing(true);
    try {
      // Sort actions so structural fixes (style, caption rewrite, em-dash) run before granular styling
      const sorted = [...actions].sort(
        (a, b) => (ACTION_ORDER[a.type] ?? 50) - (ACTION_ORDER[b.type] ?? 50)
      );

      // Deduplicate identical page setup fixes in same batch
      const seenPageFix = new Set<string>();
      const deduped = sorted.filter((act) => {
        if (act.type === "fix_page_setup") {
          const key = `page-${act.sectionIndex ?? 0}`;
          if (seenPageFix.has(key)) return false;
          seenPageFix.add(key);
        }
        return true;
      });

      const updatedBuf = await applyDocxFixes(
        currentBuffer,
        deduped,
        activePreset
      );
      const reparsed = await parseDocx(updatedBuf, fileName);

      setHistory((prev) => [...prev.slice(-19), currentBuffer]);
      setCurrentBuffer(updatedBuf);
      setParsedDoc(reparsed);
      showToast(`Đã áp dụng: ${label}`);
    } catch (err) {
      showToast(
        `Lỗi khi sửa tài liệu: ${err instanceof Error ? err.message : "Unknown"}`
      );
    } finally {
      setIsFixing(false);
    }
  };

  const handleUndo = async () => {
    if (history.length === 0) return;
    const prevBuf = history[history.length - 1];
    setHistory((h) => h.slice(0, -1));
    setCurrentBuffer(prevBuf);
    const reparsed = await parseDocx(prevBuf, fileName);
    setParsedDoc(reparsed);
    showToast("Đã hoàn tác bước sửa gần nhất.");
  };

  const handleResetOriginal = async () => {
    if (!originalBuffer) return;
    setHistory([]);
    setCurrentBuffer(originalBuffer);
    const reparsed = await parseDocx(originalBuffer, fileName);
    setParsedDoc(reparsed);
    setIgnoredIds(new Set());
    showToast("Đã khôi phục về file gốc ban đầu.");
  };

  const handleDownloadDocx = () => {
    if (!currentBuffer) return;
    const blob = new Blob([currentBuffer], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    const baseName = fileName.replace(/\.docx$/i, "") || "report";
    a.href = url;
    a.download = `${baseName}_ChuanHoa.docx`;
    a.click();
    URL.revokeObjectURL(url);
    showToast(`Đang tải về ${baseName}_ChuanHoa.docx`);
  };

  const handleExportMarkdown = () => {
    if (!parsedDoc || !analysis) return;
    const md = exportReportAsMarkdown(parsedDoc, analysis, activePreset);
    const blob = new Blob([md], { type: "text/markdown;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    const baseName = fileName.replace(/\.docx$/i, "") || "report";
    a.href = url;
    a.download = `AuditReport_${baseName}.md`;
    a.click();
    URL.revokeObjectURL(url);
    showToast("Đã xuất báo cáo lỗi dạng Markdown (.md)");
  };

  const handleSavePreset = (updated: FormatPreset) => {
    const nextPresets = presets.map((p) =>
      p.id === updated.id ? updated : p
    );
    setPresets(nextPresets);
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(nextPresets));
    } catch {
      // ignore
    }
    setShowPresetModal(false);
    showToast(`Đã cập nhật bộ quy chuẩn "${updated.name}".`);
  };

  const handleToggleIgnore = (issueId: string) => {
    setIgnoredIds((prev) => {
      const next = new Set(prev);
      if (next.has(issueId)) next.delete(issueId);
      else next.add(issueId);
      return next;
    });
  };

  return (
    <div className="min-h-screen flex flex-col bg-slate-50">
      {/* TOP NAV HEADER */}
      <header className="sticky top-0 z-30 h-[57px] border-b border-slate-200 bg-white px-4 flex items-center justify-between gap-3">
        <div className="flex items-center gap-3 min-w-0">
          <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-indigo-600 text-white shrink-0">
            <FileText className="h-4 w-4" />
          </div>
          <div className="min-w-0">
            <div className="flex items-center gap-2">
              <span className="text-sm font-bold text-slate-900 tracking-tight">
                CheckDocs DATN
              </span>
              {fileName && (
                <span className="hidden sm:inline-flex items-center rounded-md bg-slate-100 px-2 py-0.5 text-xs font-medium text-slate-700 truncate max-w-[240px]">
                  {fileName}
                </span>
              )}
            </div>
          </div>
        </div>

        {/* Center/Right Controls */}
        <div className="flex items-center gap-2">
          {/* Preset Selector */}
          <select
            value={activePresetId}
            onChange={(e) => setActivePresetId(e.target.value)}
            className="hidden md:block rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-white focus:outline-none focus:border-indigo-400 cursor-pointer"
          >
            {presets.map((p) => (
              <option key={p.id} value={p.id}>
                {p.name}
              </option>
            ))}
          </select>

          <button
            onClick={() => setShowPresetModal(true)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            title="Chỉnh sửa thông số quy chuẩn"
          >
            <SlidersHorizontal className="h-3.5 w-3.5" />
            <span className="hidden sm:inline">Quy chuẩn</span>
          </button>

          {parsedDoc && (
            <>
              <div className="h-5 w-px bg-slate-200 mx-0.5" />

              <button
                disabled={history.length === 0 || isFixing}
                onClick={handleUndo}
                title="Hoàn tác bước sửa gần nhất"
                className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 cursor-pointer"
              >
                <Undo2 className="h-3.5 w-3.5" />
                <span className="hidden xl:inline">Undo ({history.length})</span>
              </button>

              {history.length > 0 && (
                <button
                  disabled={isFixing}
                  onClick={handleResetOriginal}
                  title="Khôi phục về file gốc ban đầu"
                  className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  <RotateCcw className="h-3.5 w-3.5" />
                  <span className="hidden xl:inline">Bản gốc</span>
                </button>
              )}

              <button
                onClick={handleExportMarkdown}
                title="Xuất danh sách lỗi ra file Markdown"
                className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
              >
                <FileCode2 className="h-3.5 w-3.5" />
                <span className="hidden lg:inline">Báo cáo .md</span>
              </button>

              <button
                onClick={handleDownloadDocx}
                className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-600 px-3.5 py-1.5 text-xs font-semibold text-white shadow-xs hover:bg-emerald-700 transition cursor-pointer"
              >
                <Download className="h-3.5 w-3.5" />
                <span>Tải .docx đã sửa</span>
              </button>

              <button
                onClick={() => {
                  setParsedDoc(null);
                  setOriginalBuffer(null);
                  setCurrentBuffer(null);
                  setHistory([]);
                  setFileName("");
                }}
                title="Đóng file hiện tại và chọn file khác"
                className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-50 cursor-pointer"
              >
                <FolderOpen className="h-3.5 w-3.5" />
                <span className="hidden sm:inline">Đổi file</span>
              </button>
            </>
          )}
        </div>
      </header>

      {/* MAIN CONTENT */}
      <main className="flex-1">
        {!parsedDoc || !analysis ? (
          <UploadLanding
            activePreset={activePreset}
            onFileSelected={handleFileSelected}
            onLoadSample={handleLoadSample}
            onOpenPresetEditor={() => setShowPresetModal(true)}
            isLoading={isLoading}
            errorMsg={errorMsg}
          />
        ) : (
          <DocumentWorkbench
            doc={parsedDoc}
            analysis={analysis}
            preset={activePreset}
            scope={scope}
            ignoredIds={ignoredIds}
            isFixing={isFixing}
            onScopeChange={setScope}
            onApplyFixes={handleApplyFixes}
            onToggleIgnore={handleToggleIgnore}
            onClearIgnored={() => setIgnoredIds(new Set())}
          />
        )}
      </main>

      {/* PRESET EDITOR MODAL */}
      {showPresetModal && (
        <PresetEditorModal
          preset={activePreset}
          onSave={handleSavePreset}
          onClose={() => setShowPresetModal(false)}
        />
      )}

      {/* TOAST NOTIFICATION */}
      {toastMsg && (
        <div className="fixed bottom-5 right-5 z-50 flex items-center gap-2 rounded-xl bg-slate-900 px-4 py-2.5 text-xs font-medium text-white shadow-lg border border-slate-700">
          <CheckCircle2 className="h-4 w-4 text-emerald-400 shrink-0" />
          <span>{toastMsg}</span>
        </div>
      )}
    </div>
  );
}
