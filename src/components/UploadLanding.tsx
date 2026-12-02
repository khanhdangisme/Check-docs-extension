"use client";

import React, { useRef, useState } from "react";
import {
  FileUp,
  Sparkles,
  CheckCircle2,
  ShieldCheck,
  SlidersHorizontal,
  Wand2,
  FileText,
  Layers,
  AlertTriangle,
} from "lucide-react";
import { FormatPreset } from "@/lib/types";
import { PRIORITY_ERROR_META } from "@/lib/presets";

interface UploadLandingProps {
  activePreset: FormatPreset;
  onFileSelected: (file: File) => void;
  onLoadSample: () => void;
  onOpenPresetEditor: () => void;
  isLoading: boolean;
  errorMsg: string | null;
}

export function UploadLanding({
  activePreset,
  onFileSelected,
  onLoadSample,
  onOpenPresetEditor,
  isLoading,
  errorMsg,
}: UploadLandingProps) {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [isDragging, setIsDragging] = useState(false);

  const handleFiles = (files: FileList | null) => {
    if (!files || files.length === 0) return;
    const file = files[0];
    onFileSelected(file);
  };

  return (
    <div className="mx-auto max-w-6xl px-4 py-10 sm:px-6 lg:px-8">
      {/* Hero */}
      <div className="text-center max-w-3xl mx-auto mb-10">
        <div className="inline-flex items-center gap-2 rounded-full bg-indigo-50 border border-indigo-200 px-3.5 py-1 text-xs font-semibold text-indigo-700 mb-4">
          <ShieldCheck className="h-3.5 w-3.5" />
          100% xử lý trực tiếp trên trình duyệt • Không upload dữ liệu lên server
        </div>
        <h1 className="text-3xl sm:text-4xl font-bold tracking-tight text-slate-900 mb-3">
          Kiểm tra & Tự động Chuẩn hóa Báo cáo Đồ án{" "}
          <span className="text-indigo-600">.docx</span>
        </h1>
        <p className="text-slate-600 text-base leading-relaxed">
          Quét toàn bộ tài liệu hoặc khoanh khối theo Chương/Mục để phát hiện lỗi
          Font, Size, Heading, đánh số Figure/Table, gạch dài{" "}
          <code className="px-1.5 py-0.5 rounded bg-rose-50 text-rose-700 font-mono text-sm">
            —
          </code>{" "}
          của AI, ảnh dính Heading và tự động sửa 1-click giữ nguyên hình ảnh &
          bảng biểu.
        </p>
      </div>

      {/* Dropzone Card */}
      <div className="max-w-3xl mx-auto mb-12">
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            handleFiles(e.dataTransfer.files);
          }}
          onClick={() => inputRef.current?.click()}
          className={`relative cursor-pointer rounded-2xl border-2 border-dashed p-10 text-center transition-all ${
            isDragging
              ? "border-indigo-500 bg-indigo-50/70 scale-[1.01]"
              : "border-slate-300 bg-white hover:border-indigo-400 hover:bg-slate-50/60"
          } shadow-sm`}
        >
          <input
            ref={inputRef}
            type="file"
            accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            className="hidden"
            onChange={(e) => handleFiles(e.target.files)}
          />

          <div className="mx-auto mb-4 flex h-14 w-14 items-center justify-center rounded-2xl bg-indigo-100 text-indigo-600">
            <FileUp className="h-7 w-7" />
          </div>

          <h2 className="text-lg font-semibold text-slate-900 mb-1">
            {isLoading
              ? "Đang phân tích cấu trúc OOXML của tài liệu..."
              : "Kéo thả file .docx vào đây hoặc bấm để chọn file"}
          </h2>
          <p className="text-sm text-slate-500 mb-5">
            Dùng Google Docs? Chỉ cần chọn{" "}
            <span className="font-medium text-slate-700">
              Tệp → Tải xuống → Microsoft Word (.docx)
            </span>{" "}
            rồi thả vào đây.
          </p>

          <div
            className="flex flex-wrap items-center justify-center gap-3"
            onClick={(e) => e.stopPropagation()}
          >
            <button
              type="button"
              disabled={isLoading}
              onClick={() => inputRef.current?.click()}
              className="inline-flex items-center gap-2 rounded-xl bg-indigo-600 px-5 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-indigo-700 disabled:opacity-50 transition cursor-pointer"
            >
              <FileText className="h-4 w-4" />
              Chọn file .docx từ máy
            </button>

            <button
              type="button"
              disabled={isLoading}
              onClick={onLoadSample}
              className="inline-flex items-center gap-2 rounded-xl border border-indigo-200 bg-indigo-50 px-5 py-2.5 text-sm font-semibold text-indigo-700 hover:bg-indigo-100 disabled:opacity-50 transition cursor-pointer"
            >
              <Sparkles className="h-4 w-4" />
              Dùng thử file báo cáo mẫu (có sẵn lỗi)
            </button>

            <button
              type="button"
              onClick={onOpenPresetEditor}
              className="inline-flex items-center gap-2 rounded-xl border border-slate-200 bg-white px-4 py-2.5 text-sm font-medium text-slate-700 hover:bg-slate-50 transition cursor-pointer"
            >
              <SlidersHorizontal className="h-4 w-4" />
              Tùy chỉnh Quy chuẩn
            </button>
          </div>

          {errorMsg && (
            <div className="mt-5 inline-flex items-center gap-2 rounded-lg bg-rose-50 border border-rose-200 px-4 py-2 text-sm text-rose-700">
              <AlertTriangle className="h-4 w-4 shrink-0" />
              <span>{errorMsg}</span>
            </div>
          )}
        </div>

        {/* Active preset pill */}
        <div className="mt-3 flex flex-wrap items-center justify-between gap-2 px-1 text-xs text-slate-500">
          <span>
            Quy chuẩn đang áp dụng:{" "}
            <strong className="text-slate-700">{activePreset.name}</strong>
          </span>
          <span>
            Khổ {activePreset.pageSetup.paperSize} • Lề{" "}
            {activePreset.pageSetup.marginLeftCm}-
            {activePreset.pageSetup.marginRightCm}-
            {activePreset.pageSetup.marginTopCm}-
            {activePreset.pageSetup.marginBottomCm} cm •{" "}
            {activePreset.pageSetup.defaultFont}{" "}
            {activePreset.pageSetup.defaultFontSizePt}pt • Giãn dòng{" "}
            {activePreset.pageSetup.defaultLineSpacing}
          </span>
        </div>
      </div>

      {/* 7 Practical Errors Highlight */}
      <div className="mb-10">
        <div className="flex items-center gap-2 mb-4">
          <Wand2 className="h-5 w-5 text-indigo-600" />
          <h3 className="text-base font-bold text-slate-900">
            7 Lỗi Thực Tế Hay Gặp Nhất Được Kiểm Tra & Auto-Fix Tự Động
          </h3>
        </div>
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
          {Object.entries(PRIORITY_ERROR_META).map(([num, meta]) => (
            <div
              key={num}
              className="rounded-xl border border-slate-200 bg-white p-4 shadow-xs"
            >
              <div className="flex items-center gap-2 mb-1.5">
                <span className="inline-flex h-6 w-6 items-center justify-center rounded-md bg-rose-100 text-xs font-bold text-rose-700">
                  #{num}
                </span>
                <span className="text-xs font-semibold text-slate-500 uppercase tracking-wide">
                  Auto-Fix
                </span>
              </div>
              <p className="text-sm font-medium text-slate-800 leading-snug">
                {meta.title}
              </p>
            </div>
          ))}
          <div className="rounded-xl border border-indigo-200 bg-indigo-50/50 p-4">
            <div className="flex items-center gap-2 mb-1.5">
              <Layers className="h-5 w-5 text-indigo-600" />
              <span className="text-xs font-semibold text-indigo-700 uppercase tracking-wide">
                + 47 Thành phần
              </span>
            </div>
            <p className="text-sm font-medium text-indigo-950 leading-snug">
              Kiểm tra đầy đủ Spacing, Căn lề, Khổ A4, Lề trang, Repeat Header
              Rows & Keep with next.
            </p>
          </div>
        </div>
      </div>

      {/* Capabilities Footer */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
        <div className="rounded-xl border border-slate-200 bg-white p-5">
          <CheckCircle2 className="h-5 w-5 text-emerald-600 mb-2" />
          <h4 className="font-semibold text-slate-900 text-sm mb-1">
            Quét Full hoặc Quét Khối Chỉ Định
          </h4>
          <p className="text-xs text-slate-600 leading-relaxed">
            Chọn quét toàn bộ đồ án, tick chọn từng Chương/Mục trong cây
            Outline, hoặc khoanh dải đoạn văn / dán đoạn cần kiểm tra.
          </p>
        </div>
        <div className="rounded-xl border border-slate-200 bg-white p-5">
          <CheckCircle2 className="h-5 w-5 text-emerald-600 mb-2" />
          <h4 className="font-semibold text-slate-900 text-sm mb-1">
            Fix Từng Lỗi, Theo Nhóm hoặc Fix Hết
          </h4>
          <p className="text-xs text-slate-600 leading-relaxed">
            Sửa trực tiếp ở tầng XML của file .docx, bảo toàn nguyên vẹn hình
            ảnh, công thức, bảng biểu và có Hoàn tác (Undo) từng bước.
          </p>
        </div>
        <div className="rounded-xl border border-slate-200 bg-white p-5">
          <CheckCircle2 className="h-5 w-5 text-emerald-600 mb-2" />
          <h4 className="font-semibold text-slate-900 text-sm mb-1">
            Tùy Biến Quy Chuẩn Theo Trường
          </h4>
          <p className="text-xs text-slate-600 leading-relaxed">
            Sẵn bộ quy chuẩn ĐATN 47 thành phần, dễ dàng chỉnh sửa thông số cho
            template FPT University và Export/Import JSON chia sẻ cả nhóm.
          </p>
        </div>
      </div>
    </div>
  );
}
