"use client";

import React, { useRef, useState } from "react";
import {
  X,
  RotateCcw,
  Download,
  Upload,
  Check,
  SlidersHorizontal,
  FileSpreadsheet,
  LayoutTemplate,
} from "lucide-react";
import {
  Alignment,
  ComponentRule,
  ComponentType,
  EnabledRuleToggles,
  FormatPreset,
} from "@/lib/types";
import { COMPONENT_GROUPS, DEFAULT_PRESETS } from "@/lib/presets";

interface PresetEditorModalProps {
  preset: FormatPreset;
  onSave: (updated: FormatPreset) => void;
  onClose: () => void;
}

const TOGGLE_ITEMS: {
  key: keyof EnabledRuleToggles;
  label: string;
  group: "priority" | "style" | "advanced";
}[] = [
  {
    key: "missingHeadingStyle",
    label: "#1 Thiếu style loại văn bản (Heading 1–6 / Chapter Title)",
    group: "priority",
  },
  {
    key: "aiEmDash",
    label: '#2 Lỗi gạch dài "—" / "–" (AI gen) → sửa thành "-"',
    group: "priority",
  },
  {
    key: "imageInHeading",
    label: "#3 Lỗi ảnh dán nhầm vào dòng Heading",
    group: "priority",
  },
  {
    key: "figureTableNumbering",
    label: "#4 Sai thứ tự / định dạng số Figure & Table",
    group: "priority",
  },
  {
    key: "wrongHeadingLevel",
    label: "#5 Sai cấp độ Heading (VD: 1.1 lại để Heading 1)",
    group: "priority",
  },
  {
    key: "wrongFontFamily",
    label: "#6 Sai font chữ (Times New Roman / Consolas / Cambria Math)",
    group: "priority",
  },
  {
    key: "wrongFontSize",
    label: "#7 Sai kích thước chữ (pt) theo từng thành phần",
    group: "priority",
  },
  {
    key: "wrongFontStyle",
    label: "Kiểu chữ (Bold, Italic, Uppercase)",
    group: "style",
  },
  {
    key: "wrongAlignment",
    label: "Căn lề đoạn văn (Justify, Left, Center, Right)",
    group: "style",
  },
  {
    key: "wrongFontColor",
    label: "Màu chữ chuẩn đen (#000000)",
    group: "style",
  },
  {
    key: "wrongLineSpacing",
    label: "Giãn dòng (Line Spacing: 1.0 / 1.15 / 1.5)",
    group: "style",
  },
  {
    key: "wrongParagraphSpacing",
    label: "Khoảng cách đoạn (Space Before / After pt)",
    group: "style",
  },
  {
    key: "wrongIndent",
    label: "Thụt đầu dòng & Hanging Indent (Body 1.27cm, Ref 1.27cm)",
    group: "style",
  },
  {
    key: "pageSetup",
    label: "Bố cục trang (Khổ giấy A4, Lề 3-2-2-2 cm, Nền trắng)",
    group: "advanced",
  },
  {
    key: "headingKeepWithNext",
    label: "Bật Keep with next & Keep lines together cho Heading / Table Caption",
    group: "advanced",
  },
  {
    key: "chapterPageBreak",
    label: "Bật Page Break Before cho Chapter Title",
    group: "advanced",
  },
  {
    key: "widowOrphanControl",
    label: "Bật Widow/Orphan Control cho văn bản",
    group: "advanced",
  },
  {
    key: "tableSettings",
    label: "Bảng: Repeat Header Rows & Tắt ngắt hàng qua trang",
    group: "advanced",
  },
  {
    key: "manualSpaceAlignment",
    label: "Phát hiện căn chỉnh thủ công bằng nhiều dấu cách liên tiếp",
    group: "advanced",
  },
  {
    key: "manualLineBreak",
    label: "Phát hiện ngắt dòng thủ công (Shift + Enter)",
    group: "advanced",
  },
];

export function PresetEditorModal({
  preset,
  onSave,
  onClose,
}: PresetEditorModalProps) {
  const [draft, setDraft] = useState<FormatPreset>(() =>
    JSON.parse(JSON.stringify(preset))
  );
  const [tab, setTab] = useState<"toggles" | "components" | "page">("toggles");
  const [compGroup, setCompGroup] = useState<ComponentRule["group"]>("headings");
  const importRef = useRef<HTMLInputElement | null>(null);

  const updateToggle = (key: keyof EnabledRuleToggles, val: boolean) => {
    setDraft((prev) => ({
      ...prev,
      toggles: { ...prev.toggles, [key]: val },
    }));
  };

  const updateComponent = <K extends keyof ComponentRule>(
    compId: ComponentType,
    field: K,
    value: ComponentRule[K]
  ) => {
    setDraft((prev) => ({
      ...prev,
      components: {
        ...prev.components,
        [compId]: {
          ...prev.components[compId],
          [field]: value,
        },
      },
    }));
  };

  const updatePageSetup = <K extends keyof FormatPreset["pageSetup"]>(
    field: K,
    value: FormatPreset["pageSetup"][K]
  ) => {
    setDraft((prev) => ({
      ...prev,
      pageSetup: {
        ...prev.pageSetup,
        [field]: value,
      },
    }));
  };

  const handleExportJson = () => {
    const blob = new Blob([JSON.stringify(draft, null, 2)], {
      type: "application/json",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${draft.id || "custom-preset"}.json`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleImportJson = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const f = e.target.files?.[0];
    if (!f) return;
    try {
      const text = await f.text();
      const parsed = JSON.parse(text) as FormatPreset;
      if (parsed.components && parsed.pageSetup && parsed.toggles) {
        setDraft(parsed);
      } else {
        alert("File JSON không đúng định dạng Preset của CheckDocs DATN.");
      }
    } catch {
      alert("Không thể đọc file JSON preset.");
    }
    e.target.value = "";
  };

  const handleReset = () => {
    const base =
      DEFAULT_PRESETS.find((p) => p.id === preset.id) || DEFAULT_PRESETS[0];
    setDraft(JSON.parse(JSON.stringify(base)));
  };

  const groupComponents = (
    Object.values(draft.components) as ComponentRule[]
  ).filter((c) => c.group === compGroup);

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-xs p-4">
      <div className="flex max-h-[90vh] w-full max-w-5xl flex-col overflow-hidden rounded-2xl bg-white shadow-2xl border border-slate-200">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
          <div>
            <h2 className="text-lg font-bold text-slate-900">
              Tùy chỉnh Bộ Quy Chuẩn (Preset Editor)
            </h2>
            <p className="text-xs text-slate-500">
              Chỉnh thông số theo template chính thức của trường (VD: FPT
              University) và Export JSON chia sẻ cho cả nhóm.
            </p>
          </div>
          <button
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-600 cursor-pointer"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        {/* Tabs */}
        <div className="flex items-center justify-between border-b border-slate-200 bg-slate-50 px-6 py-2">
          <div className="flex gap-1">
            <button
              onClick={() => setTab("toggles")}
              className={`inline-flex items-center gap-1.5 rounded-lg px-3.5 py-2 text-xs font-semibold transition cursor-pointer ${
                tab === "toggles"
                  ? "bg-white text-indigo-700 shadow-xs border border-slate-200"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <SlidersHorizontal className="h-3.5 w-3.5" />
              Bật / Tắt Quy tắc (20)
            </button>
            <button
              onClick={() => setTab("components")}
              className={`inline-flex items-center gap-1.5 rounded-lg px-3.5 py-2 text-xs font-semibold transition cursor-pointer ${
                tab === "components"
                  ? "bg-white text-indigo-700 shadow-xs border border-slate-200"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              Bảng 47 Thành phần
            </button>
            <button
              onClick={() => setTab("page")}
              className={`inline-flex items-center gap-1.5 rounded-lg px-3.5 py-2 text-xs font-semibold transition cursor-pointer ${
                tab === "page"
                  ? "bg-white text-indigo-700 shadow-xs border border-slate-200"
                  : "text-slate-600 hover:text-slate-900"
              }`}
            >
              <LayoutTemplate className="h-3.5 w-3.5" />
              Bố cục trang (A4 & Lề)
            </button>
          </div>

          <div className="flex items-center gap-2">
            <input
              ref={importRef}
              type="file"
              accept=".json"
              className="hidden"
              onChange={handleImportJson}
            />
            <button
              onClick={() => importRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              <Upload className="h-3.5 w-3.5" />
              Import JSON
            </button>
            <button
              onClick={handleExportJson}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              <Download className="h-3.5 w-3.5" />
              Export JSON
            </button>
            <button
              onClick={handleReset}
              className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              Mặc định
            </button>
          </div>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto custom-scroll p-6">
          {tab === "toggles" && (
            <div className="space-y-6">
              <div>
                <h3 className="text-xs font-bold uppercase tracking-wider text-rose-600 mb-3">
                  7 Lỗi Thực Tế Ưu Tiên
                </h3>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                  {TOGGLE_ITEMS.filter((i) => i.group === "priority").map(
                    (item) => (
                      <label
                        key={item.key}
                        className="flex items-center gap-3 rounded-xl border border-slate-200 p-3 hover:bg-slate-50 cursor-pointer"
                      >
                        <input
                          type="checkbox"
                          checked={draft.toggles[item.key]}
                          onChange={(e) =>
                            updateToggle(item.key, e.target.checked)
                          }
                          className="h-4 w-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                        />
                        <span className="text-sm text-slate-800">
                          {item.label}
                        </span>
                      </label>
                    )
                  )}
                </div>
              </div>

              <div>
                <h3 className="text-xs font-bold uppercase tracking-wider text-indigo-600 mb-3">
                  Định dạng Kiểu chữ, Căn lề & Khoảng cách
                </h3>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                  {TOGGLE_ITEMS.filter((i) => i.group === "style").map(
                    (item) => (
                      <label
                        key={item.key}
                        className="flex items-center gap-3 rounded-xl border border-slate-200 p-3 hover:bg-slate-50 cursor-pointer"
                      >
                        <input
                          type="checkbox"
                          checked={draft.toggles[item.key]}
                          onChange={(e) =>
                            updateToggle(item.key, e.target.checked)
                          }
                          className="h-4 w-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                        />
                        <span className="text-sm text-slate-800">
                          {item.label}
                        </span>
                      </label>
                    )
                  )}
                </div>
              </div>

              <div>
                <h3 className="text-xs font-bold uppercase tracking-wider text-slate-600 mb-3">
                  Bố cục trang & Thiết lập Word Nâng cao (Mục 3 & 5)
                </h3>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                  {TOGGLE_ITEMS.filter((i) => i.group === "advanced").map(
                    (item) => (
                      <label
                        key={item.key}
                        className="flex items-center gap-3 rounded-xl border border-slate-200 p-3 hover:bg-slate-50 cursor-pointer"
                      >
                        <input
                          type="checkbox"
                          checked={draft.toggles[item.key]}
                          onChange={(e) =>
                            updateToggle(item.key, e.target.checked)
                          }
                          className="h-4 w-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                        />
                        <span className="text-sm text-slate-800">
                          {item.label}
                        </span>
                      </label>
                    )
                  )}
                </div>
              </div>
            </div>
          )}

          {tab === "components" && (
            <div>
              <div className="flex flex-wrap gap-1.5 mb-4">
                {COMPONENT_GROUPS.map((g) => (
                  <button
                    key={g.key}
                    onClick={() => setCompGroup(g.key)}
                    className={`rounded-lg px-3 py-1.5 text-xs font-medium transition cursor-pointer ${
                      compGroup === g.key
                        ? "bg-indigo-600 text-white"
                        : "bg-slate-100 text-slate-700 hover:bg-slate-200"
                    }`}
                  >
                    {g.label}
                  </button>
                ))}
              </div>

              <div className="overflow-x-auto rounded-xl border border-slate-200">
                <table className="w-full text-left text-xs">
                  <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                    <tr>
                      <th className="px-3 py-2.5 font-semibold">Thành phần</th>
                      <th className="px-3 py-2.5 font-semibold">Font</th>
                      <th className="px-3 py-2.5 font-semibold w-20">
                        Size (pt)
                      </th>
                      <th className="px-3 py-2.5 font-semibold text-center">
                        B / I / UP
                      </th>
                      <th className="px-3 py-2.5 font-semibold">Căn lề</th>
                      <th className="px-3 py-2.5 font-semibold w-20">
                        Line Sp.
                      </th>
                      <th className="px-3 py-2.5 font-semibold w-20">
                        Before
                      </th>
                      <th className="px-3 py-2.5 font-semibold w-20">After</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {groupComponents.map((c) => (
                      <tr key={c.id} className="hover:bg-slate-50/70">
                        <td className="px-3 py-2 font-medium text-slate-800">
                          {c.label}
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={c.fontFamily}
                            onChange={(e) =>
                              updateComponent(c.id, "fontFamily", e.target.value)
                            }
                            className="w-36 rounded-md border border-slate-200 px-2 py-1 text-xs"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="number"
                            step="0.5"
                            value={c.fontSizePt}
                            onChange={(e) =>
                              updateComponent(
                                c.id,
                                "fontSizePt",
                                Number(e.target.value)
                              )
                            }
                            className="w-16 rounded-md border border-slate-200 px-2 py-1 text-xs"
                          />
                        </td>
                        <td className="px-3 py-2 text-center">
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() =>
                                updateComponent(c.id, "bold", !c.bold)
                              }
                              className={`h-6 w-6 rounded text-xs font-bold cursor-pointer ${
                                c.bold
                                  ? "bg-indigo-600 text-white"
                                  : "bg-slate-100 text-slate-500"
                              }`}
                            >
                              B
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                updateComponent(c.id, "italic", !c.italic)
                              }
                              className={`h-6 w-6 rounded text-xs italic font-serif cursor-pointer ${
                                c.italic
                                  ? "bg-indigo-600 text-white"
                                  : "bg-slate-100 text-slate-500"
                              }`}
                            >
                              I
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                updateComponent(
                                  c.id,
                                  "uppercase",
                                  !c.uppercase
                                )
                              }
                              className={`h-6 px-1.5 rounded text-[10px] font-semibold cursor-pointer ${
                                c.uppercase
                                  ? "bg-indigo-600 text-white"
                                  : "bg-slate-100 text-slate-500"
                              }`}
                            >
                              AA
                            </button>
                          </div>
                        </td>
                        <td className="px-3 py-2">
                          <select
                            value={c.alignment}
                            onChange={(e) =>
                              updateComponent(
                                c.id,
                                "alignment",
                                e.target.value as Alignment
                              )
                            }
                            className="rounded-md border border-slate-200 px-2 py-1 text-xs bg-white"
                          >
                            <option value="left">Left</option>
                            <option value="center">Center</option>
                            <option value="right">Right</option>
                            <option value="justify">Justify</option>
                            <option value="inherit">Inherit</option>
                          </select>
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="number"
                            step="0.05"
                            value={c.lineSpacing ?? ""}
                            placeholder="-"
                            onChange={(e) =>
                              updateComponent(
                                c.id,
                                "lineSpacing",
                                e.target.value === ""
                                  ? undefined
                                  : Number(e.target.value)
                              )
                            }
                            className="w-16 rounded-md border border-slate-200 px-2 py-1 text-xs"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="number"
                            step="1"
                            value={c.spaceBeforePt ?? ""}
                            placeholder="-"
                            onChange={(e) =>
                              updateComponent(
                                c.id,
                                "spaceBeforePt",
                                e.target.value === ""
                                  ? undefined
                                  : Number(e.target.value)
                              )
                            }
                            className="w-16 rounded-md border border-slate-200 px-2 py-1 text-xs"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="number"
                            step="1"
                            value={c.spaceAfterPt ?? ""}
                            placeholder="-"
                            onChange={(e) =>
                              updateComponent(
                                c.id,
                                "spaceAfterPt",
                                e.target.value === ""
                                  ? undefined
                                  : Number(e.target.value)
                              )
                            }
                            className="w-16 rounded-md border border-slate-200 px-2 py-1 text-xs"
                          />
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {tab === "page" && (
            <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
              <div className="space-y-4 rounded-xl border border-slate-200 p-4">
                <h3 className="text-sm font-bold text-slate-900">
                  Khổ giấy & Hướng trang
                </h3>
                <div className="grid grid-cols-2 gap-3">
                  <div>
                    <label className="block text-xs font-medium text-slate-600 mb-1">
                      Khổ giấy
                    </label>
                    <select
                      value={draft.pageSetup.paperSize}
                      onChange={(e) => {
                        const val = e.target.value as "A4" | "Letter";
                        updatePageSetup("paperSize", val);
                        if (val === "A4") {
                          updatePageSetup("widthCm", 21);
                          updatePageSetup("heightCm", 29.7);
                        } else {
                          updatePageSetup("widthCm", 21.59);
                          updatePageSetup("heightCm", 27.94);
                        }
                      }}
                      className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm bg-white"
                    >
                      <option value="A4">A4 (21 × 29.7 cm)</option>
                      <option value="Letter">Letter (21.59 × 27.94 cm)</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-600 mb-1">
                      Hướng trang
                    </label>
                    <select
                      value={draft.pageSetup.orientation}
                      onChange={(e) =>
                        updatePageSetup(
                          "orientation",
                          e.target.value as "portrait" | "landscape"
                        )
                      }
                      className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm bg-white"
                    >
                      <option value="portrait">Portrait (Dọc)</option>
                      <option value="landscape">Landscape (Ngang)</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-600 mb-1">
                      Font mặc định
                    </label>
                    <input
                      type="text"
                      value={draft.pageSetup.defaultFont}
                      onChange={(e) =>
                        updatePageSetup("defaultFont", e.target.value)
                      }
                      className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-medium text-slate-600 mb-1">
                      Size mặc định (pt)
                    </label>
                    <input
                      type="number"
                      value={draft.pageSetup.defaultFontSizePt}
                      onChange={(e) =>
                        updatePageSetup(
                          "defaultFontSizePt",
                          Number(e.target.value)
                        )
                      }
                      className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm"
                    />
                  </div>
                </div>
              </div>

              <div className="space-y-4 rounded-xl border border-slate-200 p-4">
                <h3 className="text-sm font-bold text-slate-900">
                  Lề trang & Khoảng cách Header/Footer (cm)
                </h3>
                <div className="grid grid-cols-2 gap-3">
                  {(
                    [
                      ["marginLeftCm", "Lề Trái (Left cm)"],
                      ["marginRightCm", "Lề Phải (Right cm)"],
                      ["marginTopCm", "Lề Trên (Top cm)"],
                      ["marginBottomCm", "Lề Dưới (Bottom cm)"],
                      ["headerDistanceCm", "Header Distance (cm)"],
                      ["footerDistanceCm", "Footer Distance (cm)"],
                    ] as const
                  ).map(([field, label]) => (
                    <div key={field}>
                      <label className="block text-xs font-medium text-slate-600 mb-1">
                        {label}
                      </label>
                      <input
                        type="number"
                        step="0.05"
                        value={draft.pageSetup[field]}
                        onChange={(e) =>
                          updatePageSetup(field, Number(e.target.value))
                        }
                        className="w-full rounded-lg border border-slate-200 px-3 py-2 text-sm"
                      />
                    </div>
                  ))}
                </div>
              </div>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="flex items-center justify-end gap-3 border-t border-slate-200 bg-slate-50 px-6 py-3.5">
          <button
            onClick={onClose}
            className="rounded-xl border border-slate-200 bg-white px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
          >
            Hủy
          </button>
          <button
            onClick={() => onSave(draft)}
            className="inline-flex items-center gap-2 rounded-xl bg-indigo-600 px-5 py-2 text-sm font-semibold text-white shadow-sm hover:bg-indigo-700 cursor-pointer"
          >
            <Check className="h-4 w-4" />
            Lưu & Quét lại tài liệu
          </button>
        </div>
      </div>
    </div>
  );
}
