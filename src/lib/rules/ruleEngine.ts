import {
  AnalysisResult,
  AnalysisScope,
  ComponentRule,
  FormatIssue,
  FormatPreset,
  IssueCategory,
  ParagraphBlock,
  ParsedDocument,
} from "../types";

const ALIGN_LABELS: Record<string, string> = {
  left: "Trái (Left)",
  center: "Giữa (Center)",
  right: "Phải (Right)",
  justify: "Đều 2 bên (Justify)",
  inherit: "Theo đoạn văn",
};

function makeSnippet(text: string, maxLen = 90): string {
  const cleaned = text.replace(/\s+/g, " ").trim();
  if (!cleaned) return "(Đoạn trống / Hình ảnh)";
  return cleaned.length > maxLen ? cleaned.slice(0, maxLen - 3) + "..." : cleaned;
}

function getActiveBlockSet(
  doc: ParsedDocument,
  scope: AnalysisScope
): Set<number> | null {
  if (scope.mode === "full") return null; // null = all blocks
  const active = new Set<number>();

  if (scope.mode === "outline") {
    const selectedSet = new Set(scope.selectedOutlineIds);
    for (const node of doc.outline) {
      if (selectedSet.has(node.id)) {
        for (let idx = node.startBlockIndex; idx <= node.endBlockIndex; idx++) {
          active.add(idx);
        }
      }
    }
    return active;
  }

  if (scope.mode === "range") {
    if (scope.rangeStartBlock !== null && scope.rangeEndBlock !== null) {
      const lo = Math.min(scope.rangeStartBlock, scope.rangeEndBlock);
      const hi = Math.max(scope.rangeStartBlock, scope.rangeEndBlock);
      for (let idx = lo; idx <= hi; idx++) {
        active.add(idx);
      }
    } else if (scope.rangeStartBlock !== null) {
      active.add(scope.rangeStartBlock);
    }
    return active;
  }

  return null;
}

function describeFontStyle(
  bold: boolean,
  italic: boolean,
  uppercase?: boolean
): string {
  const parts: string[] = [];
  if (bold) parts.push("Bold");
  if (italic) parts.push("Italic");
  if (uppercase) parts.push("Uppercase");
  return parts.length > 0 ? parts.join(", ") : "Regular";
}

function parseCaption(text: string): {
  kind: "figure" | "table";
  labelWord: string;
  rawNumber: string;
  separator: string;
  captionBody: string;
} | null {
  const trimmed = text.trim();
  const figMatch = trimmed.match(
    /^(Figure|Fig\.?|Hình)\s+([A-Z0-9]+(?:[.\-]\d+)*)\s*([.:–—-]?)\s*(.*)$/i
  );
  if (figMatch) {
    const rawLabel = figMatch[1];
    const normalizedLabel = /^hình/i.test(rawLabel) ? "Hình" : "Figure";
    return {
      kind: "figure",
      labelWord: normalizedLabel,
      rawNumber: figMatch[2],
      separator: figMatch[3] || "",
      captionBody: figMatch[4].trim(),
    };
  }

  const tblMatch = trimmed.match(
    /^(Table|Bảng)\s+([A-Z0-9]+(?:[.\-]\d+)*)\s*([.:–—-]?)\s*(.*)$/i
  );
  if (tblMatch) {
    const rawLabel = tblMatch[1];
    const normalizedLabel = /^bảng/i.test(rawLabel) ? "Bảng" : "Table";
    return {
      kind: "table",
      labelWord: normalizedLabel,
      rawNumber: tblMatch[2],
      separator: tblMatch[3] || "",
      captionBody: tblMatch[4].trim(),
    };
  }

  return null;
}

export function analyzeDocument(
  doc: ParsedDocument,
  preset: FormatPreset,
  scope: AnalysisScope
): AnalysisResult {
  const issues: FormatIssue[] = [];
  const activeBlocks = getActiveBlockSet(doc, scope);
  const toggles = preset.toggles;
  let issueSeq = 0;

  const isInScope = (blockIndex: number): boolean => {
    if (activeBlocks === null) return true;
    return activeBlocks.has(blockIndex);
  };

  const pushIssue = (issue: Omit<FormatIssue, "id">) => {
    issueSeq += 1;
    issues.push({
      id: `issue-${issueSeq}-${issue.ruleId}-${issue.blockIndex}`,
      ...issue,
    });
  };

  // =========================================================================
  // 1. PAGE SETUP CHECKS (Section 3)
  // =========================================================================
  if (toggles.pageSetup && (scope.mode === "full" || scope.includePageSetup)) {
    const psRule = preset.pageSetup;
    for (const ps of doc.pageSetups) {
      const sizeMismatch =
        Math.abs(ps.widthCm - psRule.widthCm) > 0.25 ||
        Math.abs(ps.heightCm - psRule.heightCm) > 0.25 ||
        ps.orientation !== psRule.orientation;

      const marginMismatch =
        Math.abs(ps.marginLeftCm - psRule.marginLeftCm) > 0.15 ||
        Math.abs(ps.marginRightCm - psRule.marginRightCm) > 0.15 ||
        Math.abs(ps.marginTopCm - psRule.marginTopCm) > 0.15 ||
        Math.abs(ps.marginBottomCm - psRule.marginBottomCm) > 0.15 ||
        Math.abs(ps.headerDistanceCm - psRule.headerDistanceCm) > 0.15 ||
        Math.abs(ps.footerDistanceCm - psRule.footerDistanceCm) > 0.15;

      if (sizeMismatch) {
        pushIssue({
          ruleId: "wrong_page_size",
          category: "layout",
          severity: "error",
          title: `Khổ giấy / hướng trang chưa đúng chuẩn ${psRule.paperSize}`,
          description: `Phần trang #${ps.sectionIndex + 1} đang là ${ps.widthCm} × ${ps.heightCm} cm (${ps.orientation}), cần đổi về ${psRule.paperSize} (${psRule.widthCm} × ${psRule.heightCm} cm, ${psRule.orientation}).`,
          locationLabel: `Bố cục trang (Section ${ps.sectionIndex + 1})`,
          partPath: "word/document.xml",
          blockIndex: -1,
          snippet: `Khổ giấy ${ps.widthCm} × ${ps.heightCm} cm`,
          currentValue: `${ps.widthCm} × ${ps.heightCm} cm (${ps.orientation})`,
          expectedValue: `${psRule.paperSize} (${psRule.widthCm} × ${psRule.heightCm} cm, ${psRule.orientation})`,
          autoFixable: true,
          fixAction: {
            type: "fix_page_setup",
            targetPart: "word/document.xml",
            sectionIndex: ps.sectionIndex,
          },
        });
      }

      if (marginMismatch) {
        pushIssue({
          ruleId: "wrong_page_margins",
          category: "layout",
          severity: "error",
          title: "Lề trang (Margins) chưa đúng quy chuẩn",
          description: `Lề hiện tại (Trái/Phải/Trên/Dưới) là ${ps.marginLeftCm}/${ps.marginRightCm}/${ps.marginTopCm}/${ps.marginBottomCm} cm (Header/Footer: ${ps.headerDistanceCm}/${ps.footerDistanceCm} cm).`,
          locationLabel: `Bố cục trang (Section ${ps.sectionIndex + 1})`,
          partPath: "word/document.xml",
          blockIndex: -1,
          snippet: `Margins L:${ps.marginLeftCm} R:${ps.marginRightCm} T:${ps.marginTopCm} B:${ps.marginBottomCm} cm`,
          currentValue: `L:${ps.marginLeftCm} / R:${ps.marginRightCm} / T:${ps.marginTopCm} / B:${ps.marginBottomCm} cm`,
          expectedValue: `L:${psRule.marginLeftCm} / R:${psRule.marginRightCm} / T:${psRule.marginTopCm} / B:${psRule.marginBottomCm} cm (H/F: ${psRule.headerDistanceCm} cm)`,
          autoFixable: true,
          fixAction: {
            type: "fix_page_setup",
            targetPart: "word/document.xml",
            sectionIndex: ps.sectionIndex,
          },
        });
      }

      if (
        ps.backgroundHex.toUpperCase() !==
        psRule.pageBackgroundHex.toUpperCase()
      ) {
        pushIssue({
          ruleId: "wrong_page_background",
          category: "layout",
          severity: "warning",
          title: "Màu nền trang không phải màu trắng (#FFFFFF)",
          description: `Nền trang hiện tại đang là #${ps.backgroundHex}.`,
          locationLabel: "Bố cục trang",
          partPath: "word/document.xml",
          blockIndex: -1,
          snippet: `Page Background #${ps.backgroundHex}`,
          currentValue: `#${ps.backgroundHex}`,
          expectedValue: `#${psRule.pageBackgroundHex}`,
          autoFixable: true,
          fixAction: {
            type: "fix_page_background",
            targetPart: "word/document.xml",
          },
        });
      }
    }
  }

  // =========================================================================
  // 2. DOCUMENT-WIDE TRACKERS (for Figure/Table numbering & Heading hierarchy)
  // =========================================================================
  const figCounterByChapter = new Map<string, number>();
  const tblCounterByChapter = new Map<string, number>();
  let lastHeadingLevel = 0;

  // =========================================================================
  // 3. PARAGRAPH-BY-PARAGRAPH CHECKS
  // =========================================================================
  for (let i = 0; i < doc.blocks.length; i++) {
    const b: ParagraphBlock = doc.blocks[i];
    const trimmed = b.text.trim();
    const inScope = isInScope(b.blockIndex);
    const rule: ComponentRule =
      preset.components[b.componentType] || preset.components.body_text;

    const locationLabel =
      b.partPath === "word/document.xml"
        ? b.inTable
          ? `Bảng #${(b.tableIndex ?? 0) + 1} (Hàng ${(b.tableRowIndex ?? 0) + 1}, Cột ${(b.tableColIndex ?? 0) + 1})`
          : `Đoạn #${b.blockIndex + 1} • ${b.componentLabel.split(" (")[0]}`
        : `${b.partPath.replace("word/", "")} • Đoạn #${b.paragraphIndex + 1}`;

    // -----------------------------------------------------------------------
    // PRIORITY #3: Image pasted inside a Heading paragraph!
    // -----------------------------------------------------------------------
    if (b.hasImage && b.headingLevel !== null) {
      if (toggles.imageInHeading && inScope) {
        pushIssue({
          ruleId: "image_in_heading",
          category: "priority",
          severity: "error",
          priorityBadge: 3,
          title: `Ảnh bị dính style Heading ${b.headingLevel}`,
          description:
            "Đoạn chứa hình ảnh đang mang style Heading, sẽ khiến hình ảnh bị nhảy sai vào Mục lục tự động (Table of Contents).",
          locationLabel,
          partPath: b.partPath,
          blockIndex: b.blockIndex,
          paragraphIndex: b.paragraphIndex,
          componentType: "image_block",
          snippet: trimmed
            ? `[Hình ảnh] ${makeSnippet(trimmed, 60)}`
            : "[Khối hình ảnh đang mang style Heading]",
          currentValue: `Heading ${b.headingLevel}`,
          expectedValue: "Normal (Căn giữa, không nằm trong Outline)",
          autoFixable: true,
          fixAction: {
            type: "fix_image_in_heading",
            targetPart: b.partPath,
            paragraphIndex: b.paragraphIndex,
          },
        });
      }
      // If pure image paragraph, skip text-only rules
      if (!trimmed) continue;
    }

    // Skip completely empty non-image paragraphs
    if (!trimmed) continue;

    // -----------------------------------------------------------------------
    // PRIORITY #2: AI-generated em-dash "—" or en-dash "–"
    // -----------------------------------------------------------------------
    if (toggles.aiEmDash && /[—–]/.test(b.text) && inScope) {
      const dashCount = (b.text.match(/[—–]/g) || []).length;
      pushIssue({
        ruleId: "ai_em_dash",
        category: "priority",
        severity: "error",
        priorityBadge: 2,
        title: `Phát hiện ${dashCount} dấu gạch dài "—" / "–" (lỗi AI gen)`,
        description:
          'Văn bản chứa ký tự gạch ngang dài "—" (em-dash) hoặc "–" (en-dash), cần thay bằng dấu gạch nối chuẩn "-".',
        locationLabel,
        partPath: b.partPath,
        blockIndex: b.blockIndex,
        paragraphIndex: b.paragraphIndex,
        componentType: b.componentType,
        snippet: makeSnippet(b.text),
        currentValue: `Chứa ${dashCount} ký tự "—" / "–"`,
        expectedValue: 'Dùng dấu trừ chuẩn "-"',
        autoFixable: true,
        fixAction: {
          type: "replace_em_dash",
          targetPart: b.partPath,
          paragraphIndex: b.paragraphIndex,
        },
      });
    }

    // -----------------------------------------------------------------------
    // PRIORITY #1: Missing Heading / Document Type Style
    // -----------------------------------------------------------------------
    if (
      toggles.missingHeadingStyle &&
      b.partPath === "word/document.xml" &&
      !b.inTable
    ) {
      if (b.inferredHeadingLevel !== null && b.headingLevel === null) {
        if (inScope) {
          const expectedStyle = `Heading ${b.inferredHeadingLevel}`;
          const targetComp = `heading_${b.inferredHeadingLevel}` as keyof FormatPreset["components"];
          pushIssue({
            ruleId: "missing_heading_style",
            category: "priority",
            severity: "error",
            priorityBadge: 1,
            title: `Thiếu style ${expectedStyle} (đang để văn bản thường)`,
            description: `Đoạn "${makeSnippet(trimmed, 50)}" có cấu trúc mục cấp ${b.inferredHeadingLevel} nhưng chưa được gắn style ${expectedStyle} (đang là "${b.styleName || "Normal"}"). Sẽ không hiện trong Mục lục tự động.`,
            locationLabel,
            partPath: b.partPath,
            blockIndex: b.blockIndex,
            paragraphIndex: b.paragraphIndex,
            componentType: b.componentType,
            snippet: makeSnippet(trimmed),
            currentValue: b.styleName || "Normal (Body Text)",
            expectedValue: expectedStyle,
            autoFixable: true,
            fixAction: {
              type: "set_paragraph_style",
              targetPart: b.partPath,
              paragraphIndex: b.paragraphIndex,
              payload: {
                expectedStyleName: expectedStyle,
                componentType: targetComp,
              },
            },
          });
        }
      } else if (
        b.componentType === "chapter_title" &&
        b.headingLevel === null
      ) {
        if (inScope) {
          pushIssue({
            ruleId: "missing_heading_style",
            category: "priority",
            severity: "error",
            priorityBadge: 1,
            title: "Tiêu đề Chương thiếu style Heading 1",
            description:
              "Tiêu đề chương đang để văn bản thường (Normal), cần gán style Heading 1 chuẩn để Mục lục tự nhận diện.",
            locationLabel,
            partPath: b.partPath,
            blockIndex: b.blockIndex,
            paragraphIndex: b.paragraphIndex,
            componentType: b.componentType,
            snippet: makeSnippet(trimmed),
            currentValue: b.styleName || "Normal",
            expectedValue: "Heading 1 (Chapter Title)",
            autoFixable: true,
            fixAction: {
              type: "set_paragraph_style",
              targetPart: b.partPath,
              paragraphIndex: b.paragraphIndex,
              payload: {
                expectedStyleName: "Heading 1",
                componentType: "chapter_title",
              },
            },
          });
        }
      }
    }

    // -----------------------------------------------------------------------
    // PRIORITY #5: Wrong Heading Level (e.g. "1.1." styled as Heading 1!)
    // -----------------------------------------------------------------------
    if (
      toggles.wrongHeadingLevel &&
      b.partPath === "word/document.xml" &&
      !b.inTable
    ) {
      if (
        b.headingLevel !== null &&
        b.inferredHeadingLevel !== null &&
        b.headingLevel !== b.inferredHeadingLevel
      ) {
        if (inScope) {
          const expectedStyle = `Heading ${b.inferredHeadingLevel}`;
          const targetComp = `heading_${b.inferredHeadingLevel}` as keyof FormatPreset["components"];
          pushIssue({
            ruleId: "wrong_heading_level",
            category: "priority",
            severity: "error",
            priorityBadge: 5,
            title: `Sai cấp độ tiêu đề: đang là Heading ${b.headingLevel}, phải là ${expectedStyle}`,
            description: `Mục "${makeSnippet(trimmed, 55)}" có đánh số cấp ${b.inferredHeadingLevel} nhưng lại đang gán style Heading ${b.headingLevel}.`,
            locationLabel,
            partPath: b.partPath,
            blockIndex: b.blockIndex,
            paragraphIndex: b.paragraphIndex,
            componentType: b.componentType,
            snippet: makeSnippet(trimmed),
            currentValue: `Heading ${b.headingLevel}`,
            expectedValue: expectedStyle,
            autoFixable: true,
            fixAction: {
              type: "set_paragraph_style",
              targetPart: b.partPath,
              paragraphIndex: b.paragraphIndex,
              payload: {
                expectedStyleName: expectedStyle,
                componentType: targetComp,
              },
            },
          });
        }
      } else if (
        b.headingLevel !== null &&
        b.inferredHeadingLevel === null &&
        b.componentType !== "chapter_title" &&
        lastHeadingLevel > 0 &&
        b.headingLevel > lastHeadingLevel + 1
      ) {
        if (inScope) {
          const expectedLvl = lastHeadingLevel + 1;
          pushIssue({
            ruleId: "wrong_heading_level",
            category: "priority",
            severity: "warning",
            priorityBadge: 5,
            title: `Nhảy cóc cấp độ Heading (Heading ${lastHeadingLevel} → Heading ${b.headingLevel})`,
            description: `Tiêu đề nhảy từ cấp ${lastHeadingLevel} lên cấp ${b.headingLevel} mà không có Heading ${expectedLvl} ở giữa.`,
            locationLabel,
            partPath: b.partPath,
            blockIndex: b.blockIndex,
            paragraphIndex: b.paragraphIndex,
            componentType: b.componentType,
            snippet: makeSnippet(trimmed),
            currentValue: `Heading ${b.headingLevel}`,
            expectedValue: `Heading ${expectedLvl}`,
            autoFixable: true,
            fixAction: {
              type: "set_paragraph_style",
              targetPart: b.partPath,
              paragraphIndex: b.paragraphIndex,
              payload: {
                expectedStyleName: `Heading ${expectedLvl}`,
                componentType: `heading_${expectedLvl}`,
              },
            },
          });
        }
      }

      if (b.componentType === "chapter_title") {
        lastHeadingLevel = 0;
      } else if (b.inferredHeadingLevel !== null) {
        lastHeadingLevel = b.inferredHeadingLevel;
      } else if (b.headingLevel !== null) {
        lastHeadingLevel = b.headingLevel;
      }
    }

    // -----------------------------------------------------------------------
    // PRIORITY #4: Figure & Table Numbering + Bold Prefix / Regular Caption
    // -----------------------------------------------------------------------
    if (
      (b.componentType === "figure_caption" ||
        b.componentType === "table_caption") &&
      b.partPath === "word/document.xml"
    ) {
      const parsedCap = parseCaption(trimmed);
      if (parsedCap) {
        const chapKey = b.chapterNumber || "1";
        const counterMap =
          parsedCap.kind === "figure"
            ? figCounterByChapter
            : tblCounterByChapter;
        const nextSeq = (counterMap.get(chapKey) || 0) + 1;
        counterMap.set(chapKey, nextSeq);

        const expectedNum = `${chapKey}.${nextSeq}`;
        const expectedPrefix = `${parsedCap.labelWord} ${expectedNum}.`;
        const currentPrefix = `${parsedCap.labelWord} ${parsedCap.rawNumber}${parsedCap.separator}`;

        const numberWrong =
          parsedCap.rawNumber !== expectedNum || parsedCap.separator !== ".";

        // Check if number prefix is Bold and caption body is Regular
        const firstRun = b.runs.find((r) => r.text.trim().length > 0);
        const captionBodyHasWrongBold =
          parsedCap.captionBody.length > 0 && b.bold; // entire caption bold!
        const prefixMissingBold = firstRun ? !firstRun.bold : false;

        if (toggles.figureTableNumbering && inScope) {
          if (numberWrong) {
            pushIssue({
              ruleId: "figure_table_numbering",
              category: "priority",
              severity: "error",
              priorityBadge: 4,
              title: `Sai thứ tự/định dạng đánh số ${parsedCap.labelWord}: "${currentPrefix}" → "${expectedPrefix}"`,
              description: `Trong Chương ${chapKey}, ${parsedCap.kind === "figure" ? "hình" : "bảng"} thứ ${nextSeq} phải được đánh số là "${expectedPrefix}" (in đậm phần số, in thường phần chú thích).`,
              locationLabel,
              partPath: b.partPath,
              blockIndex: b.blockIndex,
              paragraphIndex: b.paragraphIndex,
              componentType: b.componentType,
              snippet: makeSnippet(trimmed),
              currentValue: currentPrefix,
              expectedValue: `${expectedPrefix} ${parsedCap.captionBody}`.trim(),
              autoFixable: true,
              fixAction: {
                type: "fix_figure_table_number",
                targetPart: b.partPath,
                paragraphIndex: b.paragraphIndex,
                payload: {
                  kind: parsedCap.kind,
                  newPrefix: expectedPrefix,
                  captionBody: parsedCap.captionBody,
                },
              },
            });
          } else if (captionBodyHasWrongBold || prefixMissingBold) {
            pushIssue({
              ruleId: "figure_table_caption_style",
              category: "numbering",
              severity: "warning",
              priorityBadge: 4,
              title: `Sai kiểu chữ ${parsedCap.labelWord} Number / Caption`,
              description: `Theo quy chuẩn: phần số "${expectedPrefix}" phải in đậm (Bold), còn phần mô tả "${makeSnippet(parsedCap.captionBody, 45)}" phải in thường (Regular).`,
              locationLabel,
              partPath: b.partPath,
              blockIndex: b.blockIndex,
              paragraphIndex: b.paragraphIndex,
              componentType: b.componentType,
              snippet: makeSnippet(trimmed),
              currentValue: b.bold
                ? "Toàn bộ dòng đang in đậm"
                : "Phần số chưa in đậm",
              expectedValue: `**${expectedPrefix}** (Bold) + Mô tả (Regular)`,
              autoFixable: true,
              fixAction: {
                type: "fix_caption_style_split",
                targetPart: b.partPath,
                paragraphIndex: b.paragraphIndex,
                payload: {
                  kind: parsedCap.kind,
                  newPrefix: expectedPrefix,
                  captionBody: parsedCap.captionBody,
                },
              },
            });
          }
        }
      }
    }

    // Remaining checks only apply to blocks inside the active scope
    if (!inScope) continue;

    // If heading level was mismatched (e.g. 1.1. styled as Heading 1), evaluate size/style against its TRUE target component!
    const effectiveRule: ComponentRule =
      b.inferredHeadingLevel !== null &&
      b.partPath === "word/document.xml" &&
      !b.inTable
        ? preset.components[
            `heading_${b.inferredHeadingLevel}` as keyof FormatPreset["components"]
          ] || rule
        : rule;

    // -----------------------------------------------------------------------
    // PRIORITY #6: Font Family
    // -----------------------------------------------------------------------
    if (toggles.wrongFontFamily && b.componentType !== "equation") {
      const nonCodeFonts = b.runs
        .filter(
          (r) =>
            r.text.trim().length > 0 &&
            !r.hasEquation &&
            !(b.componentType === "body_text" && r.isCode)
        )
        .map((r) => r.fontFamily || b.fontFamily);

      const badFonts = Array.from(
        new Set(
          nonCodeFonts.filter(
            (f) => f.toLowerCase() !== effectiveRule.fontFamily.toLowerCase()
          )
        )
      );

      if (badFonts.length > 0) {
        pushIssue({
          ruleId: "wrong_font_family",
          category: "priority",
          severity: "error",
          priorityBadge: 6,
          title: `Sai font chữ: đang dùng ${badFonts.join(", ")}`,
          description: `Thành phần "${effectiveRule.label}" yêu cầu font ${effectiveRule.fontFamily}.`,
          locationLabel,
          partPath: b.partPath,
          blockIndex: b.blockIndex,
          paragraphIndex: b.paragraphIndex,
          componentType: effectiveRule.id,
          snippet: makeSnippet(trimmed),
          currentValue: badFonts.join(", "),
          expectedValue: effectiveRule.fontFamily,
          autoFixable: true,
          fixAction: {
            type: "set_font_family",
            targetPart: b.partPath,
            paragraphIndex: b.paragraphIndex,
            payload: {
              fontFamily: effectiveRule.fontFamily,
              preserveInlineCode: b.componentType === "body_text",
            },
          },
        });
      }
    }

    // -----------------------------------------------------------------------
    // PRIORITY #7: Font Size (pt)
    // -----------------------------------------------------------------------
    if (toggles.wrongFontSize && b.componentType !== "equation") {
      const nonCodeSizes = b.runs
        .filter(
          (r) =>
            r.text.trim().length > 0 &&
            !r.hasEquation &&
            !(b.componentType === "body_text" && r.isCode)
        )
        .map((r) => r.fontSizePt ?? b.fontSizePt);

      const badSizes = Array.from(
        new Set(
          nonCodeSizes.filter(
            (sz) => Math.abs(sz - effectiveRule.fontSizePt) > 0.25
          )
        )
      );

      if (badSizes.length > 0) {
        pushIssue({
          ruleId: "wrong_font_size",
          category: "priority",
          severity: "error",
          priorityBadge: 7,
          title: `Sai kích thước chữ (${badSizes.map((s) => `${s}pt`).join(", ")} ≠ ${effectiveRule.fontSizePt}pt)`,
          description: `Thành phần "${effectiveRule.label}" yêu cầu cỡ chữ ${effectiveRule.fontSizePt} pt.`,
          locationLabel,
          partPath: b.partPath,
          blockIndex: b.blockIndex,
          paragraphIndex: b.paragraphIndex,
          componentType: effectiveRule.id,
          snippet: makeSnippet(trimmed),
          currentValue: badSizes.map((s) => `${s} pt`).join(", "),
          expectedValue: `${effectiveRule.fontSizePt} pt`,
          autoFixable: true,
          fixAction: {
            type: "set_font_size",
            targetPart: b.partPath,
            paragraphIndex: b.paragraphIndex,
            payload: {
              fontSizePt: effectiveRule.fontSizePt,
              preserveInlineCode: b.componentType === "body_text",
            },
          },
        });
      }
    }

    // -----------------------------------------------------------------------
    // TYPOGRAPHY: Font Style (Bold / Italic / Uppercase)
    // -----------------------------------------------------------------------
    if (
      toggles.wrongFontStyle &&
      b.componentType !== "figure_caption" &&
      b.componentType !== "table_caption" &&
      b.componentType !== "keywords_content" &&
      b.componentType !== "equation"
    ) {
      const isProse =
        b.componentType === "body_text" ||
        b.componentType === "bullet_list" ||
        b.componentType === "numbered_list" ||
        b.componentType === "abstract_content";

      // For prose, only flag if ENTIRE paragraph is accidentally bold or italic
      const boldMismatch = isProse
        ? b.bold && !effectiveRule.bold
        : b.bold !== effectiveRule.bold;
      const italicMismatch = isProse
        ? b.italic && !effectiveRule.italic
        : b.italic !== effectiveRule.italic;
      const upperMismatch = Boolean(effectiveRule.uppercase) && !b.uppercase;

      if (boldMismatch || italicMismatch || upperMismatch) {
        pushIssue({
          ruleId: "wrong_font_style",
          category: "typography",
          severity: "warning",
          title: `Sai kiểu chữ (${describeFontStyle(b.bold, b.italic, b.uppercase)})`,
          description: `Thành phần "${effectiveRule.label}" yêu cầu kiểu chữ ${describeFontStyle(effectiveRule.bold, effectiveRule.italic, effectiveRule.uppercase)}.`,
          locationLabel,
          partPath: b.partPath,
          blockIndex: b.blockIndex,
          paragraphIndex: b.paragraphIndex,
          componentType: effectiveRule.id,
          snippet: makeSnippet(trimmed),
          currentValue: describeFontStyle(b.bold, b.italic, b.uppercase),
          expectedValue: describeFontStyle(
            effectiveRule.bold,
            effectiveRule.italic,
            effectiveRule.uppercase
          ),
          autoFixable: true,
          fixAction: {
            type: "set_font_style",
            targetPart: b.partPath,
            paragraphIndex: b.paragraphIndex,
            payload: {
              bold: effectiveRule.bold,
              italic: effectiveRule.italic,
              uppercase: Boolean(effectiveRule.uppercase),
            },
          },
        });
      }
    }

    // -----------------------------------------------------------------------
    // TYPOGRAPHY: Alignment
    // -----------------------------------------------------------------------
    if (
      toggles.wrongAlignment &&
      effectiveRule.alignment !== "inherit" &&
      b.alignment !== effectiveRule.alignment
    ) {
      pushIssue({
        ruleId: "wrong_alignment",
        category: "typography",
        severity: "warning",
        title: `Sai căn lề: ${ALIGN_LABELS[b.alignment]} → ${ALIGN_LABELS[effectiveRule.alignment]}`,
        description: `Thành phần "${effectiveRule.label}" yêu cầu căn lề ${ALIGN_LABELS[effectiveRule.alignment]}.`,
        locationLabel,
        partPath: b.partPath,
        blockIndex: b.blockIndex,
        paragraphIndex: b.paragraphIndex,
        componentType: effectiveRule.id,
        snippet: makeSnippet(trimmed),
        currentValue: ALIGN_LABELS[b.alignment],
        expectedValue: ALIGN_LABELS[effectiveRule.alignment],
        autoFixable: true,
        fixAction: {
          type: "set_alignment",
          targetPart: b.partPath,
          paragraphIndex: b.paragraphIndex,
          payload: { alignment: effectiveRule.alignment },
        },
      });
    }

    // -----------------------------------------------------------------------
    // TYPOGRAPHY: Font Color
    // -----------------------------------------------------------------------
    if (
      toggles.wrongFontColor &&
      effectiveRule.fontColorHex &&
      b.componentType !== "hyperlink" &&
      b.componentType !== "code_block" &&
      b.colorHex.toUpperCase() !== effectiveRule.fontColorHex.toUpperCase()
    ) {
      pushIssue({
        ruleId: "wrong_font_color",
        category: "typography",
        severity: "warning",
        title: `Màu chữ không phải màu đen (#${b.colorHex})`,
        description: `Quy chuẩn màu chữ là #${effectiveRule.fontColorHex} (Đen).`,
        locationLabel,
        partPath: b.partPath,
        blockIndex: b.blockIndex,
        paragraphIndex: b.paragraphIndex,
        componentType: effectiveRule.id,
        snippet: makeSnippet(trimmed),
        currentValue: `#${b.colorHex}`,
        expectedValue: `#${effectiveRule.fontColorHex}`,
        autoFixable: true,
        fixAction: {
          type: "set_font_color",
          targetPart: b.partPath,
          paragraphIndex: b.paragraphIndex,
          payload: { colorHex: effectiveRule.fontColorHex },
        },
      });
    }

    // -----------------------------------------------------------------------
    // SPACING: Line Spacing
    // -----------------------------------------------------------------------
    if (
      toggles.wrongLineSpacing &&
      effectiveRule.lineSpacing !== undefined &&
      b.lineSpacing !== null &&
      Math.abs(b.lineSpacing - effectiveRule.lineSpacing) > 0.07
    ) {
      pushIssue({
        ruleId: "wrong_line_spacing",
        category: "spacing",
        severity: "warning",
        title: `Sai giãn dòng: ${b.lineSpacing} → ${effectiveRule.lineSpacing}`,
        description: `Thành phần "${effectiveRule.label}" yêu cầu giãn dòng (Line Spacing) là ${effectiveRule.lineSpacing}.`,
        locationLabel,
        partPath: b.partPath,
        blockIndex: b.blockIndex,
        paragraphIndex: b.paragraphIndex,
        componentType: effectiveRule.id,
        snippet: makeSnippet(trimmed),
        currentValue: `${b.lineSpacing}`,
        expectedValue: `${effectiveRule.lineSpacing}`,
        autoFixable: true,
        fixAction: {
          type: "set_line_spacing",
          targetPart: b.partPath,
          paragraphIndex: b.paragraphIndex,
          payload: { lineSpacing: effectiveRule.lineSpacing },
        },
      });
    }

    // -----------------------------------------------------------------------
    // SPACING: Space Before / Space After
    // -----------------------------------------------------------------------
    if (
      toggles.wrongParagraphSpacing &&
      (effectiveRule.spaceBeforePt !== undefined ||
        effectiveRule.spaceAfterPt !== undefined)
    ) {
      const actualBefore = b.spaceBeforePt ?? 0;
      const actualAfter = b.spaceAfterPt ?? 0;
      const expBefore = effectiveRule.spaceBeforePt ?? 0;
      const expAfter = effectiveRule.spaceAfterPt ?? 0;

      const beforeDiff = Math.abs(actualBefore - expBefore) > 0.6;
      const afterDiff = Math.abs(actualAfter - expAfter) > 0.6;

      if (beforeDiff || afterDiff) {
        pushIssue({
          ruleId: "wrong_paragraph_spacing",
          category: "spacing",
          severity: "warning",
          title: `Sai khoảng cách đoạn (Before ${actualBefore}pt / After ${actualAfter}pt)`,
          description: `Thành phần "${effectiveRule.label}" yêu cầu Before ${expBefore} pt, After ${expAfter} pt.`,
          locationLabel,
          partPath: b.partPath,
          blockIndex: b.blockIndex,
          paragraphIndex: b.paragraphIndex,
          componentType: effectiveRule.id,
          snippet: makeSnippet(trimmed),
          currentValue: `Before ${actualBefore} pt / After ${actualAfter} pt`,
          expectedValue: `Before ${expBefore} pt / After ${expAfter} pt`,
          autoFixable: true,
          fixAction: {
            type: "set_paragraph_spacing",
            targetPart: b.partPath,
            paragraphIndex: b.paragraphIndex,
            payload: {
              spaceBeforePt: expBefore,
              spaceAfterPt: expAfter,
            },
          },
        });
      }
    }

    // -----------------------------------------------------------------------
    // SPACING: Indents (First Line, Heading 0cm, References Hanging 1.27cm)
    // -----------------------------------------------------------------------
    if (toggles.wrongIndent && b.partPath === "word/document.xml" && !b.inTable) {
      if (
        effectiveRule.id === "body_text" &&
        effectiveRule.firstLineIndentCm !== undefined
      ) {
        const actualFirst = b.firstLineIndentCm ?? 0;
        if (Math.abs(actualFirst - effectiveRule.firstLineIndentCm) > 0.15) {
          pushIssue({
            ruleId: "wrong_indent",
            category: "spacing",
            severity: "info",
            title: `Thụt đầu dòng đoạn văn: ${actualFirst} cm → ${effectiveRule.firstLineIndentCm} cm`,
            description: `Đoạn Body Text nên thụt đầu dòng (First Line Indent) ${effectiveRule.firstLineIndentCm} cm.`,
            locationLabel,
            partPath: b.partPath,
            blockIndex: b.blockIndex,
            paragraphIndex: b.paragraphIndex,
            componentType: effectiveRule.id,
            snippet: makeSnippet(trimmed),
            currentValue: `${actualFirst} cm`,
            expectedValue: `First Line ${effectiveRule.firstLineIndentCm} cm`,
            autoFixable: true,
            fixAction: {
              type: "set_indent",
              targetPart: b.partPath,
              paragraphIndex: b.paragraphIndex,
              payload: { firstLineIndentCm: effectiveRule.firstLineIndentCm },
            },
          });
        }
      } else if (
        effectiveRule.id.startsWith("heading_") &&
        ((b.firstLineIndentCm ?? 0) > 0.15 || (b.leftIndentCm ?? 0) > 0.15)
      ) {
        pushIssue({
          ruleId: "wrong_indent",
          category: "spacing",
          severity: "warning",
          title: "Heading bị thụt lề (quy chuẩn 0 cm)",
          description: `Tiêu đề đang thụt lề trái ${b.leftIndentCm ?? 0} cm / đầu dòng ${b.firstLineIndentCm ?? 0} cm, cần về 0 cm.`,
          locationLabel,
          partPath: b.partPath,
          blockIndex: b.blockIndex,
          paragraphIndex: b.paragraphIndex,
          componentType: effectiveRule.id,
          snippet: makeSnippet(trimmed),
          currentValue: `Left ${b.leftIndentCm ?? 0} cm, First ${b.firstLineIndentCm ?? 0} cm`,
          expectedValue: "0 cm",
          autoFixable: true,
          fixAction: {
            type: "set_indent",
            targetPart: b.partPath,
            paragraphIndex: b.paragraphIndex,
            payload: { firstLineIndentCm: 0, leftIndentCm: 0 },
          },
        });
      } else if (
        effectiveRule.id === "references" &&
        effectiveRule.hangingIndentCm !== undefined
      ) {
        const actualHang = b.hangingIndentCm ?? 0;
        if (Math.abs(actualHang - effectiveRule.hangingIndentCm) > 0.15) {
          pushIssue({
            ruleId: "wrong_indent",
            category: "spacing",
            severity: "warning",
            title: `Tài liệu tham khảo thiếu Hanging Indent ${effectiveRule.hangingIndentCm} cm`,
            description: `Mục References chuẩn IEEE cần thụt treo (Hanging Indent) ${effectiveRule.hangingIndentCm} cm.`,
            locationLabel,
            partPath: b.partPath,
            blockIndex: b.blockIndex,
            paragraphIndex: b.paragraphIndex,
            componentType: effectiveRule.id,
            snippet: makeSnippet(trimmed),
            currentValue: `Hanging ${actualHang} cm`,
            expectedValue: `Hanging ${effectiveRule.hangingIndentCm} cm`,
            autoFixable: true,
            fixAction: {
              type: "set_indent",
              targetPart: b.partPath,
              paragraphIndex: b.paragraphIndex,
              payload: {
                hangingIndentCm: effectiveRule.hangingIndentCm,
                leftIndentCm: effectiveRule.hangingIndentCm,
              },
            },
          });
        }
      }
    }

    // -----------------------------------------------------------------------
    // WORD SETUP (Section 5): Keep with next, Keep lines together, Page break, Widow/Orphan
    // -----------------------------------------------------------------------
    if (
      toggles.headingKeepWithNext &&
      b.partPath === "word/document.xml" &&
      !b.inTable
    ) {
      const isHeading =
        effectiveRule.id.startsWith("heading_") ||
        effectiveRule.id === "chapter_title";
      const isTableCaption = effectiveRule.id === "table_caption";

      if (isHeading && (!b.keepNext || !b.keepLines)) {
        pushIssue({
          ruleId: "heading_keep_with_next",
          category: "word_setup",
          severity: "info",
          title: "Heading chưa bật Keep with next / Keep lines together",
          description:
            "Bật Keep with next & Keep lines together để tránh tiêu đề bị rớt trơ trọi ở cuối trang.",
          locationLabel,
          partPath: b.partPath,
          blockIndex: b.blockIndex,
          paragraphIndex: b.paragraphIndex,
          componentType: effectiveRule.id,
          snippet: makeSnippet(trimmed),
          currentValue: `KeepNext: ${b.keepNext ? "Bật" : "Tắt"}, KeepLines: ${b.keepLines ? "Bật" : "Tắt"}`,
          expectedValue: "Bật cả Keep with next & Keep lines together",
          autoFixable: true,
          fixAction: {
            type: "set_keep_with_next",
            targetPart: b.partPath,
            paragraphIndex: b.paragraphIndex,
            payload: { keepLines: true },
          },
        });
      } else if (isTableCaption && !b.keepNext) {
        pushIssue({
          ruleId: "heading_keep_with_next",
          category: "word_setup",
          severity: "info",
          title: "Table Caption chưa bật Keep with next",
          description:
            "Tên bảng nên bật Keep with next để không bị tách khỏi bảng khi sang trang mới.",
          locationLabel,
          partPath: b.partPath,
          blockIndex: b.blockIndex,
          paragraphIndex: b.paragraphIndex,
          componentType: effectiveRule.id,
          snippet: makeSnippet(trimmed),
          currentValue: "KeepNext: Tắt",
          expectedValue: "KeepNext: Bật",
          autoFixable: true,
          fixAction: {
            type: "set_keep_with_next",
            targetPart: b.partPath,
            paragraphIndex: b.paragraphIndex,
            payload: { keepLines: false },
          },
        });
      }
    }

    if (
      toggles.chapterPageBreak &&
      b.componentType === "chapter_title" &&
      b.partPath === "word/document.xml" &&
      b.blockIndex > 0 &&
      !b.pageBreakBefore
    ) {
      pushIssue({
        ruleId: "chapter_page_break",
        category: "word_setup",
        severity: "info",
        title: "Tiêu đề Chương chưa bật Page Break Before",
        description:
          "Mỗi Chapter Title nên bật Page Break Before để tự động bắt đầu ở đầu trang mới thay vì bấm Enter nhiều lần.",
        locationLabel,
        partPath: b.partPath,
        blockIndex: b.blockIndex,
        paragraphIndex: b.paragraphIndex,
        componentType: b.componentType,
        snippet: makeSnippet(trimmed),
        currentValue: "Page Break Before: Tắt",
        expectedValue: "Page Break Before: Bật",
        autoFixable: true,
        fixAction: {
          type: "set_page_break_before",
          targetPart: b.partPath,
          paragraphIndex: b.paragraphIndex,
        },
      });
    }

    if (
      toggles.widowOrphanControl &&
      b.componentType === "body_text" &&
      !b.widowControl
    ) {
      pushIssue({
        ruleId: "widow_orphan_control",
        category: "word_setup",
        severity: "info",
        title: "Đoạn văn đang tắt Widow/Orphan Control",
        description:
          "Nên bật Widow/Orphan Control để tránh 1 dòng đơn lẻ nằm đầu hoặc cuối trang.",
        locationLabel,
        partPath: b.partPath,
        blockIndex: b.blockIndex,
        paragraphIndex: b.paragraphIndex,
        componentType: b.componentType,
        snippet: makeSnippet(trimmed),
        currentValue: "Tắt",
        expectedValue: "Bật",
        autoFixable: true,
        fixAction: {
          type: "set_widow_control",
          targetPart: b.partPath,
          paragraphIndex: b.paragraphIndex,
        },
      });
    }

    // -----------------------------------------------------------------------
    // CLEANLINESS: Manual Space Alignment & Manual Line Break
    // -----------------------------------------------------------------------
    if (
      toggles.manualSpaceAlignment &&
      b.componentType !== "code_block" &&
      b.componentType !== "toc_content" &&
      / {3,}/.test(b.text)
    ) {
      pushIssue({
        ruleId: "manual_space_alignment",
        category: "word_setup",
        severity: "warning",
        title: "Phát hiện căn chỉnh thủ công bằng nhiều dấu cách liên tiếp",
        description:
          "Đoạn văn có từ 3 dấu cách trở lên liên tiếp (Manual Space Alignment). Nên thay bằng khoảng trắng đơn hoặc dùng Tab/Indent.",
        locationLabel,
        partPath: b.partPath,
        blockIndex: b.blockIndex,
        paragraphIndex: b.paragraphIndex,
        componentType: b.componentType,
        snippet: makeSnippet(b.text),
        currentValue: "Chứa nhiều dấu cách liên tiếp",
        expectedValue: "Khoảng trắng đơn chuẩn",
        autoFixable: true,
        fixAction: {
          type: "fix_manual_spaces",
          targetPart: b.partPath,
          paragraphIndex: b.paragraphIndex,
        },
      });
    }

    if (
      toggles.manualLineBreak &&
      b.componentType !== "code_block" &&
      b.hasManualLineBreak
    ) {
      pushIssue({
        ruleId: "manual_line_break",
        category: "word_setup",
        severity: "info",
        title: "Phát hiện ngắt dòng thủ công (Shift + Enter)",
        description:
          "Hạn chế dùng Manual Line Break (Shift+Enter) trong đoạn văn căn đều (Justify) vì sẽ làm giãn chữ xấu.",
        locationLabel,
        partPath: b.partPath,
        blockIndex: b.blockIndex,
        paragraphIndex: b.paragraphIndex,
        componentType: b.componentType,
        snippet: makeSnippet(b.text),
        currentValue: "Có ký tự ngắt dòng thủ công",
        expectedValue: "Bỏ Shift+Enter thừa",
        autoFixable: true,
        fixAction: {
          type: "fix_manual_line_breaks",
          targetPart: b.partPath,
          paragraphIndex: b.paragraphIndex,
        },
      });
    }
  }

  // =========================================================================
  // 4. TABLE SETTINGS CHECKS (Section 5: Repeat Header Rows & CantSplit)
  // =========================================================================
  if (toggles.tableSettings) {
    for (const tbl of doc.tables) {
      if (tbl.rowCount < 2) continue;
      if (tbl.blockIndex >= 0 && !isInScope(tbl.blockIndex)) continue;

      if (!tbl.hasRepeatHeaderRow || tbl.rowsAllowBreak) {
        const missingParts: string[] = [];
        if (!tbl.hasRepeatHeaderRow) missingParts.push("Repeat Header Rows");
        if (tbl.rowsAllowBreak)
          missingParts.push("Tắt Allow row to break across pages");

        pushIssue({
          ruleId: "table_settings",
          category: "word_setup",
          severity: "warning",
          title: `Bảng #${tbl.tableIndex + 1} thiếu thiết lập chuẩn Word`,
          description: `Bảng (${tbl.rowCount} hàng × ${tbl.colCount} cột) chưa cấu hình: ${missingParts.join(", ")}.`,
          locationLabel: `Bảng #${tbl.tableIndex + 1}`,
          partPath: "word/document.xml",
          blockIndex: tbl.blockIndex,
          tableIndex: tbl.tableIndex,
          snippet: tbl.previewText,
          currentValue: missingParts.join(" + "),
          expectedValue: "Bật Repeat Header Rows & Tắt ngắt hàng qua trang",
          autoFixable: true,
          fixAction: {
            type: "fix_table_settings",
            targetPart: "word/document.xml",
            tableIndex: tbl.tableIndex,
          },
        });
      }
    }
  }

  // =========================================================================
  // 5. COMPUTE SUMMARY & SCORE
  // =========================================================================
  const byCategory: Record<IssueCategory, number> = {
    priority: 0,
    typography: 0,
    spacing: 0,
    layout: 0,
    numbering: 0,
    word_setup: 0,
  };
  const priorityCounts: Record<number, number> = {
    1: 0,
    2: 0,
    3: 0,
    4: 0,
    5: 0,
    6: 0,
    7: 0,
  };

  let errors = 0;
  let warnings = 0;
  let info = 0;
  let autoFixable = 0;

  for (const iss of issues) {
    byCategory[iss.category] = (byCategory[iss.category] || 0) + 1;
    if (iss.severity === "error") errors++;
    else if (iss.severity === "warning") warnings++;
    else info++;
    if (iss.autoFixable) autoFixable++;
    if (iss.priorityBadge && priorityCounts[iss.priorityBadge] !== undefined) {
      priorityCounts[iss.priorityBadge]++;
    }
  }

  // Transparent compliance score (0..100)
  const scopedParagraphs = Math.max(
    1,
    doc.blocks.filter(
      (b) =>
        b.partPath === "word/document.xml" &&
        (b.text.trim().length > 0 || b.hasImage) &&
        isInScope(b.blockIndex)
    ).length
  );
  const weightedPenalty = errors * 3 + warnings * 1.2 + info * 0.4;
  const maxPenaltyRef = Math.max(18, scopedParagraphs * 2.2);
  const score =
    issues.length === 0
      ? 100
      : Math.max(
          0,
          Math.min(99, Math.round(100 - (weightedPenalty / maxPenaltyRef) * 100))
        );

  return {
    issues,
    score,
    summary: {
      total: issues.length,
      errors,
      warnings,
      info,
      autoFixable,
      byCategory,
      priorityCounts,
    },
  };
}
