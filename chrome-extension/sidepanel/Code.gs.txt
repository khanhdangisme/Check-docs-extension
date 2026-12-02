/**
 * CheckDocs DATN — Google Docs Sidebar Add-on
 * Kiểm tra & tự động chuẩn hóa định dạng báo cáo đồ án trực tiếp trong Google Docs.
 * Không cần API Key, không cần Google Cloud OAuth.
 */

var PT_PER_CM = 28.3464567;
var SETTINGS_KEY = "CHECKDOCS_DATN_SETTINGS_V1";

// ============================================================================
// MENU & SIDEBAR ENTRY POINTS
// ============================================================================

function onInstall(e) {
  onOpen(e);
}

function onOpen(e) {
  var ui = DocumentApp.getUi();
  ui.createMenu("CheckDocs DATN")
    .addItem("Mở bảng kiểm tra (Sidebar)", "showSidebar")
    .addSeparator()
    .addItem("Quét toàn bộ tài liệu", "openAndScanFull")
    .addItem("Quét đoạn đang bôi đen", "openAndScanSelection")
    .addSeparator()
    .addItem("Chèn văn bản mẫu có sẵn lỗi (Demo)", "insertSampleBuggyContent")
    .addToUi();
}

function showSidebar() {
  var template = HtmlService.createTemplateFromFile("Sidebar");
  template.initialMode = "full";
  var html = template.evaluate().setTitle("CheckDocs DATN").setWidth(320);
  DocumentApp.getUi().showSidebar(html);
}

function openAndScanFull() {
  var template = HtmlService.createTemplateFromFile("Sidebar");
  template.initialMode = "full";
  var html = template.evaluate().setTitle("CheckDocs DATN").setWidth(320);
  DocumentApp.getUi().showSidebar(html);
}

function openAndScanSelection() {
  var template = HtmlService.createTemplateFromFile("Sidebar");
  template.initialMode = "selection";
  var html = template.evaluate().setTitle("CheckDocs DATN").setWidth(320);
  DocumentApp.getUi().showSidebar(html);
}

// ============================================================================
// PRESETS & SETTINGS (Synced with checkdocreport.md)
// ============================================================================

function getBaseComponentRules_(bodyFontSizePt) {
  var bodyPt = bodyFontSizePt || 13;
  return {
    report_title: {
      label: "Report Title",
      fontFamily: "Times New Roman",
      fontSizePt: 24,
      bold: true,
      italic: false,
      uppercase: false,
      alignment: "center",
      lineSpacing: 1.0,
      spaceBeforePt: 0,
      spaceAfterPt: 12,
    },
    subtitle: {
      label: "Subtitle",
      fontFamily: "Times New Roman",
      fontSizePt: 18,
      bold: false,
      italic: false,
      uppercase: false,
      alignment: "center",
      lineSpacing: 1.0,
      spaceBeforePt: 0,
      spaceAfterPt: 12,
    },
    chapter_title: {
      label: "Chapter Title",
      fontFamily: "Times New Roman",
      fontSizePt: 18,
      bold: true,
      italic: false,
      uppercase: true,
      alignment: "center",
      lineSpacing: 1.5,
      spaceBeforePt: 18,
      spaceAfterPt: 12,
      leftIndentCm: 0,
      firstLineIndentCm: 0,
    },
    heading_1: {
      label: "Heading 1",
      fontFamily: "Times New Roman",
      fontSizePt: 16,
      bold: true,
      italic: false,
      uppercase: false,
      alignment: "left",
      lineSpacing: 1.5,
      spaceBeforePt: 12,
      spaceAfterPt: 6,
      leftIndentCm: 0,
      firstLineIndentCm: 0,
    },
    heading_2: {
      label: "Heading 2",
      fontFamily: "Times New Roman",
      fontSizePt: 14,
      bold: true,
      italic: false,
      uppercase: false,
      alignment: "left",
      lineSpacing: 1.5,
      spaceBeforePt: 12,
      spaceAfterPt: 6,
      leftIndentCm: 0,
      firstLineIndentCm: 0,
    },
    heading_3: {
      label: "Heading 3",
      fontFamily: "Times New Roman",
      fontSizePt: 13,
      bold: true,
      italic: false,
      uppercase: false,
      alignment: "left",
      lineSpacing: 1.5,
      spaceBeforePt: 6,
      spaceAfterPt: 6,
      leftIndentCm: 0,
      firstLineIndentCm: 0,
    },
    heading_4: {
      label: "Heading 4",
      fontFamily: "Times New Roman",
      fontSizePt: 13,
      bold: true,
      italic: true,
      uppercase: false,
      alignment: "left",
      lineSpacing: 1.5,
      spaceBeforePt: 6,
      spaceAfterPt: 3,
      leftIndentCm: 0,
      firstLineIndentCm: 0,
    },
    heading_5: {
      label: "Heading 5",
      fontFamily: "Times New Roman",
      fontSizePt: 12,
      bold: true,
      italic: false,
      uppercase: false,
      alignment: "left",
      lineSpacing: 1.5,
      spaceBeforePt: 6,
      spaceAfterPt: 3,
      leftIndentCm: 0,
      firstLineIndentCm: 0,
    },
    heading_6: {
      label: "Heading 6",
      fontFamily: "Times New Roman",
      fontSizePt: 12,
      bold: true,
      italic: true,
      uppercase: false,
      alignment: "left",
      lineSpacing: 1.5,
      spaceBeforePt: 6,
      spaceAfterPt: 3,
      leftIndentCm: 0,
      firstLineIndentCm: 0,
    },
    body_text: {
      label: "Body Text",
      fontFamily: "Times New Roman",
      fontSizePt: bodyPt,
      bold: false,
      italic: false,
      uppercase: false,
      alignment: "justify",
      lineSpacing: 1.5,
      spaceBeforePt: 0,
      spaceAfterPt: 6,
      firstLineIndentCm: 1.27,
    },
    bullet_list: {
      label: "Bullet List",
      fontFamily: "Times New Roman",
      fontSizePt: bodyPt,
      bold: false,
      italic: false,
      uppercase: false,
      alignment: "left",
      lineSpacing: 1.5,
      spaceBeforePt: 0,
      spaceAfterPt: 3,
    },
    numbered_list: {
      label: "Numbered List",
      fontFamily: "Times New Roman",
      fontSizePt: bodyPt,
      bold: false,
      italic: false,
      uppercase: false,
      alignment: "left",
      lineSpacing: 1.5,
      spaceBeforePt: 0,
      spaceAfterPt: 3,
    },
    figure_number: {
      label: "Figure Number",
      fontFamily: "Times New Roman",
      fontSizePt: 12,
      bold: true,
      italic: false,
      alignment: "center",
      lineSpacing: 1.0,
      spaceBeforePt: 6,
      spaceAfterPt: 6,
    },
    figure_caption: {
      label: "Figure Caption",
      fontFamily: "Times New Roman",
      fontSizePt: 12,
      bold: false,
      italic: false,
      alignment: "center",
      lineSpacing: 1.0,
      spaceBeforePt: 6,
      spaceAfterPt: 6,
    },
    figure_note: {
      label: "Figure Note",
      fontFamily: "Times New Roman",
      fontSizePt: 11,
      bold: false,
      italic: false,
      alignment: "left",
      lineSpacing: 1.0,
      spaceBeforePt: 3,
      spaceAfterPt: 6,
    },
    figure_source: {
      label: "Figure Source",
      fontFamily: "Times New Roman",
      fontSizePt: 11,
      bold: false,
      italic: true,
      alignment: "center",
      lineSpacing: 1.0,
      spaceBeforePt: 3,
      spaceAfterPt: 6,
    },
    table_number: {
      label: "Table Number",
      fontFamily: "Times New Roman",
      fontSizePt: 12,
      bold: true,
      italic: false,
      alignment: "center",
      lineSpacing: 1.0,
      spaceBeforePt: 6,
      spaceAfterPt: 6,
    },
    table_caption: {
      label: "Table Caption",
      fontFamily: "Times New Roman",
      fontSizePt: 12,
      bold: false,
      italic: false,
      alignment: "center",
      lineSpacing: 1.0,
      spaceBeforePt: 6,
      spaceAfterPt: 6,
    },
    table_header: {
      label: "Table Header",
      fontFamily: "Times New Roman",
      fontSizePt: 12,
      bold: true,
      italic: false,
      alignment: "center",
      lineSpacing: 1.0,
      spaceBeforePt: 0,
      spaceAfterPt: 3,
    },
    table_content: {
      label: "Table Content",
      fontFamily: "Times New Roman",
      fontSizePt: 12,
      bold: false,
      italic: false,
      alignment: "left",
      lineSpacing: 1.0,
      spaceBeforePt: 0,
      spaceAfterPt: 3,
    },
    table_note: {
      label: "Table Note",
      fontFamily: "Times New Roman",
      fontSizePt: 11,
      bold: false,
      italic: false,
      alignment: "left",
      lineSpacing: 1.0,
      spaceBeforePt: 3,
      spaceAfterPt: 6,
    },
    table_source: {
      label: "Table Source",
      fontFamily: "Times New Roman",
      fontSizePt: 11,
      bold: false,
      italic: true,
      alignment: "left",
      lineSpacing: 1.0,
      spaceBeforePt: 3,
      spaceAfterPt: 6,
    },
    note_content: {
      label: "Note",
      fontFamily: "Times New Roman",
      fontSizePt: 11,
      bold: false,
      italic: false,
      alignment: "left",
      lineSpacing: 1.0,
      spaceBeforePt: 3,
      spaceAfterPt: 6,
    },
    header: {
      label: "Header",
      fontFamily: "Times New Roman",
      fontSizePt: 10,
      bold: false,
      italic: false,
      alignment: "left",
    },
    footer: {
      label: "Footer",
      fontFamily: "Times New Roman",
      fontSizePt: 10,
      bold: false,
      italic: false,
      alignment: "center",
    },
    code_block: {
      label: "Code Block",
      fontFamily: "Consolas",
      fontSizePt: 10,
      bold: false,
      italic: false,
      alignment: "left",
      lineSpacing: 1.0,
      spaceBeforePt: 6,
      spaceAfterPt: 6,
    },
    references: {
      label: "References",
      fontFamily: "Times New Roman",
      fontSizePt: 12,
      bold: false,
      italic: false,
      alignment: "left",
      lineSpacing: 1.15,
      spaceBeforePt: 0,
      spaceAfterPt: 6,
      hangingIndentCm: 1.27,
    },
    appendix_title: {
      label: "Appendix Title",
      fontFamily: "Times New Roman",
      fontSizePt: 16,
      bold: true,
      italic: false,
      alignment: "center",
      lineSpacing: 1.5,
      spaceBeforePt: 18,
      spaceAfterPt: 12,
    },
    toc_title: {
      label: "TOC / List Title",
      fontFamily: "Times New Roman",
      fontSizePt: 16,
      bold: true,
      italic: false,
      uppercase: true,
      alignment: "center",
      lineSpacing: 1.5,
      spaceBeforePt: 0,
      spaceAfterPt: 6,
    },
    abstract_title: {
      label: "Abstract Title",
      fontFamily: "Times New Roman",
      fontSizePt: 16,
      bold: true,
      italic: false,
      uppercase: true,
      alignment: "center",
      lineSpacing: 1.5,
      spaceBeforePt: 0,
      spaceAfterPt: 12,
    },
    abstract_content: {
      label: "Abstract Content",
      fontFamily: "Times New Roman",
      fontSizePt: bodyPt,
      bold: false,
      italic: false,
      alignment: "justify",
      lineSpacing: 1.5,
      spaceBeforePt: 0,
      spaceAfterPt: 6,
    },
    keywords_content: {
      label: "Keywords",
      fontFamily: "Times New Roman",
      fontSizePt: bodyPt,
      bold: false,
      italic: false,
      alignment: "left",
      lineSpacing: 1.5,
      spaceBeforePt: 0,
      spaceAfterPt: 6,
    },
    image_block: {
      label: "Image Block",
      fontFamily: "Times New Roman",
      fontSizePt: bodyPt,
      bold: false,
      italic: false,
      alignment: "center",
      lineSpacing: 1.0,
      spaceBeforePt: 6,
      spaceAfterPt: 6,
    },
  };
}

function getDefaultSettings_() {
  return {
    presetId: "datn-standard",
    defaultFont: "Times New Roman",
    bodyFontSizePt: 13,
    defaultLineSpacing: 1.5,
    paperWidthCm: 21,
    paperHeightCm: 29.7,
    marginLeftCm: 3,
    marginRightCm: 2,
    marginTopCm: 2,
    marginBottomCm: 2,
    toggles: {
      missingHeadingStyle: true,
      aiEmDash: true,
      imageInHeading: true,
      figureTableNumbering: true,
      wrongHeadingLevel: true,
      wrongFontFamily: true,
      wrongFontSize: true,
      wrongFontStyle: true,
      wrongAlignment: true,
      wrongFontColor: true,
      wrongLineSpacing: true,
      wrongParagraphSpacing: true,
      wrongIndent: true,
      pageSetup: true,
      manualSpaceAlignment: true,
    },
  };
}

function getSettings() {
  var defaults = getDefaultSettings_();
  try {
    var saved = PropertiesService.getUserProperties().getProperty(SETTINGS_KEY);
    if (!saved) return defaults;
    var parsed = JSON.parse(saved);
    return {
      presetId: parsed.presetId || defaults.presetId,
      defaultFont: parsed.defaultFont || defaults.defaultFont,
      bodyFontSizePt: Number(parsed.bodyFontSizePt) || defaults.bodyFontSizePt,
      defaultLineSpacing:
        Number(parsed.defaultLineSpacing) || defaults.defaultLineSpacing,
      paperWidthCm: Number(parsed.paperWidthCm) || defaults.paperWidthCm,
      paperHeightCm: Number(parsed.paperHeightCm) || defaults.paperHeightCm,
      marginLeftCm: Number(parsed.marginLeftCm) || defaults.marginLeftCm,
      marginRightCm: Number(parsed.marginRightCm) || defaults.marginRightCm,
      marginTopCm: Number(parsed.marginTopCm) || defaults.marginTopCm,
      marginBottomCm: Number(parsed.marginBottomCm) || defaults.marginBottomCm,
      toggles: Object.assign({}, defaults.toggles, parsed.toggles || {}),
    };
  } catch (e) {
    return defaults;
  }
}

function saveSettings(newSettings) {
  PropertiesService.getUserProperties().setProperty(
    SETTINGS_KEY,
    JSON.stringify(newSettings)
  );
  return getSettings();
}

function applyPresetDefaults(presetId) {
  var s = getDefaultSettings_();
  s.presetId = presetId;
  if (presetId === "fpt-capstone-12pt") {
    s.bodyFontSizePt = 12;
  } else if (presetId === "quick-7-errors") {
    s.toggles.wrongFontStyle = false;
    s.toggles.wrongAlignment = false;
    s.toggles.wrongFontColor = false;
    s.toggles.wrongLineSpacing = false;
    s.toggles.wrongParagraphSpacing = false;
    s.toggles.wrongIndent = false;
    s.toggles.pageSetup = false;
    s.toggles.manualSpaceAlignment = false;
  }
  return saveSettings(s);
}

// ============================================================================
// HELPERS FOR DOCUMENTAPP READING
// ============================================================================

function ptToCm_(pt) {
  return Math.round((pt / PT_PER_CM) * 100) / 100;
}

function cmToPt_(cm) {
  return Math.round(cm * PT_PER_CM * 100) / 100;
}

function headingEnumToLevel_(headingEnum) {
  switch (headingEnum) {
    case DocumentApp.ParagraphHeading.HEADING1:
      return 1;
    case DocumentApp.ParagraphHeading.HEADING2:
      return 2;
    case DocumentApp.ParagraphHeading.HEADING3:
      return 3;
    case DocumentApp.ParagraphHeading.HEADING4:
      return 4;
    case DocumentApp.ParagraphHeading.HEADING5:
      return 5;
    case DocumentApp.ParagraphHeading.HEADING6:
      return 6;
    default:
      return null;
  }
}

function levelToHeadingEnum_(lvl) {
  switch (Number(lvl)) {
    case 1:
      return DocumentApp.ParagraphHeading.HEADING1;
    case 2:
      return DocumentApp.ParagraphHeading.HEADING2;
    case 3:
      return DocumentApp.ParagraphHeading.HEADING3;
    case 4:
      return DocumentApp.ParagraphHeading.HEADING4;
    case 5:
      return DocumentApp.ParagraphHeading.HEADING5;
    case 6:
      return DocumentApp.ParagraphHeading.HEADING6;
    default:
      return DocumentApp.ParagraphHeading.NORMAL;
  }
}

function alignmentEnumToStr_(alignEnum) {
  switch (alignEnum) {
    case DocumentApp.HorizontalAlignment.CENTER:
      return "center";
    case DocumentApp.HorizontalAlignment.RIGHT:
      return "right";
    case DocumentApp.HorizontalAlignment.JUSTIFY:
      return "justify";
    case DocumentApp.HorizontalAlignment.LEFT:
    default:
      return "left";
  }
}

function strToAlignmentEnum_(str) {
  switch (str) {
    case "center":
      return DocumentApp.HorizontalAlignment.CENTER;
    case "right":
      return DocumentApp.HorizontalAlignment.RIGHT;
    case "justify":
      return DocumentApp.HorizontalAlignment.JUSTIFY;
    case "left":
    default:
      return DocumentApp.HorizontalAlignment.LEFT;
  }
}

var ALIGN_LABELS_ = {
  left: "Trái (Left)",
  center: "Giữa (Center)",
  right: "Phải (Right)",
  justify: "Đều 2 bên (Justify)",
};

var MONO_FONTS_ = {
  consolas: true,
  "courier new": true,
  courier: true,
  "roboto mono": true,
  "source code pro": true,
  "fira code": true,
  "jetbrains mono": true,
  menlo: true,
  monaco: true,
};

function isMonoFont_(f) {
  return Boolean(f && MONO_FONTS_[String(f).toLowerCase().trim()]);
}

function normalizeColor_(hex) {
  if (!hex) return "#000000";
  var c = String(hex).trim().toUpperCase();
  if (c.charAt(0) !== "#") c = "#" + c;
  return c;
}

function makeSnippet_(text, maxLen) {
  var limit = maxLen || 78;
  var cleaned = String(text || "").replace(/\s+/g, " ").trim();
  if (!cleaned) return "(Đoạn trống / Hình ảnh)";
  return cleaned.length > limit
    ? cleaned.slice(0, limit - 3) + "..."
    : cleaned;
}

function inferHeadingLevelFromText_(text) {
  var trimmed = String(text || "").trim();
  if (!trimmed || trimmed.length > 140) return null;
  if (
    /^(?:figure|fig\.?|hình|table|bảng|equation|source|nguồn|note|ghi chú|appendix|phụ lục|chapter|chương)/i.test(
      trimmed
    )
  ) {
    return null;
  }
  if ((trimmed.match(/\.\s+/g) || []).length >= 2) return null;

  var multiMatch = trimmed.match(/^(\d+(?:\.\d+){1,5})\.?\s+([^\d\s].*)$/);
  if (multiMatch) {
    var segs = multiMatch[1].split(".");
    var titlePart = multiMatch[2].trim();
    if (
      segs.length >= 2 &&
      segs.length <= 6 &&
      titlePart.length >= 2 &&
      titlePart.length <= 120 &&
      !/^(?:%|cm|mm|pt|px|kg|ms|mb|gb|tb|usd|vnd|triệu|tỷ|năm)\b/i.test(
        titlePart
      )
    ) {
      return segs.length;
    }
  }

  var singleMatch = trimmed.match(/^([1-9]\d?)\.\s+([A-ZÀ-Ỹ][^.!?]{2,95})$/);
  if (singleMatch) {
    var num = Number(singleMatch[1]);
    if (num >= 1 && num <= 20) return 1;
  }
  return null;
}

function parseCaption_(text) {
  var trimmed = String(text || "").trim();
  var figMatch = trimmed.match(
    /^(Figure|Fig\.?|Hình)\s+([A-Z0-9]+(?:[.\-]\d+)*)\s*([.:–—-]?)\s*(.*)$/i
  );
  if (figMatch) {
    return {
      kind: "figure",
      labelWord: /^hình/i.test(figMatch[1]) ? "Hình" : "Figure",
      rawNumber: figMatch[2],
      separator: figMatch[3] || "",
      captionBody: figMatch[4].trim(),
    };
  }
  var tblMatch = trimmed.match(
    /^(Table|Bảng)\s+([A-Z0-9]+(?:[.\-]\d+)*)\s*([.:–—-]?)\s*(.*)$/i
  );
  if (tblMatch) {
    return {
      kind: "table",
      labelWord: /^bảng/i.test(tblMatch[1]) ? "Bảng" : "Table",
      rawNumber: tblMatch[2],
      separator: tblMatch[3] || "",
      captionBody: tblMatch[4].trim(),
    };
  }
  return null;
}

function paragraphHasImage_(para) {
  try {
    if (para.getPositionedImages && para.getPositionedImages().length > 0) {
      return true;
    }
  } catch (e) {}
  var n = para.getNumChildren();
  for (var i = 0; i < n; i++) {
    var t = para.getChild(i).getType();
    if (
      t === DocumentApp.ElementType.INLINE_IMAGE ||
      t === DocumentApp.ElementType.INLINE_DRAWING
    ) {
      return true;
    }
  }
  return false;
}

function inspectParagraphRuns_(para, docDefaultFont, docDefaultSize) {
  var textObj = para.editAsText();
  var fullText = textObj.getText();
  var indices = textObj.getTextAttributeIndices();

  var fonts = {};
  var sizes = {};
  var nonEmptyRuns = 0;
  var boldRuns = 0;
  var italicRuns = 0;
  var firstNonEmptyBold = false;
  var firstSeen = false;
  var nonBlackColor = null;

  for (var i = 0; i < indices.length; i++) {
    var start = indices[i];
    var end = i + 1 < indices.length ? indices[i + 1] : fullText.length;
    var seg = fullText.substring(start, end);
    if (!seg || !seg.trim()) continue;

    nonEmptyRuns++;
    var f = textObj.getFontFamily(start) || docDefaultFont || "Arial";
    var sz = textObj.getFontSize(start) || docDefaultSize || 11;
    var b = Boolean(textObj.isBold(start));
    var it = Boolean(textObj.isItalic(start));
    var col = normalizeColor_(textObj.getForegroundColor(start));
    var link = textObj.getLinkUrl(start);

    if (!firstSeen) {
      firstNonEmptyBold = b;
      firstSeen = true;
    }

    if (!isMonoFont_(f)) {
      fonts[f] = true;
      sizes[sz] = true;
    }
    if (b) boldRuns++;
    if (it) italicRuns++;
    if (!link && col !== "#000000" && !nonBlackColor) {
      nonBlackColor = col;
    }
  }

  var fontList = Object.keys(fonts);
  var sizeList = Object.keys(sizes).map(Number);

  return {
    fullText: fullText,
    fonts: fontList,
    sizes: sizeList,
    primaryFont: fontList[0] || docDefaultFont || "Arial",
    primarySize: sizeList[0] || docDefaultSize || 11,
    allBold: nonEmptyRuns > 0 && boldRuns === nonEmptyRuns,
    allItalic: nonEmptyRuns > 0 && italicRuns === nonEmptyRuns,
    firstRunBold: firstNonEmptyBold,
    uppercase:
      fullText.trim().length > 0 &&
      fullText.trim() === fullText.trim().toUpperCase() &&
      /[A-ZÀ-Ỹ]/.test(fullText),
    colorHex: nonBlackColor || "#000000",
  };
}

// ============================================================================
// PATH RESOLUTION (Allows jumping to & fixing exact Google Docs elements)
// ============================================================================

function pathKey_(path) {
  if (path.kind === "body") return "body:" + path.childIndex;
  if (path.kind === "table_cell") {
    return (
      "tbl:" +
      path.tableChildIndex +
      ":" +
      path.rowIndex +
      ":" +
      path.colIndex +
      ":" +
      path.paraIndex
    );
  }
  if (path.kind === "header") return "hdr:" + path.paraIndex;
  if (path.kind === "footer") return "ftr:" + path.paraIndex;
  return "page";
}

function resolveParagraphByPath_(doc, path) {
  var body = doc.getBody();
  if (path.kind === "body") {
    if (path.childIndex >= body.getNumChildren()) return null;
    var el = body.getChild(path.childIndex);
    var t = el.getType();
    if (
      t === DocumentApp.ElementType.PARAGRAPH ||
      t === DocumentApp.ElementType.LIST_ITEM
    ) {
      return el;
    }
    return null;
  }
  if (path.kind === "table_cell") {
    if (path.tableChildIndex >= body.getNumChildren()) return null;
    var tbl = body.getChild(path.tableChildIndex);
    if (tbl.getType() !== DocumentApp.ElementType.TABLE) return null;
    var table = tbl.asTable();
    if (path.rowIndex >= table.getNumRows()) return null;
    var row = table.getRow(path.rowIndex);
    if (path.colIndex >= row.getNumCells()) return null;
    var cell = row.getCell(path.colIndex);
    if (path.paraIndex >= cell.getNumChildren()) return null;
    var p = cell.getChild(path.paraIndex);
    var pt = p.getType();
    if (
      pt === DocumentApp.ElementType.PARAGRAPH ||
      pt === DocumentApp.ElementType.LIST_ITEM
    ) {
      return p;
    }
    return null;
  }
  if (path.kind === "header") {
    var hdr = doc.getHeader();
    if (!hdr || path.paraIndex >= hdr.getNumChildren()) return null;
    return hdr.getChild(path.paraIndex);
  }
  if (path.kind === "footer") {
    var ftr = doc.getFooter();
    if (!ftr || path.paraIndex >= ftr.getNumChildren()) return null;
    return ftr.getChild(path.paraIndex);
  }
  return null;
}

function getSelectedPathKeys_(doc) {
  var keys = {};
  var selection = doc.getSelection();
  var body = doc.getBody();

  var registerParagraphElement = function (el) {
    // Walk up to Paragraph or ListItem
    var curr = el;
    while (
      curr &&
      curr.getType() !== DocumentApp.ElementType.PARAGRAPH &&
      curr.getType() !== DocumentApp.ElementType.LIST_ITEM &&
      curr.getType() !== DocumentApp.ElementType.BODY_SECTION
    ) {
      curr = curr.getParent();
    }
    if (
      !curr ||
      (curr.getType() !== DocumentApp.ElementType.PARAGRAPH &&
        curr.getType() !== DocumentApp.ElementType.LIST_ITEM)
    ) {
      return;
    }

    var parent = curr.getParent();
    if (!parent) return;

    if (parent.getType() === DocumentApp.ElementType.BODY_SECTION) {
      var idx = body.getChildIndex(curr);
      keys["body:" + idx] = true;
    } else if (parent.getType() === DocumentApp.ElementType.TABLE_CELL) {
      var cell = parent.asTableCell();
      var row = cell.getParent().asTableRow();
      var table = row.getParent().asTable();
      var tblIdx = body.getChildIndex(table);
      var rIdx = table.getChildIndex(row);
      var cIdx = row.getChildIndex(cell);
      var pIdx = cell.getChildIndex(curr);
      keys["tbl:" + tblIdx + ":" + rIdx + ":" + cIdx + ":" + pIdx] = true;
    } else if (parent.getType() === DocumentApp.ElementType.HEADER_SECTION) {
      keys["hdr:" + parent.getChildIndex(curr)] = true;
    } else if (parent.getType() === DocumentApp.ElementType.FOOTER_SECTION) {
      keys["ftr:" + parent.getChildIndex(curr)] = true;
    }
  };

  if (selection) {
    var rangeEls = selection.getRangeElements();
    for (var i = 0; i < rangeEls.length; i++) {
      var el = rangeEls[i].getElement();
      var et = el.getType();
      if (et === DocumentApp.ElementType.TABLE) {
        var tbl = el.asTable();
        var tIdx = body.getChildIndex(tbl);
        for (var r = 0; r < tbl.getNumRows(); r++) {
          var row = tbl.getRow(r);
          for (var c = 0; c < row.getNumCells(); c++) {
            var cell = row.getCell(c);
            for (var p = 0; p < cell.getNumChildren(); p++) {
              keys["tbl:" + tIdx + ":" + r + ":" + c + ":" + p] = true;
            }
          }
        }
      } else if (et === DocumentApp.ElementType.TABLE_ROW) {
        var rowEl = el.asTableRow();
        var tblEl = rowEl.getParent().asTable();
        var tIdx2 = body.getChildIndex(tblEl);
        var rIdx2 = tblEl.getChildIndex(rowEl);
        for (var c2 = 0; c2 < rowEl.getNumCells(); c2++) {
          var cell2 = rowEl.getCell(c2);
          for (var p2 = 0; p2 < cell2.getNumChildren(); p2++) {
            keys["tbl:" + tIdx2 + ":" + rIdx2 + ":" + c2 + ":" + p2] = true;
          }
        }
      } else if (et === DocumentApp.ElementType.TABLE_CELL) {
        var cell3 = el.asTableCell();
        var row3 = cell3.getParent().asTableRow();
        var tbl3 = row3.getParent().asTable();
        var tIdx3 = body.getChildIndex(tbl3);
        var rIdx3 = tbl3.getChildIndex(row3);
        var cIdx3 = row3.getChildIndex(cell3);
        for (var p3 = 0; p3 < cell3.getNumChildren(); p3++) {
          keys["tbl:" + tIdx3 + ":" + rIdx3 + ":" + cIdx3 + ":" + p3] = true;
        }
      } else {
        registerParagraphElement(el);
      }
    }
    return { hasSelection: Object.keys(keys).length > 0, keys: keys };
  }

  // Fallback to cursor paragraph if nothing highlighted
  var cursor = doc.getCursor();
  if (cursor) {
    registerParagraphElement(cursor.getElement());
    return {
      hasSelection: Object.keys(keys).length > 0,
      fromCursor: true,
      keys: keys,
    };
  }

  return { hasSelection: false, keys: keys };
}

// ============================================================================
// MAIN DOCUMENT SCANNER (Full or Native Selection)
// ============================================================================

function scanDocument(mode) {
  var doc = DocumentApp.getActiveDocument();
  var body = doc.getBody();
  var settings = getSettings();
  var rules = getBaseComponentRules_(settings.bodyFontSizePt);
  var toggles = settings.toggles;

  // Apply custom default font & line spacing overrides to rules
  Object.keys(rules).forEach(function (k) {
    if (k !== "code_block") {
      rules[k].fontFamily = settings.defaultFont;
    }
  });
  rules.body_text.lineSpacing = settings.defaultLineSpacing;
  rules.abstract_content.lineSpacing = settings.defaultLineSpacing;

  var scanMode = mode === "selection" ? "selection" : "full";
  var selectionInfo =
    scanMode === "selection"
      ? getSelectedPathKeys_(doc)
      : { hasSelection: true, keys: null };

  if (scanMode === "selection" && !selectionInfo.hasSelection) {
    return {
      docTitle: doc.getName(),
      mode: scanMode,
      needsSelection: true,
      score: 100,
      issues: [],
      stats: { paragraphs: 0, headings: 0, images: 0, tables: 0, scopedCount: 0 },
      summary: {
        total: 0,
        errors: 0,
        warnings: 0,
        info: 0,
        priorityCounts: { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0, 7: 0 },
      },
      pageSetup: null,
    };
  }

  var bodyAttrs = body.getAttributes();
  var docDefaultFont =
    bodyAttrs[DocumentApp.Attribute.FONT_FAMILY] || "Arial";
  var docDefaultSize = bodyAttrs[DocumentApp.Attribute.FONT_SIZE] || 11;

  // Collect all paragraph-like items with metadata
  var items = [];
  var tableCount = 0;
  var imageCount = 0;
  var headingCount = 0;

  var numBodyChildren = body.getNumChildren();
  for (var i = 0; i < numBodyChildren; i++) {
    var child = body.getChild(i);
    var cType = child.getType();
    if (
      cType === DocumentApp.ElementType.PARAGRAPH ||
      cType === DocumentApp.ElementType.LIST_ITEM
    ) {
      var p =
        cType === DocumentApp.ElementType.LIST_ITEM
          ? child.asListItem()
          : child.asParagraph();
      items.push({
        el: p,
        path: { kind: "body", childIndex: i },
        isList: cType === DocumentApp.ElementType.LIST_ITEM,
        inTable: false,
        tableIndex: -1,
        rowIndex: -1,
        colIndex: -1,
        isHeaderRow: false,
        part: "body",
      });
    } else if (cType === DocumentApp.ElementType.TABLE) {
      var tbl = child.asTable();
      var thisTableIdx = tableCount++;
      for (var r = 0; r < tbl.getNumRows(); r++) {
        var row = tbl.getRow(r);
        for (var c = 0; c < row.getNumCells(); c++) {
          var cell = row.getCell(c);
          for (var pi = 0; pi < cell.getNumChildren(); pi++) {
            var cp = cell.getChild(pi);
            var cpt = cp.getType();
            if (
              cpt === DocumentApp.ElementType.PARAGRAPH ||
              cpt === DocumentApp.ElementType.LIST_ITEM
            ) {
              items.push({
                el:
                  cpt === DocumentApp.ElementType.LIST_ITEM
                    ? cp.asListItem()
                    : cp.asParagraph(),
                path: {
                  kind: "table_cell",
                  tableChildIndex: i,
                  rowIndex: r,
                  colIndex: c,
                  paraIndex: pi,
                },
                isList: cpt === DocumentApp.ElementType.LIST_ITEM,
                inTable: true,
                tableIndex: thisTableIdx,
                rowIndex: r,
                colIndex: c,
                isHeaderRow: r === 0,
                part: "body",
              });
            }
          }
        }
      }
    }
  }

  // Header & Footer paragraphs (only in full mode)
  if (scanMode === "full") {
    var hdr = doc.getHeader();
    if (hdr) {
      for (var hi = 0; hi < hdr.getNumChildren(); hi++) {
        var hp = hdr.getChild(hi);
        if (hp.getType() === DocumentApp.ElementType.PARAGRAPH) {
          items.push({
            el: hp.asParagraph(),
            path: { kind: "header", paraIndex: hi },
            isList: false,
            inTable: false,
            part: "header",
          });
        }
      }
    }
    var ftr = doc.getFooter();
    if (ftr) {
      for (var fi = 0; fi < ftr.getNumChildren(); fi++) {
        var fp = ftr.getChild(fi);
        if (fp.getType() === DocumentApp.ElementType.PARAGRAPH) {
          items.push({
            el: fp.asParagraph(),
            path: { kind: "footer", paraIndex: fi },
            isList: false,
            inTable: false,
            part: "footer",
          });
        }
      }
    }
  }

  var issues = [];
  var issueSeq = 0;
  var pushIssue = function (obj) {
    issueSeq++;
    obj.id = "gdoc-issue-" + issueSeq;
    issues.push(obj);
  };

  // Page Setup Check
  var pageW = ptToCm_(body.getPageWidth());
  var pageH = ptToCm_(body.getPageHeight());
  var marL = ptToCm_(body.getMarginLeft());
  var marR = ptToCm_(body.getMarginRight());
  var marT = ptToCm_(body.getMarginTop());
  var marB = ptToCm_(body.getMarginBottom());

  var pageSetup = {
    widthCm: pageW,
    heightCm: pageH,
    marginLeftCm: marL,
    marginRightCm: marR,
    marginTopCm: marT,
    marginBottomCm: marB,
  };

  if (toggles.pageSetup && scanMode === "full") {
    var sizeWrong =
      Math.abs(pageW - settings.paperWidthCm) > 0.25 ||
      Math.abs(pageH - settings.paperHeightCm) > 0.25;
    var marginWrong =
      Math.abs(marL - settings.marginLeftCm) > 0.15 ||
      Math.abs(marR - settings.marginRightCm) > 0.15 ||
      Math.abs(marT - settings.marginTopCm) > 0.15 ||
      Math.abs(marB - settings.marginBottomCm) > 0.15;

    if (sizeWrong) {
      pushIssue({
        ruleId: "wrong_page_size",
        category: "layout",
        severity: "error",
        title: "Khổ giấy chưa đúng chuẩn A4 (21 × 29.7 cm)",
        description:
          "Trang hiện tại là " + pageW + " × " + pageH + " cm.",
        locationLabel: "Bố cục trang (Page Setup)",
        path: { kind: "page" },
        snippet: "Khổ giấy " + pageW + " × " + pageH + " cm",
        currentValue: pageW + " × " + pageH + " cm",
        expectedValue:
          settings.paperWidthCm + " × " + settings.paperHeightCm + " cm",
        autoFixable: true,
        fixAction: { type: "fix_page_setup", path: { kind: "page" } },
      });
    }
    if (marginWrong) {
      pushIssue({
        ruleId: "wrong_page_margins",
        category: "layout",
        severity: "error",
        title: "Lề trang (Margins) chưa đúng quy chuẩn",
        description:
          "Lề hiện tại (Trái/Phải/Trên/Dưới): " +
          marL +
          "/" +
          marR +
          "/" +
          marT +
          "/" +
          marB +
          " cm.",
        locationLabel: "Bố cục trang (Page Setup)",
        path: { kind: "page" },
        snippet:
          "L:" + marL + " R:" + marR + " T:" + marT + " B:" + marB + " cm",
        currentValue: marL + "/" + marR + "/" + marT + "/" + marB + " cm",
        expectedValue:
          settings.marginLeftCm +
          "/" +
          settings.marginRightCm +
          "/" +
          settings.marginTopCm +
          "/" +
          settings.marginBottomCm +
          " cm",
        autoFixable: true,
        fixAction: { type: "fix_page_setup", path: { kind: "page" } },
      });
    }
  }

  // Context trackers across document
  var currentSection = "front";
  var currentChapter = null;
  var lastVisualKind = null;
  var figCounter = {};
  var tblCounter = {};
  var lastHeadingLevel = 0;
  var scopedCount = 0;
  var nonEmptyParagraphs = 0;

  for (var idx = 0; idx < items.length; idx++) {
    var item = items[idx];
    var p = item.el;
    var key = pathKey_(item.path);
    var inScope =
      scanMode === "full" || Boolean(selectionInfo.keys && selectionInfo.keys[key]);

    var hasImg = paragraphHasImage_(p);
    if (hasImg) imageCount++;

    var headingEnum = p.getHeading();
    var headingLevel = headingEnumToLevel_(headingEnum);
    if (headingLevel !== null) headingCount++;

    var runInfo = inspectParagraphRuns_(p, docDefaultFont, docDefaultSize);
    var rawText = runInfo.fullText;
    var trimmed = rawText.trim();

    if (!trimmed && !hasImg) continue;
    nonEmptyParagraphs++;
    if (inScope) scopedCount++;

    // Classify component type
    var inferredLevel =
      item.part === "body" && !item.inTable
        ? inferHeadingLevelFromText_(trimmed)
        : null;
    var compType = "body_text";

    if (item.part === "header") {
      compType = "header";
    } else if (item.part === "footer") {
      compType = "footer";
    } else if (item.inTable) {
      compType = item.isHeaderRow ? "table_header" : "table_content";
      lastVisualKind = "table";
    } else if (hasImg && !trimmed) {
      compType = "image_block";
      lastVisualKind = "figure";
    } else if (headingEnum === DocumentApp.ParagraphHeading.TITLE) {
      compType = "report_title";
    } else if (headingEnum === DocumentApp.ParagraphHeading.SUBTITLE) {
      compType = "subtitle";
    } else if (
      /^(?:chapter|chương|phần)\s+([0-9]+|[IVXLCDM]+)\b/i.test(trimmed) &&
      trimmed.length <= 140
    ) {
      var cm = trimmed.match(
        /^(?:chapter|chương|phần)\s+([0-9]+|[IVXLCDM]+)\b/i
      );
      currentSection = "body";
      currentChapter = cm[1];
      compType = "chapter_title";
    } else if (
      /^(?:appendix|phụ\s*lục)\s+([A-Z0-9])\b/i.test(trimmed) &&
      trimmed.length <= 140
    ) {
      var am = trimmed.match(/^(?:appendix|phụ\s*lục)\s+([A-Z0-9])\b/i);
      currentSection = "appendix";
      currentChapter = am[1].toUpperCase();
      compType = "appendix_title";
    } else if (
      /^(?:table of contents|mục lục|list of figures|danh mục hình(?:\s*ảnh)?|list of tables|danh mục bảng(?:\s*biểu)?|list of abbreviations|danh mục (?:các )?(?:từ|chữ) viết tắt)$/i.test(
        trimmed
      )
    ) {
      compType = "toc_title";
    } else if (/^(?:abstract|tóm tắt(?: đồ án| báo cáo)?)$/i.test(trimmed)) {
      currentSection = "abstract";
      compType = "abstract_title";
    } else if (/^(?:references|tài liệu tham khảo)$/i.test(trimmed)) {
      currentSection = "references";
      compType = "chapter_title";
    } else if (/^(?:keywords|từ\s*khóa)\s*[:：]/i.test(trimmed)) {
      compType = "keywords_content";
    } else if (
      /^(?:figure|fig\.?|hình)\s+[A-Z0-9]+(?:[.\-]\d+)*\s*[.:–—-]?\s*/i.test(
        trimmed
      ) &&
      trimmed.length <= 250
    ) {
      compType = "figure_caption";
      lastVisualKind = "figure";
    } else if (
      /^(?:table|bảng)\s+[A-Z0-9]+(?:[.\-]\d+)*\s*[.:–—-]?\s*/i.test(
        trimmed
      ) &&
      trimmed.length <= 250
    ) {
      compType = "table_caption";
      lastVisualKind = "table";
    } else if (/^(?:source|nguồn)\s*[:：]/i.test(trimmed)) {
      compType =
        lastVisualKind === "table" ? "table_source" : "figure_source";
    } else if (/^(?:note|ghi\s*chú|chú\s*thích)\s*[:：]/i.test(trimmed)) {
      compType =
        lastVisualKind === "table"
          ? "table_note"
          : lastVisualKind === "figure"
          ? "figure_note"
          : "note_content";
    } else if (
      currentSection === "references" ||
      (/^\[\d+\]\s+/.test(trimmed) && trimmed.length > 15)
    ) {
      compType = "references";
    } else if (headingLevel !== null) {
      var nl = trimmed.match(/^([1-9]\d?)\./);
      if (headingLevel === 1 && nl && currentSection !== "appendix") {
        currentSection = "body";
        if (!currentChapter) currentChapter = nl[1];
      }
      compType = "heading_" + headingLevel;
      lastVisualKind = null;
    } else if (inferredLevel !== null) {
      var nl2 = trimmed.match(/^([1-9]\d?)\./);
      if (inferredLevel === 1 && nl2 && currentSection !== "appendix") {
        currentSection = "body";
        if (!currentChapter) currentChapter = nl2[1];
      }
      compType = "heading_" + inferredLevel;
      lastVisualKind = null;
    } else if (isMonoFont_(runInfo.primaryFont)) {
      compType = "code_block";
    } else if (item.isList) {
      var gt = p.getGlyphType();
      compType =
        gt === DocumentApp.GlyphType.NUMBER ||
        gt === DocumentApp.GlyphType.LATIN_LOWER ||
        gt === DocumentApp.GlyphType.ROMAN_LOWER
          ? "numbered_list"
          : "bullet_list";
    } else if (currentSection === "abstract") {
      compType = "abstract_content";
    } else {
      compType = "body_text";
      if (!hasImg) lastVisualKind = null;
    }

    var rule = rules[compType] || rules.body_text;
    var locLabel = item.inTable
      ? "Bảng #" +
        (item.tableIndex + 1) +
        " (H" +
        (item.rowIndex + 1) +
        ", C" +
        (item.colIndex + 1) +
        ")"
      : item.part === "header"
      ? "Header"
      : item.part === "footer"
      ? "Footer"
      : "Đoạn #" + (item.path.childIndex + 1) + " • " + rule.label;

    // ------------------------------------------------------------------------
    // PRIORITY #3: Image pasted inside a Heading
    // ------------------------------------------------------------------------
    if (hasImg && headingLevel !== null) {
      if (toggles.imageInHeading && inScope) {
        pushIssue({
          ruleId: "image_in_heading",
          category: "priority",
          severity: "error",
          priorityBadge: 3,
          title: "Ảnh bị dính style Heading " + headingLevel,
          description:
            "Ảnh nằm trong đoạn mang style Heading sẽ bị nhảy sai vào Mục lục tự động.",
          locationLabel: locLabel,
          path: item.path,
          snippet: trimmed
            ? "[Ảnh] " + makeSnippet_(trimmed, 50)
            : "[Hình ảnh đang mang style Heading " + headingLevel + "]",
          currentValue: "Heading " + headingLevel,
          expectedValue: "Normal (Căn giữa)",
          autoFixable: true,
          fixAction: { type: "fix_image_in_heading", path: item.path },
        });
      }
      if (!trimmed) continue;
    }

    if (!trimmed) continue;

    // ------------------------------------------------------------------------
    // PRIORITY #2: AI em-dash "—" / en-dash "–"
    // ------------------------------------------------------------------------
    if (toggles.aiEmDash && /[—–]/.test(rawText) && inScope) {
      var dashCount = (rawText.match(/[—–]/g) || []).length;
      pushIssue({
        ruleId: "ai_em_dash",
        category: "priority",
        severity: "error",
        priorityBadge: 2,
        title: 'Phát hiện ' + dashCount + ' dấu gạch dài "—" / "–" (AI gen)',
        description:
          'Thay thế ký tự gạch ngang dài "—" / "–" bằng dấu trừ chuẩn "-".',
        locationLabel: locLabel,
        path: item.path,
        snippet: makeSnippet_(rawText),
        currentValue: dashCount + ' ký tự "—" / "–"',
        expectedValue: 'Dấu trừ "-"',
        autoFixable: true,
        fixAction: { type: "replace_em_dash", path: item.path },
      });
    }

    // ------------------------------------------------------------------------
    // PRIORITY #1: Missing Heading Style
    // ------------------------------------------------------------------------
    if (toggles.missingHeadingStyle && item.part === "body" && !item.inTable) {
      if (inferredLevel !== null && headingLevel === null && inScope) {
        pushIssue({
          ruleId: "missing_heading_style",
          category: "priority",
          severity: "error",
          priorityBadge: 1,
          title: "Thiếu style Heading " + inferredLevel + " (đang là Normal)",
          description:
            "Đoạn có đánh số mục cấp " +
            inferredLevel +
            " nhưng chưa gắn Heading " +
            inferredLevel +
            ".",
          locationLabel: locLabel,
          path: item.path,
          snippet: makeSnippet_(trimmed),
          currentValue: "Normal text",
          expectedValue: "Heading " + inferredLevel,
          autoFixable: true,
          fixAction: {
            type: "set_heading_style",
            path: item.path,
            payload: {
              headingLevel: inferredLevel,
              componentType: "heading_" + inferredLevel,
            },
          },
        });
      } else if (
        compType === "chapter_title" &&
        headingLevel === null &&
        inScope
      ) {
        pushIssue({
          ruleId: "missing_heading_style",
          category: "priority",
          severity: "error",
          priorityBadge: 1,
          title: "Tiêu đề Chương thiếu style Heading 1",
          description:
            "Tiêu đề Chương đang ở Normal text, cần gán Heading 1 để hiện trong Outline & Mục lục.",
          locationLabel: locLabel,
          path: item.path,
          snippet: makeSnippet_(trimmed),
          currentValue: "Normal text",
          expectedValue: "Heading 1 (Chapter Title)",
          autoFixable: true,
          fixAction: {
            type: "set_heading_style",
            path: item.path,
            payload: { headingLevel: 1, componentType: "chapter_title" },
          },
        });
      }
    }

    // ------------------------------------------------------------------------
    // PRIORITY #5: Wrong Heading Level
    // ------------------------------------------------------------------------
    if (toggles.wrongHeadingLevel && item.part === "body" && !item.inTable) {
      if (
        headingLevel !== null &&
        inferredLevel !== null &&
        headingLevel !== inferredLevel
      ) {
        if (inScope) {
          pushIssue({
            ruleId: "wrong_heading_level",
            category: "priority",
            severity: "error",
            priorityBadge: 5,
            title:
              "Sai cấp Heading: đang là Heading " +
              headingLevel +
              " → phải là Heading " +
              inferredLevel,
            description:
              'Mục "' +
              makeSnippet_(trimmed, 45) +
              '" thuộc cấp ' +
              inferredLevel +
              " nhưng đang để Heading " +
              headingLevel +
              ".",
            locationLabel: locLabel,
            path: item.path,
            snippet: makeSnippet_(trimmed),
            currentValue: "Heading " + headingLevel,
            expectedValue: "Heading " + inferredLevel,
            autoFixable: true,
            fixAction: {
              type: "set_heading_style",
              path: item.path,
              payload: {
                headingLevel: inferredLevel,
                componentType: "heading_" + inferredLevel,
              },
            },
          });
        }
      } else if (
        headingLevel !== null &&
        inferredLevel === null &&
        compType !== "chapter_title" &&
        lastHeadingLevel > 0 &&
        headingLevel > lastHeadingLevel + 1
      ) {
        if (inScope) {
          var expLvl = lastHeadingLevel + 1;
          pushIssue({
            ruleId: "wrong_heading_level",
            category: "priority",
            severity: "warning",
            priorityBadge: 5,
            title:
              "Nhảy cóc Heading (H" + lastHeadingLevel + " → H" + headingLevel + ")",
            description:
              "Nên sử dụng Heading " + expLvl + " thay vì nhảy cấp.",
            locationLabel: locLabel,
            path: item.path,
            snippet: makeSnippet_(trimmed),
            currentValue: "Heading " + headingLevel,
            expectedValue: "Heading " + expLvl,
            autoFixable: true,
            fixAction: {
              type: "set_heading_style",
              path: item.path,
              payload: {
                headingLevel: expLvl,
                componentType: "heading_" + expLvl,
              },
            },
          });
        }
      }

      if (compType === "chapter_title") {
        lastHeadingLevel = 0;
      } else if (inferredLevel !== null) {
        lastHeadingLevel = inferredLevel;
      } else if (headingLevel !== null) {
        lastHeadingLevel = headingLevel;
      }
    }

    // ------------------------------------------------------------------------
    // PRIORITY #4: Figure & Table Numbering (counted globally across doc!)
    // ------------------------------------------------------------------------
    if (
      (compType === "figure_caption" || compType === "table_caption") &&
      item.part === "body"
    ) {
      var cap = parseCaption_(trimmed);
      if (cap) {
        var cKey = currentChapter || "1";
        var map = cap.kind === "figure" ? figCounter : tblCounter;
        var nextNum = (map[cKey] || 0) + 1;
        map[cKey] = nextNum;

        var expectedNum = cKey + "." + nextNum;
        var expectedPrefix = cap.labelWord + " " + expectedNum + ".";
        var currentPrefix = cap.labelWord + " " + cap.rawNumber + cap.separator;
        var numWrong = cap.rawNumber !== expectedNum || cap.separator !== ".";
        var styleWrong =
          (cap.captionBody.length > 0 && runInfo.allBold) ||
          !runInfo.firstRunBold;

        if (toggles.figureTableNumbering && inScope) {
          if (numWrong) {
            pushIssue({
              ruleId: "figure_table_numbering",
              category: "priority",
              severity: "error",
              priorityBadge: 4,
              title:
                "Sai số " +
                cap.labelWord +
                ': "' +
                currentPrefix +
                '" → "' +
                expectedPrefix +
                '"',
              description:
                "Trong Chương " +
                cKey +
                ", thứ tự đúng phải là " +
                expectedPrefix +
                " (in đậm số, in thường mô tả).",
              locationLabel: locLabel,
              path: item.path,
              snippet: makeSnippet_(trimmed),
              currentValue: currentPrefix,
              expectedValue: expectedPrefix,
              autoFixable: true,
              fixAction: {
                type: "fix_caption",
                path: item.path,
                payload: {
                  kind: cap.kind,
                  newPrefix: expectedPrefix,
                  captionBody: cap.captionBody,
                },
              },
            });
          } else if (styleWrong) {
            pushIssue({
              ruleId: "figure_table_caption_style",
              category: "numbering",
              severity: "warning",
              priorityBadge: 4,
              title: "Sai kiểu chữ " + cap.labelWord + " Number / Caption",
              description:
                "Phần số (" +
                expectedPrefix +
                ") phải Bold, phần mô tả phía sau phải Regular.",
              locationLabel: locLabel,
              path: item.path,
              snippet: makeSnippet_(trimmed),
              currentValue: runInfo.allBold
                ? "Cả dòng đang Bold"
                : "Phần số chưa Bold",
              expectedValue: expectedPrefix + " (Bold) + Mô tả (Regular)",
              autoFixable: true,
              fixAction: {
                type: "fix_caption",
                path: item.path,
                payload: {
                  kind: cap.kind,
                  newPrefix: expectedPrefix,
                  captionBody: cap.captionBody,
                },
              },
            });
          }
        }
      }
    }

    if (!inScope) continue;

    // Effective target rule (if heading level mismatch, check size/font against true target heading)
    var effRule =
      inferredLevel !== null && item.part === "body" && !item.inTable
        ? rules["heading_" + inferredLevel] || rule
        : rule;

    // ------------------------------------------------------------------------
    // PRIORITY #6: Font Family
    // ------------------------------------------------------------------------
    if (toggles.wrongFontFamily) {
      var badFonts = runInfo.fonts.filter(function (f) {
        return f.toLowerCase() !== effRule.fontFamily.toLowerCase();
      });
      if (badFonts.length > 0) {
        pushIssue({
          ruleId: "wrong_font_family",
          category: "priority",
          severity: "error",
          priorityBadge: 6,
          title: "Sai font chữ: " + badFonts.join(", "),
          description:
            effRule.label + " yêu cầu font " + effRule.fontFamily + ".",
          locationLabel: locLabel,
          path: item.path,
          snippet: makeSnippet_(trimmed),
          currentValue: badFonts.join(", "),
          expectedValue: effRule.fontFamily,
          autoFixable: true,
          fixAction: {
            type: "set_font_family",
            path: item.path,
            payload: { fontFamily: effRule.fontFamily },
          },
        });
      }
    }

    // ------------------------------------------------------------------------
    // PRIORITY #7: Font Size
    // ------------------------------------------------------------------------
    if (toggles.wrongFontSize) {
      var badSizes = runInfo.sizes.filter(function (sz) {
        return Math.abs(sz - effRule.fontSizePt) > 0.25;
      });
      if (badSizes.length > 0) {
        pushIssue({
          ruleId: "wrong_font_size",
          category: "priority",
          severity: "error",
          priorityBadge: 7,
          title:
            "Sai cỡ chữ: " +
            badSizes
              .map(function (s) {
                return s + "pt";
              })
              .join(", ") +
            " ≠ " +
            effRule.fontSizePt +
            "pt",
          description:
            effRule.label + " yêu cầu cỡ chữ " + effRule.fontSizePt + " pt.",
          locationLabel: locLabel,
          path: item.path,
          snippet: makeSnippet_(trimmed),
          currentValue: badSizes
            .map(function (s) {
              return s + " pt";
            })
            .join(", "),
          expectedValue: effRule.fontSizePt + " pt",
          autoFixable: true,
          fixAction: {
            type: "set_font_size",
            path: item.path,
            payload: { fontSizePt: effRule.fontSizePt },
          },
        });
      }
    }

    // ------------------------------------------------------------------------
    // TYPOGRAPHY: Style (Bold / Italic / Uppercase)
    // ------------------------------------------------------------------------
    if (
      toggles.wrongFontStyle &&
      compType !== "figure_caption" &&
      compType !== "table_caption" &&
      compType !== "keywords_content"
    ) {
      var isProse =
        compType === "body_text" ||
        compType === "bullet_list" ||
        compType === "numbered_list" ||
        compType === "abstract_content";
      var boldBad = isProse
        ? runInfo.allBold && !effRule.bold
        : runInfo.allBold !== Boolean(effRule.bold);
      var italicBad = isProse
        ? runInfo.allItalic && !effRule.italic
        : runInfo.allItalic !== Boolean(effRule.italic);
      var upperBad = Boolean(effRule.uppercase) && !runInfo.uppercase;

      if (boldBad || italicBad || upperBad) {
        var expStyle = [];
        if (effRule.bold) expStyle.push("Bold");
        if (effRule.italic) expStyle.push("Italic");
        if (effRule.uppercase) expStyle.push("Uppercase");
        var curStyle = [];
        if (runInfo.allBold) curStyle.push("Bold");
        if (runInfo.allItalic) curStyle.push("Italic");
        if (runInfo.uppercase) curStyle.push("Uppercase");

        pushIssue({
          ruleId: "wrong_font_style",
          category: "typography",
          severity: "warning",
          title:
            "Sai kiểu chữ (" + (curStyle.join(", ") || "Regular") + ")",
          description:
            effRule.label +
            " yêu cầu: " +
            (expStyle.join(", ") || "Regular") +
            ".",
          locationLabel: locLabel,
          path: item.path,
          snippet: makeSnippet_(trimmed),
          currentValue: curStyle.join(", ") || "Regular",
          expectedValue: expStyle.join(", ") || "Regular",
          autoFixable: true,
          fixAction: {
            type: "set_font_style",
            path: item.path,
            payload: {
              bold: Boolean(effRule.bold),
              italic: Boolean(effRule.italic),
              uppercase: Boolean(effRule.uppercase),
            },
          },
        });
      }
    }

    // ------------------------------------------------------------------------
    // TYPOGRAPHY: Alignment
    // ------------------------------------------------------------------------
    if (toggles.wrongAlignment && effRule.alignment) {
      var actualAlign = alignmentEnumToStr_(p.getAlignment());
      if (actualAlign !== effRule.alignment) {
        pushIssue({
          ruleId: "wrong_alignment",
          category: "typography",
          severity: "warning",
          title:
            "Sai căn lề: " +
            ALIGN_LABELS_[actualAlign] +
            " → " +
            ALIGN_LABELS_[effRule.alignment],
          description:
            effRule.label +
            " cần căn lề " +
            ALIGN_LABELS_[effRule.alignment] +
            ".",
          locationLabel: locLabel,
          path: item.path,
          snippet: makeSnippet_(trimmed),
          currentValue: ALIGN_LABELS_[actualAlign],
          expectedValue: ALIGN_LABELS_[effRule.alignment],
          autoFixable: true,
          fixAction: {
            type: "set_alignment",
            path: item.path,
            payload: { alignment: effRule.alignment },
          },
        });
      }
    }

    // ------------------------------------------------------------------------
    // TYPOGRAPHY: Font Color
    // ------------------------------------------------------------------------
    if (
      toggles.wrongFontColor &&
      compType !== "code_block" &&
      runInfo.colorHex !== "#000000"
    ) {
      pushIssue({
        ruleId: "wrong_font_color",
        category: "typography",
        severity: "warning",
        title: "Màu chữ khác màu đen (" + runInfo.colorHex + ")",
        description: "Quy chuẩn màu chữ báo cáo là Đen (#000000).",
        locationLabel: locLabel,
        path: item.path,
        snippet: makeSnippet_(trimmed),
        currentValue: runInfo.colorHex,
        expectedValue: "#000000",
        autoFixable: true,
        fixAction: {
          type: "set_font_color",
          path: item.path,
          payload: { colorHex: "#000000" },
        },
      });
    }

    // ------------------------------------------------------------------------
    // SPACING: Line Spacing
    // ------------------------------------------------------------------------
    if (toggles.wrongLineSpacing && effRule.lineSpacing !== undefined) {
      var ls = p.getLineSpacing();
      var actualLs = ls !== null ? Math.round(ls * 100) / 100 : 1.15;
      if (Math.abs(actualLs - effRule.lineSpacing) > 0.07) {
        pushIssue({
          ruleId: "wrong_line_spacing",
          category: "spacing",
          severity: "warning",
          title: "Sai giãn dòng: " + actualLs + " → " + effRule.lineSpacing,
          description:
            effRule.label +
            " yêu cầu Line Spacing là " +
            effRule.lineSpacing +
            ".",
          locationLabel: locLabel,
          path: item.path,
          snippet: makeSnippet_(trimmed),
          currentValue: String(actualLs),
          expectedValue: String(effRule.lineSpacing),
          autoFixable: true,
          fixAction: {
            type: "set_line_spacing",
            path: item.path,
            payload: { lineSpacing: effRule.lineSpacing },
          },
        });
      }
    }

    // ------------------------------------------------------------------------
    // SPACING: Before / After
    // ------------------------------------------------------------------------
    if (
      toggles.wrongParagraphSpacing &&
      (effRule.spaceBeforePt !== undefined || effRule.spaceAfterPt !== undefined)
    ) {
      var actualBefore = p.getSpacingBefore() || 0;
      var actualAfter = p.getSpacingAfter() || 0;
      var expBefore = effRule.spaceBeforePt || 0;
      var expAfter = effRule.spaceAfterPt || 0;

      if (
        Math.abs(actualBefore - expBefore) > 0.7 ||
        Math.abs(actualAfter - expAfter) > 0.7
      ) {
        pushIssue({
          ruleId: "wrong_paragraph_spacing",
          category: "spacing",
          severity: "warning",
          title:
            "Sai khoảng cách đoạn (Before " +
            Math.round(actualBefore) +
            " / After " +
            Math.round(actualAfter) +
            " pt)",
          description:
            effRule.label +
            " yêu cầu Before " +
            expBefore +
            "pt, After " +
            expAfter +
            "pt.",
          locationLabel: locLabel,
          path: item.path,
          snippet: makeSnippet_(trimmed),
          currentValue:
            "Before " +
            Math.round(actualBefore) +
            "pt / After " +
            Math.round(actualAfter) +
            "pt",
          expectedValue: "Before " + expBefore + "pt / After " + expAfter + "pt",
          autoFixable: true,
          fixAction: {
            type: "set_paragraph_spacing",
            path: item.path,
            payload: { spaceBeforePt: expBefore, spaceAfterPt: expAfter },
          },
        });
      }
    }

    // ------------------------------------------------------------------------
    // SPACING: Indents
    // ------------------------------------------------------------------------
    if (toggles.wrongIndent && item.part === "body" && !item.inTable) {
      var curFirstCm = ptToCm_(p.getIndentFirstLine() || 0);
      var curLeftCm = ptToCm_(p.getIndentStart() || 0);
      if (compType === "body_text" && effRule.firstLineIndentCm !== undefined) {
        if (Math.abs(curFirstCm - effRule.firstLineIndentCm) > 0.18) {
          pushIssue({
            ruleId: "wrong_indent",
            category: "spacing",
            severity: "info",
            title:
              "Thụt đầu dòng đoạn văn: " +
              curFirstCm +
              " → " +
              effRule.firstLineIndentCm +
              " cm",
            description:
              "Body Text chuẩn nên thụt đầu dòng " +
              effRule.firstLineIndentCm +
              " cm.",
            locationLabel: locLabel,
            path: item.path,
            snippet: makeSnippet_(trimmed),
            currentValue: curFirstCm + " cm",
            expectedValue: "First Line " + effRule.firstLineIndentCm + " cm",
            autoFixable: true,
            fixAction: {
              type: "set_indent",
              path: item.path,
              payload: {
                firstLineIndentCm: effRule.firstLineIndentCm,
                leftIndentCm: 0,
              },
            },
          });
        }
      } else if (
        compType.indexOf("heading_") === 0 &&
        (curFirstCm > 0.15 || curLeftCm > 0.15)
      ) {
        pushIssue({
          ruleId: "wrong_indent",
          category: "spacing",
          severity: "warning",
          title: "Heading bị thụt lề (quy chuẩn 0 cm)",
          description: "Tiêu đề không nên thụt lề trái hoặc thụt đầu dòng.",
          locationLabel: locLabel,
          path: item.path,
          snippet: makeSnippet_(trimmed),
          currentValue: "Left " + curLeftCm + " cm / First " + curFirstCm + " cm",
          expectedValue: "0 cm",
          autoFixable: true,
          fixAction: {
            type: "set_indent",
            path: item.path,
            payload: { firstLineIndentCm: 0, leftIndentCm: 0 },
          },
        });
      } else if (compType === "references") {
        // Hanging indent in Google Docs = indentStart = 1.27cm, indentFirstLine = 0cm
        if (Math.abs(curLeftCm - 1.27) > 0.2 || curFirstCm > 0.15) {
          pushIssue({
            ruleId: "wrong_indent",
            category: "spacing",
            severity: "warning",
            title: "References thiếu Hanging Indent 1.27 cm",
            description: "Tài liệu tham khảo chuẩn IEEE cần thụt treo 1.27 cm.",
            locationLabel: locLabel,
            path: item.path,
            snippet: makeSnippet_(trimmed),
            currentValue: "Start " + curLeftCm + " cm",
            expectedValue: "Hanging 1.27 cm",
            autoFixable: true,
            fixAction: {
              type: "set_indent",
              path: item.path,
              payload: { firstLineIndentCm: 0, leftIndentCm: 1.27 },
            },
          });
        }
      }
    }

    // ------------------------------------------------------------------------
    // CLEANLINESS: Manual Space Alignment
    // ------------------------------------------------------------------------
    if (
      toggles.manualSpaceAlignment &&
      compType !== "code_block" &&
      / {3,}/.test(rawText)
    ) {
      pushIssue({
        ruleId: "manual_space_alignment",
        category: "word_setup",
        severity: "warning",
        title: "Căn chỉnh thủ công bằng nhiều dấu cách liên tiếp",
        description:
          "Phát hiện từ 3 dấu cách trở lên liên tiếp trong đoạn văn.",
        locationLabel: locLabel,
        path: item.path,
        snippet: makeSnippet_(rawText),
        currentValue: "Nhiều dấu cách liên tiếp",
        expectedValue: "Khoảng trắng đơn",
        autoFixable: true,
        fixAction: { type: "fix_manual_spaces", path: item.path },
      });
    }
  }

  // Summary & Score
  var errors = 0;
  var warnings = 0;
  var info = 0;
  var priorityCounts = { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0, 7: 0 };

  for (var j = 0; j < issues.length; j++) {
    var iss = issues[j];
    if (iss.severity === "error") errors++;
    else if (iss.severity === "warning") warnings++;
    else info++;
    if (iss.priorityBadge && priorityCounts[iss.priorityBadge] !== undefined) {
      priorityCounts[iss.priorityBadge]++;
    }
  }

  var denom = Math.max(15, Math.max(1, scopedCount) * 2.2);
  var penalty = errors * 3 + warnings * 1.2 + info * 0.4;
  var score =
    issues.length === 0
      ? 100
      : Math.max(0, Math.min(99, Math.round(100 - (penalty / denom) * 100)));

  return {
    docTitle: doc.getName(),
    mode: scanMode,
    fromCursor: Boolean(selectionInfo.fromCursor),
    needsSelection: false,
    score: score,
    issues: issues,
    stats: {
      paragraphs: nonEmptyParagraphs,
      headings: headingCount,
      images: imageCount,
      tables: tableCount,
      scopedCount: scopedCount,
    },
    summary: {
      total: issues.length,
      errors: errors,
      warnings: warnings,
      info: info,
      priorityCounts: priorityCounts,
    },
    pageSetup: pageSetup,
  };
}

// ============================================================================
// NAVIGATION: JUMP TO & HIGHLIGHT EXACT ERROR IN GOOGLE DOCS
// ============================================================================

function jumpToIssue(path) {
  var doc = DocumentApp.getActiveDocument();
  if (!path || path.kind === "page") return false;
  var el = resolveParagraphByPath_(doc, path);
  if (!el) return false;
  var rangeBuilder = doc.newRange();
  rangeBuilder.addElement(el);
  doc.setSelection(rangeBuilder.build());
  return true;
}

// ============================================================================
// AUTO-FIX ENGINE (Single Fix, Group Fix, or Fix All)
// ============================================================================

var FIX_ORDER_ = {
  fix_page_setup: 1,
  fix_image_in_heading: 2,
  set_heading_style: 3,
  replace_em_dash: 4,
  fix_manual_spaces: 5,
  fix_caption: 6,
  set_font_family: 7,
  set_font_size: 8,
  set_font_style: 9,
  set_font_color: 10,
  set_alignment: 11,
  set_line_spacing: 12,
  set_paragraph_spacing: 13,
  set_indent: 14,
};

function applyRuleToParagraph_(p, rule) {
  var textObj = p.editAsText();
  var str = textObj.getText();
  if (rule.uppercase && str) {
    textObj.setText(str.toUpperCase());
    str = textObj.getText();
  }
  if (str.length > 0) {
    textObj.setFontFamily(rule.fontFamily);
    textObj.setFontSize(rule.fontSizePt);
    textObj.setBold(Boolean(rule.bold));
    textObj.setItalic(Boolean(rule.italic));
    textObj.setForegroundColor("#000000");
  }
  if (rule.alignment) {
    p.setAlignment(strToAlignmentEnum_(rule.alignment));
  }
  if (rule.lineSpacing !== undefined) {
    p.setLineSpacing(rule.lineSpacing);
  }
  if (rule.spaceBeforePt !== undefined) {
    p.setSpacingBefore(rule.spaceBeforePt);
  }
  if (rule.spaceAfterPt !== undefined) {
    p.setSpacingAfter(rule.spaceAfterPt);
  }
  if (rule.leftIndentCm !== undefined) {
    p.setIndentStart(cmToPt_(rule.leftIndentCm));
  }
  if (rule.firstLineIndentCm !== undefined) {
    p.setIndentFirstLine(cmToPt_(rule.firstLineIndentCm));
  }
}

function applyFixesAndRescan(actions, mode) {
  var doc = DocumentApp.getActiveDocument();
  var body = doc.getBody();
  var settings = getSettings();
  var rules = getBaseComponentRules_(settings.bodyFontSizePt);
  Object.keys(rules).forEach(function (k) {
    if (k !== "code_block") rules[k].fontFamily = settings.defaultFont;
  });
  rules.body_text.lineSpacing = settings.defaultLineSpacing;

  var sorted = (actions || []).slice().sort(function (a, b) {
    return (FIX_ORDER_[a.type] || 50) - (FIX_ORDER_[b.type] || 50);
  });

  var fixedPageAlready = false;
  var appliedCount = 0;

  for (var i = 0; i < sorted.length; i++) {
    var act = sorted[i];
    if (!act) continue;

    if (act.type === "fix_page_setup") {
      if (fixedPageAlready) continue;
      fixedPageAlready = true;
      body.setPageWidth(cmToPt_(settings.paperWidthCm));
      body.setPageHeight(cmToPt_(settings.paperHeightCm));
      body.setMarginLeft(cmToPt_(settings.marginLeftCm));
      body.setMarginRight(cmToPt_(settings.marginRightCm));
      body.setMarginTop(cmToPt_(settings.marginTopCm));
      body.setMarginBottom(cmToPt_(settings.marginBottomCm));
      appliedCount++;
      continue;
    }

    var p = resolveParagraphByPath_(doc, act.path);
    if (!p) continue;
    var payload = act.payload || {};
    var textObj = p.editAsText();

    switch (act.type) {
      case "fix_image_in_heading":
        p.setHeading(DocumentApp.ParagraphHeading.NORMAL);
        p.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
        p.setLineSpacing(1.0);
        p.setSpacingBefore(6);
        p.setSpacingAfter(6);
        p.setIndentFirstLine(0);
        p.setIndentStart(0);
        appliedCount++;
        break;

      case "set_heading_style":
        p.setHeading(levelToHeadingEnum_(payload.headingLevel || 1));
        var targetRule = rules[payload.componentType] || rules.heading_1;
        applyRuleToParagraph_(p, targetRule);
        appliedCount++;
        break;

      case "replace_em_dash":
        textObj.replaceText("(\\d)\\s*[—–]\\s*(\\d)", "$1-$2");
        textObj.replaceText("\\s*[—–]\\s*", " - ");
        appliedCount++;
        break;

      case "fix_manual_spaces":
        textObj.replaceText(" {3,}", " ");
        appliedCount++;
        break;

      case "fix_caption": {
        var prefix = String(payload.newPrefix || "");
        var capBody = String(payload.captionBody || "");
        var fullCap = capBody ? prefix + " " + capBody : prefix;
        var capRule =
          payload.kind === "table"
            ? rules.table_caption
            : rules.figure_caption;

        textObj.setText(fullCap);
        if (fullCap.length > 0) {
          textObj.setFontFamily(capRule.fontFamily);
          textObj.setFontSize(capRule.fontSizePt);
          textObj.setItalic(false);
          textObj.setForegroundColor("#000000");
          textObj.setBold(0, fullCap.length - 1, false);
          if (prefix.length > 0) {
            textObj.setBold(0, Math.min(prefix.length - 1, fullCap.length - 1), true);
          }
        }
        p.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
        p.setLineSpacing(1.0);
        p.setSpacingBefore(6);
        p.setSpacingAfter(6);
        p.setIndentFirstLine(0);
        p.setIndentStart(0);
        appliedCount++;
        break;
      }

      case "set_font_family": {
        var fam = payload.fontFamily || settings.defaultFont;
        if (textObj.getText().length > 0) {
          textObj.setFontFamily(fam);
        }
        try {
          var famAttr = {};
          famAttr[DocumentApp.Attribute.FONT_FAMILY] = fam;
          p.setAttributes(famAttr);
        } catch (e) {}
        appliedCount++;
        break;
      }

      case "set_font_size": {
        var sz = Number(payload.fontSizePt) || settings.bodyFontSizePt;
        if (textObj.getText().length > 0) {
          textObj.setFontSize(sz);
        }
        try {
          var szAttr = {};
          szAttr[DocumentApp.Attribute.FONT_SIZE] = sz;
          p.setAttributes(szAttr);
        } catch (e) {}
        appliedCount++;
        break;
      }

      case "set_font_style": {
        var txt = textObj.getText();
        if (payload.uppercase && txt) {
          textObj.setText(txt.toUpperCase());
          txt = textObj.getText();
        }
        if (txt.length > 0) {
          textObj.setBold(Boolean(payload.bold));
          textObj.setItalic(Boolean(payload.italic));
        }
        try {
          var stAttr = {};
          stAttr[DocumentApp.Attribute.BOLD] = Boolean(payload.bold);
          stAttr[DocumentApp.Attribute.ITALIC] = Boolean(payload.italic);
          p.setAttributes(stAttr);
        } catch (e) {}
        appliedCount++;
        break;
      }

      case "set_font_color": {
        var col = payload.colorHex || "#000000";
        if (col.charAt(0) !== "#") col = "#" + col;
        if (textObj.getText().length > 0) {
          textObj.setForegroundColor(col);
        }
        try {
          var colAttr = {};
          colAttr[DocumentApp.Attribute.FOREGROUND_COLOR] = col;
          p.setAttributes(colAttr);
        } catch (e) {}
        appliedCount++;
        break;
      }

      case "set_alignment":
        p.setAlignment(strToAlignmentEnum_(payload.alignment || "justify"));
        appliedCount++;
        break;

      case "set_line_spacing":
        p.setLineSpacing(Number(payload.lineSpacing) || settings.defaultLineSpacing);
        appliedCount++;
        break;

      case "set_paragraph_spacing":
        if (payload.spaceBeforePt !== undefined) {
          p.setSpacingBefore(Number(payload.spaceBeforePt));
        }
        if (payload.spaceAfterPt !== undefined) {
          p.setSpacingAfter(Number(payload.spaceAfterPt));
        }
        appliedCount++;
        break;

      case "set_indent":
        if (payload.leftIndentCm !== undefined) {
          p.setIndentStart(cmToPt_(Number(payload.leftIndentCm)));
        }
        if (payload.firstLineIndentCm !== undefined) {
          p.setIndentFirstLine(cmToPt_(Number(payload.firstLineIndentCm)));
        }
        appliedCount++;
        break;
    }
  }

  var res = scanDocument(mode);
  res.appliedCount = appliedCount;
  return res;
}

// ============================================================================
// DEMO HELPER: INSERT SAMPLE BUGGY CONTENT INTO CURRENT DOC
// ============================================================================

function insertSampleBuggyContent() {
  var doc = DocumentApp.getActiveDocument();
  var body = doc.getBody();

  // Set wrong page setup (Letter + 1 inch margins)
  body.setPageWidth(612);
  body.setPageHeight(792);
  body.setMarginLeft(72);
  body.setMarginRight(72);
  body.setMarginTop(72);
  body.setMarginBottom(72);

  var p1 = body.appendParagraph("Chapter 1: Introduction");
  p1.setHeading(DocumentApp.ParagraphHeading.NORMAL);
  p1.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
  p1.editAsText().setFontFamily("Arial").setFontSize(15).setBold(true);

  var p2 = body.appendParagraph("1. System Overview");
  p2.setHeading(DocumentApp.ParagraphHeading.NORMAL);
  p2.editAsText().setFontFamily("Calibri").setFontSize(12).setBold(true);

  var p3 = body.appendParagraph(
    "Hệ thống CheckDocs DATN — được thiết kế để nhúng chạy song song trong Google Docs — giúp cả nhóm đồ án phát hiện nhanh lỗi trình bày     và sửa chỉ trong 1 cú click."
  );
  p3.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
  p3.setLineSpacing(1.15);
  p3.editAsText()
    .setFontFamily("Arial")
    .setFontSize(11)
    .setForegroundColor("#444444");

  var p4 = body.appendParagraph("1.1. System Architecture");
  p4.setHeading(DocumentApp.ParagraphHeading.HEADING1);
  p4.editAsText().setFontFamily("Arial").setFontSize(16).setBold(true);

  // Tiny inline image pasted inside Heading 2 (Bug #3!)
  var pngBytes = Utilities.base64Decode(
    "iVBORw0KGgoAAAANSUhEUgAAACgAAAAoCAIAAAADnC86AAAAQklEQVR4nO3NsQ0AAAzCMP5/un0J20AS4k5m3t3t7gAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAOA3Bw/uAAG572J6AAAAAElFTkSuQmCC"
  );
  var blob = Utilities.newBlob(pngBytes, "image/png", "architecture.png");
  var pImg = body.appendParagraph("");
  pImg.setHeading(DocumentApp.ParagraphHeading.HEADING2);
  pImg.appendInlineImage(blob);

  var pFig1 = body.appendParagraph("Figure 1.1: System Architecture Diagram");
  pFig1.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
  pFig1.editAsText().setFontFamily("Arial").setFontSize(11).setBold(true);

  var pFig2 = body.appendParagraph(
    "Figure 1.4. Database ERD (Nhảy cóc từ 1.1 sang 1.4)"
  );
  pFig2.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
  pFig2.editAsText().setFontFamily("Times New Roman").setFontSize(11).setBold(false);

  var pTblCap = body.appendParagraph("Table 1.3. Functional Requirements");
  pTblCap.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
  pTblCap.editAsText().setFontFamily("Arial").setFontSize(11);

  var tbl = body.appendTable([
    ["ID", "Feature", "Description"],
    ["FR-01", "Native Selection", "Quét khối đang bôi đen — trực tiếp trên Docs"],
    ["FR-02", "One-Click Fix", "Sửa ngay trên Google Docs — hỗ trợ Cmd+Z"],
  ]);
  for (var r = 0; r < tbl.getNumRows(); r++) {
    for (var c = 0; c < tbl.getRow(r).getNumCells(); c++) {
      var cellP = tbl.getRow(r).getCell(c).getChild(0).asParagraph();
      cellP.editAsText().setFontFamily("Calibri").setFontSize(11).setBold(false);
    }
  }

  return scanDocument("full");
}

// ============================================================================
// STANDALONE WEB APP BRIDGE FOR CHROME EXTENSION (Deploy 1 lần, sửa MỌI Docs!)
// ============================================================================

/**
 * Đặt mã bí mật (tùy chọn) để chỉ Chrome Extension của bạn/nhóm được phép gọi Bridge.
 * Để trống "" nếu muốn dùng nhanh không cần nhập mã, hoặc điền chuỗi bất kỳ (VD: "datn-2026").
 */
var BRIDGE_SECRET_TOKEN = "";

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}

function doGet(e) {
  return jsonOut_({
    ok: true,
    service: "CheckDocs DATN Bridge",
    version: "1.0.0",
    requiresToken: Boolean(BRIDGE_SECRET_TOKEN),
  });
}

function collectBridgeParagraphs_(doc) {
  var body = doc.getBody();
  var items = [];
  var tableIndex = -1;
  var n = body.getNumChildren();
  for (var i = 0; i < n; i++) {
    var child = body.getChild(i);
    var t = child.getType();
    if (
      t === DocumentApp.ElementType.PARAGRAPH ||
      t === DocumentApp.ElementType.LIST_ITEM
    ) {
      var p =
        t === DocumentApp.ElementType.LIST_ITEM
          ? child.asListItem()
          : child.asParagraph();
      items.push({
        el: p,
        text: p.getText().trim(),
        hasImage: paragraphHasImage_(p),
        headingLevel: headingEnumToLevel_(p.getHeading()),
        inTable: false,
        tableIndex: -1,
        rowIndex: -1,
        colIndex: -1,
      });
    } else if (t === DocumentApp.ElementType.TABLE) {
      tableIndex++;
      var tbl = child.asTable();
      for (var r = 0; r < tbl.getNumRows(); r++) {
        var row = tbl.getRow(r);
        for (var c = 0; c < row.getNumCells(); c++) {
          var cell = row.getCell(c);
          for (var pi = 0; pi < cell.getNumChildren(); pi++) {
            var cp = cell.getChild(pi);
            var ct = cp.getType();
            if (
              ct === DocumentApp.ElementType.PARAGRAPH ||
              ct === DocumentApp.ElementType.LIST_ITEM
            ) {
              var cpEl =
                ct === DocumentApp.ElementType.LIST_ITEM
                  ? cp.asListItem()
                  : cp.asParagraph();
              items.push({
                el: cpEl,
                text: cpEl.getText().trim(),
                hasImage: paragraphHasImage_(cpEl),
                headingLevel: headingEnumToLevel_(cpEl.getHeading()),
                inTable: true,
                tableIndex: tableIndex,
                rowIndex: r,
                colIndex: c,
              });
            }
          }
        }
      }
    }
  }
  return items;
}

function findBridgeTarget_(items, act) {
  // 1. Image-only paragraph stuck in Heading
  if (act.type === "fix_image_in_heading" && !act.matchText) {
    var imgOrdinal = act.imageOrdinal || 0;
    var seen = 0;
    for (var i = 0; i < items.length; i++) {
      if (items[i].hasImage && items[i].headingLevel !== null) {
        if (seen === imgOrdinal) return items[i].el;
        seen++;
      }
    }
    // Fallback: first image in heading
    for (var j = 0; j < items.length; j++) {
      if (items[j].hasImage && items[j].headingLevel !== null) {
        return items[j].el;
      }
    }
    return null;
  }

  var needle = String(act.matchText || "")
    .replace(/\s+/g, " ")
    .trim();

  // 2. Table cell match (exact table/row/col first)
  if (act.inTable && typeof act.tableIndex === "number") {
    for (var t = 0; t < items.length; t++) {
      var it = items[t];
      if (
        it.inTable &&
        it.tableIndex === act.tableIndex &&
        it.rowIndex === act.rowIndex &&
        it.colIndex === act.colIndex
      ) {
        var normCell = it.text.replace(/\s+/g, " ").trim();
        if (!needle || normCell === needle || normCell.indexOf(needle.slice(0, 30)) === 0) {
          return it.el;
        }
      }
    }
  }

  // 3. Exact normalized text match with occurrenceIndex
  if (needle) {
    var targetOcc = act.occurrenceIndex || 0;
    var occ = 0;
    var fallback = null;
    for (var k = 0; k < items.length; k++) {
      var norm = items[k].text.replace(/\s+/g, " ").trim();
      if (norm === needle) {
        if (occ === targetOcc) return items[k].el;
        if (!fallback) fallback = items[k].el;
        occ++;
      }
    }
    if (fallback) return fallback;

    // 4. Prefix match fallback (useful if previous action in same batch modified em-dash or spaces!)
    var shortNeedle = needle
      .replace(/[—–]/g, "-")
      .replace(/\s+/g, " ")
      .slice(0, 36)
      .toLowerCase();
    for (var m = 0; m < items.length; m++) {
      var normM = items[m].text
        .replace(/[—–]/g, "-")
        .replace(/\s+/g, " ")
        .toLowerCase();
      if (normM.indexOf(shortNeedle) !== -1) {
        return items[m].el;
      }
    }
  }

  return null;
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) || "{}";
    var payload = JSON.parse(raw);

    if (BRIDGE_SECRET_TOKEN && payload.token !== BRIDGE_SECRET_TOKEN) {
      return jsonOut_({
        ok: false,
        error: "Sai Secret Token. Vui lòng kiểm tra lại cấu hình kết nối.",
      });
    }

    if (payload.ping) {
      return jsonOut_({ ok: true, message: "Kết nối Bridge thành công!" });
    }

    var docId = payload.docId;
    if (!docId) {
      return jsonOut_({ ok: false, error: "Thiếu docId của Google Docs." });
    }

    var doc = DocumentApp.openById(docId);
    var body = doc.getBody();
    var presetCfg = payload.pageSetup || {};
    var bodyFontPt = Number(presetCfg.defaultFontSizePt) || 13;
    var defaultFont = presetCfg.defaultFont || "Times New Roman";
    var rules = getBaseComponentRules_(bodyFontPt);
    Object.keys(rules).forEach(function (k) {
      if (k !== "code_block") rules[k].fontFamily = defaultFont;
    });

    var actions = (payload.actions || []).slice().sort(function (a, b) {
      return (FIX_ORDER_[a.type] || 50) - (FIX_ORDER_[b.type] || 50);
    });

    var items = collectBridgeParagraphs_(doc);
    var appliedCount = 0;
    var fixedPage = false;

    for (var i = 0; i < actions.length; i++) {
      var act = actions[i];
      if (!act) continue;

      if (act.type === "fix_page_setup") {
        if (fixedPage) continue;
        fixedPage = true;
        body.setPageWidth(cmToPt_(Number(presetCfg.widthCm) || 21));
        body.setPageHeight(cmToPt_(Number(presetCfg.heightCm) || 29.7));
        body.setMarginLeft(cmToPt_(Number(presetCfg.marginLeftCm) || 3));
        body.setMarginRight(cmToPt_(Number(presetCfg.marginRightCm) || 2));
        body.setMarginTop(cmToPt_(Number(presetCfg.marginTopCm) || 2));
        body.setMarginBottom(cmToPt_(Number(presetCfg.marginBottomCm) || 2));
        appliedCount++;
        continue;
      }

      var p = findBridgeTarget_(items, act);
      if (!p) continue;
      var pl = act.payload || {};
      var textObj = p.editAsText();

      switch (act.type) {
        case "fix_image_in_heading":
          p.setHeading(DocumentApp.ParagraphHeading.NORMAL);
          p.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
          p.setLineSpacing(1.0);
          p.setSpacingBefore(6);
          p.setSpacingAfter(6);
          p.setIndentFirstLine(0);
          p.setIndentStart(0);
          appliedCount++;
          break;

        case "set_heading_style":
        case "set_paragraph_style": {
          var lvl = pl.headingLevel;
          if (!lvl && pl.expectedStyleName) {
            var hm = String(pl.expectedStyleName).match(/([1-6])/);
            lvl = hm ? Number(hm[1]) : 1;
          }
          p.setHeading(levelToHeadingEnum_(lvl || 1));
          var tRule = rules[pl.componentType] || rules["heading_" + (lvl || 1)] || rules.heading_1;
          applyRuleToParagraph_(p, tRule);
          appliedCount++;
          break;
        }

        case "replace_em_dash":
          textObj.replaceText("(\\d)\\s*[—–]\\s*(\\d)", "$1-$2");
          textObj.replaceText("\\s*[—–]\\s*", " - ");
          appliedCount++;
          break;

        case "fix_manual_spaces":
          textObj.replaceText(" {3,}", " ");
          appliedCount++;
          break;

        case "fix_manual_line_breaks":
          textObj.replaceText("\\u000b", " ");
          appliedCount++;
          break;

        case "fix_caption":
        case "fix_figure_table_number":
        case "fix_caption_style_split": {
          var prefix = String(pl.newPrefix || "");
          var capBody = String(pl.captionBody || "");
          var fullCap = capBody ? prefix + " " + capBody : prefix;
          var capRule =
            pl.kind === "table" ? rules.table_caption : rules.figure_caption;
          textObj.setText(fullCap);
          if (fullCap.length > 0) {
            textObj.setFontFamily(capRule.fontFamily);
            textObj.setFontSize(capRule.fontSizePt);
            textObj.setItalic(false);
            textObj.setForegroundColor("#000000");
            textObj.setBold(0, fullCap.length - 1, false);
            if (prefix.length > 0) {
              textObj.setBold(
                0,
                Math.min(prefix.length - 1, fullCap.length - 1),
                true
              );
            }
          }
          p.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
          p.setLineSpacing(1.0);
          p.setSpacingBefore(6);
          p.setSpacingAfter(6);
          p.setIndentFirstLine(0);
          p.setIndentStart(0);
          appliedCount++;
          break;
        }

        case "set_font_family": {
          var bFam = pl.fontFamily || defaultFont;
          if (textObj.getText().length > 0) {
            textObj.setFontFamily(bFam);
          }
          try {
            var bFamAttr = {};
            bFamAttr[DocumentApp.Attribute.FONT_FAMILY] = bFam;
            p.setAttributes(bFamAttr);
          } catch (e) {}
          appliedCount++;
          break;
        }

        case "set_font_size": {
          var bSz = Number(pl.fontSizePt) || bodyFontPt;
          if (textObj.getText().length > 0) {
            textObj.setFontSize(bSz);
          }
          try {
            var bSzAttr = {};
            bSzAttr[DocumentApp.Attribute.FONT_SIZE] = bSz;
            p.setAttributes(bSzAttr);
          } catch (e) {}
          appliedCount++;
          break;
        }

        case "set_font_style": {
          var txt = textObj.getText();
          if (pl.uppercase && txt) {
            textObj.setText(txt.toUpperCase());
            txt = textObj.getText();
          }
          if (txt.length > 0) {
            textObj.setBold(Boolean(pl.bold));
            textObj.setItalic(Boolean(pl.italic));
          }
          try {
            var bStAttr = {};
            bStAttr[DocumentApp.Attribute.BOLD] = Boolean(pl.bold);
            bStAttr[DocumentApp.Attribute.ITALIC] = Boolean(pl.italic);
            p.setAttributes(bStAttr);
          } catch (e) {}
          appliedCount++;
          break;
        }

        case "set_font_color": {
          var hex = String(pl.colorHex || "000000");
          if (hex.charAt(0) !== "#") hex = "#" + hex;
          if (textObj.getText().length > 0) {
            textObj.setForegroundColor(hex);
          }
          try {
            var bColAttr = {};
            bColAttr[DocumentApp.Attribute.FOREGROUND_COLOR] = hex;
            p.setAttributes(bColAttr);
          } catch (e) {}
          appliedCount++;
          break;
        }

        case "set_alignment":
          p.setAlignment(strToAlignmentEnum_(pl.alignment || "justify"));
          appliedCount++;
          break;

        case "set_line_spacing":
          p.setLineSpacing(Number(pl.lineSpacing) || 1.5);
          appliedCount++;
          break;

        case "set_paragraph_spacing":
          if (pl.spaceBeforePt !== undefined) {
            p.setSpacingBefore(Number(pl.spaceBeforePt));
          }
          if (pl.spaceAfterPt !== undefined) {
            p.setSpacingAfter(Number(pl.spaceAfterPt));
          }
          appliedCount++;
          break;

        case "set_indent":
          if (pl.hangingIndentCm !== undefined && Number(pl.hangingIndentCm) > 0) {
            p.setIndentStart(cmToPt_(Number(pl.hangingIndentCm)));
            p.setIndentFirstLine(0);
          } else {
            if (pl.leftIndentCm !== undefined) {
              p.setIndentStart(cmToPt_(Number(pl.leftIndentCm)));
            }
            if (pl.firstLineIndentCm !== undefined) {
              p.setIndentFirstLine(cmToPt_(Number(pl.firstLineIndentCm)));
            }
          }
          appliedCount++;
          break;
      }
    }

    doc.saveAndClose();
    return jsonOut_({ ok: true, appliedCount: appliedCount });
  } catch (err) {
    return jsonOut_({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  }
}
