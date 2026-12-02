export type Alignment = "left" | "center" | "right" | "justify" | "inherit";

export type ComponentType =
  | "report_title"
  | "subtitle"
  | "chapter_title"
  | "heading_1"
  | "heading_2"
  | "heading_3"
  | "heading_4"
  | "heading_5"
  | "heading_6"
  | "body_text"
  | "bullet_list"
  | "numbered_list"
  | "figure_number"
  | "figure_caption"
  | "figure_note"
  | "figure_source"
  | "table_number"
  | "table_caption"
  | "table_header"
  | "table_content"
  | "table_note"
  | "table_source"
  | "note_label"
  | "note_content"
  | "footnote"
  | "endnote"
  | "header"
  | "footer"
  | "page_number"
  | "equation"
  | "equation_number"
  | "inline_code"
  | "code_block"
  | "block_quote"
  | "citation"
  | "references"
  | "appendix_title"
  | "toc_title"
  | "toc_content"
  | "list_of_figures"
  | "list_of_tables"
  | "list_of_abbreviations"
  | "abstract_title"
  | "abstract_content"
  | "keywords_label"
  | "keywords_content"
  | "hyperlink"
  | "image_block";

export interface ComponentRule {
  id: ComponentType;
  label: string;
  group:
    | "headings"
    | "body"
    | "figures_tables"
    | "notes_meta"
    | "special"
    | "front_back";
  fontFamily: string;
  fontSizePt: number;
  bold: boolean;
  italic: boolean;
  uppercase?: boolean;
  underline?: boolean;
  alignment: Alignment;
  lineSpacing?: number; // multiplier e.g. 1.0, 1.15, 1.5
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  firstLineIndentCm?: number;
  leftIndentCm?: number;
  hangingIndentCm?: number;
  fontColorHex?: string; // e.g. "000000"
  expectedStyleName?: string; // Word style name e.g. "Heading 1"
}

export interface PageSetupRule {
  paperSize: "A4" | "Letter";
  widthCm: number;
  heightCm: number;
  orientation: "portrait" | "landscape";
  marginLeftCm: number;
  marginRightCm: number;
  marginTopCm: number;
  marginBottomCm: number;
  headerDistanceCm: number;
  footerDistanceCm: number;
  firstLineIndentCm: number;
  headingIndentCm: number;
  bulletIndentCm: number;
  bulletHangingIndentCm: number;
  referenceHangingIndentCm: number;
  defaultFont: string;
  defaultFontSizePt: number;
  defaultLineSpacing: number;
  defaultAlignment: Alignment;
  fontColorHex: string;
  pageBackgroundHex: string;
}

export interface EnabledRuleToggles {
  // 7 Practical Priority Rules
  missingHeadingStyle: boolean;
  aiEmDash: boolean;
  imageInHeading: boolean;
  figureTableNumbering: boolean;
  wrongHeadingLevel: boolean;
  wrongFontFamily: boolean;
  wrongFontSize: boolean;
  // Typography & Paragraph Rules
  wrongFontStyle: boolean;
  wrongAlignment: boolean;
  wrongFontColor: boolean;
  wrongLineSpacing: boolean;
  wrongParagraphSpacing: boolean;
  wrongIndent: boolean;
  // Page Layout Rules
  pageSetup: boolean;
  // Advanced Word / Cleanliness Rules
  headingKeepWithNext: boolean;
  widowOrphanControl: boolean;
  chapterPageBreak: boolean;
  tableSettings: boolean;
  manualSpaceAlignment: boolean;
  manualLineBreak: boolean;
}

export interface FormatPreset {
  id: string;
  name: string;
  description: string;
  components: Record<ComponentType, ComponentRule>;
  pageSetup: PageSetupRule;
  toggles: EnabledRuleToggles;
}

export type IssueSeverity = "error" | "warning" | "info";

export type IssueCategory =
  | "priority"
  | "typography"
  | "spacing"
  | "layout"
  | "numbering"
  | "word_setup";

export type FixActionType =
  | "set_paragraph_style"
  | "replace_em_dash"
  | "fix_image_in_heading"
  | "fix_figure_table_number"
  | "fix_caption_style_split"
  | "set_font_family"
  | "set_font_size"
  | "set_font_style"
  | "set_font_color"
  | "set_alignment"
  | "set_line_spacing"
  | "set_paragraph_spacing"
  | "set_indent"
  | "fix_page_setup"
  | "fix_page_background"
  | "set_keep_with_next"
  | "set_widow_control"
  | "set_page_break_before"
  | "fix_table_settings"
  | "fix_manual_spaces"
  | "fix_manual_line_breaks";

export interface FixAction {
  type: FixActionType;
  targetPart: string; // e.g. "word/document.xml", "word/header1.xml"
  paragraphIndex?: number; // index within targetPart's paragraphs
  tableIndex?: number; // index within document's tables
  sectionIndex?: number; // for sectPr
  payload?: Record<string, unknown>;
}

export interface FormatIssue {
  id: string;
  ruleId: string;
  category: IssueCategory;
  severity: IssueSeverity;
  title: string;
  description: string;
  locationLabel: string;
  partPath: string;
  blockIndex: number; // -1 for document-level (page setup)
  paragraphIndex?: number;
  tableIndex?: number;
  componentType?: ComponentType;
  snippet: string;
  currentValue: string;
  expectedValue: string;
  autoFixable: boolean;
  fixAction?: FixAction;
  priorityBadge?: number; // 1..7 for the 7 practical issues in checkdocreport.md
}

export interface RunInfo {
  index: number;
  text: string;
  fontFamily: string | null;
  fontSizePt: number | null;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  allCaps: boolean;
  colorHex: string | null;
  isHyperlink: boolean;
  isCode: boolean;
  hasImage: boolean;
  hasBreak: boolean;
  hasPageBreak: boolean;
  hasEquation: boolean;
}

export interface ParagraphBlock {
  blockIndex: number;
  paragraphIndex: number; // index among all <w:p> in the partPath
  partPath: string; // "word/document.xml", "word/header1.xml", etc.
  text: string;
  styleId: string | null;
  styleName: string | null;
  headingLevel: number | null; // 1..6 if styled as heading
  inferredHeadingLevel: number | null; // 1..6 inferred from numbering e.g. "1.1."
  componentType: ComponentType;
  componentLabel: string;
  fontFamily: string;
  mixedFonts: string[];
  fontSizePt: number;
  mixedSizes: number[];
  bold: boolean;
  mixedBold: boolean;
  italic: boolean;
  mixedItalic: boolean;
  uppercase: boolean;
  underline: boolean;
  colorHex: string;
  alignment: Alignment;
  lineSpacing: number | null; // multiplier
  spaceBeforePt: number | null;
  spaceAfterPt: number | null;
  firstLineIndentCm: number | null;
  leftIndentCm: number | null;
  hangingIndentCm: number | null;
  keepNext: boolean;
  keepLines: boolean;
  widowControl: boolean;
  pageBreakBefore: boolean;
  hasImage: boolean;
  hasEquation: boolean;
  hasManualLineBreak: boolean;
  isListItem: boolean;
  listType: "bullet" | "numbered" | null;
  inTable: boolean;
  tableIndex: number | null;
  tableRowIndex: number | null;
  tableColIndex: number | null;
  isTableHeaderRow: boolean;
  chapterNumber: string | null; // e.g. "1", "2", "A"
  runs: RunInfo[];
}

export interface TableInfo {
  tableIndex: number;
  blockIndex: number;
  rowCount: number;
  colCount: number;
  hasRepeatHeaderRow: boolean;
  rowsAllowBreak: boolean;
  previewText: string;
}

export interface PageSetupInfo {
  sectionIndex: number;
  widthCm: number;
  heightCm: number;
  orientation: "portrait" | "landscape";
  marginLeftCm: number;
  marginRightCm: number;
  marginTopCm: number;
  marginBottomCm: number;
  headerDistanceCm: number;
  footerDistanceCm: number;
  backgroundHex: string;
}

export interface OutlineNode {
  id: string;
  title: string;
  level: number; // 0 = Chapter/Appendix/Front, 1..6 = Heading 1..6
  startBlockIndex: number;
  endBlockIndex: number;
  componentType: ComponentType;
  issueCount: number;
}

export interface ParsedDocument {
  fileName: string;
  blocks: ParagraphBlock[];
  tables: TableInfo[];
  pageSetups: PageSetupInfo[];
  outline: OutlineNode[];
  stats: {
    paragraphCount: number;
    headingCount: number;
    imageCount: number;
    tableCount: number;
    wordCount: number;
  };
}

export interface AnalysisScope {
  mode: "full" | "outline" | "range";
  selectedOutlineIds: string[];
  rangeStartBlock: number | null;
  rangeEndBlock: number | null;
  includePageSetup: boolean;
}

export interface AnalysisResult {
  issues: FormatIssue[];
  score: number; // 0..100
  summary: {
    total: number;
    errors: number;
    warnings: number;
    info: number;
    autoFixable: number;
    byCategory: Record<IssueCategory, number>;
    priorityCounts: Record<number, number>;
  };
}
