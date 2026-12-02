import JSZip from "jszip";
import {
  Alignment,
  ComponentType,
  OutlineNode,
  PageSetupInfo,
  ParagraphBlock,
  ParsedDocument,
  RunInfo,
  TableInfo,
} from "../types";
import { DEFAULT_PRESETS } from "../presets";
import {
  getAttrW,
  getDescendantsByLocalName,
  getDirectChild,
  getDirectChildren,
  halfPointsToPt,
  lineValToMultiplier,
  mapJcToAlignment,
  normalizeFontName,
  normalizeHexColor,
  parseBoolW,
  parseXml,
  twipsToCm,
  twipsToPt,
} from "./ooxmlUtils";

interface ResolvedRunStyle {
  fontFamily: string | null;
  fontSizePt: number | null;
  bold: boolean | null;
  italic: boolean | null;
  underline: boolean | null;
  allCaps: boolean | null;
  colorHex: string | null;
}

interface ResolvedParaStyle {
  alignment: Alignment | null;
  lineSpacing: number | null;
  spaceBeforePt: number | null;
  spaceAfterPt: number | null;
  firstLineIndentCm: number | null;
  leftIndentCm: number | null;
  hangingIndentCm: number | null;
  keepNext: boolean | null;
  keepLines: boolean | null;
  widowControl: boolean | null;
  pageBreakBefore: boolean | null;
  outlineLvl: number | null;
  numId: string | null;
  ilvl: string | null;
}

interface StyleDef {
  styleId: string;
  name: string;
  type: string;
  basedOn: string | null;
  pPr: ResolvedParaStyle;
  rPr: ResolvedRunStyle;
}

interface ThemeFonts {
  majorLatin: string;
  minorLatin: string;
}

const COMPONENT_LABELS: Record<ComponentType, string> = (() => {
  const map = {} as Record<ComponentType, string>;
  const comps = DEFAULT_PRESETS[0].components;
  for (const key of Object.keys(comps) as ComponentType[]) {
    map[key] = comps[key].label;
  }
  return map;
})();

function emptyRunStyle(): ResolvedRunStyle {
  return {
    fontFamily: null,
    fontSizePt: null,
    bold: null,
    italic: null,
    underline: null,
    allCaps: null,
    colorHex: null,
  };
}

function emptyParaStyle(): ResolvedParaStyle {
  return {
    alignment: null,
    lineSpacing: null,
    spaceBeforePt: null,
    spaceAfterPt: null,
    firstLineIndentCm: null,
    leftIndentCm: null,
    hangingIndentCm: null,
    keepNext: null,
    keepLines: null,
    widowControl: null,
    pageBreakBefore: null,
    outlineLvl: null,
    numId: null,
    ilvl: null,
  };
}

function mergeRunStyle(
  base: ResolvedRunStyle,
  override: ResolvedRunStyle
): ResolvedRunStyle {
  return {
    fontFamily: override.fontFamily ?? base.fontFamily,
    fontSizePt: override.fontSizePt ?? base.fontSizePt,
    bold: override.bold ?? base.bold,
    italic: override.italic ?? base.italic,
    underline: override.underline ?? base.underline,
    allCaps: override.allCaps ?? base.allCaps,
    colorHex: override.colorHex ?? base.colorHex,
  };
}

function mergeParaStyle(
  base: ResolvedParaStyle,
  override: ResolvedParaStyle
): ResolvedParaStyle {
  return {
    alignment: override.alignment ?? base.alignment,
    lineSpacing: override.lineSpacing ?? base.lineSpacing,
    spaceBeforePt: override.spaceBeforePt ?? base.spaceBeforePt,
    spaceAfterPt: override.spaceAfterPt ?? base.spaceAfterPt,
    firstLineIndentCm: override.firstLineIndentCm ?? base.firstLineIndentCm,
    leftIndentCm: override.leftIndentCm ?? base.leftIndentCm,
    hangingIndentCm: override.hangingIndentCm ?? base.hangingIndentCm,
    keepNext: override.keepNext ?? base.keepNext,
    keepLines: override.keepLines ?? base.keepLines,
    widowControl: override.widowControl ?? base.widowControl,
    pageBreakBefore: override.pageBreakBefore ?? base.pageBreakBefore,
    outlineLvl: override.outlineLvl ?? base.outlineLvl,
    numId: override.numId ?? base.numId,
    ilvl: override.ilvl ?? base.ilvl,
  };
}

function extractRPr(
  rPrEl: Element | null,
  themeFonts: ThemeFonts
): ResolvedRunStyle {
  if (!rPrEl) return emptyRunStyle();
  const res = emptyRunStyle();

  const rFonts = getDirectChild(rPrEl, "rFonts");
  if (rFonts) {
    const explicit =
      getAttrW(rFonts, "ascii") ||
      getAttrW(rFonts, "hAnsi") ||
      getAttrW(rFonts, "cs") ||
      getAttrW(rFonts, "eastAsia");
    if (explicit) {
      res.fontFamily = normalizeFontName(explicit);
    } else {
      const themeAttr =
        getAttrW(rFonts, "asciiTheme") || getAttrW(rFonts, "hAnsiTheme");
      if (themeAttr) {
        res.fontFamily = themeAttr.toLowerCase().includes("major")
          ? themeFonts.majorLatin
          : themeFonts.minorLatin;
      }
    }
  }

  const sz = getDirectChild(rPrEl, "sz") || getDirectChild(rPrEl, "szCs");
  if (sz) {
    const val = Number(getAttrW(sz, "val"));
    if (!Number.isNaN(val) && val > 0) {
      res.fontSizePt = halfPointsToPt(val);
    }
  }

  const bEl = getDirectChild(rPrEl, "b");
  if (bEl) res.bold = parseBoolW(bEl);

  const iEl = getDirectChild(rPrEl, "i");
  if (iEl) res.italic = parseBoolW(iEl);

  const uEl = getDirectChild(rPrEl, "u");
  if (uEl) {
    const uVal = (getAttrW(uEl, "val") || "single").toLowerCase();
    res.underline = uVal !== "none";
  }

  const capsEl = getDirectChild(rPrEl, "caps");
  if (capsEl) res.allCaps = parseBoolW(capsEl);

  const colorEl = getDirectChild(rPrEl, "color");
  if (colorEl) {
    const val = getAttrW(colorEl, "val");
    if (val) res.colorHex = normalizeHexColor(val);
  }

  return res;
}

function extractPPr(pPrEl: Element | null): ResolvedParaStyle {
  if (!pPrEl) return emptyParaStyle();
  const res = emptyParaStyle();

  const jcEl = getDirectChild(pPrEl, "jc");
  if (jcEl) {
    const val = getAttrW(jcEl, "val");
    if (val) res.alignment = mapJcToAlignment(val);
  }

  const spacingEl = getDirectChild(pPrEl, "spacing");
  if (spacingEl) {
    const lineAttr = getAttrW(spacingEl, "line");
    const lineRule = (getAttrW(spacingEl, "lineRule") || "auto").toLowerCase();
    if (lineAttr) {
      const lineNum = Number(lineAttr);
      if (!Number.isNaN(lineNum) && lineNum > 0) {
        if (lineRule === "auto") {
          res.lineSpacing = lineValToMultiplier(lineNum);
        } else {
          // Exact / atLeast in twips -> approximate multiplier relative to 12pt=240
          res.lineSpacing = lineValToMultiplier(lineNum);
        }
      }
    }
    const beforeAttr = getAttrW(spacingEl, "before");
    if (beforeAttr !== null) {
      const num = Number(beforeAttr);
      if (!Number.isNaN(num)) res.spaceBeforePt = twipsToPt(num);
    }
    const afterAttr = getAttrW(spacingEl, "after");
    if (afterAttr !== null) {
      const num = Number(afterAttr);
      if (!Number.isNaN(num)) res.spaceAfterPt = twipsToPt(num);
    }
  }

  const indEl = getDirectChild(pPrEl, "ind");
  if (indEl) {
    const firstLine = getAttrW(indEl, "firstLine");
    if (firstLine !== null) {
      const n = Number(firstLine);
      if (!Number.isNaN(n)) res.firstLineIndentCm = twipsToCm(n);
    }
    const hanging = getAttrW(indEl, "hanging");
    if (hanging !== null) {
      const n = Number(hanging);
      if (!Number.isNaN(n)) res.hangingIndentCm = twipsToCm(n);
    }
    const left = getAttrW(indEl, "left") ?? getAttrW(indEl, "start");
    if (left !== null) {
      const n = Number(left);
      if (!Number.isNaN(n)) res.leftIndentCm = twipsToCm(n);
    }
  }

  const keepNextEl = getDirectChild(pPrEl, "keepNext");
  if (keepNextEl) res.keepNext = parseBoolW(keepNextEl);

  const keepLinesEl = getDirectChild(pPrEl, "keepLines");
  if (keepLinesEl) res.keepLines = parseBoolW(keepLinesEl);

  const widowEl = getDirectChild(pPrEl, "widowControl");
  if (widowEl) res.widowControl = parseBoolW(widowEl);

  const pbEl = getDirectChild(pPrEl, "pageBreakBefore");
  if (pbEl) res.pageBreakBefore = parseBoolW(pbEl);

  const outlineEl = getDirectChild(pPrEl, "outlineLvl");
  if (outlineEl) {
    const lvl = Number(getAttrW(outlineEl, "val"));
    if (!Number.isNaN(lvl) && lvl >= 0 && lvl <= 8) {
      res.outlineLvl = lvl + 1;
    }
  }

  const numPrEl = getDirectChild(pPrEl, "numPr");
  if (numPrEl) {
    const numIdEl = getDirectChild(numPrEl, "numId");
    const ilvlEl = getDirectChild(numPrEl, "ilvl");
    const numIdVal = numIdEl ? getAttrW(numIdEl, "val") : null;
    if (numIdVal && numIdVal !== "0") {
      res.numId = numIdVal;
      res.ilvl = ilvlEl ? getAttrW(ilvlEl, "val") || "0" : "0";
    }
  }

  return res;
}

async function parseThemeFonts(zip: JSZip): Promise<ThemeFonts> {
  const defaults: ThemeFonts = {
    majorLatin: "Calibri Light",
    minorLatin: "Calibri",
  };
  const themeFile = zip.file("word/theme/theme1.xml");
  if (!themeFile) return defaults;
  try {
    const xml = await themeFile.async("string");
    const doc = parseXml(xml);
    const major = getDescendantsByLocalName(doc, "majorFont")[0];
    const minor = getDescendantsByLocalName(doc, "minorFont")[0];
    if (major) {
      const latin = getDirectChild(major, "latin");
      const tf = latin?.getAttribute("typeface");
      if (tf) defaults.majorLatin = tf;
    }
    if (minor) {
      const latin = getDirectChild(minor, "latin");
      const tf = latin?.getAttribute("typeface");
      if (tf) defaults.minorLatin = tf;
    }
  } catch {
    // ignore
  }
  return defaults;
}

async function parseStyles(
  zip: JSZip,
  themeFonts: ThemeFonts
): Promise<{
  styles: Map<string, StyleDef>;
  defaultPPr: ResolvedParaStyle;
  defaultRPr: ResolvedRunStyle;
  normalStyleId: string | null;
}> {
  const styles = new Map<string, StyleDef>();
  let defaultPPr = emptyParaStyle();
  let defaultRPr = emptyRunStyle();
  let normalStyleId: string | null = null;

  const stylesFile = zip.file("word/styles.xml");
  if (!stylesFile) {
    return { styles, defaultPPr, defaultRPr, normalStyleId };
  }

  const xml = await stylesFile.async("string");
  const doc = parseXml(xml);

  const docDefaults = getDescendantsByLocalName(doc, "docDefaults")[0];
  if (docDefaults) {
    const rPrDef = getDirectChild(docDefaults, "rPrDefault");
    const pPrDef = getDirectChild(docDefaults, "pPrDefault");
    if (rPrDef) {
      defaultRPr = extractRPr(getDirectChild(rPrDef, "rPr"), themeFonts);
    }
    if (pPrDef) {
      defaultPPr = extractPPr(getDirectChild(pPrDef, "pPr"));
    }
  }

  const styleEls = getDescendantsByLocalName(doc, "style");
  for (const el of styleEls) {
    const styleId = getAttrW(el, "styleId");
    if (!styleId) continue;
    const type = getAttrW(el, "type") || "paragraph";
    const isDefault = parseBoolW(el) || getAttrW(el, "default") === "1";
    const nameEl = getDirectChild(el, "name");
    const name = (nameEl ? getAttrW(nameEl, "val") : null) || styleId;
    const basedOnEl = getDirectChild(el, "basedOn");
    const basedOn = basedOnEl ? getAttrW(basedOnEl, "val") : null;

    if (
      type === "paragraph" &&
      (isDefault || name.toLowerCase() === "normal" || styleId === "Normal")
    ) {
      if (!normalStyleId) normalStyleId = styleId;
    }

    styles.set(styleId, {
      styleId,
      name,
      type,
      basedOn,
      pPr: extractPPr(getDirectChild(el, "pPr")),
      rPr: extractRPr(getDirectChild(el, "rPr"), themeFonts),
    });
  }

  return { styles, defaultPPr, defaultRPr, normalStyleId };
}

function resolveStyleChain(
  styleId: string | null,
  styles: Map<string, StyleDef>,
  defaultPPr: ResolvedParaStyle,
  defaultRPr: ResolvedRunStyle,
  normalStyleId: string | null
): { pPr: ResolvedParaStyle; rPr: ResolvedRunStyle; styleName: string | null } {
  const chain: StyleDef[] = [];
  const visited = new Set<string>();
  let currId = styleId || normalStyleId;

  while (currId && !visited.has(currId)) {
    visited.add(currId);
    const def = styles.get(currId);
    if (!def) break;
    chain.unshift(def);
    currId = def.basedOn;
  }

  let pPr = { ...defaultPPr };
  let rPr = { ...defaultRPr };
  for (const def of chain) {
    pPr = mergeParaStyle(pPr, def.pPr);
    rPr = mergeRunStyle(rPr, def.rPr);
  }

  const ownDef = styleId ? styles.get(styleId) : null;
  return {
    pPr,
    rPr,
    styleName: ownDef ? ownDef.name : null,
  };
}

async function parseNumberingMap(
  zip: JSZip
): Promise<Map<string, "bullet" | "numbered">> {
  const map = new Map<string, "bullet" | "numbered">();
  const numFile = zip.file("word/numbering.xml");
  if (!numFile) return map;

  try {
    const xml = await numFile.async("string");
    const doc = parseXml(xml);
    const abstractMap = new Map<string, Map<string, "bullet" | "numbered">>();

    for (const absEl of getDescendantsByLocalName(doc, "abstractNum")) {
      const absId = getAttrW(absEl, "abstractNumId");
      if (!absId) continue;
      const lvlMap = new Map<string, "bullet" | "numbered">();
      for (const lvlEl of getDirectChildren(absEl, "lvl")) {
        const ilvl = getAttrW(lvlEl, "ilvl") || "0";
        const numFmtEl = getDirectChild(lvlEl, "numFmt");
        const fmt = (numFmtEl ? getAttrW(numFmtEl, "val") : "") || "";
        lvlMap.set(
          ilvl,
          fmt.toLowerCase() === "bullet" ? "bullet" : "numbered"
        );
      }
      abstractMap.set(absId, lvlMap);
    }

    for (const numEl of getDescendantsByLocalName(doc, "num")) {
      const numId = getAttrW(numEl, "numId");
      const absRef = getDirectChild(numEl, "abstractNumId");
      const absId = absRef ? getAttrW(absRef, "val") : null;
      if (!numId || !absId) continue;
      const lvlMap = abstractMap.get(absId);
      if (lvlMap) {
        for (const [ilvl, kind] of lvlMap.entries()) {
          map.set(`${numId}:${ilvl}`, kind);
        }
      }
    }
  } catch {
    // ignore
  }
  return map;
}

function detectHeadingLevelFromStyle(
  styleId: string | null,
  styleName: string | null,
  outlineLvl: number | null
): number | null {
  const candidates = [styleName || "", styleId || ""];
  for (const s of candidates) {
    const trimmed = s.trim();
    const match = trimmed.match(/^(?:heading|tiêu\s*đề)\s*([1-6])$/i);
    if (match) return Number(match[1]);
    const matchCompact = trimmed.match(/^h([1-6])$/i);
    if (matchCompact) return Number(matchCompact[1]);
  }
  if (outlineLvl !== null && outlineLvl >= 1 && outlineLvl <= 6) {
    return outlineLvl;
  }
  return null;
}

/**
 * Infer expected heading level from numbering patterns like:
 * "1. Overview" -> 1
 * "1.1. Architecture" -> 2
 * "1.1.1. Backend" -> 3
 * "1.1.1.1. Auth" -> 4
 * "1.1.1.1.1. Token" -> 5
 * "1.1.1.1.1.1. Validation" -> 6
 */
export function inferHeadingLevelFromText(text: string): number | null {
  const trimmed = text.trim();
  if (!trimmed || trimmed.length > 140) return null;
  // Ignore figure/table captions, references [1], equations (1.1), dates, or full sentences ending with period
  if (
    /^(?:figure|fig\.?|hình|table|bảng|equation|source|nguồn|note|ghi chú|appendix|phụ lục|chapter|chương)/i.test(
      trimmed
    )
  ) {
    return null;
  }
  // Ignore sentences that look like normal prose (very long or multiple sentences)
  if ((trimmed.match(/\.\s+/g) || []).length >= 2) return null;

  // Multi-level numbering: e.g. "1.2.3." or "1.2.3 " (levels 2..6)
  const multiMatch = trimmed.match(
    /^(\d+(?:\.\d+){1,5})\.?\s+([^\d\s].*)$/
  );
  if (multiMatch) {
    const segments = multiMatch[1].split(".");
    const titlePart = multiMatch[2].trim();
    // Avoid matching decimal quantities like "2.5 kg of..." or years
    if (
      segments.length >= 2 &&
      segments.length <= 6 &&
      titlePart.length >= 2 &&
      titlePart.length <= 120 &&
      !/^(?:%|cm|mm|pt|px|kg|ms|mb|gb|tb|usd|vnd|triệu|tỷ|năm)\b/i.test(
        titlePart
      )
    ) {
      return segments.length;
    }
  }

  // Level 1 numbering: e.g. "1. System Overview" or "2. Literature Review"
  // Require short title-like phrase (not ending with sentence punctuation)
  const singleMatch = trimmed.match(/^([1-9]\d?)\.\s+([A-ZÀ-Ỹ][^.!?]{2,95})$/);
  if (singleMatch) {
    const num = Number(singleMatch[1]);
    if (num >= 1 && num <= 20) {
      return 1;
    }
  }

  return null;
}

const MONOSPACE_FONTS = [
  "consolas",
  "courier new",
  "courier",
  "fira code",
  "jetbrains mono",
  "menlo",
  "monaco",
  "roboto mono",
  "source code pro",
  "cascadia code",
];

function isMonospaceFont(font: string | null): boolean {
  if (!font) return false;
  return MONOSPACE_FONTS.includes(font.trim().toLowerCase());
}

function extractPageSetups(doc: Document): PageSetupInfo[] {
  const sectPrs = getDescendantsByLocalName(doc, "sectPr");
  const bgEl = getDirectChild(doc.documentElement, "background");
  const bgColor = bgEl ? normalizeHexColor(getAttrW(bgEl, "color")) : "FFFFFF";

  const setups: PageSetupInfo[] = [];
  sectPrs.forEach((sectPr, idx) => {
    const pgSz = getDirectChild(sectPr, "pgSz");
    const pgMar = getDirectChild(sectPr, "pgMar");

    const wTwips = pgSz ? Number(getAttrW(pgSz, "w") || "12240") : 12240;
    const hTwips = pgSz ? Number(getAttrW(pgSz, "h") || "15840") : 15840;
    const orientAttr = pgSz ? getAttrW(pgSz, "orient") : null;
    const orientation: "portrait" | "landscape" =
      orientAttr === "landscape" || wTwips > hTwips ? "landscape" : "portrait";

    const leftTwips = pgMar ? Number(getAttrW(pgMar, "left") || "1440") : 1440;
    const rightTwips = pgMar ? Number(getAttrW(pgMar, "right") || "1440") : 1440;
    const topTwips = pgMar ? Number(getAttrW(pgMar, "top") || "1440") : 1440;
    const bottomTwips = pgMar
      ? Number(getAttrW(pgMar, "bottom") || "1440")
      : 1440;
    const headerTwips = pgMar
      ? Number(getAttrW(pgMar, "header") || "720")
      : 720;
    const footerTwips = pgMar
      ? Number(getAttrW(pgMar, "footer") || "720")
      : 720;

    setups.push({
      sectionIndex: idx,
      widthCm: twipsToCm(wTwips),
      heightCm: twipsToCm(hTwips),
      orientation,
      marginLeftCm: twipsToCm(leftTwips),
      marginRightCm: twipsToCm(rightTwips),
      marginTopCm: twipsToCm(topTwips),
      marginBottomCm: twipsToCm(bottomTwips),
      headerDistanceCm: twipsToCm(headerTwips),
      footerDistanceCm: twipsToCm(footerTwips),
      backgroundHex: bgColor || "FFFFFF",
    });
  });

  if (setups.length === 0) {
    setups.push({
      sectionIndex: 0,
      widthCm: 21.59,
      heightCm: 27.94,
      orientation: "portrait",
      marginLeftCm: 2.54,
      marginRightCm: 2.54,
      marginTopCm: 2.54,
      marginBottomCm: 2.54,
      headerDistanceCm: 1.27,
      footerDistanceCm: 1.27,
      backgroundHex: bgColor || "FFFFFF",
    });
  }

  return setups;
}

function classifyBlocks(blocks: ParagraphBlock[]): void {
  let currentSection:
    | "front"
    | "abstract"
    | "toc"
    | "lof"
    | "lot"
    | "loa"
    | "body"
    | "references"
    | "appendix" = "front";
  let currentChapter: string | null = null;
  let lastVisualKind: "figure" | "table" | null = null;

  for (let i = 0; i < blocks.length; i++) {
    const b = blocks[i];
    const trimmed = b.text.trim();
    const lower = trimmed.toLowerCase();
    const styleLower = (b.styleName || b.styleId || "").toLowerCase();

    // Non-main parts (header, footer, footnote, endnote)
    if (b.partPath.includes("header")) {
      b.componentType = "header";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }
    if (b.partPath.includes("footer")) {
      b.componentType =
        /^\d+$|^[ivxlcdm]+$/i.test(trimmed) || trimmed.includes("PAGE")
          ? "page_number"
          : "footer";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }
    if (b.partPath.includes("footnotes")) {
      b.componentType = "footnote";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }
    if (b.partPath.includes("endnotes")) {
      b.componentType = "endnote";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Tables
    if (b.inTable) {
      b.chapterNumber = currentChapter;
      b.componentType = b.isTableHeaderRow ? "table_header" : "table_content";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      lastVisualKind = "table";
      continue;
    }

    // Image-only or image block
    if (b.hasImage && trimmed.length === 0) {
      b.chapterNumber = currentChapter;
      b.componentType = "image_block";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      lastVisualKind = "figure";
      continue;
    }

    // Equations
    if (b.hasEquation) {
      b.chapterNumber = currentChapter;
      b.componentType = "equation";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Title & Subtitle
    if (styleLower === "title" || styleLower === "report title") {
      b.componentType = "report_title";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }
    if (styleLower === "subtitle") {
      b.componentType = "subtitle";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Chapter Title: "CHAPTER 1: ..." / "CHƯƠNG 1: ..."
    const chapterMatch = trimmed.match(
      /^(?:chapter|chương|phần)\s+([0-9]+|[IVXLCDM]+)\b/i
    );
    if (chapterMatch && trimmed.length <= 140) {
      currentSection = "body";
      currentChapter = chapterMatch[1];
      b.chapterNumber = currentChapter;
      b.componentType = "chapter_title";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Appendix Title: "Appendix A..." / "Phụ lục A..."
    const appendixMatch = trimmed.match(/^(?:appendix|phụ\s*lục)\s+([A-Z0-9])\b/i);
    if (appendixMatch && trimmed.length <= 140) {
      currentSection = "appendix";
      currentChapter = appendixMatch[1].toUpperCase();
      b.chapterNumber = currentChapter;
      b.componentType = "appendix_title";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Front/Back special section titles
    if (/^(?:table of contents|mục lục)$/i.test(trimmed)) {
      currentSection = "toc";
      b.componentType = "toc_title";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }
    if (/^(?:list of figures|danh mục hình(?:\s*ảnh)?|danh mục các hình)$/i.test(trimmed)) {
      currentSection = "lof";
      b.componentType = "toc_title";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }
    if (/^(?:list of tables|danh mục bảng(?:\s*biểu)?|danh mục các bảng)$/i.test(trimmed)) {
      currentSection = "lot";
      b.componentType = "toc_title";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }
    if (
      /^(?:list of abbreviations|danh mục (?:các )?(?:từ|chữ) viết tắt)$/i.test(
        trimmed
      )
    ) {
      currentSection = "loa";
      b.componentType = "toc_title";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }
    if (/^(?:abstract|tóm tắt(?: đồ án| báo cáo)?)$/i.test(trimmed)) {
      currentSection = "abstract";
      b.componentType = "abstract_title";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }
    if (/^(?:references|tài liệu tham khảo)$/i.test(trimmed)) {
      currentSection = "references";
      b.componentType = "chapter_title";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Keywords line
    if (/^(?:keywords|từ\s*khóa)\s*[:：]/i.test(trimmed)) {
      b.componentType = "keywords_content";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Figure Caption: "Figure 1.1. ..." / "Hình 1.1: ..."
    if (/^(?:figure|fig\.?|hình)\s+[A-Z0-9]+(?:[.\-]\d+)*\s*[.:–—-]?\s*/i.test(trimmed) && trimmed.length <= 250) {
      b.chapterNumber = currentChapter;
      b.componentType = "figure_caption";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      lastVisualKind = "figure";
      continue;
    }

    // Table Caption: "Table 1.1. ..." / "Bảng 1.1: ..."
    if (/^(?:table|bảng)\s+[A-Z0-9]+(?:[.\-]\d+)*\s*[.:–—-]?\s*/i.test(trimmed) && trimmed.length <= 250) {
      b.chapterNumber = currentChapter;
      b.componentType = "table_caption";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      lastVisualKind = "table";
      continue;
    }

    // Source line
    if (/^(?:source|nguồn)\s*[:：]/i.test(trimmed)) {
      b.chapterNumber = currentChapter;
      b.componentType =
        lastVisualKind === "table" ? "table_source" : "figure_source";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Note line
    if (/^(?:note|ghi\s*chú|chú\s*thích)\s*[:：]/i.test(trimmed)) {
      b.chapterNumber = currentChapter;
      b.componentType =
        lastVisualKind === "table"
          ? "table_note"
          : lastVisualKind === "figure"
          ? "figure_note"
          : "note_content";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // References entries
    if (
      currentSection === "references" ||
      (/^\[\d+\]\s+/.test(trimmed) && trimmed.length > 15)
    ) {
      b.chapterNumber = currentChapter;
      b.componentType = "references";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // TOC / LOF / LOT / LOA content
    if (styleLower.startsWith("toc") || currentSection === "toc") {
      if (b.headingLevel === null && b.inferredHeadingLevel === null) {
        b.componentType = "toc_content";
        b.componentLabel = COMPONENT_LABELS[b.componentType];
        continue;
      }
    }
    if (currentSection === "lof" && b.headingLevel === null && !chapterMatch) {
      b.componentType = "list_of_figures";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }
    if (currentSection === "lot" && b.headingLevel === null && !chapterMatch) {
      b.componentType = "list_of_tables";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }
    if (currentSection === "loa" && b.headingLevel === null && !chapterMatch) {
      b.componentType = "list_of_abbreviations";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Heading 1..6 (by explicit style OR inferred numbering)
    if (b.headingLevel !== null) {
      // Update currentChapter if level 1 numbered heading and no explicit CHAPTER yet
      const numLead = trimmed.match(/^([1-9]\d?)\./);
      if (b.headingLevel === 1 && numLead && currentSection !== "appendix") {
        currentSection = "body";
        if (!currentChapter) currentChapter = numLead[1];
      }
      b.chapterNumber = currentChapter;
      b.componentType = `heading_${b.headingLevel}` as ComponentType;
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      lastVisualKind = null;
      continue;
    }

    if (b.inferredHeadingLevel !== null) {
      const numLead = trimmed.match(/^([1-9]\d?)\./);
      if (b.inferredHeadingLevel === 1 && numLead && currentSection !== "appendix") {
        currentSection = "body";
        if (!currentChapter) currentChapter = numLead[1];
      }
      b.chapterNumber = currentChapter;
      // Mark expected componentType as heading_N so size/font/style rules align cleanly
      b.componentType = `heading_${b.inferredHeadingLevel}` as ComponentType;
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      lastVisualKind = null;
      continue;
    }

    // Code block
    if (
      styleLower.includes("code") ||
      (isMonospaceFont(b.fontFamily) && trimmed.length > 0)
    ) {
      b.chapterNumber = currentChapter;
      b.componentType = "code_block";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Block quote
    if (styleLower.includes("quote")) {
      b.chapterNumber = currentChapter;
      b.componentType = "block_quote";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Lists
    if (b.isListItem) {
      b.chapterNumber = currentChapter;
      b.componentType =
        b.listType === "numbered" ? "numbered_list" : "bullet_list";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Abstract body
    if (currentSection === "abstract") {
      b.componentType = "abstract_content";
      b.componentLabel = COMPONENT_LABELS[b.componentType];
      continue;
    }

    // Default body text
    b.chapterNumber = currentChapter;
    b.componentType = "body_text";
    b.componentLabel = COMPONENT_LABELS[b.componentType];
    if (trimmed.length > 0 && !b.hasImage) {
      lastVisualKind = null;
    }
  }
}

function buildOutline(blocks: ParagraphBlock[]): OutlineNode[] {
  const nodes: OutlineNode[] = [];
  const mainBlocks = blocks.filter((b) => b.partPath === "word/document.xml");

  for (const b of mainBlocks) {
    const trimmed = b.text.trim();
    if (!trimmed) continue;

    let level: number | null = null;
    if (
      b.componentType === "chapter_title" ||
      b.componentType === "appendix_title" ||
      b.componentType === "abstract_title" ||
      b.componentType === "toc_title"
    ) {
      level = 0;
    } else if (b.componentType.startsWith("heading_")) {
      level = Number(b.componentType.replace("heading_", ""));
    }

    if (level !== null) {
      nodes.push({
        id: `outline-${b.blockIndex}`,
        title: trimmed.length > 80 ? trimmed.slice(0, 77) + "..." : trimmed,
        level,
        startBlockIndex: b.blockIndex,
        endBlockIndex: mainBlocks.length > 0 ? mainBlocks[mainBlocks.length - 1].blockIndex : b.blockIndex,
        componentType: b.componentType,
        issueCount: 0,
      });
    }
  }

  // Compute each node's endBlockIndex (stops before next node of same or higher level)
  for (let i = 0; i < nodes.length; i++) {
    for (let j = i + 1; j < nodes.length; j++) {
      if (nodes[j].level <= nodes[i].level) {
        nodes[i].endBlockIndex = nodes[j].startBlockIndex - 1;
        break;
      }
    }
  }

  return nodes;
}

export async function parseDocx(
  buffer: ArrayBuffer,
  fileName: string
): Promise<ParsedDocument> {
  const zip = await JSZip.loadAsync(buffer);
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("File .docx không hợp lệ: thiếu word/document.xml");
  }

  const themeFonts = await parseThemeFonts(zip);
  const { styles, defaultPPr, defaultRPr, normalStyleId } = await parseStyles(
    zip,
    themeFonts
  );
  const numberingMap = await parseNumberingMap(zip);

  const blocks: ParagraphBlock[] = [];
  const tables: TableInfo[] = [];

  const docXmlStr = await docFile.async("string");
  const mainDoc = parseXml(docXmlStr);
  const pageSetups = extractPageSetups(mainDoc);

  // Helper to parse paragraphs in a given XML part
  const parsePart = (xmlDoc: Document, partPath: string) => {
    // Map each <w:p> inside tables to table metadata
    const tableMetaByP = new Map<
      Element,
      {
        tableIndex: number;
        rowIndex: number;
        colIndex: number;
        isHeaderRow: boolean;
      }
    >();

    if (partPath === "word/document.xml") {
      const tblEls = getDescendantsByLocalName(xmlDoc, "tbl");
      tblEls.forEach((tblEl, tblIdx) => {
        const rows = getDirectChildren(tblEl, "tr");
        let hasRepeatHeaderRow = false;
        let rowsAllowBreak = false;
        let maxCols = 0;
        let firstText = "";

        const rowFlags = rows.map((trEl) => {
          const trPr = getDirectChild(trEl, "trPr");
          const tblHeaderEl = trPr ? getDirectChild(trPr, "tblHeader") : null;
          const cantSplitEl = trPr ? getDirectChild(trPr, "cantSplit") : null;
          return {
            hasTblHeader: parseBoolW(tblHeaderEl) === true,
            hasCantSplit: parseBoolW(cantSplitEl) === true,
          };
        });

        // Guard: if Google Docs/Word erroneously tags ALL rows of a multi-row table with tblHeader,
        // only row 0 is treated as the header row.
        const allRowsMarkedHeader =
          rows.length > 1 && rowFlags.every((f) => f.hasTblHeader);

        rows.forEach((trEl, rIdx) => {
          const { hasTblHeader, hasCantSplit } = rowFlags[rIdx];
          const isHeader =
            rIdx === 0 || (!allRowsMarkedHeader && hasTblHeader && rIdx === 1 && rowFlags[0].hasTblHeader);
          if (rIdx === 0 && hasTblHeader) hasRepeatHeaderRow = true;
          if (!hasCantSplit) rowsAllowBreak = true;

          const cells = getDirectChildren(trEl, "tc");
          if (cells.length > maxCols) maxCols = cells.length;

          cells.forEach((tcEl, cIdx) => {
            const cellPs = getDescendantsByLocalName(tcEl, "p");
            for (const p of cellPs) {
              if (!firstText) {
                const t = p.textContent?.trim();
                if (t) firstText = t;
              }
              tableMetaByP.set(p, {
                tableIndex: tblIdx,
                rowIndex: rIdx,
                colIndex: cIdx,
                isHeaderRow: isHeader,
              });
            }
          });
        });

        tables.push({
          tableIndex: tblIdx,
          blockIndex: -1, // populated when first paragraph of table is seen
          rowCount: rows.length,
          colCount: maxCols,
          hasRepeatHeaderRow,
          rowsAllowBreak,
          previewText: firstText.slice(0, 80) || `Bảng #${tblIdx + 1}`,
        });
      });
    }

    const allPs = getDescendantsByLocalName(xmlDoc, "p");

    allPs.forEach((pEl, pIdx) => {
      const pPrEl = getDirectChild(pEl, "pPr");
      const pStyleEl = pPrEl ? getDirectChild(pPrEl, "pStyle") : null;
      const styleId = pStyleEl ? getAttrW(pStyleEl, "val") : null;

      const resolvedStyle = resolveStyleChain(
        styleId,
        styles,
        defaultPPr,
        defaultRPr,
        normalStyleId
      );
      const directPPr = extractPPr(pPrEl);
      const effectivePPr = mergeParaStyle(resolvedStyle.pPr, directPPr);

      const pMarkRPr = pPrEl
        ? extractRPr(getDirectChild(pPrEl, "rPr"), themeFonts)
        : emptyRunStyle();
      const paraBaseRPr = mergeRunStyle(resolvedStyle.rPr, pMarkRPr);

      // Walk direct children of <w:p> to collect runs, hyperlinks, equations
      const runs: RunInfo[] = [];
      let fullText = "";
      let hasImage = false;
      let hasEquation = false;
      let hasManualLineBreak = false;

      const processRunEl = (rEl: Element, isHyperlink: boolean) => {
        const rPrEl = getDirectChild(rEl, "rPr");
        const rStyleEl = rPrEl ? getDirectChild(rPrEl, "rStyle") : null;
        const rStyleId = rStyleEl ? getAttrW(rStyleEl, "val") : null;
        let runBaseRPr = paraBaseRPr;
        if (rStyleId && styles.has(rStyleId)) {
          const rStyleResolved = resolveStyleChain(
            rStyleId,
            styles,
            emptyParaStyle(),
            emptyRunStyle(),
            null
          );
          runBaseRPr = mergeRunStyle(paraBaseRPr, rStyleResolved.rPr);
        }
        const directRPr = extractRPr(rPrEl, themeFonts);
        const effRPr = mergeRunStyle(runBaseRPr, directRPr);

        let runText = "";
        let runHasImage = false;
        let runHasBreak = false;
        let runHasPageBreak = false;

        for (let ci = 0; ci < rEl.childNodes.length; ci++) {
          const child = rEl.childNodes[ci];
          if (child.nodeType !== 1) continue;
          const cel = child as Element;
          const lname = cel.localName;
          if (lname === "t") {
            runText += cel.textContent || "";
          } else if (lname === "tab") {
            runText += "\t";
          } else if (lname === "br") {
            const brType = (getAttrW(cel, "type") || "").toLowerCase();
            if (brType === "page") {
              runHasPageBreak = true;
            } else {
              runHasBreak = true;
              hasManualLineBreak = true;
              runText += "\n";
            }
          } else if (
            lname === "drawing" ||
            lname === "pict" ||
            lname === "object" ||
            lname === "AlternateContent"
          ) {
            if (
              lname !== "AlternateContent" ||
              getDescendantsByLocalName(cel, "drawing").length > 0 ||
              getDescendantsByLocalName(cel, "pict").length > 0
            ) {
              runHasImage = true;
              hasImage = true;
            }
          }
        }

        if (runText || runHasImage || runHasBreak) {
          fullText += runText;
          runs.push({
            index: runs.length,
            text: runText,
            fontFamily: effRPr.fontFamily,
            fontSizePt: effRPr.fontSizePt,
            bold: Boolean(effRPr.bold),
            italic: Boolean(effRPr.italic),
            underline: Boolean(effRPr.underline) || isHyperlink,
            allCaps: Boolean(effRPr.allCaps),
            colorHex: effRPr.colorHex,
            isHyperlink,
            isCode: isMonospaceFont(effRPr.fontFamily),
            hasImage: runHasImage,
            hasBreak: runHasBreak,
            hasPageBreak: runHasPageBreak,
            hasEquation: false,
          });
        }
      };

      for (let i = 0; i < pEl.childNodes.length; i++) {
        const child = pEl.childNodes[i];
        if (child.nodeType !== 1) continue;
        const cel = child as Element;
        if (cel.localName === "r") {
          processRunEl(cel, false);
        } else if (cel.localName === "hyperlink") {
          for (const hr of getDirectChildren(cel, "r")) {
            processRunEl(hr, true);
          }
        } else if (cel.localName === "oMath" || cel.localName === "oMathPara") {
          hasEquation = true;
          const eqText = cel.textContent || "[Equation]";
          fullText += eqText;
          runs.push({
            index: runs.length,
            text: eqText,
            fontFamily: "Cambria Math",
            fontSizePt: paraBaseRPr.fontSizePt ?? 13,
            bold: false,
            italic: false,
            underline: false,
            allCaps: false,
            colorHex: "000000",
            isHyperlink: false,
            isCode: false,
            hasImage: false,
            hasBreak: false,
            hasPageBreak: false,
            hasEquation: true,
          });
        } else if (cel.localName === "sdt" || cel.localName === "ins") {
          // Tracked insertions or structured document tags
          for (const innerR of getDescendantsByLocalName(cel, "r")) {
            processRunEl(innerR, false);
          }
        }
      }

      // Compute dominant font / size / style across text runs
      const textRuns = runs.filter((r) => r.text.trim().length > 0 && !r.hasEquation);
      const fontSet = new Set<string>();
      const sizeSet = new Set<number>();
      let boldCount = 0;
      let italicCount = 0;
      let underlineCount = 0;
      let allCapsCount = 0;
      let dominantColor = textRuns.length > 0 ? "000000" : paraBaseRPr.colorHex || "000000";

      for (const r of textRuns) {
        fontSet.add(r.fontFamily || paraBaseRPr.fontFamily || themeFonts.minorLatin);
        sizeSet.add(r.fontSizePt ?? paraBaseRPr.fontSizePt ?? 11);
        if (r.bold) boldCount++;
        if (r.italic) italicCount++;
        if (r.underline) underlineCount++;
        if (r.allCaps) allCapsCount++;
        const runEffColor = r.colorHex || paraBaseRPr.colorHex || "000000";
        if (runEffColor !== "000000" && !r.isHyperlink && dominantColor === "000000") {
          dominantColor = runEffColor;
        }
      }

      const mixedFonts = Array.from(fontSet);
      const mixedSizes = Array.from(sizeSet);
      const primaryFont =
        mixedFonts[0] || paraBaseRPr.fontFamily || themeFonts.minorLatin;
      const primarySize = mixedSizes[0] ?? paraBaseRPr.fontSizePt ?? 11;

      const allBold = textRuns.length > 0 && boldCount === textRuns.length;
      const allItalic = textRuns.length > 0 && italicCount === textRuns.length;
      const allUnderline =
        textRuns.length > 0 && underlineCount === textRuns.length;
      const allCaps =
        (textRuns.length > 0 && allCapsCount === textRuns.length) ||
        (fullText.trim().length > 0 &&
          fullText.trim() === fullText.trim().toUpperCase() &&
          /[A-ZÀ-Ỹ]/.test(fullText));

      const headingLevel = detectHeadingLevelFromStyle(
        styleId,
        resolvedStyle.styleName,
        effectivePPr.outlineLvl
      );
      const inferredHeadingLevel =
        partPath === "word/document.xml" && !tableMetaByP.has(pEl)
          ? inferHeadingLevelFromText(fullText)
          : null;

      let listType: "bullet" | "numbered" | null = null;
      if (effectivePPr.numId) {
        listType =
          numberingMap.get(
            `${effectivePPr.numId}:${effectivePPr.ilvl || "0"}`
          ) || "bullet";
      }

      const tblMeta = tableMetaByP.get(pEl);
      const blockIndex = blocks.length;
      if (tblMeta && tables[tblMeta.tableIndex].blockIndex === -1) {
        tables[tblMeta.tableIndex].blockIndex = blockIndex;
      }

      blocks.push({
        blockIndex,
        paragraphIndex: pIdx,
        partPath,
        text: fullText,
        styleId,
        styleName: resolvedStyle.styleName,
        headingLevel,
        inferredHeadingLevel,
        componentType: "body_text",
        componentLabel: COMPONENT_LABELS.body_text,
        fontFamily: primaryFont,
        mixedFonts,
        fontSizePt: primarySize,
        mixedSizes,
        bold: allBold,
        mixedBold: boldCount > 0 && boldCount < textRuns.length,
        italic: allItalic,
        mixedItalic: italicCount > 0 && italicCount < textRuns.length,
        uppercase: allCaps,
        underline: allUnderline,
        colorHex: dominantColor,
        alignment: effectivePPr.alignment || "left",
        lineSpacing: effectivePPr.lineSpacing,
        spaceBeforePt: effectivePPr.spaceBeforePt,
        spaceAfterPt: effectivePPr.spaceAfterPt,
        firstLineIndentCm: effectivePPr.firstLineIndentCm,
        leftIndentCm: effectivePPr.leftIndentCm,
        hangingIndentCm: effectivePPr.hangingIndentCm,
        keepNext: Boolean(effectivePPr.keepNext),
        keepLines: Boolean(effectivePPr.keepLines),
        widowControl: effectivePPr.widowControl !== false,
        pageBreakBefore: Boolean(effectivePPr.pageBreakBefore),
        hasImage,
        hasEquation,
        hasManualLineBreak,
        isListItem: Boolean(effectivePPr.numId),
        listType,
        inTable: Boolean(tblMeta),
        tableIndex: tblMeta ? tblMeta.tableIndex : null,
        tableRowIndex: tblMeta ? tblMeta.rowIndex : null,
        tableColIndex: tblMeta ? tblMeta.colIndex : null,
        isTableHeaderRow: tblMeta ? tblMeta.isHeaderRow : false,
        chapterNumber: null,
        runs,
      });
    });
  };

  // Parse main body
  parsePart(mainDoc, "word/document.xml");

  // Parse headers, footers, footnotes, endnotes if present
  const extraParts = Object.keys(zip.files).filter(
    (name) =>
      /^word\/(?:header\d+|footer\d+|footnotes|endnotes)\.xml$/i.test(name) &&
      !zip.files[name].dir
  );
  for (const partName of extraParts) {
    try {
      const xmlStr = await zip.files[partName].async("string");
      const xmlDoc = parseXml(xmlStr);
      parsePart(xmlDoc, partName);
    } catch {
      // ignore malformed extra parts
    }
  }

  // Classify every block into its canonical academic component type
  classifyBlocks(blocks);

  const outline = buildOutline(blocks);

  const mainBlocks = blocks.filter((b) => b.partPath === "word/document.xml");
  const wordCount = mainBlocks.reduce((acc, b) => {
    const words = b.text.trim().split(/\s+/).filter(Boolean);
    return acc + words.length;
  }, 0);

  return {
    fileName,
    blocks,
    tables,
    pageSetups,
    outline,
    stats: {
      paragraphCount: mainBlocks.filter((b) => b.text.trim().length > 0 || b.hasImage).length,
      headingCount: mainBlocks.filter(
        (b) => b.headingLevel !== null || b.componentType === "chapter_title"
      ).length,
      imageCount: mainBlocks.filter((b) => b.hasImage).length,
      tableCount: tables.length,
      wordCount,
    },
  };
}
