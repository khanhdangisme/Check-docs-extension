import JSZip from "jszip";
import { ComponentRule, FixAction, FormatPreset } from "../types";
import {
  PPR_ORDER,
  RPR_ORDER,
  SECTPR_ORDER,
  XML_NS,
  cmToTwips,
  createWElement,
  getAttrW,
  getDescendantsByLocalName,
  getDirectChild,
  getDirectChildren,
  getOrCreateChild,
  mapAlignmentToJc,
  multiplierToLineVal,
  parseXml,
  ptToHalfPoints,
  ptToTwips,
  removeAttrW,
  removeDirectChild,
  serializeXml,
  setAttrW,
} from "./ooxmlUtils";

const MONOSPACE_FONTS = new Set([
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
]);

function ensurePPr(doc: Document, pEl: Element): Element {
  const existing = getDirectChild(pEl, "pPr");
  if (existing) return existing;
  const pPr = createWElement(doc, "pPr");
  pEl.insertBefore(pPr, pEl.firstChild);
  return pPr;
}

function ensureRPr(doc: Document, rEl: Element): Element {
  const existing = getDirectChild(rEl, "rPr");
  if (existing) return existing;
  const rPr = createWElement(doc, "rPr");
  rEl.insertBefore(rPr, rEl.firstChild);
  return rPr;
}

function getParagraphRuns(pEl: Element): Element[] {
  const runs: Element[] = [];
  for (let i = 0; i < pEl.childNodes.length; i++) {
    const child = pEl.childNodes[i];
    if (child.nodeType !== 1) continue;
    const cel = child as Element;
    if (cel.localName === "r") {
      runs.push(cel);
    } else if (cel.localName === "hyperlink") {
      for (const hr of getDirectChildren(cel, "r")) {
        runs.push(hr);
      }
    }
  }
  return runs;
}

function isRunMonospace(rEl: Element): boolean {
  const rPr = getDirectChild(rEl, "rPr");
  const rFonts = rPr ? getDirectChild(rPr, "rFonts") : null;
  if (!rFonts) return false;
  const font = (
    getAttrW(rFonts, "ascii") ||
    getAttrW(rFonts, "hAnsi") ||
    ""
  )
    .trim()
    .toLowerCase();
  return MONOSPACE_FONTS.has(font);
}

function applyRPrFont(doc: Document, rPr: Element, fontFamily: string): void {
  const rFonts = getOrCreateChild(doc, rPr, "rFonts", RPR_ORDER);
  setAttrW(rFonts, "ascii", fontFamily);
  setAttrW(rFonts, "hAnsi", fontFamily);
  setAttrW(rFonts, "cs", fontFamily);
  setAttrW(rFonts, "eastAsia", fontFamily);
  removeAttrW(rFonts, "asciiTheme");
  removeAttrW(rFonts, "hAnsiTheme");
  removeAttrW(rFonts, "cstheme");
  removeAttrW(rFonts, "eastAsiaTheme");
}

function applyRPrSize(doc: Document, rPr: Element, sizePt: number): void {
  const halfPt = String(ptToHalfPoints(sizePt));
  const sz = getOrCreateChild(doc, rPr, "sz", RPR_ORDER);
  setAttrW(sz, "val", halfPt);
  const szCs = getOrCreateChild(doc, rPr, "szCs", RPR_ORDER);
  setAttrW(szCs, "val", halfPt);
}

function applyRPrBool(
  doc: Document,
  rPr: Element,
  tagName: "b" | "bCs" | "i" | "iCs" | "caps",
  enabled: boolean
): void {
  const el = getOrCreateChild(doc, rPr, tagName, RPR_ORDER);
  if (enabled) {
    removeAttrW(el, "val");
  } else {
    setAttrW(el, "val", "0");
  }
}

function applyRPrColor(doc: Document, rPr: Element, hex: string): void {
  const color = getOrCreateChild(doc, rPr, "color", RPR_ORDER);
  setAttrW(color, "val", hex.replace(/^#/, "").toUpperCase());
  removeAttrW(color, "themeColor");
  removeAttrW(color, "themeShade");
  removeAttrW(color, "themeTint");
}

function applyRPrUnderline(
  doc: Document,
  rPr: Element,
  underline: boolean
): void {
  const u = getOrCreateChild(doc, rPr, "u", RPR_ORDER);
  setAttrW(u, "val", underline ? "single" : "none");
}

function ensureStyleExists(
  stylesDoc: Document | null,
  expectedStyleName: string,
  rule?: ComponentRule
): string {
  const canonicalId = expectedStyleName.replace(/\s+/g, "");
  if (!stylesDoc) return canonicalId;

  const existingStyles = getDescendantsByLocalName(stylesDoc, "style");
  for (const s of existingStyles) {
    const sid = getAttrW(s, "styleId") || "";
    const nameEl = getDirectChild(s, "name");
    const nameVal = (nameEl ? getAttrW(nameEl, "val") : "") || "";
    if (
      nameVal.toLowerCase() === expectedStyleName.toLowerCase() ||
      sid.toLowerCase() === canonicalId.toLowerCase()
    ) {
      return sid;
    }
  }

  // Create style definition if missing
  const styleEl = createWElement(stylesDoc, "style");
  setAttrW(styleEl, "type", "paragraph");
  setAttrW(styleEl, "styleId", canonicalId);

  const nameEl = createWElement(stylesDoc, "name");
  setAttrW(nameEl, "val", expectedStyleName.toLowerCase());
  styleEl.appendChild(nameEl);

  const basedOn = createWElement(stylesDoc, "basedOn");
  setAttrW(basedOn, "val", "Normal");
  styleEl.appendChild(basedOn);

  const next = createWElement(stylesDoc, "next");
  setAttrW(next, "val", "Normal");
  styleEl.appendChild(next);

  const qFormat = createWElement(stylesDoc, "qFormat");
  styleEl.appendChild(qFormat);

  const headingMatch = expectedStyleName.match(/^heading\s*([1-6])$/i);
  const pPr = createWElement(stylesDoc, "pPr");
  if (headingMatch) {
    const keepNext = createWElement(stylesDoc, "keepNext");
    pPr.appendChild(keepNext);
    const keepLines = createWElement(stylesDoc, "keepLines");
    pPr.appendChild(keepLines);
    const outlineLvl = createWElement(stylesDoc, "outlineLvl");
    setAttrW(outlineLvl, "val", String(Number(headingMatch[1]) - 1));
    pPr.appendChild(outlineLvl);
  }
  if (rule) {
    const spacing = createWElement(stylesDoc, "spacing");
    if (rule.spaceBeforePt !== undefined) {
      setAttrW(spacing, "before", String(ptToTwips(rule.spaceBeforePt)));
    }
    if (rule.spaceAfterPt !== undefined) {
      setAttrW(spacing, "after", String(ptToTwips(rule.spaceAfterPt)));
    }
    if (rule.lineSpacing !== undefined) {
      setAttrW(spacing, "line", String(multiplierToLineVal(rule.lineSpacing)));
      setAttrW(spacing, "lineRule", "auto");
    }
    pPr.appendChild(spacing);
  }
  styleEl.appendChild(pPr);

  if (rule) {
    const rPr = createWElement(stylesDoc, "rPr");
    applyRPrFont(stylesDoc, rPr, rule.fontFamily);
    applyRPrSize(stylesDoc, rPr, rule.fontSizePt);
    if (rule.bold) {
      applyRPrBool(stylesDoc, rPr, "b", true);
      applyRPrBool(stylesDoc, rPr, "bCs", true);
    }
    if (rule.italic) {
      applyRPrBool(stylesDoc, rPr, "i", true);
      applyRPrBool(stylesDoc, rPr, "iCs", true);
    }
    if (rule.fontColorHex) {
      applyRPrColor(stylesDoc, rPr, rule.fontColorHex);
    }
    styleEl.appendChild(rPr);
  }

  stylesDoc.documentElement.appendChild(styleEl);
  return canonicalId;
}

function setParagraphAlignment(
  doc: Document,
  pEl: Element,
  alignment: "left" | "center" | "right" | "justify" | "inherit"
): void {
  if (alignment === "inherit") return;
  const pPr = ensurePPr(doc, pEl);
  const jc = getOrCreateChild(doc, pPr, "jc", PPR_ORDER);
  setAttrW(jc, "val", mapAlignmentToJc(alignment));
}

function setParagraphLineSpacing(
  doc: Document,
  pEl: Element,
  lineSpacing: number
): void {
  const pPr = ensurePPr(doc, pEl);
  const spacing = getOrCreateChild(doc, pPr, "spacing", PPR_ORDER);
  setAttrW(spacing, "line", String(multiplierToLineVal(lineSpacing)));
  setAttrW(spacing, "lineRule", "auto");
}

function setParagraphBeforeAfter(
  doc: Document,
  pEl: Element,
  beforePt?: number,
  afterPt?: number
): void {
  const pPr = ensurePPr(doc, pEl);
  const spacing = getOrCreateChild(doc, pPr, "spacing", PPR_ORDER);
  if (beforePt !== undefined) {
    setAttrW(spacing, "before", String(ptToTwips(beforePt)));
    removeAttrW(spacing, "beforeAutospacing");
  }
  if (afterPt !== undefined) {
    setAttrW(spacing, "after", String(ptToTwips(afterPt)));
    removeAttrW(spacing, "afterAutospacing");
  }
}

function setParagraphIndent(
  doc: Document,
  pEl: Element,
  opts: {
    firstLineCm?: number;
    leftCm?: number;
    hangingCm?: number;
  }
): void {
  const pPr = ensurePPr(doc, pEl);
  const ind = getOrCreateChild(doc, pPr, "ind", PPR_ORDER);
  if (opts.firstLineCm !== undefined) {
    removeAttrW(ind, "hanging");
    if (opts.firstLineCm === 0) {
      setAttrW(ind, "firstLine", "0");
    } else {
      setAttrW(ind, "firstLine", String(cmToTwips(opts.firstLineCm)));
    }
  }
  if (opts.hangingCm !== undefined && opts.hangingCm > 0) {
    removeAttrW(ind, "firstLine");
    setAttrW(ind, "hanging", String(cmToTwips(opts.hangingCm)));
  }
  if (opts.leftCm !== undefined) {
    setAttrW(ind, "left", String(cmToTwips(opts.leftCm)));
    removeAttrW(ind, "start");
  }
}

function applyFullComponentRuleToParagraph(
  doc: Document,
  pEl: Element,
  rule: ComponentRule,
  preserveInlineCode = true
): void {
  const pPr = ensurePPr(doc, pEl);
  const pRPr = getOrCreateChild(doc, pPr, "rPr", PPR_ORDER);
  applyRPrFont(doc, pRPr, rule.fontFamily);
  applyRPrSize(doc, pRPr, rule.fontSizePt);
  applyRPrBool(doc, pRPr, "b", rule.bold);
  applyRPrBool(doc, pRPr, "bCs", rule.bold);
  applyRPrBool(doc, pRPr, "i", rule.italic);
  applyRPrBool(doc, pRPr, "iCs", rule.italic);
  if (rule.uppercase) {
    applyRPrBool(doc, pRPr, "caps", true);
  }
  if (rule.fontColorHex) {
    applyRPrColor(doc, pRPr, rule.fontColorHex);
  }

  for (const rEl of getParagraphRuns(pEl)) {
    if (preserveInlineCode && isRunMonospace(rEl) && rule.id === "body_text") {
      continue;
    }
    const rPr = ensureRPr(doc, rEl);
    applyRPrFont(doc, rPr, rule.fontFamily);
    applyRPrSize(doc, rPr, rule.fontSizePt);
    applyRPrBool(doc, rPr, "b", rule.bold);
    applyRPrBool(doc, rPr, "bCs", rule.bold);
    applyRPrBool(doc, rPr, "i", rule.italic);
    applyRPrBool(doc, rPr, "iCs", rule.italic);
    if (rule.uppercase) {
      applyRPrBool(doc, rPr, "caps", true);
      for (const tEl of getDirectChildren(rEl, "t")) {
        if (tEl.textContent) {
          tEl.textContent = tEl.textContent.toUpperCase();
        }
      }
    }
    if (rule.fontColorHex) {
      applyRPrColor(doc, rPr, rule.fontColorHex);
    }
  }

  if (rule.alignment !== "inherit") {
    setParagraphAlignment(doc, pEl, rule.alignment);
  }
  if (rule.lineSpacing !== undefined) {
    setParagraphLineSpacing(doc, pEl, rule.lineSpacing);
  }
  if (rule.spaceBeforePt !== undefined || rule.spaceAfterPt !== undefined) {
    setParagraphBeforeAfter(doc, pEl, rule.spaceBeforePt, rule.spaceAfterPt);
  }
  if (
    rule.firstLineIndentCm !== undefined ||
    rule.leftIndentCm !== undefined ||
    rule.hangingIndentCm !== undefined
  ) {
    setParagraphIndent(doc, pEl, {
      firstLineCm: rule.firstLineIndentCm,
      leftCm: rule.leftIndentCm,
      hangingCm: rule.hangingIndentCm,
    });
  }
}

function replaceEmDashInParagraph(pEl: Element): void {
  const tEls = getDescendantsByLocalName(pEl, "t");
  for (const tEl of tEls) {
    const orig = tEl.textContent || "";
    if (!/[—–]/.test(orig)) continue;
    // Normalize em-dash / en-dash to hyphen "-"
    // If surrounded by word chars without spaces like "hệ thống—cụ thể", turn into "hệ thống - cụ thể"
    // If already spaced " — ", turn into " - "
    // If numeric range "2020–2026" or "1–5", turn into "2020-2026"
    let updated = orig
      .replace(/(\d)\s*[—–]\s*(\d)/g, "$1-$2")
      .replace(/\s*[—–]\s*/g, " - ");
    // Preserve leading/trailing space if original had it or didn't
    if (!orig.startsWith(" ") && updated.startsWith(" - ")) {
      // Only trim leading space if the dash was literally at index 0
      if (/^[—–]/.test(orig)) {
        updated = updated.replace(/^ - /, "- ");
      }
    }
    tEl.textContent = updated;
    if (updated.startsWith(" ") || updated.endsWith(" ")) {
      tEl.setAttributeNS(XML_NS, "xml:space", "preserve");
    }
  }
}

function fixManualSpacesInParagraph(pEl: Element): void {
  const tEls = getDescendantsByLocalName(pEl, "t");
  for (const tEl of tEls) {
    const orig = tEl.textContent || "";
    if (/ {3,}/.test(orig)) {
      const updated = orig.replace(/ {3,}/g, " ");
      tEl.textContent = updated;
      if (updated.startsWith(" ") || updated.endsWith(" ")) {
        tEl.setAttributeNS(XML_NS, "xml:space", "preserve");
      }
    }
  }
}

function fixManualLineBreaksInParagraph(doc: Document, pEl: Element): void {
  const brEls = getDescendantsByLocalName(pEl, "br");
  for (const br of brEls) {
    const brType = (getAttrW(br, "type") || "").toLowerCase();
    if (brType === "page" || brType === "column") continue;
    const parent = br.parentNode;
    if (parent) {
      const t = createWElement(doc, "t");
      t.setAttributeNS(XML_NS, "xml:space", "preserve");
      t.textContent = " ";
      parent.replaceChild(t, br);
    }
  }
}

function rewriteCaptionRuns(
  doc: Document,
  pEl: Element,
  prefixText: string,
  captionText: string,
  numberRule: ComponentRule,
  captionRule: ComponentRule
): void {
  // Remove existing <w:r> and <w:hyperlink> direct children while preserving <w:pPr>, bookmarks, etc.
  const toRemove: Element[] = [];
  for (let i = 0; i < pEl.childNodes.length; i++) {
    const child = pEl.childNodes[i];
    if (child.nodeType === 1) {
      const el = child as Element;
      if (el.localName === "r" || el.localName === "hyperlink") {
        toRemove.push(el);
      }
    }
  }
  for (const el of toRemove) {
    pEl.removeChild(el);
  }

  // Run 1: Figure/Table Number (Bold)
  const r1 = createWElement(doc, "r");
  const rPr1 = createWElement(doc, "rPr");
  applyRPrFont(doc, rPr1, numberRule.fontFamily);
  applyRPrSize(doc, rPr1, numberRule.fontSizePt);
  applyRPrBool(doc, rPr1, "b", numberRule.bold);
  applyRPrBool(doc, rPr1, "bCs", numberRule.bold);
  applyRPrBool(doc, rPr1, "i", numberRule.italic);
  applyRPrBool(doc, rPr1, "iCs", numberRule.italic);
  applyRPrColor(doc, rPr1, numberRule.fontColorHex || "000000");
  r1.appendChild(rPr1);

  const t1 = createWElement(doc, "t");
  t1.setAttributeNS(XML_NS, "xml:space", "preserve");
  t1.textContent = captionText ? `${prefixText} ` : prefixText;
  r1.appendChild(t1);
  pEl.appendChild(r1);

  // Run 2: Caption Description (Regular)
  if (captionText) {
    const r2 = createWElement(doc, "r");
    const rPr2 = createWElement(doc, "rPr");
    applyRPrFont(doc, rPr2, captionRule.fontFamily);
    applyRPrSize(doc, rPr2, captionRule.fontSizePt);
    applyRPrBool(doc, rPr2, "b", captionRule.bold);
    applyRPrBool(doc, rPr2, "bCs", captionRule.bold);
    applyRPrBool(doc, rPr2, "i", captionRule.italic);
    applyRPrBool(doc, rPr2, "iCs", captionRule.italic);
    applyRPrColor(doc, rPr2, captionRule.fontColorHex || "000000");
    r2.appendChild(rPr2);

    const t2 = createWElement(doc, "t");
    t2.setAttributeNS(XML_NS, "xml:space", "preserve");
    t2.textContent = captionText;
    r2.appendChild(t2);
    pEl.appendChild(r2);
  }

  setParagraphAlignment(doc, pEl, captionRule.alignment);
  if (captionRule.lineSpacing !== undefined) {
    setParagraphLineSpacing(doc, pEl, captionRule.lineSpacing);
  }
  setParagraphBeforeAfter(
    doc,
    pEl,
    captionRule.spaceBeforePt ?? 6,
    captionRule.spaceAfterPt ?? 6
  );
  setParagraphIndent(doc, pEl, { firstLineCm: 0, leftCm: 0 });
}

export async function applyDocxFixes(
  buffer: ArrayBuffer,
  actions: FixAction[],
  preset: FormatPreset
): Promise<ArrayBuffer> {
  if (actions.length === 0) return buffer;

  const zip = await JSZip.loadAsync(buffer);
  const loadedDocs = new Map<string, Document>();
  const modifiedParts = new Set<string>();

  const loadXmlPart = async (partPath: string): Promise<Document | null> => {
    if (loadedDocs.has(partPath)) return loadedDocs.get(partPath)!;
    const f = zip.file(partPath);
    if (!f) return null;
    const xmlStr = await f.async("string");
    const doc = parseXml(xmlStr);
    loadedDocs.set(partPath, doc);
    return doc;
  };

  const stylesDoc = await loadXmlPart("word/styles.xml");

  for (const action of actions) {
    const doc = await loadXmlPart(action.targetPart);
    if (!doc) continue;

    if (action.type === "fix_page_setup") {
      const sectPrs = getDescendantsByLocalName(doc, "sectPr");
      const targetSect =
        sectPrs[action.sectionIndex ?? 0] ?? sectPrs[sectPrs.length - 1];
      if (!targetSect) continue;

      const ps = preset.pageSetup;
      const pgSz = getOrCreateChild(doc, targetSect, "pgSz", SECTPR_ORDER);
      const wTwips =
        ps.orientation === "landscape"
          ? cmToTwips(ps.heightCm)
          : cmToTwips(ps.widthCm);
      const hTwips =
        ps.orientation === "landscape"
          ? cmToTwips(ps.widthCm)
          : cmToTwips(ps.heightCm);
      setAttrW(pgSz, "w", String(wTwips));
      setAttrW(pgSz, "h", String(hTwips));
      if (ps.orientation === "landscape") {
        setAttrW(pgSz, "orient", "landscape");
      } else {
        removeAttrW(pgSz, "orient");
      }

      const pgMar = getOrCreateChild(doc, targetSect, "pgMar", SECTPR_ORDER);
      setAttrW(pgMar, "left", String(cmToTwips(ps.marginLeftCm)));
      setAttrW(pgMar, "right", String(cmToTwips(ps.marginRightCm)));
      setAttrW(pgMar, "top", String(cmToTwips(ps.marginTopCm)));
      setAttrW(pgMar, "bottom", String(cmToTwips(ps.marginBottomCm)));
      setAttrW(pgMar, "header", String(cmToTwips(ps.headerDistanceCm)));
      setAttrW(pgMar, "footer", String(cmToTwips(ps.footerDistanceCm)));
      modifiedParts.add(action.targetPart);
      continue;
    }

    if (action.type === "fix_page_background") {
      const bgEl = getDirectChild(doc.documentElement, "background");
      if (bgEl) {
        setAttrW(
          bgEl,
          "color",
          preset.pageSetup.pageBackgroundHex.replace(/^#/, "").toUpperCase()
        );
        modifiedParts.add(action.targetPart);
      }
      continue;
    }

    if (action.type === "fix_table_settings") {
      const tbls = getDescendantsByLocalName(doc, "tbl");
      const tbl = tbls[action.tableIndex ?? 0];
      if (!tbl) continue;
      const rows = getDirectChildren(tbl, "tr");
      rows.forEach((tr, rIdx) => {
        const trPr = getOrCreateChild(doc, tr, "trPr");
        if (tr.firstChild !== trPr) {
          tr.insertBefore(trPr, tr.firstChild);
        }
        getOrCreateChild(doc, trPr, "cantSplit");
        if (rIdx === 0) {
          getOrCreateChild(doc, trPr, "tblHeader");
        }
      });
      modifiedParts.add(action.targetPart);
      continue;
    }

    // Paragraph-level actions
    if (action.paragraphIndex === undefined) continue;
    const allPs = getDescendantsByLocalName(doc, "p");
    const pEl = allPs[action.paragraphIndex];
    if (!pEl) continue;

    const payload = action.payload || {};

    switch (action.type) {
      case "set_paragraph_style": {
        const expectedStyleName = String(payload.expectedStyleName || "Heading 1");
        const componentId = payload.componentType as keyof FormatPreset["components"] | undefined;
        const rule = componentId ? preset.components[componentId] : undefined;
        const styleId = ensureStyleExists(stylesDoc, expectedStyleName, rule);
        if (stylesDoc) modifiedParts.add("word/styles.xml");

        const pPr = ensurePPr(doc, pEl);
        const pStyle = getOrCreateChild(doc, pPr, "pStyle", PPR_ORDER);
        setAttrW(pStyle, "val", styleId);
        // Remove conflicting direct outlineLvl so style controls outline cleanly
        removeDirectChild(pPr, "outlineLvl");

        if (rule) {
          applyFullComponentRuleToParagraph(doc, pEl, rule, true);
          if (expectedStyleName.toLowerCase().startsWith("heading")) {
            getOrCreateChild(doc, pPr, "keepNext", PPR_ORDER);
            getOrCreateChild(doc, pPr, "keepLines", PPR_ORDER);
          }
        }
        modifiedParts.add(action.targetPart);
        break;
      }

      case "replace_em_dash": {
        replaceEmDashInParagraph(pEl);
        modifiedParts.add(action.targetPart);
        break;
      }

      case "fix_image_in_heading": {
        const normalId = ensureStyleExists(stylesDoc, "Normal", preset.components.body_text);
        if (stylesDoc) modifiedParts.add("word/styles.xml");

        const pPr = ensurePPr(doc, pEl);
        const pStyle = getOrCreateChild(doc, pPr, "pStyle", PPR_ORDER);
        setAttrW(pStyle, "val", normalId);
        removeDirectChild(pPr, "outlineLvl");
        removeDirectChild(pPr, "keepNext");
        removeDirectChild(pPr, "keepLines");
        setParagraphAlignment(doc, pEl, "center");
        setParagraphLineSpacing(doc, pEl, 1.0);
        setParagraphBeforeAfter(doc, pEl, 6, 6);
        setParagraphIndent(doc, pEl, { firstLineCm: 0, leftCm: 0 });
        modifiedParts.add(action.targetPart);
        break;
      }

      case "fix_figure_table_number":
      case "fix_caption_style_split": {
        const kind = payload.kind === "table" ? "table" : "figure";
        const newPrefix = String(payload.newPrefix || "");
        const captionBody = String(payload.captionBody || "");
        const numRule =
          kind === "table"
            ? preset.components.table_number
            : preset.components.figure_number;
        const capRule =
          kind === "table"
            ? preset.components.table_caption
            : preset.components.figure_caption;

        rewriteCaptionRuns(doc, pEl, newPrefix, captionBody, numRule, capRule);
        if (kind === "table") {
          const pPr = ensurePPr(doc, pEl);
          getOrCreateChild(doc, pPr, "keepNext", PPR_ORDER);
        }
        modifiedParts.add(action.targetPart);
        break;
      }

      case "set_font_family": {
        const fontFamily = String(payload.fontFamily || preset.pageSetup.defaultFont);
        const preserveInlineCode = payload.preserveInlineCode !== false;
        const pPr = ensurePPr(doc, pEl);
        const pRPr = getOrCreateChild(doc, pPr, "rPr", PPR_ORDER);
        applyRPrFont(doc, pRPr, fontFamily);
        for (const rEl of getParagraphRuns(pEl)) {
          if (preserveInlineCode && isRunMonospace(rEl)) continue;
          const rPr = ensureRPr(doc, rEl);
          applyRPrFont(doc, rPr, fontFamily);
        }
        modifiedParts.add(action.targetPart);
        break;
      }

      case "set_font_size": {
        const fontSizePt = Number(payload.fontSizePt || preset.pageSetup.defaultFontSizePt);
        const preserveInlineCode = payload.preserveInlineCode !== false;
        const pPr = ensurePPr(doc, pEl);
        const pRPr = getOrCreateChild(doc, pPr, "rPr", PPR_ORDER);
        applyRPrSize(doc, pRPr, fontSizePt);
        for (const rEl of getParagraphRuns(pEl)) {
          if (preserveInlineCode && isRunMonospace(rEl)) continue;
          const rPr = ensureRPr(doc, rEl);
          applyRPrSize(doc, rPr, fontSizePt);
        }
        modifiedParts.add(action.targetPart);
        break;
      }

      case "set_font_style": {
        const bold = Boolean(payload.bold);
        const italic = Boolean(payload.italic);
        const uppercase = Boolean(payload.uppercase);
        const underline = payload.underline !== undefined ? Boolean(payload.underline) : undefined;

        const pPr = ensurePPr(doc, pEl);
        const pRPr = getOrCreateChild(doc, pPr, "rPr", PPR_ORDER);
        applyRPrBool(doc, pRPr, "b", bold);
        applyRPrBool(doc, pRPr, "bCs", bold);
        applyRPrBool(doc, pRPr, "i", italic);
        applyRPrBool(doc, pRPr, "iCs", italic);
        if (uppercase) applyRPrBool(doc, pRPr, "caps", true);
        if (underline !== undefined) applyRPrUnderline(doc, pRPr, underline);

        for (const rEl of getParagraphRuns(pEl)) {
          const rPr = ensureRPr(doc, rEl);
          applyRPrBool(doc, rPr, "b", bold);
          applyRPrBool(doc, rPr, "bCs", bold);
          applyRPrBool(doc, rPr, "i", italic);
          applyRPrBool(doc, rPr, "iCs", italic);
          if (uppercase) {
            applyRPrBool(doc, rPr, "caps", true);
            for (const tEl of getDirectChildren(rEl, "t")) {
              if (tEl.textContent) {
                tEl.textContent = tEl.textContent.toUpperCase();
              }
            }
          }
          if (underline !== undefined) applyRPrUnderline(doc, rPr, underline);
        }
        modifiedParts.add(action.targetPart);
        break;
      }

      case "set_font_color": {
        const hex = String(payload.colorHex || preset.pageSetup.fontColorHex);
        const pPr = ensurePPr(doc, pEl);
        const pRPr = getOrCreateChild(doc, pPr, "rPr", PPR_ORDER);
        applyRPrColor(doc, pRPr, hex);
        for (const rEl of getParagraphRuns(pEl)) {
          const rPr = ensureRPr(doc, rEl);
          applyRPrColor(doc, rPr, hex);
        }
        modifiedParts.add(action.targetPart);
        break;
      }

      case "set_alignment": {
        const alignment = (payload.alignment as "left" | "center" | "right" | "justify") || "justify";
        setParagraphAlignment(doc, pEl, alignment);
        modifiedParts.add(action.targetPart);
        break;
      }

      case "set_line_spacing": {
        const lineSpacing = Number(payload.lineSpacing || preset.pageSetup.defaultLineSpacing);
        setParagraphLineSpacing(doc, pEl, lineSpacing);
        modifiedParts.add(action.targetPart);
        break;
      }

      case "set_paragraph_spacing": {
        const beforePt =
          payload.spaceBeforePt !== undefined ? Number(payload.spaceBeforePt) : undefined;
        const afterPt =
          payload.spaceAfterPt !== undefined ? Number(payload.spaceAfterPt) : undefined;
        setParagraphBeforeAfter(doc, pEl, beforePt, afterPt);
        modifiedParts.add(action.targetPart);
        break;
      }

      case "set_indent": {
        setParagraphIndent(doc, pEl, {
          firstLineCm:
            payload.firstLineIndentCm !== undefined
              ? Number(payload.firstLineIndentCm)
              : undefined,
          leftCm:
            payload.leftIndentCm !== undefined
              ? Number(payload.leftIndentCm)
              : undefined,
          hangingCm:
            payload.hangingIndentCm !== undefined
              ? Number(payload.hangingIndentCm)
              : undefined,
        });
        modifiedParts.add(action.targetPart);
        break;
      }

      case "set_keep_with_next": {
        const pPr = ensurePPr(doc, pEl);
        getOrCreateChild(doc, pPr, "keepNext", PPR_ORDER);
        if (payload.keepLines) {
          getOrCreateChild(doc, pPr, "keepLines", PPR_ORDER);
        }
        modifiedParts.add(action.targetPart);
        break;
      }

      case "set_widow_control": {
        const pPr = ensurePPr(doc, pEl);
        const w = getOrCreateChild(doc, pPr, "widowControl", PPR_ORDER);
        removeAttrW(w, "val");
        modifiedParts.add(action.targetPart);
        break;
      }

      case "set_page_break_before": {
        const pPr = ensurePPr(doc, pEl);
        getOrCreateChild(doc, pPr, "pageBreakBefore", PPR_ORDER);
        modifiedParts.add(action.targetPart);
        break;
      }

      case "fix_manual_spaces": {
        fixManualSpacesInParagraph(pEl);
        modifiedParts.add(action.targetPart);
        break;
      }

      case "fix_manual_line_breaks": {
        fixManualLineBreaksInParagraph(doc, pEl);
        modifiedParts.add(action.targetPart);
        break;
      }
    }
  }

  for (const partPath of modifiedParts) {
    const doc = loadedDocs.get(partPath);
    if (doc) {
      zip.file(partPath, serializeXml(doc));
    }
  }

  return await zip.generateAsync({
    type: "arraybuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
}
