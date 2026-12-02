export const W_NS =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const M_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/math";
export const A_NS =
  "http://schemas.openxmlformats.org/drawingml/2006/main";
export const XML_NS = "http://www.w3.org/XML/1998/namespace";

export const TWIPS_PER_PT = 20;
export const TWIPS_PER_CM = 566.929133858; // 1440 / 2.54

export function twipsToCm(twips: number): number {
  return Math.round((twips / TWIPS_PER_CM) * 100) / 100;
}

export function cmToTwips(cm: number): number {
  return Math.round(cm * TWIPS_PER_CM);
}

export function twipsToPt(twips: number): number {
  return Math.round((twips / TWIPS_PER_PT) * 10) / 10;
}

export function ptToTwips(pt: number): number {
  return Math.round(pt * TWIPS_PER_PT);
}

export function halfPointsToPt(halfPt: number): number {
  return Math.round((halfPt / 2) * 10) / 10;
}

export function ptToHalfPoints(pt: number): number {
  return Math.round(pt * 2);
}

export function lineValToMultiplier(lineVal: number): number {
  return Math.round((lineVal / 240) * 100) / 100;
}

export function multiplierToLineVal(mult: number): number {
  return Math.round(mult * 240);
}

export function getAttrW(el: Element | null, localAttrName: string): string | null {
  if (!el) return null;
  return (
    el.getAttributeNS(W_NS, localAttrName) ??
    el.getAttribute(`w:${localAttrName}`) ??
    el.getAttribute(localAttrName)
  );
}

export function setAttrW(el: Element, localAttrName: string, value: string): void {
  el.setAttributeNS(W_NS, `w:${localAttrName}`, value);
}

export function removeAttrW(el: Element, localAttrName: string): void {
  el.removeAttributeNS(W_NS, localAttrName);
  el.removeAttribute(`w:${localAttrName}`);
  el.removeAttribute(localAttrName);
}

export function getDirectChildren(parent: Element | null, localName?: string): Element[] {
  if (!parent) return [];
  const result: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const node = parent.childNodes[i];
    if (node.nodeType === 1) {
      const el = node as Element;
      if (!localName || el.localName === localName) {
        result.push(el);
      }
    }
  }
  return result;
}

export function getDirectChild(parent: Element | null, localName: string): Element | null {
  if (!parent) return null;
  for (let i = 0; i < parent.childNodes.length; i++) {
    const node = parent.childNodes[i];
    if (node.nodeType === 1 && (node as Element).localName === localName) {
      return node as Element;
    }
  }
  return null;
}

export function getDescendantsByLocalName(
  parent: Element | Document,
  localName: string
): Element[] {
  const all = parent.getElementsByTagName("*");
  const result: Element[] = [];
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === localName) {
      result.push(all[i]);
    }
  }
  return result;
}

export function createWElement(doc: Document, localName: string): Element {
  return doc.createElementNS(W_NS, `w:${localName}`);
}

// Standard OOXML element order for <w:pPr>
export const PPR_ORDER = [
  "pStyle",
  "keepNext",
  "keepLines",
  "pageBreakBefore",
  "framePr",
  "widowControl",
  "numPr",
  "suppressLineNumbers",
  "pBdr",
  "shd",
  "tabs",
  "suppressAutoHyphens",
  "kinsoku",
  "wordWrap",
  "overflowPunct",
  "topLinePunct",
  "autoSpaceDE",
  "autoSpaceDN",
  "bidi",
  "adjustRightInd",
  "snapToGrid",
  "spacing",
  "ind",
  "contextualSpacing",
  "mirrorIndents",
  "suppressOverlap",
  "jc",
  "textDirection",
  "textAlignment",
  "textboxTightWrap",
  "outlineLvl",
  "divId",
  "cnfStyle",
  "rPr",
  "sectPr",
  "pPrChange",
];

// Standard OOXML element order for <w:rPr>
export const RPR_ORDER = [
  "rStyle",
  "rFonts",
  "b",
  "bCs",
  "i",
  "iCs",
  "caps",
  "smallCaps",
  "strike",
  "dstrike",
  "outline",
  "shadow",
  "emboss",
  "imprint",
  "noProof",
  "snapToGrid",
  "vanish",
  "webHidden",
  "color",
  "spacing",
  "w",
  "kern",
  "position",
  "sz",
  "szCs",
  "highlight",
  "u",
  "effect",
  "bdr",
  "shd",
  "fitText",
  "vertAlign",
  "rtl",
  "cs",
  "em",
  "lang",
  "eastAsianLayout",
  "specVanish",
  "oMath",
  "rPrChange",
];

export const SECTPR_ORDER = [
  "footnotePr",
  "endnotePr",
  "type",
  "pgSz",
  "pgMar",
  "paperSrc",
  "pgBorders",
  "lnNumType",
  "pgNumType",
  "cols",
  "formProt",
  "vAlign",
  "noEndnote",
  "titlePg",
  "textDirection",
  "bidi",
  "rtlGutter",
  "docGrid",
  "printerSettings",
  "sectPrChange",
];

export function insertInOrder(
  parent: Element,
  child: Element,
  orderList: string[]
): void {
  const targetIdx = orderList.indexOf(child.localName);
  if (targetIdx === -1) {
    parent.appendChild(child);
    return;
  }
  const existingChildren = getDirectChildren(parent);
  for (const sibling of existingChildren) {
    const sibIdx = orderList.indexOf(sibling.localName);
    if (sibIdx !== -1 && sibIdx > targetIdx) {
      parent.insertBefore(child, sibling);
      return;
    }
  }
  parent.appendChild(child);
}

export function getOrCreateChild(
  doc: Document,
  parent: Element,
  localName: string,
  orderList?: string[]
): Element {
  const existing = getDirectChild(parent, localName);
  if (existing) return existing;
  const created = createWElement(doc, localName);
  if (orderList) {
    insertInOrder(parent, created, orderList);
  } else {
    parent.appendChild(created);
  }
  return created;
}

export function removeDirectChild(parent: Element | null, localName: string): void {
  if (!parent) return;
  const existing = getDirectChild(parent, localName);
  if (existing) {
    parent.removeChild(existing);
  }
}

export function parseBoolW(el: Element | null): boolean | null {
  if (!el) return null;
  const val = getAttrW(el, "val");
  if (val === null) return true;
  const lower = val.toLowerCase();
  if (lower === "0" || lower === "false" || lower === "off" || lower === "none") {
    return false;
  }
  return true;
}

export function parseXml(xmlStr: string): Document {
  const parser = new DOMParser();
  const doc = parser.parseFromString(xmlStr, "application/xml");
  return doc;
}

export function serializeXml(doc: Document): string {
  const serializer = new XMLSerializer();
  let xml = serializer.serializeToString(doc);
  if (!xml.startsWith("<?xml")) {
    xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml;
  }
  return xml;
}

export function normalizeFontName(font: string | null | undefined): string {
  if (!font) return "Times New Roman";
  return font.trim();
}

export function normalizeHexColor(val: string | null | undefined): string {
  if (!val) return "000000";
  const cleaned = val.trim().replace(/^#/, "").toUpperCase();
  if (cleaned === "AUTO" || cleaned === "") return "000000";
  return cleaned;
}

export function mapJcToAlignment(
  jc: string | null | undefined
): "left" | "center" | "right" | "justify" {
  switch ((jc || "").toLowerCase()) {
    case "center":
      return "center";
    case "right":
    case "end":
      return "right";
    case "both":
    case "distribute":
    case "justify":
      return "justify";
    case "left":
    case "start":
    default:
      return "left";
  }
}

export function mapAlignmentToJc(
  alignment: "left" | "center" | "right" | "justify" | "inherit"
): string {
  switch (alignment) {
    case "center":
      return "center";
    case "right":
      return "right";
    case "justify":
      return "both";
    case "left":
    default:
      return "left";
  }
}
