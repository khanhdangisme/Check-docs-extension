import fs from "node:fs";
import path from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { DEFAULT_PRESETS } from "../presets";
import { generateSampleReportDocx } from "../docx/sampleGenerator";
import { parseDocx } from "../docx/docxParser";
import { analyzeDocument } from "../rules/ruleEngine";
import { applyDocxFixes } from "../docx/docxFixer";
import { AnalysisScope, FixAction } from "../types";

const FULL_SCOPE: AnalysisScope = {
  mode: "full",
  selectedOutlineIds: [],
  rangeStartBlock: null,
  rangeEndBlock: null,
  includePageSetup: true,
};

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

describe("CheckDocs DATN Engine (OOXML Parser + RuleEngine + Auto-Fixer)", () => {
  const preset = DEFAULT_PRESETS[0];

  it("detects all 7 practical priority errors + layout + table issues on sample .docx", async () => {
    const buf = await generateSampleReportDocx();
    const doc = await parseDocx(buf, "sample.docx");
    const result = analyzeDocument(doc, preset, FULL_SCOPE);

    // Every single priority error #1..#7 must be detected
    for (let p = 1; p <= 7; p++) {
      expect(
        result.summary.priorityCounts[p],
        `Expected priority error #${p} to be detected`
      ).toBeGreaterThan(0);
    }

    // Page setup & table issues must be detected
    const ruleIds = new Set(result.issues.map((i) => i.ruleId));
    expect(ruleIds.has("wrong_page_size")).toBe(true);
    expect(ruleIds.has("wrong_page_margins")).toBe(true);
    expect(ruleIds.has("table_settings")).toBe(true);
    expect(ruleIds.has("manual_space_alignment")).toBe(true);
    expect(ruleIds.has("chapter_page_break")).toBe(true);
    expect(result.score).toBeLessThan(70);
  });

  it("auto-fixes all issues in-place, preserves images & tables, and reaches 100/100", async () => {
    let buf = await generateSampleReportDocx();
    let doc = await parseDocx(buf, "sample.docx");
    let result = analyzeDocument(doc, preset, FULL_SCOPE);

    const origImageCount = doc.stats.imageCount;
    const origTableCount = doc.stats.tableCount;
    expect(origImageCount).toBe(2);
    expect(origTableCount).toBe(1);

    // Run single-pass Fix All (just like clicking "Fix tất cả" once in the UI)
    const actions = result.issues
      .filter((i) => i.autoFixable && i.fixAction)
      .map((i) => i.fixAction!)
      .sort(
        (a, b) => (ACTION_ORDER[a.type] ?? 50) - (ACTION_ORDER[b.type] ?? 50)
      );
    buf = await applyDocxFixes(buf, actions, preset);
    doc = await parseDocx(buf, "sample.docx");
    result = analyzeDocument(doc, preset, FULL_SCOPE);

    expect(result.issues).toEqual([]);
    expect(result.score).toBe(100);

    // Images and tables are 100% preserved
    expect(doc.stats.imageCount).toBe(origImageCount);
    expect(doc.stats.tableCount).toBe(origTableCount);

    // Verify key content fixes actually landed in XML
    const allText = doc.blocks.map((b) => b.text).join("\n");
    expect(allText).not.toContain("—");
    expect(allText).toContain("Figure 1.2.");
    expect(allText).toContain("Table 1.1.");
    expect(allText).toContain("CHAPTER 1: INTRODUCTION");

    // Verify A4 & 3-2-2-2 margins
    const ps = doc.pageSetups[0];
    expect(Math.abs(ps.widthCm - 21)).toBeLessThan(0.1);
    expect(Math.abs(ps.heightCm - 29.7)).toBeLessThan(0.1);
    expect(Math.abs(ps.marginLeftCm - 3)).toBeLessThan(0.1);
    expect(Math.abs(ps.marginRightCm - 2)).toBeLessThan(0.1);
  });

  it("supports scoped checking by block range without breaking figure numbering", async () => {
    const buf = await generateSampleReportDocx();
    const doc = await parseDocx(buf, "sample.docx");

    // Find the block containing Figure 1.3.
    const figBlock = doc.blocks.find((b) => b.text.includes("Figure 1.3."));
    expect(figBlock).toBeDefined();

    const scopedResult = analyzeDocument(doc, preset, {
      mode: "range",
      selectedOutlineIds: [],
      rangeStartBlock: figBlock!.blockIndex,
      rangeEndBlock: figBlock!.blockIndex,
      includePageSetup: false,
    });

    // All returned issues must belong strictly to that single block
    expect(scopedResult.issues.length).toBeGreaterThan(0);
    for (const iss of scopedResult.issues) {
      expect(iss.blockIndex).toBe(figBlock!.blockIndex);
    }

    // Should still know expected number is Figure 1.2. (not 1.1.) because Figure 1.1. preceded it!
    const numIssue = scopedResult.issues.find(
      (i) => i.ruleId === "figure_table_numbering"
    );
    expect(numIssue).toBeDefined();
    expect(numIssue!.expectedValue).toContain("Figure 1.2.");
  });

  it("handles the super-buggy BaoCao_DATN_SieuLoi_Test.docx and reaches 100/100 in 1 pass", async () => {
    const filePath = path.resolve(process.cwd(), "BaoCao_DATN_SieuLoi_Test.docx");
    const nodeBuf = fs.readFileSync(filePath);
    const arrayBuf = nodeBuf.buffer.slice(
      nodeBuf.byteOffset,
      nodeBuf.byteOffset + nodeBuf.byteLength
    );

    const parsedBefore = await parseDocx(arrayBuf, "BaoCao_DATN_SieuLoi_Test.docx");
    const resBefore = analyzeDocument(parsedBefore, preset, FULL_SCOPE);

    expect(resBefore.summary.total).toBeGreaterThan(80);
    expect(resBefore.score).toBe(0);
    for (let p = 1; p <= 7; p++) {
      expect(resBefore.summary.priorityCounts[p]).toBeGreaterThan(0);
    }

    const actions = resBefore.issues
      .filter((i) => i.autoFixable && i.fixAction)
      .map((i) => i.fixAction!)
      .sort(
        (a, b) => (ACTION_ORDER[a.type] ?? 50) - (ACTION_ORDER[b.type] ?? 50)
      );

    const fixedBuf = await applyDocxFixes(arrayBuf, actions, preset);
    const parsedAfter = await parseDocx(fixedBuf, "BaoCao_DATN_SieuLoi_Test.docx");
    const resAfter = analyzeDocument(parsedAfter, preset, FULL_SCOPE);

    expect(resAfter.issues).toEqual([]);
    expect(resAfter.score).toBe(100);
    expect(parsedAfter.stats.imageCount).toBe(4);
    expect(parsedAfter.stats.tableCount).toBe(2);

    const textAfter = parsedAfter.blocks.map((b) => b.text).join("\n");
    expect(textAfter).not.toContain("—");
    expect(textAfter).not.toContain("–");
    expect(textAfter).toContain("Figure 1.1.");
    expect(textAfter).toContain("Figure 1.2.");
    expect(textAfter).toContain("Figure 2.1.");
    expect(textAfter).toContain("Figure A.1.");
    expect(textAfter).toContain("Table 1.1.");
    expect(textAfter).toContain("Table 2.1.");
  });

  it("correctly handles Google Docs export quirks: tblHeader val='0' and stale pPr color on bullet lists", async () => {
    const zip = new JSZip();
    zip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`
    );
    zip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tr>
        <w:trPr><w:tblHeader w:val="1"/></w:trPr>
        <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Hạng mục</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:trPr><w:tblHeader w:val="0"/></w:trPr>
        <w:tc><w:p><w:r><w:t>Thương hiệu</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p>
      <w:pPr>
        <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
        <w:rPr><w:color w:val="334155"/></w:rPr>
      </w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="26"/><w:color w:val="000000"/></w:rPr>
        <w:t>Tuần 3-4: Tổ chức demo nội bộ.</w:t>
      </w:r>
    </w:p>
  </w:body>
</w:document>`
    );

    const buf = await zip.generateAsync({ type: "arraybuffer" });
    const parsed = await parseDocx(buf, "gdocs-quirks.docx");

    const row0 = parsed.blocks.find((b) => b.text.includes("Hạng mục"));
    const row1 = parsed.blocks.find((b) => b.text.includes("Thương hiệu"));
    const bullet = parsed.blocks.find((b) => b.text.includes("Tuần 3-4"));

    expect(row0?.componentType).toBe("table_header");
    expect(row1?.componentType).toBe("table_content");
    expect(bullet?.colorHex).toBe("000000");
  });
});
