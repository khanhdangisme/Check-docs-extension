import fs from "node:fs";
import path from "node:path";
import JSZip from "jszip";

// 40x40 valid PNG image (indigo square) so it renders visibly in Word / Google Docs
const SAMPLE_PNG_BASE64 =
  "iVBORw0KGgoAAAANSUhEUgAAACgAAAAoCAIAAAADnC86AAAAQklEQVR4nO3NsQ0AAAzCMP5/un0J20AS4k5m3t3t7gAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAOA3Bw/uAAG572J6AAAAAElFTkSuQmCC";

function imageParagraphXml({ pPrXml = "", id = 1, name = "Picture 1" }) {
  return `
    <w:p>
      ${pPrXml}
      <w:r>
        <w:drawing>
          <wp:inline>
            <wp:extent cx="1828800" cy="1143000"/>
            <wp:docPr id="${id}" name="${name}"/>
            <a:graphic>
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic>
                  <pic:nvPicPr><pic:cNvPr id="${id}" name="${name}.png"/><pic:cNvPicPr/></pic:nvPicPr>
                  <pic:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
                  <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="1143000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
                </pic:pic>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>`;
}

async function main() {
  const zip = new JSZip();

  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>`
  );

  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
  );

  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/diagram.png"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>`
  );

  zip.file("word/media/diagram.png", SAMPLE_PNG_BASE64, { base64: true });

  // Buggy Header (Arial 12pt right-aligned instead of Times New Roman 10pt left)
  zip.file(
    "word/header1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="right"/></w:pPr>
    <w:r>
      <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>
      <w:t>Graduation Thesis Report — Draft Version</w:t>
    </w:r>
  </w:p>
</w:hdr>`
  );

  // Buggy Footer (Calibri 14pt left-aligned instead of Times New Roman 10pt center)
  zip.file(
    "word/footer1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:jc w:val="left"/></w:pPr>
    <w:r>
      <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>
      <w:t>FPT University — Capstone Project 2026</w:t>
    </w:r>
  </w:p>
</w:ftr>`
  );

  zip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="160" w:line="276" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/>
    <w:basedOn w:val="Normal"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Subtitle">
    <w:name w:val="Subtitle"/>
    <w:basedOn w:val="Normal"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="1"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="2"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading4">
    <w:name w:val="heading 4"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="3"/></w:pPr>
  </w:style>
</w:styles>`
  );

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:background w:color="F5F5F5"/>
  <w:body>
    <!-- Report Title: Comic Sans MS, 18pt, not bold, left aligned, blue -->
    <w:p>
      <w:pPr><w:pStyle w:val="Title"/><w:jc w:val="left"/><w:spacing w:before="120" w:after="60" w:line="360" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Comic Sans MS" w:hAnsi="Comic Sans MS"/><w:color w:val="1D4ED8"/><w:sz w:val="36"/><w:szCs w:val="36"/></w:rPr>
        <w:t>SMART ACADEMIC THESIS FORMAT CHECKER SYSTEM</w:t>
      </w:r>
    </w:p>

    <!-- Subtitle: Calibri 14pt bold left -->
    <w:p>
      <w:pPr><w:pStyle w:val="Subtitle"/><w:jc w:val="left"/><w:spacing w:before="60" w:after="60" w:line="360" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:color w:val="2563EB"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>
        <w:t>Capstone Project Documentation — Software Engineering</w:t>
      </w:r>
    </w:p>

    <!-- Abstract Title: lowercase, Arial 12pt, left -->
    <w:p>
      <w:pPr><w:jc w:val="left"/><w:spacing w:before="120" w:after="60" w:line="240" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>
        <w:t>Abstract</w:t>
      </w:r>
    </w:p>

    <!-- Abstract Content: Calibri 11pt, left, line spacing 1.0, AI em-dash -->
    <w:p>
      <w:pPr><w:jc w:val="left"/><w:spacing w:before="60" w:after="200" w:line="240" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>
        <w:t>Báo cáo này trình bày giải pháp kiểm chuẩn định dạng tài liệu — giúp sinh viên phát hiện nhanh lỗi trình bày — đồng thời tự động sửa hàng loạt trên trình duyệt mà không cần cài đặt phức tạp.</w:t>
      </w:r>
    </w:p>

    <!-- Keywords: wrong font & size -->
    <w:p>
      <w:pPr><w:jc w:val="right"/><w:spacing w:before="120" w:after="200" w:line="240" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>
        <w:t>Keywords: Academic Formatting, OOXML, Auto-Fix, Graduation Thesis</w:t>
      </w:r>
    </w:p>

    <!-- CHAPTER 1: Missing Heading 1 style (Normal!), lowercase, Arial 15pt, left, no Page Break Before -->
    <w:p>
      <w:pPr>
        <w:pStyle w:val="Normal"/>
        <w:jc w:val="left"/>
        <w:spacing w:before="120" w:after="60" w:line="240" w:lineRule="auto"/>
      </w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:color w:val="0F172A"/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr>
        <w:t>Chapter 1: Introduction</w:t>
      </w:r>
    </w:p>

    <!-- BUG #1: Missing Heading 1 style (styled as Normal!), Calibri 12pt -->
    <w:p>
      <w:pPr>
        <w:pStyle w:val="Normal"/>
        <w:jc w:val="center"/>
        <w:ind w:left="720"/>
        <w:spacing w:before="60" w:after="60" w:line="240" w:lineRule="auto"/>
      </w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>
        <w:t>1. System Overview</w:t>
      </w:r>
    </w:p>

    <!-- Body Text with MEGA combo: AI em-dash + en-dash + Arial 11pt + mixed 14pt + gray color + left align + LS 1.15 + no first line indent + widowControl=0 + manual spaces + Shift+Enter -->
    <w:p>
      <w:pPr>
        <w:widowControl w:val="0"/>
        <w:jc w:val="left"/>
        <w:spacing w:before="120" w:after="240" w:line="276" w:lineRule="auto"/>
      </w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:color w:val="444444"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>
        <w:t xml:space="preserve">Trong quá trình viết đồ án tốt nghiệp — đặc biệt khi tổng hợp nội dung từ nhiều thành viên trong giai đoạn 2025–2026 — tài liệu thường bị lệch font, sai cỡ chữ     và căn chỉnh thủ công bằng nhiều dấu cách.</w:t>
      </w:r>
      <w:r><w:br/></w:r>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:color w:val="444444"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>
        <w:t>Đoạn này còn cố tình chèn Shift+Enter (Manual Line Break) và bị lẫn cỡ chữ 14pt.</w:t>
      </w:r>
    </w:p>

    <!-- BUG #5: "1.1. System Architecture" WRONGLY styled as Heading 1 instead of Heading 2! + indented + wrong size 16pt -->
    <w:p>
      <w:pPr>
        <w:pStyle w:val="Heading1"/>
        <w:jc w:val="left"/>
        <w:ind w:left="720"/>
        <w:spacing w:before="60" w:after="200" w:line="276" w:lineRule="auto"/>
      </w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>
        <w:t>1.1. System Architecture</w:t>
      </w:r>
    </w:p>

    <!-- BUG #3: Image #1 pasted directly inside a Heading 2 paragraph! -->
    ${imageParagraphXml({
      pPrXml: `<w:pPr><w:pStyle w:val="Heading2"/><w:jc w:val="left"/></w:pPr>`,
      id: 1,
      name: "ArchitectureDiagram",
    })}

    <!-- BUG #4: Figure 1.1: wrong colon separator, entire line bold, left aligned, Arial 11pt -->
    <w:p>
      <w:pPr><w:jc w:val="left"/><w:spacing w:before="200" w:after="200" w:line="360" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>
        <w:t>Figure 1.1: Overall System Architecture Diagram</w:t>
      </w:r>
    </w:p>

    <!-- Figure Source: not italic, 13pt, left aligned -->
    <w:p>
      <w:pPr><w:jc w:val="left"/><w:spacing w:before="120" w:after="120" w:line="360" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>
        <w:t>Source: Project Team, 2026</w:t>
      </w:r>
    </w:p>

    <!-- BUG #6 & #7: Heading 3 with Verdana 15pt, missing Keep with next -->
    <w:p>
      <w:pPr><w:pStyle w:val="Heading3"/><w:jc w:val="left"/><w:spacing w:before="200" w:after="200" w:line="240" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Verdana" w:hAnsi="Verdana"/><w:b/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr>
        <w:t>1.1.1. Backend Microservices</w:t>
      </w:r>
    </w:p>

    <!-- BUG #5: "1.1.1.1. Authentication & JWT" wrongly styled as Heading 2 instead of Heading 4 (Bold + Italic 13pt)! -->
    <w:p>
      <w:pPr><w:pStyle w:val="Heading2"/><w:jc w:val="left"/><w:spacing w:before="200" w:after="200" w:line="276" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>
        <w:t>1.1.1.1. Authentication and Authorization Flow</w:t>
      </w:r>
    </w:p>

    <!-- BUG #3: Image #2 pasted inside Heading 3! -->
    ${imageParagraphXml({
      pPrXml: `<w:pPr><w:pStyle w:val="Heading3"/><w:jc w:val="right"/></w:pPr>`,
      id: 2,
      name: "ErdDiagram",
    })}

    <!-- BUG #4: Figure 1.4. skipped 1.2 & 1.3! Also prefix not bold, wrong size 11pt -->
    <w:p>
      <w:pPr><w:jc w:val="right"/><w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>
        <w:t>Figure 1.4. Database Entity Relationship Diagram</w:t>
      </w:r>
    </w:p>

    <!-- BUG #4: First table in Chapter 1 wrongly numbered "Table 1.3." instead of "Table 1.1." + missing KeepNext -->
    <w:p>
      <w:pPr><w:jc w:val="left"/><w:spacing w:before="200" w:after="200" w:line="360" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>
        <w:t>Table 1.3. Functional Requirements Specification</w:t>
      </w:r>
    </w:p>

    <!-- Table 1: Missing tblHeader & cantSplit + wrong font/size/bold/alignment + AI em-dash -->
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="left"/><w:spacing w:before="60" w:after="120" w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>ID</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="left"/><w:spacing w:before="60" w:after="120" w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>Feature Name</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="right"/><w:spacing w:before="60" w:after="120" w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t>Description</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="60" w:after="120" w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>FR-01</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="left"/><w:spacing w:before="60" w:after="120" w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Format Scanner</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="left"/><w:spacing w:before="60" w:after="120" w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Quét toàn bộ tài liệu — phát hiện mọi lỗi font và đánh số.</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="left"/><w:spacing w:before="60" w:after="120" w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>FR-02</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="left"/><w:spacing w:before="60" w:after="120" w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>One-click Fix</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="left"/><w:spacing w:before="60" w:after="120" w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Tự động sửa từng lỗi hoặc toàn bộ — giữ nguyên hình ảnh.</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>

    <!-- Table Note: wrong font & size -->
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="200" w:line="360" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>
        <w:t>Note: All requirements above are verified by automated test suites.</w:t>
      </w:r>
    </w:p>

    <!-- CHAPTER 2: Missing Page Break Before, lowercase, right aligned, Calibri 16pt -->
    <w:p>
      <w:pPr>
        <w:pStyle w:val="Heading1"/>
        <w:jc w:val="right"/>
        <w:spacing w:before="120" w:after="60" w:line="240" w:lineRule="auto"/>
      </w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>
        <w:t>Chapter 2: Implementation and Testing</w:t>
      </w:r>
    </w:p>

    <!-- BUG #1: Missing Heading 2 style -->
    <w:p>
      <w:pPr><w:pStyle w:val="Normal"/><w:jc w:val="left"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>
        <w:t>2.1. Frontend Implementation</w:t>
      </w:r>
    </w:p>

    <!-- Body paragraph accidentally ALL BOLD + ALL ITALIC + RED + centered + em-dash -->
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="200" w:line="240" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:i/><w:color w:val="B91C1C"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>
        <w:t>Đoạn văn bản này bị lỡ tay bôi đậm toàn bộ, in nghiêng, tô màu đỏ — đồng thời căn giữa sai hoàn toàn quy chuẩn đồ án tốt nghiệp.</w:t>
      </w:r>
    </w:p>

    <!-- Image #3 (clean normal block) + BUG #4: Wrong chapter prefix Figure 1.5. instead of Figure 2.1. -->
    ${imageParagraphXml({
      pPrXml: `<w:pPr><w:jc w:val="center"/></w:pPr>`,
      id: 3,
      name: "UiScreenshot",
    })}

    <w:p>
      <w:pPr><w:jc w:val="left"/><w:spacing w:before="120" w:after="120" w:line="240" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>
        <w:t>Figure 1.5. Web Application Workbench Interface</w:t>
      </w:r>
    </w:p>

    <!-- BUG #4: Table in Chapter 2 wrongly numbered Table 1.4. instead of Table 2.1. -->
    <w:p>
      <w:pPr><w:jc w:val="center"/><w:spacing w:before="120" w:after="120" w:line="240" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>
        <w:t xml:space="preserve">Table 1.4. </w:t>
      </w:r>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>
        <w:t>Performance Benchmark Results</w:t>
      </w:r>
    </w:p>

    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Document Size</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>Scan Time</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>100 pages</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>180 ms</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>

    <!-- REFERENCES: lowercase, no page break, wrong font -->
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="left"/><w:spacing w:before="120" w:after="60" w:line="240" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>
        <w:t>References</w:t>
      </w:r>
    </w:p>

    <!-- References entries: missing hanging indent, Arial 13pt, wrong line spacing 1.5, em-dash -->
    <w:p>
      <w:pPr><w:jc w:val="justify"/><w:spacing w:before="0" w:after="200" w:line="360" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>
        <w:t>[1] IEEE Editorial Style Manual for Authors — IEEE Publishing Operations, 2025.</w:t>
      </w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="justify"/><w:spacing w:before="0" w:after="200" w:line="360" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>
        <w:t>[2] ECMA-376 Office Open XML File Formats — 5th Edition, Ecma International, 2021.</w:t>
      </w:r>
    </w:p>

    <!-- APPENDIX A: wrong font/size/alignment -->
    <w:p>
      <w:pPr><w:jc w:val="left"/><w:spacing w:before="120" w:after="60" w:line="240" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>
        <w:t>Appendix A: Deployment Checklist</w:t>
      </w:r>
    </w:p>

    <!-- Image #4 + Figure in Appendix A wrongly numbered Figure 2.9. instead of Figure A.1. -->
    ${imageParagraphXml({
      pPrXml: `<w:pPr><w:jc w:val="center"/></w:pPr>`,
      id: 4,
      name: "CicdPipeline",
    })}

    <w:p>
      <w:pPr><w:jc w:val="left"/><w:spacing w:before="120" w:after="120" w:line="240" w:lineRule="auto"/></w:pPr>
      <w:r>
        <w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr>
        <w:t>Figure 2.9. Vercel Automated CI/CD Pipeline</w:t>
      </w:r>
    </w:p>

    <!-- SUPER BUGGY PAGE SETUP: Letter LANDSCAPE (15840 x 12240) + tiny margins (850 twips = 1.5cm, 567 twips = 1cm) -->
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId3"/>
      <w:footerReference w:type="default" r:id="rId4"/>
      <w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>
      <w:pgMar w:top="567" w:right="850" w:bottom="567" w:left="850" w:header="283" w:footer="283" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  zip.file("word/document.xml", documentXml);

  const outPath = path.resolve(process.cwd(), "BaoCao_DATN_SieuLoi_Test.docx");
  const buffer = await zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
  });
  fs.writeFileSync(outPath, buffer);
  console.log(`Generated ${outPath} (${buffer.length} bytes)`);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
