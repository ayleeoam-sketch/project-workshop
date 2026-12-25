import { describe, expect, it } from "vitest";
import PizZip from "pizzip";
import { PDFDocument, StandardFonts, rgb } from "pdf-lib";
import { parseAsync, renderDocument } from "docx-preview";
import { FAITHFUL_DOCX_PREVIEW_OPTIONS } from "@/lib/docx-preview-renderer";
import { fillDocx, fillPdf, type FieldDef } from "@/lib/generate";
import {
  applyScreenDragDelta,
  applyScreenResizeDelta,
  pdfPositionToPercentRect,
  screenPointToPdfPosition,
} from "@/lib/pdf-coords";

// Valid 1x1 blue PNG image bytes
const TINY_PNG_BYTES = Uint8Array.from(
  atob(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
  ),
  (c) => c.charCodeAt(0),
);

function readBlob(blob: Blob): Promise<ArrayBuffer> {
  if (typeof blob.arrayBuffer === "function") return blob.arrayBuffer();
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as ArrayBuffer);
    reader.onerror = () => reject(reader.error ?? new Error("Failed to read Blob"));
    reader.readAsArrayBuffer(blob);
  });
}

function snapshotBytes(buf: ArrayBuffer): string {
  const view = new Uint8Array(buf);
  let hash = 2166136261;
  for (let i = 0; i < view.length; i++) {
    hash ^= view[i]!;
    hash = Math.imul(hash, 16777619);
  }
  return `${view.length}:${hash >>> 0}`;
}

function buildRichMultiPageDocx(): ArrayBuffer {
  const zip = new PizZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>`,
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
  );
  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
  <Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdFtr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>`,
  );
  zip.file("word/media/image1.png", TINY_PNG_BYTES);
  zip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>
  </w:docDefaults>
</w:styles>`,
  );
  zip.file(
    "word/numbering.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1."/>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
</w:numbering>`,
  );
  zip.file(
    "word/header1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:rPr><w:color w:val="1E3A8A"/><w:b/></w:rPr><w:t>AY-LEE Official Letterhead</w:t></w:r></w:p>
</w:hdr>`,
  );
  zip.file(
    "word/footer1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:rPr><w:sz w:val="16"/><w:color w:val="64748B"/></w:rPr><w:t>Confidential Document</w:t></w:r></w:p>
</w:ftr>`,
  );

  const longParagraph =
    "This long agreement paragraph confirms that all layout properties including font family, paragraph spacing, line height, margins, table borders, header text, footer text, embedded brand image, numbering lists, and explicit page breaks remain intact during preview and document generation. ".repeat(
      2,
    );

  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    <w:p>
      <w:pPr><w:spacing w:before="120" w:after="200"/></w:pPr>
      <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="36"/><w:color w:val="0F172A"/><w:b/></w:rPr><w:t>Service Agreement</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:drawing>
        <wp:inline>
          <wp:extent cx="914400" cy="304800"/>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic>
              <pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill>
              <pic:spPr><a:xfrm><a:ext cx="914400" cy="304800"/></a:xfrm></pic:spPr>
            </pic:pic>
          </a:graphicData></a:graphic>
        </wp:inline>
      </w:drawing></w:r>
    </w:p>
    <w:p><w:r><w:t>Prepared for: {{full_name}}</w:t></w:r></w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9000" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="6" w:color="334155"/>
          <w:left w:val="single" w:sz="6" w:color="334155"/>
          <w:bottom w:val="single" w:sz="6" w:color="334155"/>
          <w:right w:val="single" w:sz="6" w:color="334155"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Fee Amount</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>{{amount}}</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Effective Date</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>{{effective_date}}</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>First numbered clause</w:t></w:r></w:p>
    <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Second numbered clause</w:t></w:r></w:p>
    <w:p><w:r><w:br w:type="page"/></w:r></w:p>
    <w:p><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:color w:val="334155"/></w:rPr><w:t>${longParagraph}</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdHdr"/>
      <w:footerReference w:type="default" r:id="rIdFtr"/>
      <w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>
      <w:pgMar w:top="1440" w:right="1080" w:bottom="1440" w:left="1080" w:header="720" w:footer="720"/>
    </w:sectPr>
  </w:body>
</w:document>`,
  );

  const bytes = zip.generate({ type: "uint8array" });
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

async function buildRichMultiPagePdf(): Promise<ArrayBuffer> {
  const pdf = await PDFDocument.create();
  const regular = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);
  const serif = await pdf.embedFont(StandardFonts.TimesRoman);
  const png = await pdf.embedPng(TINY_PNG_BYTES);

  // Page 1: Portrait A4 (595 x 842)
  const p1 = pdf.addPage([595, 842]);
  p1.drawText("AY-LEE Official Header", { x: 48, y: 800, size: 14, font: bold, color: rgb(0.12, 0.23, 0.54) });
  p1.drawImage(png, { x: 480, y: 785, width: 64, height: 24 });
  p1.drawRectangle({ x: 48, y: 650, width: 500, height: 80, borderColor: rgb(0.2, 0.25, 0.33), borderWidth: 1 });
  p1.drawLine({ start: { x: 248, y: 650 }, end: { x: 248, y: 730 }, thickness: 1, color: rgb(0.2, 0.25, 0.33) });
  p1.drawText("Client Name:", { x: 56, y: 702, size: 11, font: regular });
  p1.drawText("Page 1 Footer", { x: 48, y: 30, size: 9, font: serif, color: rgb(0.4, 0.45, 0.55) });

  // Page 2: Landscape A4 (842 x 595)
  const p2 = pdf.addPage([842, 595]);
  p2.drawText("Appendix — Landscape Schedule", { x: 48, y: 550, size: 16, font: bold });
  p2.drawText(
    "This second page uses a different orientation and width to verify aspect-ratio and page-relative overlay alignment.",
    { x: 48, y: 510, size: 11, font: serif, maxWidth: 740 },
  );
  p2.drawText("Page 2 Footer", { x: 48, y: 30, size: 9, font: regular, color: rgb(0.4, 0.45, 0.55) });

  const bytes = await pdf.save();
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

describe("Faithful DOCX preview configuration and preservation", () => {
  it("enables all layout-fidelity docx-preview options including lastRenderedPageBreak, base64 images, headers, footers, and tab stops", () => {
    expect(FAITHFUL_DOCX_PREVIEW_OPTIONS.inWrapper).toBe(true);
    expect(FAITHFUL_DOCX_PREVIEW_OPTIONS.ignoreWidth).toBe(false);
    expect(FAITHFUL_DOCX_PREVIEW_OPTIONS.ignoreHeight).toBe(false);
    expect(FAITHFUL_DOCX_PREVIEW_OPTIONS.ignoreFonts).toBe(false);
    expect(FAITHFUL_DOCX_PREVIEW_OPTIONS.breakPages).toBe(true);
    expect(FAITHFUL_DOCX_PREVIEW_OPTIONS.ignoreLastRenderedPageBreak).toBe(false);
    expect(FAITHFUL_DOCX_PREVIEW_OPTIONS.renderHeaders).toBe(true);
    expect(FAITHFUL_DOCX_PREVIEW_OPTIONS.renderFooters).toBe(true);
    expect(FAITHFUL_DOCX_PREVIEW_OPTIONS.renderFootnotes).toBe(true);
    expect(FAITHFUL_DOCX_PREVIEW_OPTIONS.renderEndnotes).toBe(true);
    expect(FAITHFUL_DOCX_PREVIEW_OPTIONS.useBase64URL).toBe(true);
    expect(FAITHFUL_DOCX_PREVIEW_OPTIONS.experimental).toBe(true);
  });

  it("parses a rich multi-page DOCX (fonts, margins, table, image, header, footer, numbering, page break) without mutating the original", async () => {
    const original = buildRichMultiPageDocx();
    const beforeHash = snapshotBytes(original);

    const parsed = await parseAsync(original.slice(0), FAITHFUL_DOCX_PREVIEW_OPTIONS);
    expect(parsed.documentPart).toBeDefined();
    expect(parsed.stylesPart).toBeDefined();
    expect(parsed.numberingPart).toBeDefined();
    expect(parsed.partsMap["word/header1.xml"]).toBeDefined();
    expect(parsed.partsMap["word/footer1.xml"]).toBeDefined();

    // Verify rendered preview nodes keep pages, header, footer, table, fonts, and embedded image intact
    const renderedNodes = await renderDocument(parsed, FAITHFUL_DOCX_PREVIEW_OPTIONS);
    const sandbox = document.createElement("div");
    for (const n of renderedNodes) sandbox.appendChild(n);
    const html = sandbox.innerHTML;
    const sections = sandbox.querySelectorAll("section.docx");
    expect(sections.length).toBeGreaterThanOrEqual(2);
    expect(html).toContain("AY-LEE Official Letterhead");
    expect(html).toContain("Confidential Document");
    expect(html).toContain("Service Agreement");
    expect(html).toContain("Times New Roman");
    expect(sandbox.querySelector("table")).not.toBeNull();
    expect(sandbox.querySelector("img")?.getAttribute("src")).toMatch(/^data:image\/png;base64,/);

    // Original buffer must stay bit-for-bit identical
    expect(snapshotBytes(original)).toBe(beforeHash);
  });

  it("generates a live filled DOCX preview from a clone while preserving original bytes, image, header, footer, table, numbering, and page break", async () => {
    const original = buildRichMultiPageDocx();
    const beforeHash = snapshotBytes(original);

    const fields: FieldDef[] = [
      { key: "full_name", label: "Full Name", field_type: "text", required: true, options: [], position: null },
      { key: "amount", label: "Amount", field_type: "number", required: true, options: [], position: null },
      { key: "effective_date", label: "Effective Date", field_type: "date", required: false, options: [], position: null },
    ];

    const filledBlob = await fillDocx(original.slice(0), fields, {
      full_name: "Ada Obi",
      amount: "750000",
      effective_date: "2026-12-24",
    });

    // Original template bytes are completely untouched
    expect(snapshotBytes(original)).toBe(beforeHash);

    const zip = new PizZip(await readBlob(filledBlob));
    const docXml = zip.file("word/document.xml")!.asText();
    expect(docXml).toContain("Ada Obi");
    expect(docXml).toContain("750,000");
    expect(docXml).toContain("24 December 2026");
    expect(docXml).toContain('<w:br w:type="page"/>');
    expect(docXml).toContain("w:tblBorders");
    expect(docXml).toContain("w:numPr");
    expect(docXml).toContain("Times New Roman");
    expect(zip.file("word/media/image1.png")).toBeTruthy();
    expect(zip.file("word/header1.xml")!.asText()).toContain("AY-LEE Official Letterhead");
    expect(zip.file("word/footer1.xml")!.asText()).toContain("Confidential Document");
    expect(zip.file("word/numbering.xml")).toBeTruthy();
  });
});

describe("Faithful multi-page PDF preview & coordinate invariance", () => {
  it("preserves original PDF bytes, page count, and mixed portrait/landscape dimensions when generating filled preview", async () => {
    const original = await buildRichMultiPagePdf();
    const beforeHash = snapshotBytes(original);

    const fields: FieldDef[] = [
      {
        key: "client_name",
        label: "Client Name",
        field_type: "text",
        required: true,
        options: [],
        position: { page: 1, x: 256, y: 696, width: 220, height: 22, size: 11, pageWidth: 595, pageHeight: 842 },
      },
      {
        key: "notes",
        label: "Notes",
        field_type: "address",
        required: false,
        options: [],
        position: { page: 2, x: 48, y: 400, width: 320, height: 60, size: 11, pageWidth: 842, pageHeight: 595 },
      },
      {
        key: "approved",
        label: "Approved",
        field_type: "checkbox",
        required: false,
        options: ["Yes", "No"],
        position: { page: 2, x: 48, y: 340, width: 16, height: 16, size: 11, input_kind: "checkbox" },
      },
      {
        key: "signature",
        label: "Signature",
        field_type: "signature",
        required: false,
        options: [],
        position: { page: 2, x: 48, y: 260, width: 200, height: 34, size: 14, input_kind: "signature" },
      },
    ];

    const filledBlob = await fillPdf(original.slice(0), fields, {
      client_name: "Ada Obi",
      notes: "14 Broad Street, Marina, Lagos Island, Lagos State",
      approved: "Yes",
      signature: "Ada Obi",
    });

    // Original buffer untouched
    expect(snapshotBytes(original)).toBe(beforeHash);

    const outPdf = await PDFDocument.load(await readBlob(filledBlob));
    expect(outPdf.getPageCount()).toBe(2);
    expect(outPdf.getPage(0).getSize()).toEqual({ width: 595, height: 842 });
    expect(outPdf.getPage(1).getSize()).toEqual({ width: 842, height: 595 });
  });

  it("keeps manual overlay positions invariant across zooms (0.5x to 2x) and resized portrait/landscape containers", () => {
    const pages = [
      { page: 1, w: 595, h: 842, pos: { page: 1, x: 256, y: 696, width: 220, height: 22, size: 11 } },
      { page: 2, w: 842, h: 595, pos: { page: 2, x: 48, y: 400, width: 320, height: 60, size: 11 } },
    ];
    const zooms = [0.5, 0.75, 1, 1.5, 2];

    for (const p of pages) {
      const expectedRect = pdfPositionToPercentRect(p.pos, p.w, p.h);
      const baseClick = screenPointToPdfPosition({
        clientX: p.pos.x,
        clientY: p.h - p.pos.y - p.pos.height / 2,
        containerRect: { left: 0, top: 0, width: p.w, height: p.h },
        pageWidth: p.w,
        pageHeight: p.h,
        fieldWidth: p.pos.width,
        fieldHeight: p.pos.height,
        size: p.pos.size,
        page: p.page,
      });

      for (const z of zooms) {
        const clickAtZoom = screenPointToPdfPosition({
          clientX: p.pos.x * z,
          clientY: (p.h - p.pos.y - p.pos.height / 2) * z,
          containerRect: { left: 0, top: 0, width: p.w * z, height: p.h * z },
          pageWidth: p.w,
          pageHeight: p.h,
          fieldWidth: p.pos.width,
          fieldHeight: p.pos.height,
          size: p.pos.size,
          page: p.page,
        });
        expect(clickAtZoom).toEqual(baseClick);

        const dragged = applyScreenDragDelta({
          origin: p.pos,
          deltaPxX: 40 * z,
          deltaPxY: 20 * z,
          containerWidth: p.w * z,
          containerHeight: p.h * z,
          pageWidth: p.w,
          pageHeight: p.h,
        });
        expect(dragged.x).toBeCloseTo(p.pos.x + 40, 1);
        expect(dragged.y).toBeCloseTo(p.pos.y - 20, 1);

        const resized = applyScreenResizeDelta({
          origin: p.pos,
          deltaPxX: 30 * z,
          deltaPxY: 15 * z,
          containerWidth: p.w * z,
          containerHeight: p.h * z,
          pageWidth: p.w,
          pageHeight: p.h,
        });
        expect(resized.width).toBeCloseTo(p.pos.width + 30, 1);
        expect(resized.height).toBeCloseTo(p.pos.height + 15, 1);

        // Percentage rect does not depend on viewport zoom
        expect(pdfPositionToPercentRect(p.pos, p.w, p.h)).toEqual(expectedRect);
      }
    }
  });
});
