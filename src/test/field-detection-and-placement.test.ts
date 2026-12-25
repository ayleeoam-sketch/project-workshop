import { describe, expect, it } from "vitest";
import PizZip from "pizzip";
import { PDFDocument } from "pdf-lib";
import { replaceTextInDocxBuffer, replaceTextInDocxXml } from "@/lib/docx-edit";
import { fillDocx, fillPdf, formatValue, missingRequired, type FieldDef } from "@/lib/generate";
import {
  applyScreenDragDelta,
  applyScreenResizeDelta,
  pdfPositionToPercentRect,
  screenPointToPdfPosition,
} from "@/lib/pdf-coords";
import {
  analyseDocx,
  inferFieldType,
  resolveFieldType,
  suggestFromStructuredLines,
  toDbFieldType,
} from "@/lib/recognition";

function buildMinimalDocxBuffer(parts: Record<string, string>): ArrayBuffer {
  const zip = new PizZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
  );
  for (const [name, xml] of Object.entries(parts)) {
    zip.file(name, xml);
  }
  const bytes = zip.generate({ type: "uint8array" });
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

function readBlob(blob: Blob): Promise<ArrayBuffer> {
  if (typeof blob.arrayBuffer === "function") {
    return blob.arrayBuffer();
  }
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as ArrayBuffer);
    reader.onerror = () => reject(reader.error ?? new Error("Failed to read Blob"));
    reader.readAsArrayBuffer(blob);
  });
}

describe("Smarter automatic field detection", () => {
  it("detects curly, spaced curly, bracket, and contextual blank formats while rejecting false positives", () => {
    const suggestions = suggestFromStructuredLines([
      { text: "Dear {{full_name}}, your payment of {{amount}} is confirmed.", area: "body" },
      { text: "Prepared for {{Full Name}} on [Date].", area: "body" },
      { text: "Applicant: [Home Address]", area: "body" },
      { text: "Phone Number: ______________", area: "body" },
      { text: "Email: ________", area: "body" },
      { text: "Authorized Signature: ________________", area: "body" },
      // False positives that MUST be ignored:
      { text: "____________________________________", area: "body" },
      { text: "See section [1] and reference [sic] for ordinary words.", area: "body" },
      { text: "This ordinary paragraph mentions a date and a signature without any blank.", area: "body" },
      { text: "[this is a long plain prose bracket note that should never become a field]", area: "body" },
    ]);

    const byKey = new Map(suggestions.map((s) => [s.key, s]));
    expect(byKey.get("full_name")?.field_type).toBe("text");
    expect(byKey.get("amount")?.field_type).toBe("number");
    expect(byKey.get("date")?.field_type).toBe("date");
    expect(byKey.get("home_address")?.field_type).toBe("address");
    expect(byKey.get("phone_number")?.field_type).toBe("phone");
    expect(byKey.get("email")?.field_type).toBe("email");
    expect(byKey.get("authorized_signature")?.field_type).toBe("signature");

    // Ensure false positives were NOT added
    expect(byKey.has("1")).toBe(false);
    expect(byKey.has("sic")).toBe(false);
    expect(byKey.has("signature")).toBe(false);
    expect(suggestions.length).toBe(7);
  });

  it("detects split Word text runs, tables, adjacent cell blanks, headers, and footers", async () => {
    const buffer = buildMinimalDocxBuffer({
      "word/header1.xml": `<?xml version="1.0" encoding="UTF-8"?>
        <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:p><w:r><w:t>Ref: [Reference Number]</w:t></w:r></w:p>
        </w:hdr>`,
      "word/document.xml": `<?xml version="1.0" encoding="UTF-8"?>
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:body>
            <w:p>
              <w:r><w:t>{</w:t></w:r>
              <w:r><w:t>{full_</w:t></w:r>
              <w:r><w:t>name}}</w:t></w:r>
            </w:p>
            <w:tbl>
              <w:tr>
                <w:tc><w:p><w:r><w:t>Amount</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>{{</w:t></w:r><w:r><w:t>amount}}</w:t></w:r></w:p></w:tc>
              </w:tr>
              <w:tr>
                <w:tc><w:p><w:r><w:t>Department</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>__________</w:t></w:r></w:p></w:tc>
              </w:tr>
            </w:tbl>
          </w:body>
        </w:document>`,
      "word/footer1.xml": `<?xml version="1.0" encoding="UTF-8"?>
        <w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:p><w:r><w:t>Signature: ____________</w:t></w:r></w:p>
        </w:ftr>`,
    });

    const result = await analyseDocx(buffer);
    const byKey = new Map(result.suggestions.map((s) => [s.key, s]));

    expect(byKey.get("full_name")?.source).toBe("placeholder");
    expect(byKey.get("amount")?.area).toBe("table");
    expect(byKey.get("amount")?.field_type).toBe("number");
    expect(byKey.get("department")?.area).toBe("table");
    expect(byKey.get("department")?.source).toBe("blank");
    expect(byKey.get("reference_number")?.area).toBe("header");
    expect(byKey.get("signature")?.area).toBe("footer");
    expect(byKey.get("signature")?.field_type).toBe("signature");
  });

  it("infers extended field types accurately", () => {
    expect(inferFieldType("student_email")).toBe("email");
    expect(inferFieldType("Phone Number")).toBe("phone");
    expect(inferFieldType("Home Address")).toBe("address");
    expect(inferFieldType("Authorized Signature")).toBe("signature");
    expect(inferFieldType("Issue Date")).toBe("date");
    expect(inferFieldType("Total Amount")).toBe("number");
    expect(inferFieldType("Terms Accepted")).toBe("checkbox");
  });
});

describe("DOCX placeholder replacement & generation", () => {
  it("replaces text split across formatted runs while preserving <w:rPr> styling", () => {
    const xml = `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Name: [Full </w:t></w:r><w:r><w:t>Name]</w:t></w:r></w:p>`;
    const res = replaceTextInDocxXml(xml, "[Full Name]", "{{full_name}}");
    expect(res.count).toBe(1);
    expect(res.xml).toContain("<w:b/>");
    expect(res.xml).toContain("{{full_name}}");
    expect(res.xml).not.toContain("[Full ");
  });

  it("replaces table text in a real DOCX buffer and populates values accurately on generation", async () => {
    const buffer = buildMinimalDocxBuffer({
      "word/document.xml": `<?xml version="1.0" encoding="UTF-8"?>
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:body>
            <w:p><w:r><w:t>Hello [Full Name]</w:t></w:r></w:p>
            <w:tbl><w:tr>
              <w:tc><w:p><w:r><w:t>Amount</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>{{amount}}</w:t></w:r></w:p></w:tc>
            </w:tr></w:tbl>
            <w:p><w:r><w:t>Approved: {{approved}}</w:t></w:r></w:p>
          </w:body>
        </w:document>`,
    });

    const replaced = await replaceTextInDocxBuffer(buffer, "[Full Name]", "Full Name");
    expect(replaced.replacements).toBe(1);
    expect(replaced.placeholder).toBe("{{full_name}}");

    const fields: FieldDef[] = [
      { key: "full_name", label: "Full Name", field_type: "text", required: true, options: [], position: null },
      { key: "amount", label: "Amount", field_type: "number", required: true, options: [], position: null },
      { key: "approved", label: "Approved", field_type: "checkbox", required: false, options: ["Yes", "No"], position: null },
    ];

    const outBlob = await fillDocx(replaced.buffer, fields, {
      full_name: "Ada Obi",
      amount: "25000",
      approved: "Yes",
    });
    const outZip = new PizZip(await readBlob(outBlob));
    const docXml = outZip.file("word/document.xml")!.asText();
    expect(docXml).toContain("Ada Obi");
    expect(docXml).toContain("25,000");
    expect(docXml).toContain("Approved: Yes");
  });
});

describe("PDF coordinate accuracy & generation", () => {
  it("keeps PDF overlay positions identical across zoom levels and resized viewports", () => {
    const pageW = 595;
    const pageH = 842;
    const pos = { page: 1, x: 100, y: 700, width: 180, height: 24, size: 11 };

    const rect = pdfPositionToPercentRect(pos, pageW, pageH);
    expect(rect.left).toBeCloseTo((100 / 595) * 100, 4);
    expect(rect.top).toBeCloseTo(((842 - 700 - 24) / 842) * 100, 4);
    expect(rect.width).toBeCloseTo((180 / 595) * 100, 4);
    expect(rect.height).toBeCloseTo((24 / 842) * 100, 4);

    // Click at exact center of the same box rendered at 1x vs 1.5x zoom
    const clickAt1x = screenPointToPdfPosition({
      clientX: 100,
      clientY: 118,
      containerRect: { left: 0, top: 0, width: pageW, height: pageH },
      pageWidth: pageW,
      pageHeight: pageH,
      fieldWidth: 180,
      fieldHeight: 24,
      size: 11,
      page: 1,
    });
    const clickAt15x = screenPointToPdfPosition({
      clientX: 150,
      clientY: 177,
      containerRect: { left: 0, top: 0, width: pageW * 1.5, height: pageH * 1.5 },
      pageWidth: pageW,
      pageHeight: pageH,
      fieldWidth: 180,
      fieldHeight: 24,
      size: 11,
      page: 1,
    });
    expect(clickAt15x).toEqual(clickAt1x);

    // Drag delta at 2x zoom moves half as many PDF points per pixel as at 1x
    const dragged = applyScreenDragDelta({
      origin: pos,
      deltaPxX: 100,
      deltaPxY: 40,
      containerWidth: pageW * 2,
      containerHeight: pageH * 2,
      pageWidth: pageW,
      pageHeight: pageH,
    });
    expect(dragged.x).toBe(150);
    expect(dragged.y).toBe(680);

    // Resize keeps top-left anchored in PDF points
    const resized = applyScreenResizeDelta({
      origin: pos,
      deltaPxX: 60,
      deltaPxY: 20,
      containerWidth: pageW,
      containerHeight: pageH,
      pageWidth: pageW,
      pageHeight: pageH,
    });
    expect(resized.width).toBe(240);
    expect(resized.height).toBe(44);
    expect(resized.y + (resized.height ?? 0)).toBeCloseTo(pos.y + pos.height, 1);
  });

  it("generates a real PDF with text, wrapped address, checkbox, and signature fields", async () => {
    const srcPdf = await PDFDocument.create();
    srcPdf.addPage([595, 842]);
    const srcBytes = await srcPdf.save();
    const copy = new Uint8Array(srcBytes.byteLength);
    copy.set(srcBytes);

    const fields: FieldDef[] = [
      {
        key: "full_name",
        label: "Full Name",
        field_type: "text",
        required: true,
        options: [],
        position: { page: 1, x: 72, y: 760, width: 200, height: 22, size: 12, pageWidth: 595, pageHeight: 842 },
      },
      {
        key: "address",
        label: "Address",
        field_type: "address",
        required: false,
        options: [],
        position: { page: 1, x: 72, y: 690, width: 150, height: 50, size: 10, pageWidth: 595, pageHeight: 842 },
      },
      {
        key: "agreed",
        label: "Agreed",
        field_type: "checkbox",
        required: true,
        options: ["Yes", "No"],
        position: { page: 1, x: 72, y: 640, width: 16, height: 16, size: 11, input_kind: "checkbox" },
      },
      {
        key: "signature",
        label: "Signature",
        field_type: "signature",
        required: false,
        options: [],
        position: { page: 1, x: 72, y: 580, width: 180, height: 32, size: 14, input_kind: "signature" },
      },
    ];

    expect(missingRequired(fields, { full_name: "Ada Obi", agreed: "No" })).toEqual(["Agreed"]);
    expect(missingRequired(fields, { full_name: "Ada Obi", agreed: "Yes" })).toEqual([]);
    expect(formatValue(fields[2]!, "Yes")).toBe("Yes");

    const outBlob = await fillPdf(copy.buffer, fields, {
      full_name: "Ada Obi",
      address: "14 Broad Street, Marina, Lagos Island, Lagos State",
      agreed: "Yes",
      signature: "Ada Obi",
    });
    expect(outBlob.type).toBe("application/pdf");
    const parsedOut = await PDFDocument.load(await readBlob(outBlob));
    expect(parsedOut.getPageCount()).toBe(1);
  });

  it("preserves extended field types and origin losslessly on the existing DB CHECK constraint", () => {
    for (const uiType of ["email", "phone", "address", "checkbox", "signature"] as const) {
      const dbType = toDbFieldType(uiType);
      expect(["text", "number", "date", "select", "textarea"]).toContain(dbType);
      expect(resolveFieldType(dbType, { page: 1, x: 0, y: 0, size: 11, input_kind: uiType })).toBe(uiType);
    }
    expect(resolveFieldType("text", null)).toBe("text");
    expect(resolveFieldType("number", { page: 1, x: 10, y: 20, size: 11 })).toBe("number");
  });
});
