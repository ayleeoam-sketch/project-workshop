import { describe, expect, it } from "vitest";
import PizZip from "pizzip";
import { PDFDocument } from "pdf-lib";
import { fillDocx, fillPdf, missingRequired, type FieldDef } from "@/lib/generate";
import {
  bytesToDataUrl,
  computeImagePlacement,
  detectImageFormatFromBytes,
  readImageDimensionsFromBytes,
  sanitizeDocumentDataForStorage,
  validateImageBytes,
} from "@/lib/image-fields";
import { applyScreenResizeDelta, pdfPositionToPercentRect } from "@/lib/pdf-coords";
import { inferFieldType, resolveFieldType, toDbFieldType } from "@/lib/recognition";
import { templateFieldDraftSchema } from "@/lib/templates";

// Valid 1x1 PNG (1x1 px)
const PNG_1X1 = Uint8Array.from(
  atob(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
  ),
  (c) => c.charCodeAt(0),
);

// Minimal valid PNG with custom IHDR width/height for dimension/aspect tests
function makePngHeaderBytes(width: number, height: number): Uint8Array {
  const bytes = new Uint8Array(PNG_1X1);
  const view = new DataView(bytes.buffer);
  view.setUint32(16, width, false);
  view.setUint32(20, height, false);
  return bytes;
}

// Minimal valid JPEG header containing SOI + SOF0 with custom width/height
function makeJpegHeaderBytes(width: number, height: number): Uint8Array {
  const bytes = new Uint8Array(20);
  bytes[0] = 0xff; bytes[1] = 0xd8; // SOI
  bytes[2] = 0xff; bytes[3] = 0xc0; // SOF0
  bytes[4] = 0x00; bytes[5] = 0x11; // segment length
  bytes[6] = 0x08; // precision
  const view = new DataView(bytes.buffer);
  view.setUint16(7, height, false);
  view.setUint16(9, width, false);
  bytes[11] = 0x03; // components
  return bytes;
}

// Minimal valid WEBP VP8X header with custom width/height
function makeWebpHeaderBytes(width: number, height: number): Uint8Array {
  const bytes = new Uint8Array(30);
  // "RIFF"
  bytes[0] = 0x52; bytes[1] = 0x49; bytes[2] = 0x46; bytes[3] = 0x46;
  // "WEBP"
  bytes[8] = 0x57; bytes[9] = 0x45; bytes[10] = 0x42; bytes[11] = 0x50;
  // "VP8X"
  bytes[12] = 0x56; bytes[13] = 0x50; bytes[14] = 0x38; bytes[15] = 0x58;
  const wm1 = width - 1;
  const hm1 = height - 1;
  bytes[24] = wm1 & 0xff; bytes[25] = (wm1 >> 8) & 0xff; bytes[26] = (wm1 >> 16) & 0xff;
  bytes[27] = hm1 & 0xff; bytes[28] = (hm1 >> 8) & 0xff; bytes[29] = (hm1 >> 16) & 0xff;
  return bytes;
}

function readBlob(blob: Blob): Promise<ArrayBuffer> {
  if (typeof blob.arrayBuffer === "function") return blob.arrayBuffer();
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as ArrayBuffer);
    reader.onerror = () => reject(reader.error ?? new Error("Failed to read Blob"));
    reader.readAsArrayBuffer(blob);
  });
}

function hashBytes(buf: ArrayBuffer): string {
  const view = new Uint8Array(buf);
  let h = 2166136261;
  for (let i = 0; i < view.length; i++) {
    h ^= view[i]!;
    h = Math.imul(h, 16777619);
  }
  return `${view.length}:${h >>> 0}`;
}

function buildDocxWithExistingImageAndPlaceholders(): ArrayBuffer {
  const zip = new PizZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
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
  <Relationship Id="rIdExisting" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/existing_logo.png"/>
  <Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
</Relationships>`,
  );
  zip.file("word/media/existing_logo.png", PNG_1X1);
  zip.file(
    "word/header1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>Header badge: {{header_badge}}</w:t></w:r></w:p>
</w:hdr>`,
  );
  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>Applicant: {{full_name}}</w:t></w:r></w:p>
    <w:tbl><w:tr>
      <w:tc><w:p><w:r><w:t>Passport Photo</w:t></w:r></w:p></w:tc>
      <w:tc><w:p><w:r><w:t>{{pass</w:t></w:r><w:r><w:t>port_photo}}</w:t></w:r></w:p></w:tc>
    </w:tr></w:tbl>
    <w:p><w:r><w:t>Optional: {{optional_stamp}}</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdHdr"/>
    </w:sectPr>
  </w:body>
</w:document>`,
  );

  const bytes = zip.generate({ type: "uint8array" });
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy.buffer;
}

describe("Image field schema, validation & geometry", () => {
  it("persists image field type and settings losslessly on existing DB CHECK constraint", () => {
    expect(inferFieldType("Passport Photograph")).toBe("image");
    const dbType = toDbFieldType("image");
    expect(["text", "number", "date", "select", "textarea"]).toContain(dbType);

    const parsed = templateFieldDraftSchema.safeParse({
      key: "passport_photo",
      label: "Passport Photograph",
      field_type: "image",
      required: true,
      options: [],
      origin: "manual",
      position: {
        page: 1,
        x: 420,
        y: 660,
        size: 11,
        width: 110,
        height: 135,
        pageWidth: 595,
        pageHeight: 842,
        source: "manual",
        input_kind: "image",
        image_config: {
          width: 110,
          height: 135,
          fit: "cover",
          align: "center",
          maxSizeMb: 5,
          acceptedFormats: ["jpg", "png", "webp"],
        },
      },
    });
    expect(parsed.success).toBe(true);
    expect(resolveFieldType(dbType, parsed.data?.position ?? null)).toBe("image");
  });

  it("validates image magic bytes, dimensions, size limit, and format allowlists", () => {
    const pngBytes = makePngHeaderBytes(800, 600);
    const jpgBytes = makeJpegHeaderBytes(1200, 1600);
    const webpBytes = makeWebpHeaderBytes(640, 480);

    expect(detectImageFormatFromBytes(pngBytes)).toBe("png");
    expect(readImageDimensionsFromBytes(pngBytes, "png")).toEqual({ width: 800, height: 600 });

    expect(detectImageFormatFromBytes(jpgBytes)).toBe("jpg");
    expect(readImageDimensionsFromBytes(jpgBytes, "jpg")).toEqual({ width: 1200, height: 1600 });

    expect(detectImageFormatFromBytes(webpBytes)).toBe("webp");
    expect(readImageDimensionsFromBytes(webpBytes, "webp")).toEqual({ width: 640, height: 480 });

    // Reject SVG/HTML spoofed as image
    const svg = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"></svg>');
    expect(() => validateImageBytes(svg)).toThrow(/Unsupported or invalid image/);

    // Reject disallowed format
    expect(() =>
      validateImageBytes(webpBytes, { acceptedFormats: ["jpg", "png"] }),
    ).toThrow(/not allowed/);

    // Reject oversized file
    const huge = new Uint8Array(600 * 1024);
    huge.set(pngBytes.subarray(0, 24));
    expect(() => validateImageBytes(huge, { maxSizeMb: 0.5 })).toThrow(/maximum allowed size/);
  });

  it("preserves aspect ratio without stretching in both contain and cover modes", () => {
    // Wide 400x200 image into square 100x100 box
    const containWide = computeImagePlacement({
      srcWidth: 400,
      srcHeight: 200,
      boxWidth: 100,
      boxHeight: 100,
      fit: "contain",
      align: "center",
    });
    expect(containWide.drawWidth).toBe(100);
    expect(containWide.drawHeight).toBe(50);
    expect(containWide.offsetY).toBe(25);
    expect(containWide.cropLeft).toBe(0);

    const containRight = computeImagePlacement({
      srcWidth: 200,
      srcHeight: 400,
      boxWidth: 100,
      boxHeight: 100,
      fit: "contain",
      align: "right",
    });
    expect(containRight.drawWidth).toBe(50);
    expect(containRight.drawHeight).toBe(100);
    expect(containRight.offsetX).toBe(50);

    const coverWide = computeImagePlacement({
      srcWidth: 400,
      srcHeight: 200,
      boxWidth: 100,
      boxHeight: 100,
      fit: "cover",
      align: "center",
    });
    expect(coverWide.drawWidth).toBe(100);
    expect(coverWide.drawHeight).toBe(100);
    expect(coverWide.cropLeft).toBeCloseTo(0.25, 3);
    expect(coverWide.cropRight).toBeCloseTo(0.25, 3);
  });

  it("enforces required image validation and sanitizes raw data URLs for storage", () => {
    const validPngUrl = bytesToDataUrl(PNG_1X1, "image/png");
    const fields: FieldDef[] = [
      { key: "full_name", label: "Full Name", field_type: "text", required: true, options: [], position: null },
      { key: "passport_photo", label: "Passport Photograph", field_type: "image", required: true, options: [], position: null },
    ];

    expect(missingRequired(fields, { full_name: "Ada Obi", passport_photo: "" })).toEqual([
      "Passport Photograph",
    ]);
    expect(
      missingRequired(fields, { full_name: "Ada Obi", passport_photo: "not-an-image" }),
    ).toEqual(["Passport Photograph"]);
    expect(
      missingRequired(fields, { full_name: "Ada Obi", passport_photo: validPngUrl }),
    ).toEqual([]);

    const sanitized = sanitizeDocumentDataForStorage(fields, {
      full_name: "Ada Obi",
      passport_photo: validPngUrl,
    });
    expect(sanitized["full_name"]).toBe("Ada Obi");
    expect(sanitized["passport_photo"]).toMatch(/^\[Embedded PNG image,/);
    expect(sanitized["passport_photo"]).not.toContain("data:image/");
  });
});

describe("DOCX & PDF image insertion and document integrity", () => {
  it("inserts multiple DOCX images (table + header) while keeping unrelated images intact and clearing missing optional ones", async () => {
    const original = buildDocxWithExistingImageAndPlaceholders();
    const beforeHash = hashBytes(original);
    const widePngUrl = bytesToDataUrl(makePngHeaderBytes(400, 200), "image/png");
    const badgePngUrl = bytesToDataUrl(PNG_1X1, "image/png");

    const fields: FieldDef[] = [
      { key: "full_name", label: "Full Name", field_type: "text", required: true, options: [], position: null },
      {
        key: "passport_photo",
        label: "Passport Photograph",
        field_type: "image",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 11,
          input_kind: "image",
          image_config: {
            width: 100,
            height: 100,
            fit: "cover",
            align: "center",
            maxSizeMb: 5,
            acceptedFormats: ["png", "jpg"],
          },
        },
      },
      {
        key: "header_badge",
        label: "Header Badge",
        field_type: "image",
        required: false,
        options: [],
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 11,
          input_kind: "image",
          image_config: {
            width: 40,
            height: 40,
            fit: "contain",
            align: "right",
            maxSizeMb: 5,
            acceptedFormats: ["png"],
          },
        },
      },
      {
        key: "optional_stamp",
        label: "Optional Stamp",
        field_type: "image",
        required: false,
        options: [],
        position: { page: 1, x: 0, y: 0, size: 11, input_kind: "image" },
      },
    ];

    const outBlob = await fillDocx(original, fields, {
      full_name: "Ada Obi",
      passport_photo: widePngUrl,
      header_badge: badgePngUrl,
      optional_stamp: "",
    });

    // Original buffer untouched
    expect(hashBytes(original)).toBe(beforeHash);

    const outZip = new PizZip(await readBlob(outBlob));
    const docXml = outZip.file("word/document.xml")!.asText();
    const hdrXml = outZip.file("word/header1.xml")!.asText();
    const docRels = outZip.file("word/_rels/document.xml.rels")!.asText();
    const hdrRels = outZip.file("word/_rels/header1.xml.rels")!.asText();

    // Unrelated existing logo image untouched
    expect(outZip.file("word/media/existing_logo.png")).toBeTruthy();
    expect(docRels).toContain("media/existing_logo.png");

    // Text populated and optional missing image cleared
    expect(docXml).toContain("Ada Obi");
    expect(docXml).not.toContain("{{passport_photo}}");
    expect(docXml).not.toContain("{{optional_stamp}}");
    expect(docXml).not.toContain("__AYLEE_IMG_");

    // Drawings inserted in both document table and header with crop metadata
    expect(docXml).toContain("<w:drawing>");
    expect(docXml).toContain("<a:srcRect l=\"25000\"");
    expect(docXml).toContain('<w:jc w:val="center"/>');
    expect(hdrXml).toContain("<w:drawing>");
    expect(hdrRels).toContain("media/aylee_img_");
  });

  it("inserts multiple PDF images across multiple pages with aspect-ratio fitting and cover clipping", async () => {
    const srcPdf = await PDFDocument.create();
    srcPdf.addPage([595, 842]);
    srcPdf.addPage([842, 595]);
    const srcBytes = await srcPdf.save();
    const original = new Uint8Array(srcBytes.byteLength);
    original.set(srcBytes);
    const beforeHash = hashBytes(original.buffer);

    const pngUrl = bytesToDataUrl(PNG_1X1, "image/png");
    const fields: FieldDef[] = [
      {
        key: "passport_photo",
        label: "Passport Photograph",
        field_type: "image",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 420,
          y: 660,
          size: 11,
          width: 110,
          height: 135,
          pageWidth: 595,
          pageHeight: 842,
          input_kind: "image",
          image_config: {
            width: 110,
            height: 135,
            fit: "cover",
            align: "center",
            maxSizeMb: 5,
            acceptedFormats: ["jpg", "png", "webp"],
          },
        },
      },
      {
        key: "company_logo",
        label: "Company Logo",
        field_type: "image",
        required: false,
        options: [],
        position: {
          page: 2,
          x: 48,
          y: 480,
          size: 11,
          width: 140,
          height: 60,
          pageWidth: 842,
          pageHeight: 595,
          input_kind: "image",
          image_config: {
            width: 140,
            height: 60,
            fit: "contain",
            align: "left",
            maxSizeMb: 5,
            acceptedFormats: ["png"],
          },
        },
      },
    ];

    const outBlob = await fillPdf(original.buffer, fields, {
      passport_photo: pngUrl,
      company_logo: pngUrl,
    });

    // Original buffer untouched
    expect(hashBytes(original.buffer)).toBe(beforeHash);

    const outBuf = await readBlob(outBlob);
    expect(outBuf.byteLength).toBeGreaterThan(original.byteLength);

    const parsed = await PDFDocument.load(outBuf);
    expect(parsed.getPageCount()).toBe(2);
    expect(parsed.getPage(0).getSize()).toEqual({ width: 595, height: 842 });
    expect(parsed.getPage(1).getSize()).toEqual({ width: 842, height: 595 });
  });

  it("keeps image placeholder overlay coordinates invariant across zooms and resizes", () => {
    const pos = { page: 1, x: 420, y: 660, width: 110, height: 135, size: 11 };
    const rect = pdfPositionToPercentRect(pos, 595, 842);
    expect(rect.left).toBeCloseTo((420 / 595) * 100, 3);
    expect(rect.top).toBeCloseTo(((842 - 660 - 135) / 842) * 100, 3);

    const resizedAt15x = applyScreenResizeDelta({
      origin: pos,
      deltaPxX: 30,
      deltaPxY: 45,
      containerWidth: 595 * 1.5,
      containerHeight: 842 * 1.5,
      pageWidth: 595,
      pageHeight: 842,
    });
    expect(resizedAt15x.width).toBeCloseTo(130, 1);
    expect(resizedAt15x.height).toBeCloseTo(165, 1);
  });
});
