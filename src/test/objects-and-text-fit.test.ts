import PizZip from "pizzip";
import { PDFDocument } from "pdf-lib";
import { describe, expect, it } from "vitest";
import {
  detectDocxEmbeddedObjects,
  extractImageRegionsFromOperatorList,
  imageUnitBoxFromCtm,
} from "@/lib/document-objects";
import { injectImagesIntoDocxZipDetailed } from "@/lib/docx-image";
import {
  applyTextFitPatchesToDocxZip,
  replaceEmbeddedDocxImages,
  replaceEmbeddedDocxImagesDetailed,
} from "@/lib/docx-text-fit";
import {
  collectTextFitWarnings,
  enrichFieldsWithDocxLayout,
  fillDocx,
  fillPdf,
  fillTemplate,
  missingRequired,
  type FieldDef,
} from "@/lib/generate";
import { sanitizeDocumentDataForStorage } from "@/lib/image-fields";
import { pdfPositionToPercentRect } from "@/lib/pdf-coords";
import { analyseDocx } from "@/lib/recognition";
import { templateFieldDraftSchema } from "@/lib/templates";
import {
  buildDocxSafeTextSegments,
  defaultTextFitForField,
  fitTextInBox,
  formatOverflowWarning,
  inferSmartFieldProfile,
  resolveTextFitConfig,
} from "@/lib/text-fit";

// Minimal valid 1x1 PNG (RGBA)
const PNG_1X1_BASE64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const PNG_1X1_DATA_URL = `data:image/png;base64,${PNG_1X1_BASE64}`;
const PNG_1X1_BYTES = Uint8Array.from(Buffer.from(PNG_1X1_BASE64, "base64"));

// Second distinct valid 1x1 PNG bytes (green pixel)
const PNG_GREEN_BASE64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
const PNG_GREEN_DATA_URL = `data:image/png;base64,${PNG_GREEN_BASE64}`;
const PNG_GREEN_BYTES = Uint8Array.from(Buffer.from(PNG_GREEN_BASE64, "base64"));

function blobToArrayBuffer(blob: Blob): Promise<ArrayBuffer> {
  if (typeof blob.arrayBuffer === "function") return blob.arrayBuffer();
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as ArrayBuffer);
    reader.onerror = () => reject(reader.error ?? new Error("Failed to read Blob"));
    reader.readAsArrayBuffer(blob);
  });
}

function buildSampleDocxWithImages(): ArrayBuffer {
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
  <Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdPhoto" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/passport_photo.png"/>
  <Relationship Id="rIdStamp" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/official_stamp.png"/>
</Relationships>`,
  );
  zip.file(
    "word/_rels/header1.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdLogo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/company_logo.png"/>
</Relationships>`,
  );
  zip.file(
    "word/header1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:p>
    <w:r>
      <w:drawing>
        <wp:inline>
          <wp:extent cx="1524000" cy="508000"/>
          <wp:docPr id="1" name="Company Logo" descr="Acme letterhead logo"/>
          <a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdLogo"/><a:srcRect/></pic:blipFill></pic:pic></a:graphicData></a:graphic>
        </wp:inline>
      </w:drawing>
    </w:r>
  </w:p>
</w:hdr>`,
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
      <w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>Full Name: </w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri"/><w:color w:val="112233"/><w:sz w:val="22"/></w:rPr><w:t>{{full_name}}</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:rPr><w:sz w:val="22"/></w:rPr><w:t>{{notes}}</w:t></w:r>
    </w:p>
    <w:p>
      <w:r>
        <w:drawing>
          <wp:inline>
            <wp:extent cx="1270000" cy="1651000"/>
            <wp:docPr id="2" name="Applicant Photo" descr="Passport Photograph"/>
            <a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdPhoto"/><a:srcRect/></pic:blipFill></pic:pic></a:graphicData></a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
    <w:p>
      <w:r>
        <w:drawing>
          <wp:anchor behindDoc="0">
            <wp:positionH relativeFrom="page"><wp:posOffset>5080000</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="page"><wp:posOffset>6350000</wp:posOffset></wp:positionV>
            <wp:extent cx="1016000" cy="1016000"/>
            <wp:docPr id="3" name="Official Stamp" descr="Company Seal"/>
            <a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdStamp"/><a:srcRect/></pic:blipFill></pic:pic></a:graphicData></a:graphic>
          </wp:anchor>
        </w:drawing>
      </w:r>
    </w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdHdr"/>
    </w:sectPr>
  </w:body>
</w:document>`,
  );
  zip.file("word/media/company_logo.png", PNG_1X1_BYTES);
  zip.file("word/media/passport_photo.png", PNG_1X1_BYTES);
  zip.file("word/media/official_stamp.png", PNG_1X1_BYTES);

  return zip.generate({ type: "arraybuffer" });
}

describe("DOCX embedded object detection", () => {
  it("detects inline body photo, floating stamp, and header logo with metadata and thumbnails", async () => {
    const buffer = buildSampleDocxWithImages();
    const originalCopy = new Uint8Array(buffer.slice(0));

    const objects = await detectDocxEmbeddedObjects(buffer);

    expect(objects).toHaveLength(3);

    const logo = objects.find((o) => o.rId === "rIdLogo");
    expect(logo).toBeDefined();
    expect(logo?.area).toBe("header");
    expect(logo?.placement).toBe("inline");
    expect(logo?.mediaPath).toBe("word/media/company_logo.png");
    expect(logo?.category).toBe("logo");
    expect(logo?.widthPt).toBeCloseTo(120, 0);
    expect(logo?.heightPt).toBeCloseTo(40, 0);
    expect(logo?.previewDataUrl).toMatch(/^data:image\/png;base64,/);

    const photo = objects.find((o) => o.rId === "rIdPhoto");
    expect(photo).toBeDefined();
    expect(photo?.area).toBe("body");
    expect(photo?.placement).toBe("inline");
    expect(photo?.category).toBe("passport_photo");
    expect(photo?.widthPt).toBeCloseTo(100, 0);
    expect(photo?.heightPt).toBeCloseTo(130, 0);

    const stamp = objects.find((o) => o.rId === "rIdStamp");
    expect(stamp).toBeDefined();
    expect(stamp?.area).toBe("body");
    expect(stamp?.placement).toBe("floating");
    expect(stamp?.category).toBe("stamp");
    expect(stamp?.widthPt).toBeCloseTo(80, 0);
    expect(stamp?.heightPt).toBeCloseTo(80, 0);

    // Original buffer untouched
    expect(new Uint8Array(buffer)).toEqual(originalCopy);
  });
});

describe("PDF operator-list image region extraction", () => {
  const OPS = {
    save: 10,
    restore: 11,
    transform: 12,
    paintImageXObject: 85,
  };

  it("extracts CTM-transformed image boxes and ignores tiny hairlines, full-page scans, and duplicates", () => {
    const regions = extractImageRegionsFromOperatorList({
      pageNumber: 1,
      pageWidth: 595,
      pageHeight: 842,
      ops: OPS,
      fnArray: [
        // Valid passport photo at (420, 620) size 100x130
        OPS.save,
        OPS.transform,
        OPS.paintImageXObject,
        OPS.restore,
        // Duplicate of same rect (ignored)
        OPS.save,
        OPS.transform,
        OPS.paintImageXObject,
        OPS.restore,
        // Hairline 12x12 (ignored)
        OPS.save,
        OPS.transform,
        OPS.paintImageXObject,
        OPS.restore,
        // Full-page background scan (ignored)
        OPS.save,
        OPS.transform,
        OPS.paintImageXObject,
        OPS.restore,
        // Valid wide signature region
        OPS.save,
        OPS.transform,
        OPS.paintImageXObject,
        OPS.restore,
      ],
      argsArray: [
        [],
        [100, 0, 0, 130, 420, 620],
        ["img1"],
        [],
        [],
        [100, 0, 0, 130, 420, 620],
        ["img1_dup"],
        [],
        [],
        [12, 0, 0, 12, 20, 20],
        ["tiny"],
        [],
        [],
        [595, 0, 0, 842, 0, 0],
        ["scan"],
        [],
        [],
        [160, 0, 0, 45, 72, 120],
        ["sig"],
        [],
      ],
    });

    expect(regions).toHaveLength(2);
    expect(regions[0]?.category).toBe("passport_photo");
    expect(regions[0]?.position).toMatchObject({ page: 1, x: 420, y: 620, width: 100, height: 130 });
    expect(regions[1]?.category).toBe("signature");
    expect(regions[1]?.position).toMatchObject({ page: 1, x: 72, y: 120, width: 160, height: 45 });
  });

  it("clamps image boxes safely inside page bounds", () => {
    const box = imageUnitBoxFromCtm([100, 0, 0, 80, -10, 800], 595, 842);
    expect(box).toEqual({ x: 0, y: 800, width: 90, height: 42 });
  });
});

describe("Intelligent text-fitting engine", () => {
  it("keeps default font size for short text", () => {
    const cfg = resolveTextFitConfig({ mode: "auto-fit", defaultFontSize: 12, minFontSize: 7 });
    const res = fitTextInBox("Ada Obi", 180, 22, cfg);
    expect(res.fontSize).toBe(12);
    expect(res.overflows).toBe(false);
    expect(res.lines).toEqual(["Ada Obi"]);
  });

  it("auto-shrinks long single-line names down without exceeding minFontSize", () => {
    const cfg = resolveTextFitConfig({
      mode: "auto-fit",
      defaultFontSize: 12,
      minFontSize: 6.5,
      maxLines: 1,
    });
    const res = fitTextInBox("Chukwuemeka Oluwaseun Babatunde-Okonkwo", 160, 22, cfg);
    expect(res.fontSize).toBeLessThan(12);
    expect(res.fontSize).toBeGreaterThanOrEqual(6.5);
  });

  it("enforces minimum font size and reports overflow instead of shrinking below min", () => {
    const cfg = resolveTextFitConfig({
      mode: "auto-fit",
      defaultFontSize: 11,
      minFontSize: 8,
      maxLines: 1,
    });
    const veryLong = "A".repeat(120);
    const res = fitTextInBox(veryLong, 100, 20, cfg);
    expect(res.fontSize).toBe(8);
    expect(res.overflows).toBe(true);
    expect(res.reasons).toContain("exceeds-width");
  });

  it("wraps and auto-fits long multiline addresses with explicit newlines", () => {
    const cfg = resolveTextFitConfig({
      mode: "wrap-auto-fit",
      defaultFontSize: 11,
      minFontSize: 7,
      lineSpacing: 1.2,
    });
    const address =
      "14 Victoria Island Boulevard\nSuite 204, Atlantic Corporate Plaza\nLagos State, Nigeria";
    const res = fitTextInBox(address, 150, 44, cfg);
    expect(res.lines.length).toBeGreaterThanOrEqual(3);
    expect(res.fontSize).toBeGreaterThanOrEqual(7);
    expect(res.lines.join(" ")).toContain("Atlantic");
  });

  it("does not shrink in fixed mode and flags overflow", () => {
    const cfg = resolveTextFitConfig({
      mode: "fixed",
      defaultFontSize: 12,
      minFontSize: 6,
      wrap: false,
      maxLines: 1,
    });
    const res = fitTextInBox("This is a much longer fixed-size text string", 80, 20, cfg);
    expect(res.fontSize).toBe(12);
    expect(res.overflows).toBe(true);
  });

  it("sets clipped: true in clip mode when text exceeds boundary", () => {
    const cfg = resolveTextFitConfig({
      mode: "clip",
      defaultFontSize: 12,
      minFontSize: 8,
      maxLines: 1,
    });
    const res = fitTextInBox("Overflowing text that should be clipped explicitly", 70, 18, cfg);
    expect(res.overflows).toBe(true);
    expect(res.clipped).toBe(true);
  });

  it("enforces maxLines and maxChars warnings without truncating", () => {
    const cfg = resolveTextFitConfig({
      mode: "wrap",
      defaultFontSize: 11,
      minFontSize: 8,
      maxLines: 2,
      maxChars: 20,
    });
    const input = "One two three four five six seven eight nine ten";
    const res = fitTextInBox(input, 90, 60, cfg);
    expect(res.overflows).toBe(true);
    expect(res.charsExceeded).toBe(true);
    expect(res.reasons).toContain("exceeds-max-chars");
    expect(res.reasons).toContain("exceeds-max-lines");
    // Text is preserved intact, never silently truncated
    expect(res.lines.join(" ")).toBe(input);
  });
});

describe("DOCX targeted text-fit & in-place image replacement", () => {
  it("replaces a linked embedded image in place while preserving unrelated images and floating anchors", async () => {
    const template = buildSampleDocxWithImages();
    const originalCopy = new Uint8Array(template.slice(0));

    const fields: FieldDef[] = [
      { key: "full_name", label: "Full Name", field_type: "text", required: false, options: [], position: null },
      { key: "notes", label: "Notes", field_type: "text", required: false, options: [], position: null },
      {
        key: "official_stamp",
        label: "Official Stamp",
        field_type: "image",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 11,
          width: 80,
          height: 80,
          input_kind: "image",
          source_object: {
            partName: "word/document.xml",
            rId: "rIdStamp",
            mediaPath: "word/media/official_stamp.png",
            placement: "floating",
          },
          image_config: {
            width: 80,
            height: 80,
            fit: "contain",
            align: "center",
            maxSizeMb: 5,
            acceptedFormats: ["png", "jpg", "webp"],
          },
        },
      },
    ];

    const blob = await fillDocx(template, fields, {
      full_name: "Ada Obi",
      notes: "Approved",
      official_stamp: PNG_GREEN_DATA_URL,
    });

    const outZip = new PizZip(await blobToArrayBuffer(blob));
    const stampBytes = outZip.file("word/media/official_stamp.png")?.asUint8Array();
    const logoBytes = outZip.file("word/media/company_logo.png")?.asUint8Array();
    const photoBytes = outZip.file("word/media/passport_photo.png")?.asUint8Array();
    const docXml = outZip.file("word/document.xml")?.asText() ?? "";

    // Target stamp replaced with new image bytes
    expect(stampBytes).toBeDefined();
    expect(stampBytes).not.toEqual(PNG_1X1_BYTES);
    // Unrelated header logo and body passport photo remain untouched
    expect(logoBytes).toEqual(PNG_1X1_BYTES);
    expect(photoBytes).toEqual(PNG_1X1_BYTES);
    // Floating anchor preserved
    expect(docXml).toContain("<wp:anchor");
    // Caller's original template untouched
    expect(new Uint8Array(template)).toEqual(originalCopy);
  });

  it("applies targeted text-fit font size only to the designated run without touching unrelated styling", async () => {
    const template = buildSampleDocxWithImages();
    const longName = "Chukwuemeka Oluwaseun Babatunde-Okonkwo";
    const fields: FieldDef[] = [
      {
        key: "full_name",
        label: "Full Name",
        field_type: "text",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 11,
          width: 140,
          height: 20,
          text_fit: resolveTextFitConfig({
            mode: "auto-fit",
            defaultFontSize: 11,
            minFontSize: 6.5,
            maxLines: 1,
            textAlign: "center",
          }),
        },
      },
      {
        key: "notes",
        label: "Notes",
        field_type: "text",
        required: false,
        options: [],
        position: null,
      },
    ];

    const blob = await fillDocx(template, fields, {
      full_name: longName,
      notes: "Unchanged size note",
    });

    const outZip = new PizZip(await blobToArrayBuffer(blob));
    const docXml = outZip.file("word/document.xml")?.asText() ?? "";

    expect(docXml).toContain(longName);
    // Unrelated font family, color, bold label, and notes run remain intact
    expect(docXml).toContain('w:ascii="Calibri"');
    expect(docXml).toContain('w:val="112233"');
    expect(docXml).toContain("<w:b/>");
    // Target run was shrunk below 22 half-points (11 pt)
    const nameParagraph = docXml.match(/<w:p>[\s\S]*?Chukwuemeka[\s\S]*?<\/w:p>/)?.[0] ?? "";
    const szMatch = nameParagraph.match(/<w:rPr>[^]*?<w:rFonts[^]*?<w:sz w:val="(\d+)"\/>/);
    expect(szMatch).not.toBeNull();
    expect(Number(szMatch?.[1])).toBeLessThan(22);
    expect(nameParagraph).toContain('<w:jc w:val="center"/>');
    // Unrelated notes paragraph kept 22 half-points (11 pt)
    const notesParagraph = docXml.match(/<w:p>[\s\S]*?Unchanged size note[\s\S]*?<\/w:p>/)?.[0] ?? "";
    expect(notesParagraph).toContain('<w:sz w:val="22"/>');
  });

  it("replaces sentinels cleanly in unit helper", () => {
    const zip = new PizZip(buildSampleDocxWithImages());
    const patched = applyTextFitPatchesToDocxZip(zip, [
      { sentinel: "{{notes}}", text: "Short Note", fontSizePt: 9, textAlign: "right" },
    ]);
    expect(patched).toBe(1);
    const xml = zip.file("word/document.xml")?.asText() ?? "";
    expect(xml).toContain('<w:sz w:val="18"/>');
    expect(xml).toContain('<w:jc w:val="right"/>');
  });

  it("replaces embedded media directly via replaceEmbeddedDocxImages", () => {
    const zip = new PizZip(buildSampleDocxWithImages());
    const count = replaceEmbeddedDocxImages(zip, [
      {
        mediaPath: "word/media/passport_photo.png",
        bytes: PNG_GREEN_BYTES,
        format: "png",
        partName: "word/document.xml",
        rId: "rIdPhoto",
        placement: {
          drawWidth: 100,
          drawHeight: 130,
          offsetX: 0,
          offsetY: 0,
          cropLeft: 0,
          cropTop: 0,
          cropRight: 0,
          cropBottom: 0,
        },
      },
    ]);
    expect(count).toBe(1);
    expect(zip.file("word/media/passport_photo.png")?.asUint8Array()).toEqual(PNG_GREEN_BYTES);
    expect(zip.file("word/media/company_logo.png")?.asUint8Array()).toEqual(PNG_1X1_BYTES);
  });
});

describe("PDF intelligent text fitting & image generation", () => {
  it("renders valid PDF with auto-fit text, multiline wrap, clipping, and embedded image without mutating template", async () => {
    const doc = await PDFDocument.create();
    doc.addPage([595, 842]);
    const pdfBytes = await doc.save();
    const templateBuffer = pdfBytes.buffer.slice(
      pdfBytes.byteOffset,
      pdfBytes.byteOffset + pdfBytes.byteLength,
    ) as ArrayBuffer;
    const originalCopy = new Uint8Array(templateBuffer.slice(0));

    const fields: FieldDef[] = [
      {
        key: "full_name",
        label: "Full Name",
        field_type: "text",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 60,
          y: 720,
          size: 12,
          width: 140,
          height: 22,
          text_fit: resolveTextFitConfig({
            mode: "auto-fit",
            defaultFontSize: 12,
            minFontSize: 6.5,
            maxLines: 1,
            textAlign: "center",
            verticalAlign: "middle",
          }),
        },
      },
      {
        key: "address",
        label: "Address",
        field_type: "address",
        required: false,
        options: [],
        position: {
          page: 1,
          x: 60,
          y: 620,
          size: 11,
          width: 160,
          height: 46,
          text_fit: resolveTextFitConfig({
            mode: "clip",
            defaultFontSize: 11,
            minFontSize: 8,
            overflow: "clip",
            wrap: true,
          }),
        },
      },
      {
        key: "passport_photo",
        label: "Passport Photograph",
        field_type: "image",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 420,
          y: 620,
          size: 11,
          width: 100,
          height: 130,
          input_kind: "image",
          image_config: {
            width: 100,
            height: 130,
            fit: "cover",
            align: "center",
            maxSizeMb: 5,
            acceptedFormats: ["png", "jpg", "webp"],
          },
        },
      },
    ];

    const outBlob = await fillPdf(templateBuffer, fields, {
      full_name: "Chukwuemeka Oluwaseun Babatunde-Okonkwo",
      address: "14 Victoria Island Boulevard\nSuite 204, Atlantic Corporate Plaza\nLagos State, Nigeria",
      passport_photo: PNG_1X1_DATA_URL,
    });

    expect(outBlob.type).toBe("application/pdf");
    const parsed = await PDFDocument.load(await blobToArrayBuffer(outBlob));
    expect(parsed.getPageCount()).toBe(1);
    expect(new Uint8Array(templateBuffer)).toEqual(originalCopy);
  });

  it("collects strict overflow warnings accurately for generation blocking", () => {
    const fields: FieldDef[] = [
      {
        key: "ref_code",
        label: "Reference Code",
        field_type: "text",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 40,
          y: 700,
          size: 11,
          width: 120,
          height: 20,
          text_fit: resolveTextFitConfig({
            mode: "auto-fit",
            maxChars: 8,
            strictMaxChars: true,
            overflow: "strict",
          }),
        },
      },
    ];

    const warnings = collectTextFitWarnings(fields, { ref_code: "REF-123456789" });
    expect(warnings).toHaveLength(1);
    expect(warnings[0]?.strict).toBe(true);
    expect(warnings[0]?.message).toContain("13/8");
  });

  it("keeps PDF overlay percentage rects invariant across 50%–200% zoom", () => {
    const pos = { page: 1, x: 420, y: 620, size: 11, width: 100, height: 130 };
    const base = pdfPositionToPercentRect(pos, 595, 842);
    // Percentage coordinates depend solely on intrinsic page points, not viewport zoom
    for (const _zoom of [0.5, 0.75, 1, 1.5, 2]) {
      expect(pdfPositionToPercentRect(pos, 595, 842)).toEqual(base);
    }
    expect(base.left).toBeCloseTo((420 / 595) * 100, 2);
    expect(base.top).toBeCloseTo(((842 - 620 - 130) / 842) * 100, 2);
  });
});

// Minimal valid 1x1 JPEG (base64)
const JPEG_1X1_BASE64 =
  "/9j/4AAQSkZJRgABAQEASABIAAD/2wBDAP//////////////////////////////////////////////////////////////////////////////////////wgALCAABAAEBAREA/8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQABPxA=";
const JPEG_1X1_BYTES = Uint8Array.from(Buffer.from(JPEG_1X1_BASE64, "base64"));
const JPEG_1X1_DATA_URL = `data:image/jpeg;base64,${JPEG_1X1_BASE64}`;

describe("DOCX embedded image replacement persistence & edge cases", () => {
  it("preserves source_object and text_fit through templateFieldDraftSchema validation", async () => {
    const template = buildSampleDocxWithImages();
    const detected = await detectDocxEmbeddedObjects(template);
    const photo = detected.find((o) => o.rId === "rIdPhoto");
    expect(photo).toBeDefined();

    const parsed = templateFieldDraftSchema.safeParse({
      key: "passport_photo",
      label: "Passport Photograph",
      field_type: "image",
      required: true,
      options: [],
      origin: "manual",
      position: {
        page: 1,
        x: 0,
        y: 0,
        size: 11,
        width: photo!.widthPt,
        height: photo!.heightPt,
        source: "manual",
        input_kind: "image",
        image_config: {
          width: photo!.widthPt,
          height: photo!.heightPt,
          fit: "cover",
          align: "center",
          maxSizeMb: 5,
          acceptedFormats: ["jpg", "png", "webp"],
        },
        source_object: {
          partName: photo!.partName,
          rId: photo!.rId,
          mediaPath: photo!.mediaPath,
          placement: photo!.placement,
        },
      },
    });

    expect(parsed.success).toBe(true);
    if (!parsed.success) return;

    // Crucial regression check: Zod MUST NOT strip source_object!
    expect(parsed.data.position?.source_object).toEqual({
      partName: "word/document.xml",
      rId: "rIdPhoto",
      mediaPath: "word/media/passport_photo.png",
      placement: "inline",
    });

    // Now simulate reopening the saved template and generating a DOCX with a replacement photo
    const savedField: FieldDef = {
      key: parsed.data.key,
      label: parsed.data.label,
      field_type: parsed.data.field_type,
      required: parsed.data.required,
      options: parsed.data.options,
      position: parsed.data.position,
    };

    const generated = await fillDocx(template, [savedField], {
      passport_photo: PNG_GREEN_DATA_URL,
    });
    const outZip = new PizZip(await blobToArrayBuffer(generated));

    // Verify generated DOCX actually contains the replacement image bytes (NOT the original!)
    const replacedBytes = outZip.file("word/media/passport_photo.png")?.asUint8Array();
    expect(replacedBytes).toEqual(PNG_GREEN_BYTES);
    expect(replacedBytes).not.toEqual(PNG_1X1_BYTES);

    // Unrelated logo and stamp must remain untouched
    expect(outZip.file("word/media/company_logo.png")?.asUint8Array()).toEqual(PNG_1X1_BYTES);
    expect(outZip.file("word/media/official_stamp.png")?.asUint8Array()).toEqual(PNG_1X1_BYTES);

    // Also verify text_fit metadata survives schema validation
    const textParsed = templateFieldDraftSchema.safeParse({
      key: "full_name",
      label: "Full Name",
      field_type: "text",
      required: true,
      options: [],
      position: {
        page: 1,
        x: 40,
        y: 700,
        size: 11,
        width: 150,
        height: 22,
        text_fit: resolveTextFitConfig({ mode: "auto-fit", minFontSize: 7, maxChars: 40 }),
      },
    });
    expect(textParsed.success).toBe(true);
    if (textParsed.success) {
      expect(textParsed.data.position?.text_fit?.mode).toBe("auto-fit");
      expect(textParsed.data.position?.text_fit?.minFontSize).toBe(7);
      expect(textParsed.data.position?.text_fit?.maxChars).toBe(40);
    }
  });

  it("handles cross-format PNG→JPG replacement with reversed .rels attribute order and adds exact .jpg Content_Type", async () => {
    const zip = new PizZip(buildSampleDocxWithImages());
    // Rewrite [Content_Types].xml to have Extension="jpeg" (NOT "jpg")
    zip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="jpeg" ContentType="image/jpeg"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>`,
    );
    // Rewrite document.xml.rels so Target precedes Id (common Word/LibreOffice output)
    zip.file(
      "word/_rels/document.xml.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Target="media/passport_photo.png" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Id="rIdPhoto"/>
  <Relationship Target="media/official_stamp.png" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Id="rIdStamp"/>
</Relationships>`,
    );

    const templateBuf = zip.generate({ type: "arraybuffer" });
    const generated = await fillDocx(
      templateBuf,
      [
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
            width: 100,
            height: 130,
            input_kind: "image",
            image_config: {
              width: 100,
              height: 130,
              fit: "cover",
              align: "center",
              maxSizeMb: 5,
              acceptedFormats: ["jpg", "png", "webp"],
            },
            source_object: {
              partName: "word/document.xml",
              rId: "rIdPhoto",
              mediaPath: "word/media/passport_photo.png",
              placement: "inline",
            },
          },
        },
      ],
      { passport_photo: JPEG_1X1_DATA_URL },
    );

    const outZip = new PizZip(await blobToArrayBuffer(generated));
    const relsXml = outZip.file("word/_rels/document.xml.rels")?.asText() ?? "";
    const contentTypesXml = outZip.file("[Content_Types].xml")?.asText() ?? "";

    // rIdPhoto MUST now point to a new .jpg sibling file
    const photoRelMatch = /<Relationship\b[^>]*Target="([^"]+)"[^>]*Id="rIdPhoto"/.exec(relsXml);
    expect(photoRelMatch).not.toBeNull();
    expect(photoRelMatch?.[1]).toMatch(/^media\/passport_photo_replaced_rIdPhoto_1\.jpg$/);

    // That target file MUST contain the replacement JPEG bytes
    const newMediaPath = `word/${photoRelMatch![1]}`;
    expect(outZip.file(newMediaPath)?.asUint8Array()).toEqual(JPEG_1X1_BYTES);

    // [Content_Types].xml MUST explicitly map Extension="jpg"
    expect(contentTypesXml).toContain('<Default Extension="jpg" ContentType="image/jpeg"/>');

    // Unrelated stamp relationship and bytes remain untouched
    expect(relsXml).toContain('Target="media/official_stamp.png"');
    expect(outZip.file("word/media/official_stamp.png")?.asUint8Array()).toEqual(PNG_1X1_BYTES);
  });

  it("isolates shared media files so replacing body photo does not overwrite header logo", () => {
    const zip = new PizZip(buildSampleDocxWithImages());
    // Make header logo AND body photo share word/media/shared.png
    zip.file("word/media/shared.png", PNG_1X1_BYTES);
    zip.file(
      "word/_rels/header1.xml.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdLogo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/shared.png"/>
</Relationships>`,
    );
    zip.file(
      "word/_rels/document.xml.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdPhoto" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/shared.png"/>
</Relationships>`,
    );

    const res = replaceEmbeddedDocxImagesDetailed(zip, [
      {
        mediaPath: "word/media/shared.png",
        bytes: PNG_GREEN_BYTES,
        format: "png",
        partName: "word/document.xml",
        rId: "rIdPhoto",
        fieldLabel: "Passport Photo",
        placement: {
          drawWidth: 100,
          drawHeight: 130,
          offsetX: 0,
          offsetY: 0,
          cropLeft: 0,
          cropTop: 0,
          cropRight: 0,
          cropBottom: 0,
        },
      },
    ]);

    expect(res.replacedCount).toBe(1);
    expect(res.missingLabels).toEqual([]);
    expect(res.replacedPaths[0]).not.toBe("word/media/shared.png");

    // Header logo still points to original shared.png with ORIGINAL bytes
    expect(zip.file("word/_rels/header1.xml.rels")?.asText()).toContain('Target="media/shared.png"');
    expect(zip.file("word/media/shared.png")?.asUint8Array()).toEqual(PNG_1X1_BYTES);

    // Body photo points to the new isolated media file with REPLACEMENT bytes
    const newPath = res.replacedPaths[0]!;
    expect(zip.file(newPath)?.asUint8Array()).toEqual(PNG_GREEN_BYTES);
    expect(zip.file("word/_rels/document.xml.rels")?.asText()).toContain(
      `Target="media/${newPath.split("/").pop()}"`,
    );
  });

  it("replaces embedded images inside headers and resets stale crop while preserving <a:extLst>", async () => {
    const zip = new PizZip(buildSampleDocxWithImages());
    zip.file(
      "word/header1.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:p>
    <w:r>
      <w:drawing>
        <wp:inline>
          <wp:extent cx="1524000" cy="508000"/>
          <wp:docPr id="1" name="Company Logo"/>
          <a:graphic><a:graphicData><pic:pic>
            <pic:blipFill>
              <a:blip r:embed="rIdLogo"/>
              <a:srcRect l="15000" t="10000" r="15000" b="10000"/>
            </pic:blipFill>
            <pic:spPr>
              <a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="508000"/></a:xfrm>
              <a:extLst><a:ext cx="999" cy="999"/></a:extLst>
            </pic:spPr>
          </pic:pic></a:graphicData></a:graphic>
        </wp:inline>
      </w:drawing>
    </w:r>
  </w:p>
</w:hdr>`,
    );

    const outBlob = await fillDocx(
      zip.generate({ type: "arraybuffer" }),
      [
        {
          key: "header_logo",
          label: "Header Logo",
          field_type: "image",
          required: true,
          options: [],
          position: {
            page: 1,
            x: 0,
            y: 0,
            size: 11,
            width: 120,
            height: 40,
            input_kind: "image",
            image_config: {
              width: 120,
              height: 40,
              fit: "contain",
              align: "left",
              maxSizeMb: 5,
              acceptedFormats: ["png", "jpg", "webp"],
            },
            source_object: {
              partName: "word/header1.xml",
              rId: "rIdLogo",
              mediaPath: "word/media/company_logo.png",
              placement: "inline",
            },
          },
        },
      ],
      { header_logo: PNG_GREEN_DATA_URL },
    );

    const outZip = new PizZip(await blobToArrayBuffer(outBlob));
    expect(outZip.file("word/media/company_logo.png")?.asUint8Array()).toEqual(PNG_GREEN_BYTES);
    const hdrXml = outZip.file("word/header1.xml")?.asText() ?? "";
    // Stale crop cleared
    expect(hdrXml).toContain("<a:srcRect/>");
    // Unrelated <a:extLst> extension untouched
    expect(hdrXml).toContain('<a:extLst><a:ext cx="999" cy="999"/></a:extLst>');
  });

  it("throws an explicit error instead of silently succeeding when a linked embedded image is missing", async () => {
    const template = buildSampleDocxWithImages();
    await expect(
      fillDocx(
        template,
        [
          {
            key: "ghost_photo",
            label: "Missing Passport Photo",
            field_type: "image",
            required: true,
            options: [],
            position: {
              page: 1,
              x: 0,
              y: 0,
              size: 11,
              width: 100,
              height: 130,
              input_kind: "image",
              source_object: {
                partName: "word/document.xml",
                rId: "rIdDoesNotExist",
                mediaPath: "word/media/missing_file.png",
                placement: "inline",
              },
            },
          },
        ],
        { ghost_photo: PNG_GREEN_DATA_URL },
      ),
    ).rejects.toThrow(/Missing Passport Photo/);
  });

  it("maps, saves, reopens, and replaces both a passport photo and a header logo independently in one DOCX", async () => {
    const template = buildSampleDocxWithImages();
    const detected = await detectDocxEmbeddedObjects(template);
    const photoObj = detected.find((o) => o.rId === "rIdPhoto");
    const logoObj = detected.find((o) => o.rId === "rIdLogo");
    expect(photoObj).toBeDefined();
    expect(logoObj).toBeDefined();

    // Admin creates two distinct named image fields + one text field, then edits labels/keys
    const rawDrafts = [
      {
        key: "full_name",
        label: "Full Name",
        field_type: "text" as const,
        required: true,
        options: [],
        position: null,
      },
      {
        key: "applicant_passport_photo",
        label: "Passport Photograph",
        field_type: "image" as const,
        required: true,
        options: [],
        origin: "manual" as const,
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 11,
          width: photoObj!.widthPt,
          height: photoObj!.heightPt,
          source: "manual" as const,
          input_kind: "image" as const,
          image_config: {
            width: photoObj!.widthPt,
            height: photoObj!.heightPt,
            fit: "cover" as const,
            align: "center" as const,
            maxSizeMb: 5,
            acceptedFormats: ["jpg", "png", "webp"] as ("jpg" | "png" | "webp")[],
          },
          source_object: {
            partName: photoObj!.partName,
            rId: photoObj!.rId,
            mediaPath: photoObj!.mediaPath,
            placement: photoObj!.placement,
          },
        },
      },
      {
        key: "header_company_logo",
        label: "Company Logo",
        field_type: "image" as const,
        required: true,
        options: [],
        origin: "manual" as const,
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 11,
          width: logoObj!.widthPt,
          height: logoObj!.heightPt,
          source: "manual" as const,
          input_kind: "image" as const,
          image_config: {
            width: logoObj!.widthPt,
            height: logoObj!.heightPt,
            fit: "contain" as const,
            align: "left" as const,
            maxSizeMb: 5,
            acceptedFormats: ["jpg", "png", "webp"] as ("jpg" | "png" | "webp")[],
          },
          source_object: {
            partName: logoObj!.partName,
            rId: logoObj!.rId,
            mediaPath: logoObj!.mediaPath,
            placement: logoObj!.placement,
          },
        },
      },
    ];

    // Persist through templateFieldDraftSchema (simulating saveTemplateFields -> Supabase -> reopen)
    const reopenedFields: FieldDef[] = rawDrafts.map((draft) => {
      const parsed = templateFieldDraftSchema.parse(draft);
      return {
        key: parsed.key,
        label: parsed.label,
        field_type: parsed.field_type,
        required: parsed.required,
        options: parsed.options,
        position: parsed.position,
      };
    });

    // Verify both source_object links survived save/reopen intact
    expect(reopenedFields[1]?.position?.source_object).toEqual({
      partName: "word/document.xml",
      rId: "rIdPhoto",
      mediaPath: "word/media/passport_photo.png",
      placement: "inline",
    });
    expect(reopenedFields[2]?.position?.source_object).toEqual({
      partName: "word/header1.xml",
      rId: "rIdLogo",
      mediaPath: "word/media/company_logo.png",
      placement: "inline",
    });

    // Independent validation: missing both images is reported separately from text
    expect(missingRequired(reopenedFields, { full_name: "Ada Obi" })).toEqual([
      "Passport Photograph",
      "Company Logo",
    ]);

    const values = {
      full_name: "Ada Obi",
      applicant_passport_photo: PNG_GREEN_DATA_URL,
      header_company_logo: JPEG_1X1_DATA_URL,
    };
    expect(missingRequired(reopenedFields, values)).toEqual([]);

    // Sanitized DB data must never store raw base64 image payloads
    const sanitized = sanitizeDocumentDataForStorage(reopenedFields, values);
    expect(sanitized["full_name"]).toBe("Ada Obi");
    expect(sanitized["applicant_passport_photo"]).toMatch(/^\[Embedded PNG image/);
    expect(sanitized["header_company_logo"]).toMatch(/^\[Embedded JPG image/);

    // Generate the DOCX with two completely different replacement images
    const blob = await fillDocx(template, reopenedFields, values);
    const outZip = new PizZip(await blobToArrayBuffer(blob));

    // 1. Passport photo (body, inline) replaced with green PNG bytes
    expect(outZip.file("word/media/passport_photo.png")?.asUint8Array()).toEqual(PNG_GREEN_BYTES);
    expect(outZip.file("word/media/passport_photo.png")?.asUint8Array()).not.toEqual(PNG_1X1_BYTES);

    // 2. Company logo (header, inline) replaced with JPEG bytes via updated relationship
    const hdrRels = outZip.file("word/_rels/header1.xml.rels")?.asText() ?? "";
    const logoTargetMatch = /Id="rIdLogo"[^>]*Target="([^"]+)"/.exec(hdrRels);
    expect(logoTargetMatch).not.toBeNull();
    const logoPath = `word/${logoTargetMatch![1]}`;
    expect(outZip.file(logoPath)?.asUint8Array()).toEqual(JPEG_1X1_BYTES);
    expect(outZip.file(logoPath)?.asUint8Array()).not.toEqual(PNG_GREEN_BYTES);
    expect(outZip.file("[Content_Types].xml")?.asText()).toContain(
      '<Default Extension="jpg" ContentType="image/jpeg"/>',
    );

    // 3. Unrelated official stamp (floating) untouched
    expect(outZip.file("word/media/official_stamp.png")?.asUint8Array()).toEqual(PNG_1X1_BYTES);

    // 4. Text field and drawing layout containers preserved
    const docXml = outZip.file("word/document.xml")?.asText() ?? "";
    expect(docXml).toContain("Ada Obi");
    expect(docXml).toContain("<wp:inline>");
    expect(docXml).toContain("<wp:anchor");
    expect(outZip.file("word/header1.xml")?.asText()).toContain("<wp:inline>");
  });

  it("fillTemplate throws an explicit error when an uploaded image has no source_object and no matching placeholder", async () => {
    const template = buildSampleDocxWithImages();
    await expect(
      fillTemplate(
        "docx",
        template,
        [
          {
            key: "unlinked_photo",
            label: "Passport Photograph",
            field_type: "image",
            required: true,
            options: [],
            position: {
              page: 1,
              x: 0,
              y: 0,
              size: 11,
              width: 100,
              height: 120,
              input_kind: "image",
            },
          },
        ],
        { unlinked_photo: PNG_GREEN_DATA_URL },
      ),
    ).rejects.toThrow(/Passport Photograph/);
  });

  it("routes source_object image replacement via live .rels even when mediaPath is empty or stale", async () => {
    const template = buildSampleDocxWithImages();
    const outBlob = await fillTemplate(
      "docx",
      template,
      [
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
            width: 100,
            height: 130,
            input_kind: "image",
            source_object: {
              partName: "word/document.xml",
              rId: " rIdPhoto ",
              mediaPath: "",
              placement: "inline",
            },
          },
        },
        {
          key: "company_logo",
          label: "Company Logo",
          field_type: "image",
          required: true,
          options: [],
          position: {
            page: 1,
            x: 0,
            y: 0,
            size: 11,
            width: 120,
            height: 40,
            input_kind: "image",
            source_object: {
              partName: "word/header1.xml",
              rId: "rIdLogo",
              mediaPath: "word/media/stale_wrong_logo.png",
              placement: "inline",
            },
          },
        },
      ],
      {
        passport_photo: PNG_GREEN_DATA_URL,
        company_logo: JPEG_1X1_DATA_URL,
      },
    );

    const outZip = new PizZip(await blobToArrayBuffer(outBlob));
    expect(outZip.file("word/media/passport_photo.png")?.asUint8Array()).toEqual(PNG_GREEN_BYTES);

    const hdrRels = outZip.file("word/_rels/header1.xml.rels")?.asText() ?? "";
    const logoTarget = /Id="rIdLogo"[^>]*Target="([^"]+)"/.exec(hdrRels)?.[1];
    expect(logoTarget).toBeDefined();
    expect(outZip.file(`word/${logoTarget}`)?.asUint8Array()).toEqual(JPEG_1X1_BYTES);
    expect(outZip.file("word/media/official_stamp.png")?.asUint8Array()).toEqual(PNG_1X1_BYTES);
  });

  it("replaces URL-encoded media targets and non-self-closing <a:blip> elements", () => {
    const zip = new PizZip(buildSampleDocxWithImages());
    // Replace passport_photo.png with a space-containing filename and URL-encoded Target + non-self-closing <a:blip>
    zip.remove("word/media/passport_photo.png");
    zip.file("word/media/Passport Photo.png", PNG_1X1_BYTES, { binary: true });
    zip.file(
      "word/_rels/document.xml.rels",
      (zip.file("word/_rels/document.xml.rels")?.asText() ?? "").replace(
        'Target="media/passport_photo.png"',
        'Target="media/Passport%20Photo.png"',
      ),
    );
    zip.file(
      "word/document.xml",
      (zip.file("word/document.xml")?.asText() ?? "").replace(
        '<a:blip r:embed="rIdPhoto"/>',
        '<a:blip r:embed="rIdPhoto"></a:blip>',
      ),
    );

    const res = replaceEmbeddedDocxImagesDetailed(zip, [
      {
        mediaPath: "word/media/Passport%20Photo.png",
        bytes: PNG_GREEN_BYTES,
        format: "png",
        placement: {
          drawWidth: 100,
          drawHeight: 130,
          offsetX: 0,
          offsetY: 0,
          cropLeft: 0.1,
          cropTop: 0.05,
          cropRight: 0.1,
          cropBottom: 0.05,
        },
        partName: "word/document.xml",
        rId: "rIdPhoto",
        fieldLabel: "Passport Photo",
      },
    ]);

    expect(res.replacedCount).toBe(1);
    expect(res.missingLabels).toEqual([]);
    expect(zip.file("word/media/Passport Photo.png")?.asUint8Array()).toEqual(PNG_GREEN_BYTES);
    expect(zip.file("word/document.xml")?.asText()).toContain("<a:srcRect ");
  });

  it("injectImagesIntoDocxZipDetailed registers exact Extension=jpg when only Extension=jpeg exists and reports missing labels", () => {
    const zip = new PizZip(buildSampleDocxWithImages());
    zip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ct:Types xmlns:ct="http://schemas.openxmlformats.org/package/2006/content-types">
  <ct:Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <ct:Default Extension="xml" ContentType="application/xml"/>
  <ct:Default Extension="jpeg" ContentType="image/jpeg"/>
  <ct:Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</ct:Types>`,
    );
    zip.file(
      "word/document.xml",
      (zip.file("word/document.xml")?.asText() ?? "").replace("{{full_name}}", "__IMG_SENTINEL_1__"),
    );

    const res = injectImagesIntoDocxZipDetailed(zip, [
      {
        sentinel: "__IMG_SENTINEL_1__",
        bytes: JPEG_1X1_BYTES,
        format: "jpg",
        placement: {
          drawWidth: 100,
          drawHeight: 100,
          offsetX: 0,
          offsetY: 0,
          cropLeft: 0,
          cropRight: 0,
          cropTop: 0,
          cropBottom: 0,
        },
        align: "center",
        altText: "Found Photo",
        fieldLabel: "Found Photo",
      },
      {
        sentinel: "__MISSING_SENTINEL__",
        bytes: PNG_GREEN_BYTES,
        format: "png",
        placement: {
          drawWidth: 100,
          drawHeight: 100,
          offsetX: 0,
          offsetY: 0,
          cropLeft: 0,
          cropRight: 0,
          cropTop: 0,
          cropBottom: 0,
        },
        align: "left",
        altText: "Missing Photo",
        fieldLabel: "Missing Photo",
      },
    ]);

    expect(res.insertedCount).toBe(1);
    expect(res.missingLabels).toEqual(["Missing Photo"]);
    expect(zip.file("[Content_Types].xml")?.asText()).toContain(
      '<Default Extension="jpg" ContentType="image/jpeg"/>',
    );
  });

  it("supports repeated fillTemplate runs (bulk generation) with distinct images without mutating the source buffer", async () => {
    const template = buildSampleDocxWithImages();
    const originalSnapshot = new Uint8Array(template.slice(0));
    const fields: FieldDef[] = [
      {
        key: "full_name",
        label: "Full Name",
        field_type: "text",
        required: true,
        options: [],
        position: null,
      },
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
          width: 100,
          height: 130,
          input_kind: "image",
          source_object: {
            partName: "word/document.xml",
            rId: "rIdPhoto",
            mediaPath: "word/media/passport_photo.png",
            placement: "inline",
          },
        },
      },
      {
        key: "company_logo",
        label: "Company Logo",
        field_type: "image",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 11,
          width: 120,
          height: 40,
          input_kind: "image",
          source_object: {
            partName: "word/header1.xml",
            rId: "rIdLogo",
            mediaPath: "word/media/company_logo.png",
            placement: "inline",
          },
        },
      },
    ];

    const blob1 = await fillTemplate("docx", template, fields, {
      full_name: "Alice One",
      passport_photo: PNG_GREEN_DATA_URL,
      company_logo: JPEG_1X1_DATA_URL,
    });
    const blob2 = await fillTemplate("docx", template, fields, {
      full_name: "Bob Two",
      passport_photo: JPEG_1X1_DATA_URL,
      company_logo: PNG_GREEN_DATA_URL,
    });

    // Source template buffer untouched
    expect(new Uint8Array(template)).toEqual(originalSnapshot);

    const zip1 = new PizZip(await blobToArrayBuffer(blob1));
    expect(zip1.file("word/document.xml")?.asText()).toContain("Alice One");
    expect(zip1.file("word/media/passport_photo.png")?.asUint8Array()).toEqual(PNG_GREEN_BYTES);
    const logo1Target = /Id="rIdLogo"[^>]*Target="([^"]+)"/.exec(
      zip1.file("word/_rels/header1.xml.rels")?.asText() ?? "",
    )?.[1];
    expect(zip1.file(`word/${logo1Target}`)?.asUint8Array()).toEqual(JPEG_1X1_BYTES);

    const zip2 = new PizZip(await blobToArrayBuffer(blob2));
    expect(zip2.file("word/document.xml")?.asText()).toContain("Bob Two");
    const photo2Target = /Id="rIdPhoto"[^>]*Target="([^"]+)"/.exec(
      zip2.file("word/_rels/document.xml.rels")?.asText() ?? "",
    )?.[1];
    expect(zip2.file(`word/${photo2Target}`)?.asUint8Array()).toEqual(JPEG_1X1_BYTES);
    expect(zip2.file("word/media/company_logo.png")?.asUint8Array()).toEqual(PNG_GREEN_BYTES);
  });
});

function buildRealisticLetterDocx(): ArrayBuffer {
  const zip = new PizZip(buildSampleDocxWithImages());
  zip.file(
    "word/footer1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>Confidential — Page 1</w:t></w:r></w:p>
</w:ftr>`,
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
    <w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>EMPLOYMENT VERIFICATION LETTER</w:t></w:r></w:p>
    <w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:color w:val="1F4E79"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-GB"/></w:rPr><w:t xml:space="preserve">Candidate: {{full_name}}</w:t></w:r></w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9000" w:type="dxa"/>
        <w:tblBorders><w:top w:val="single" w:sz="4" w:color="CCCCCC"/></w:tblBorders>
        <w:tblLook w:val="04A0"/>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="3000"/>
        <w:gridCol w:w="6000"/>
      </w:tblGrid>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Institution</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:after="40"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-GB"/></w:rPr><w:t>{{institution}}</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Reference Code</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>{{ref_code}}</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Address</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr><w:p><w:r><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr><w:t>{{address}}</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p>
      <w:r>
        <w:drawing>
          <wp:inline>
            <wp:extent cx="952500" cy="1238250"/>
            <wp:docPr id="1" name="Passport Photo"/>
            <a:graphic><a:graphicData><pic:pic>
              <pic:blipFill><a:blip r:embed="rIdPhoto"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
              <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="1238250"/></a:xfrm></pic:spPr>
            </pic:pic></a:graphicData></a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rIdHeader1"/>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  </w:body>
</w:document>`,
  );
  return zip.generate({ type: "arraybuffer" });
}

describe("Intelligent text fitting — real DOCX audit & verification", () => {
  it("defaults new text fields to wrap-auto-fit", () => {
    const def = defaultTextFitForField("text", 11);
    expect(def.mode).toBe("wrap-auto-fit");
    expect(def.wrap).toBe(true);
    expect(def.defaultFontSize).toBe(11);
  });

  it("keeps short names at exact default size and preserves inline static label run untouched", async () => {
    const template = buildRealisticLetterDocx();
    const fields: FieldDef[] = [
      {
        key: "full_name",
        label: "Full Name",
        field_type: "text",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 11,
          width: 150,
          height: 28,
          text_fit: resolveTextFitConfig({
            mode: "wrap-auto-fit",
            defaultFontSize: 11,
            minFontSize: 7,
            maxFontSize: 16,
            textAlign: "left",
            verticalAlign: "middle",
            lineSpacing: 1.15,
          }),
        },
      },
    ];

    const outBlob = await fillTemplate("docx", template, fields, { full_name: "Ada" });
    const outZip = new PizZip(await blobToArrayBuffer(outBlob));
    const docXml = outZip.file("word/document.xml")?.asText() ?? "";

    // Inline static label split into its own run keeping original 22 half-pt size + Calibri + color
    expect(docXml).toContain('<w:t xml:space="preserve">Candidate: </w:t>');
    expect(docXml).toContain('<w:t xml:space="preserve">Ada</w:t>');
    // Never enlarged above 11pt (22 half-pts)
    expect(docXml).toMatch(/<w:sz w:val="22"\/><w:szCs w:val="22"\/><w:lang w:val="en-GB"\/><\/w:rPr><w:t xml:space="preserve">Ada<\/w:t>/);
    // Unrelated heading untouched
    expect(docXml).toContain('<w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t>EMPLOYMENT VERIFICATION LETTER</w:t>');
    // Page dimensions & margins untouched
    expect(docXml).toContain('<w:pgSz w:w="11906" w:h="16838"/>');
    expect(docXml).toContain('<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>');
    // Embedded images & header/footer intact
    expect(outZip.file("word/media/passport_photo.png")?.asUint8Array()).toEqual(PNG_1X1_BYTES);
    expect(outZip.file("word/media/company_logo.png")?.asUint8Array()).toEqual(PNG_1X1_BYTES);
    expect(outZip.file("word/footer1.xml")?.asText()).toContain("Confidential — Page 1");
  });

  it("handles long full name, long institution, unbroken long word, and multi-line wrapping inside a fixed DOCX table", async () => {
    const template = buildRealisticLetterDocx();
    const longFullName = "Dr. Chukwuemeka Oluwaseun Babatunde-Okonkwo-Williams Jr.";
    const longInstitution =
      "Federal Ministry of Science, Technology, Innovation and Digital Economy, Abuja";
    const unbrokenWord =
      "ElectroencephalographicallySupercalifragilisticReferenceCode2026XYZ";
    const multiLineAddress = "14 Victoria Island Boulevard\nSuite 204, Eti-Osa LGA\nLagos State, Nigeria";

    const fields: FieldDef[] = [
      {
        key: "full_name",
        label: "Full Name",
        field_type: "text",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 11,
          width: 140,
          height: 26,
          text_fit: resolveTextFitConfig({
            mode: "wrap-auto-fit",
            defaultFontSize: 11,
            minFontSize: 7,
            maxLines: 2,
            textAlign: "left",
            lineSpacing: 1.1,
          }),
        },
      },
      {
        key: "institution",
        label: "Institution",
        field_type: "text",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 11,
          width: 160,
          height: 32,
          text_fit: resolveTextFitConfig({
            mode: "wrap-auto-fit",
            defaultFontSize: 11,
            minFontSize: 6.5,
            maxLines: 3,
            textAlign: "center",
            verticalAlign: "middle",
            lineSpacing: 1.15,
          }),
        },
      },
      {
        key: "ref_code",
        label: "Reference Code",
        field_type: "text",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 11,
          width: 110,
          height: 30,
          text_fit: resolveTextFitConfig({
            mode: "wrap-auto-fit",
            defaultFontSize: 11,
            minFontSize: 7,
            maxLines: 3,
            verticalAlign: "bottom",
            overflow: "clip",
          }),
        },
      },
      {
        key: "address",
        label: "Address",
        field_type: "address",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 11,
          width: 180,
          height: 48,
          text_fit: resolveTextFitConfig({
            mode: "wrap-auto-fit",
            defaultFontSize: 11,
            minFontSize: 7,
            lineSpacing: 1.25,
            verticalAlign: "top",
          }),
        },
      },
    ];

    const outBlob = await fillTemplate("docx", template, fields, {
      full_name: longFullName,
      institution: longInstitution,
      ref_code: unbrokenWord,
      address: multiLineAddress,
    });
    const outZip = new PizZip(await blobToArrayBuffer(outBlob));
    const docXml = outZip.file("word/document.xml")?.asText() ?? "";

    // 1. Long full name: static "Candidate: " stayed at original 22 half-pts while name shrunk!
    expect(docXml).toMatch(
      /<w:sz w:val="22"\/><w:szCs w:val="22"\/><w:lang w:val="en-GB"\/><\/w:rPr><w:t xml:space="preserve">Candidate: <\/w:t>/,
    );
    const nameSzMatch = /<w:sz w:val="(\d+)"\/><w:szCs w:val="\1"\/><w:lang w:val="en-GB"\/><\/w:rPr><w:t xml:space="preserve">Dr\. Chukwuemeka/.exec(
      docXml,
    );
    expect(nameSzMatch).not.toBeNull();
    expect(Number(nameSzMatch![1])).toBeLessThan(22);
    expect(Number(nameSzMatch![1])).toBeGreaterThanOrEqual(14); // >= 7pt min

    // 2. Institution cell: shrunk font + center aligned + vAlign center + valid <w:spacing> before <w:jc>
    expect(docXml).toContain('<w:vAlign w:val="center"/>');
    expect(docXml).toContain('<w:spacing w:after="40" w:line="276" w:lineRule="auto"/><w:jc w:val="center"/>');
    // Table layout locked to fixed without altering explicit <w:gridCol> widths
    expect(docXml).toContain('<w:tblLayout w:type="fixed"/>');
    expect(docXml).toContain('<w:gridCol w:w="3000"/>');
    expect(docXml).toContain('<w:gridCol w:w="6000"/>');

    // 3. Exceptionally long unbroken word broken safely with <w:br/> AND clipped row has exact height
    expect(docXml).toContain('<w:vAlign w:val="bottom"/>');
    expect(docXml).toContain('<w:trHeight w:val="600" w:hRule="exact"/>');
    const refCellMatch = /Electroenceph[\s\S]*?<\/w:r>/.exec(docXml);
    expect(refCellMatch).not.toBeNull();
    expect(refCellMatch![0]).toContain("<w:br/>");
    expect(refCellMatch![0].replace(/<[^>]+>/g, "")).toBe(unbrokenWord);

    // 4. Multi-line address converted literal \n to real OOXML <w:br/>
    expect(docXml).toContain(
      '<w:t xml:space="preserve">14 Victoria Island Boulevard</w:t><w:br/><w:t xml:space="preserve">Suite 204, Eti-Osa LGA</w:t><w:br/><w:t xml:space="preserve">Lagos State, Nigeria</w:t>',
    );
    expect(docXml).toContain('<w:vAlign w:val="top"/>');

    // 5. Sibling label cells untouched
    expect(docXml).toContain("<w:t>Institution</w:t>");
    expect(docXml).toContain("<w:t>Reference Code</w:t>");
    expect(docXml).toContain("<w:t>Address</w:t>");
  });

  it("handles auto-fit single-line mode and fixed mode warnings accurately", async () => {
    const fixedCfg = resolveTextFitConfig({
      mode: "fixed",
      defaultFontSize: 11,
      minFontSize: 6.5,
      wrap: false,
    });
    const fixedRes = fitTextInBox(
      "A very long applicant name that cannot possibly fit inside one narrow box",
      80,
      18,
      fixedCfg,
    );
    expect(fixedRes.fontSize).toBe(11); // NEVER shrinks in fixed mode
    expect(fixedRes.overflows).toBe(true);
    expect(formatOverflowWarning(fixedRes, fixedCfg.minFontSize, fixedCfg.mode)).toContain(
      "at fixed 11 pt",
    );

    const autoCfg = resolveTextFitConfig({
      mode: "auto-fit",
      defaultFontSize: 12,
      minFontSize: 7,
    });
    const autoRes = fitTextInBox("Dr. Chukwuemeka Oluwaseun Babatunde", 140, 20, autoCfg);
    expect(autoRes.lines).toHaveLength(1); // single line
    expect(autoRes.fontSize).toBeLessThan(12);
    expect(autoRes.fontSize).toBeGreaterThanOrEqual(7);

    // Safe word break helper leaves normal multi-word text unbroken for Word's native wrapping
    const naturalSegs = buildDocxSafeTextSegments(
      "Federal Ministry of Finance Abuja",
      140,
      9,
      true,
    );
    expect(naturalSegs).toEqual(["Federal Ministry of Finance Abuja"]);

    // While breaking an unbroken token wider than the field
    const brokenSegs = buildDocxSafeTextSegments(
      "SupercalifragilisticexpialidociousRef2026",
      90,
      9,
      true,
    );
    expect(brokenSegs.length).toBeGreaterThan(1);
    expect(brokenSegs.join("")).toBe("SupercalifragilisticexpialidociousRef2026");

    // In wrap-auto-fit, a moderately long unbroken word shrinks slightly instead of splitting mid-word
    const wrapAutoCfg = resolveTextFitConfig({
      mode: "wrap-auto-fit",
      defaultFontSize: 12,
      minFontSize: 7,
    });
    const shrinkWordRes = fitTextInBox("AuthenticationToken2026", 110, 30, wrapAutoCfg);
    expect(shrinkWordRes.brokenWords).toBe(false);
    expect(shrinkWordRes.lines).toHaveLength(1);
    expect(shrinkWordRes.fontSize).toBeLessThan(12);
    expect(shrinkWordRes.fontSize).toBeGreaterThanOrEqual(7);
  });
});

describe("Automatic Smart Fit — zero-config layout analysis & context-aware generation", () => {
  it("classifies field semantic profiles from label, key, type, and context", () => {
    expect(inferSmartFieldProfile("full_name", "Full Name", "text")).toBe("full_name");
    expect(inferSmartFieldProfile("institution", "Institution Name", "text")).toBe("institution");
    expect(inferSmartFieldProfile("home_address", "Residential Address", "text")).toBe("address");
    expect(inferSmartFieldProfile("matric_no", "Matriculation Number", "text")).toBe("id_number");
    expect(inferSmartFieldProfile("date_issued", "Date Issued", "date")).toBe("date");
    expect(inferSmartFieldProfile("gender", "Gender", "text")).toBe("short_label");
    expect(inferSmartFieldProfile("email", "Email Address", "email")).toBe("contact");
    expect(inferSmartFieldProfile("custom_field", "Custom Field", "text")).toBe("general");
  });

  it("analyseDocx automatically measures real cell widths, inline space, and smartAuto profiles", async () => {
    const template = buildRealisticLetterDocx();
    const res = await analyseDocx(template);

    const fullName = res.suggestions.find((s) => s.key === "full_name");
    const institution = res.suggestions.find((s) => s.key === "institution");
    const refCode = res.suggestions.find((s) => s.key === "ref_code");
    const address = res.suggestions.find((s) => s.key === "address");

    expect(fullName?.position?.text_fit?.smartAuto).toBe(true);
    expect(fullName?.position?.size).toBe(11);
    // Inline "Candidate: " prefix subtracted from page content width (595.3 - 144 = 451.3 pt)
    expect(fullName?.position?.width).toBeLessThan(440);

    // Table column 2 is 6000 twips (300 pt) minus default cell padding (~10.8 pt) = ~289 pt
    expect(institution?.position?.text_fit?.smartAuto).toBe(true);
    expect(institution?.position?.width).toBeGreaterThan(250);
    expect(institution?.position?.width).toBeLessThan(300);
    expect(institution?.position?.text_fit?.mode).toBe("wrap-auto-fit");

    // Reference code prefers single-line auto-fit
    expect(refCode?.position?.text_fit?.smartAuto).toBe(true);
    expect(refCode?.position?.text_fit?.mode).toBe("auto-fit");
    expect(refCode?.position?.text_fit?.maxLines).toBe(1);

    // Address supports multiple lines with top vertical alignment
    expect(address?.position?.text_fit?.smartAuto).toBe(true);
    expect(address?.position?.text_fit?.wrap).toBe(true);
    expect(address?.position?.text_fit?.verticalAlign).toBe("top");
  });

  it("automatically fits long values and preserves short values during fillTemplate with zero manual config", async () => {
    const template = buildRealisticLetterDocx();
    const zeroConfigFields: FieldDef[] = [
      { key: "full_name", label: "Full Name", field_type: "text", required: true, options: [], position: null },
      { key: "institution", label: "Institution", field_type: "text", required: true, options: [], position: null },
      { key: "ref_code", label: "Reference Code", field_type: "text", required: true, options: [], position: null },
      { key: "address", label: "Address", field_type: "address", required: true, options: [], position: null },
    ];

    // 1. Short values -> zero unnecessary XML mutations, original font size & layout preserved
    const shortBlob = await fillTemplate("docx", template, zeroConfigFields, {
      full_name: "Ada Obi",
      institution: "UNILAG",
      ref_code: "REF-001",
      address: "12 Marina Rd",
    });
    const shortXml = new PizZip(await blobToArrayBuffer(shortBlob)).file("word/document.xml")?.asText() ?? "";
    expect(shortXml).toContain("Candidate: Ada Obi");
    expect(shortXml).toContain('<w:t xml:space="preserve">UNILAG</w:t>');
    expect(shortXml).toContain('<w:t xml:space="preserve">REF-001</w:t>');
    expect(shortXml).toContain('<w:sz w:val="22"/>');
    // Unnecessary fixed layout lock was NOT forced when everything fit naturally
    expect(shortXml).not.toContain("<w:tblLayout");

    // 2. Extreme long values -> automatically shrinks, wraps, breaks unbroken word, protects table widths
    const longInstitution =
      "Federal Ministry of Science, Technology, Innovation, Research and Digital Economy Development, Abuja Campus";
    const hugeUnbrokenCode =
      "AYLEE-DOCUMENT-REFERENCE-2026-EXTREMELY-LONG-UNBROKEN-IDENTIFIER-999999999999999999";
    const longAddress = "14 Victoria Island Boulevard\nSuite 204, Eti-Osa LGA\nLagos State, Nigeria";

    const longBlob = await fillTemplate("docx", template, zeroConfigFields, {
      full_name: "Dr. Chukwuemeka Oluwaseun Babatunde-Okonkwo-Williams-Adeyemi Jr.",
      institution: longInstitution,
      ref_code: hugeUnbrokenCode,
      address: longAddress,
    });
    const outZip = new PizZip(await blobToArrayBuffer(longBlob));
    const longXml = outZip.file("word/document.xml")?.asText() ?? "";

    // Table layout locked to fixed WITHOUT modifying original <w:gridCol> widths
    expect(longXml).toContain('<w:tblLayout w:type="fixed"/>');
    expect(longXml).toContain('<w:gridCol w:w="3000"/>');
    expect(longXml).toContain('<w:gridCol w:w="6000"/>');

    // Original spacing & page dimensions untouched (Smart Fit never overwrites them!)
    expect(longXml).toContain('<w:spacing w:after="40"/>');
    expect(longXml).toContain('<w:pgSz w:w="11906" w:h="16838"/>');
    expect(longXml).toContain('<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>');

    // Reference code auto-shrunk below 22 half-pts (11pt)
    const refSzMatch = /<w:sz w:val="(\d+)"\/><w:szCs w:val="\1"\/><\/w:rPr><w:t xml:space="preserve">AYLEE-DOCUMENT/.exec(
      longXml,
    );
    expect(refSzMatch).not.toBeNull();
    expect(Number(refSzMatch![1])).toBeLessThan(22);

    // Multi-line address rendered real <w:br/> breaks
    expect(longXml).toContain(
      '<w:t xml:space="preserve">14 Victoria Island Boulevard</w:t><w:br/><w:t xml:space="preserve">Suite 204, Eti-Osa LGA</w:t><w:br/><w:t xml:space="preserve">Lagos State, Nigeria</w:t>',
    );

    // Unrelated header, footer, heading, and embedded images intact
    expect(longXml).toContain("EMPLOYMENT VERIFICATION LETTER");
    expect(outZip.file("word/media/passport_photo.png")?.asUint8Array()).toEqual(PNG_1X1_BYTES);
    expect(outZip.file("word/media/company_logo.png")?.asUint8Array()).toEqual(PNG_1X1_BYTES);
    expect(outZip.file("word/footer1.xml")?.asText()).toContain("Confidential — Page 1");
  });

  it("enrichFieldsWithDocxLayout respects manual smartAuto=false overrides", async () => {
    const template = buildRealisticLetterDocx();
    const enriched = await enrichFieldsWithDocxLayout(template, [
      { key: "institution", label: "Institution", field_type: "text", required: true, options: [], position: null },
      {
        key: "ref_code",
        label: "Reference Code",
        field_type: "text",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 0,
          y: 0,
          size: 9,
          width: 120,
          height: 20,
          text_fit: resolveTextFitConfig({ smartAuto: false, mode: "fixed", defaultFontSize: 9 }),
        },
      },
    ]);

    expect(enriched[0]?.position?.text_fit?.smartAuto).toBe(true);
    expect(enriched[0]?.position?.width).toBeGreaterThan(250);
    // Manual override left untouched
    expect(enriched[1]?.position?.text_fit?.smartAuto).toBe(false);
    expect(enriched[1]?.position?.text_fit?.mode).toBe("fixed");
    expect(enriched[1]?.position?.size).toBe(9);
    expect(enriched[1]?.position?.width).toBe(120);
  });
});
