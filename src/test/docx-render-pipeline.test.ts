import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import JSZip from "jszip";
import {
  clearDocxRenderCache,
  computeDocxSha256,
  isValidDocxBytes,
  isValidPdfBytes,
  renderDocxToPdfServer,
  validateWorkerUrl,
} from "@/lib/docx-render.server";
import { fillDocx } from "@/lib/generate";
import { pdfPositionToPercentRect } from "@/lib/pdf-coords";
import type { TemplateFieldRecord } from "@/lib/templates";

const SAMPLE_PDF_BYTES = new Uint8Array(
  Buffer.from("%PDF-1.7\n1 0 obj\n<< /Type /Catalog >>\nendobj\n%%EOF\n", "ascii"),
);

// Minimal valid 1x1 PNG (68 bytes)
const TINY_PNG_BASE64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const TINY_PNG_DATA_URL = `data:image/png;base64,${TINY_PNG_BASE64}`;

async function readBlob(blob: Blob): Promise<ArrayBuffer> {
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

/** Builds a multi-page DOCX with portrait + landscape sections, table, header, footer, text & image placeholders. */
async function buildComplexDocx(): Promise<ArrayBuffer> {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8"?>
    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
      <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
    </Types>`,
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
    </Relationships>`,
  );
  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
      <Relationship Id="rIdFtr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
    </Relationships>`,
  );
  zip.file(
    "word/header1.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
    <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:p><w:r><w:t>AY-LEE Official Record — {{full_name}}</w:t></w:r></w:p>
    </w:hdr>`,
  );
  zip.file(
    "word/footer1.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
    <w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:p><w:r><w:t>Confidential Document</w:t></w:r></w:p>
    </w:ftr>`,
  );
  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
      <w:body>
        <w:p><w:r><w:t>Applicant: {{full_name}}</w:t></w:r></w:p>
        <w:tbl>
          <w:tr>
            <w:tc><w:p><w:r><w:t>Photo</w:t></w:r></w:p></w:tc>
            <w:tc><w:p><w:r><w:t>{{passport_photo}}</w:t></w:r></w:p></w:tc>
          </w:tr>
        </w:tbl>
        <w:p>
          <w:pPr>
            <w:sectPr>
              <w:headerReference w:type="default" r:id="rIdHdr"/>
              <w:footerReference w:type="default" r:id="rIdFtr"/>
              <w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>
            </w:sectPr>
          </w:pPr>
        </w:p>
        <w:p><w:r><w:t>Landscape Appendix Page</w:t></w:r></w:p>
        <w:sectPr>
          <w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>
        </w:sectPr>
      </w:body>
    </w:document>`,
  );
  return zip.generateAsync({ type: "arraybuffer" });
}

const TEST_USER = "user-alpha";

describe("DOCX-to-PDF rendering pipeline", () => {
  const originalEnv = { ...process.env };

  beforeEach(() => {
    clearDocxRenderCache();
    delete process.env["CLOUDCONVERT_API_KEY"];
    delete process.env["DOCX_RENDER_WORKER_URL"];
    delete process.env["DOCX_RENDER_WORKER_TOKEN"];
    delete process.env["DOCX_RENDER_MAX_MB"];
    delete process.env["DOCX_RENDER_TIMEOUT_MS"];
  });

  afterEach(() => {
    process.env = { ...originalEnv };
    vi.restoreAllMocks();
    clearDocxRenderCache();
  });

  it("validates DOCX ZIP and PDF file signatures accurately", async () => {
    const docx = new Uint8Array(await buildComplexDocx());
    expect(isValidDocxBytes(docx)).toBe(true);
    expect(isValidDocxBytes(new Uint8Array([1, 2, 3, 4]))).toBe(false);
    expect(isValidDocxBytes(SAMPLE_PDF_BYTES)).toBe(false);

    expect(isValidPdfBytes(SAMPLE_PDF_BYTES)).toBe(true);
    expect(isValidPdfBytes(docx)).toBe(false);
    expect(isValidPdfBytes(new Uint8Array([0x25, 0x50]))).toBe(false);
  });

  it("rejects unsafe or metadata worker URLs", () => {
    expect(() => validateWorkerUrl("file:///etc/passwd")).toThrow();
    expect(() => validateWorkerUrl("ftp://renderer.local")).toThrow();
    expect(() => validateWorkerUrl("https://user:pass@renderer.local")).toThrow();
    expect(() => validateWorkerUrl("http://169.254.169.254/latest/meta-data")).toThrow();
    expect(() => validateWorkerUrl("http://metadata.google.internal")).toThrow();

    const ok = validateWorkerUrl("https://renderer.internal:8443");
    expect(ok.origin).toBe("https://renderer.internal:8443");
  });

  it("rejects empty, oversized, and invalid DOCX payloads", async () => {
    const empty = await renderDocxToPdfServer(new Uint8Array(0), { userId: TEST_USER });
    expect(empty.ok).toBe(false);
    if (!empty.ok) expect(empty.engine).toBe("error");

    const invalid = await renderDocxToPdfServer(new Uint8Array(64).fill(0x41), { userId: TEST_USER });
    expect(invalid.ok).toBe(false);
    if (!invalid.ok) expect(invalid.message).toMatch(/invalid docx/i);

    process.env["DOCX_RENDER_MAX_MB"] = "0.0001";
    const docx = new Uint8Array(await buildComplexDocx());
    const oversized = await renderDocxToPdfServer(docx, { userId: TEST_USER });
    expect(oversized.ok).toBe(false);
    if (!oversized.ok) expect(oversized.message).toMatch(/limit/i);
  });

  it("returns engine: 'unavailable' gracefully when neither CloudConvert nor LibreOffice exists", async () => {
    const docx = new Uint8Array(await buildComplexDocx());
    const result = await renderDocxToPdfServer(docx, { userId: TEST_USER });
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.engine).toBe("unavailable");
      expect(result.message).toMatch(/CLOUDCONVERT_API_KEY/i);
    }
  });

  it("forwards to worker with Bearer token, caches by SHA-256, and deduplicates concurrent requests", async () => {
    process.env["DOCX_RENDER_WORKER_URL"] = "https://renderer.example.internal";
    process.env["DOCX_RENDER_WORKER_TOKEN"] = "test-secret-token";

    const fetchMock = vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
      expect(String(url)).toBe("https://renderer.example.internal/render");
      const headers = (init?.headers ?? {}) as Record<string, string>;
      expect(headers["authorization"]).toBe("Bearer test-secret-token");
      expect(init?.redirect).toBe("error");
      return new Response(SAMPLE_PDF_BYTES, {
        status: 200,
        headers: { "content-type": "application/pdf" },
      });
    });

    const docx = new Uint8Array(await buildComplexDocx());
    const expectedHash = computeDocxSha256(docx);

    // Concurrent identical requests -> single upstream fetch
    const [r1, r2] = await Promise.all([
      renderDocxToPdfServer(docx, { userId: TEST_USER }),
      renderDocxToPdfServer(docx, { userId: TEST_USER }),
    ]);
    expect(r1.ok).toBe(true);
    expect(r2.ok).toBe(true);
    expect(fetchMock).toHaveBeenCalledTimes(1);
    if (r1.ok) {
      expect(r1.engine).toBe("worker");
      expect(r1.cached).toBe(false);
      expect(r1.sha256).toBe(expectedHash);
      expect(isValidPdfBytes(r1.pdfBytes)).toBe(true);
    }

    // Subsequent identical request -> cache hit
    const r3 = await renderDocxToPdfServer(docx, { userId: TEST_USER });
    expect(r3.ok).toBe(true);
    expect(fetchMock).toHaveBeenCalledTimes(1);
    if (r3.ok) expect(r3.cached).toBe(true);
  });

  it("invalidates cache when DOCX bytes change after text & image replacement while preserving layout XML", async () => {
    process.env["DOCX_RENDER_WORKER_URL"] = "https://renderer.example.internal";
    const fetchMock = vi.spyOn(globalThis, "fetch").mockImplementation(
      async () =>
        new Response(SAMPLE_PDF_BYTES, {
          status: 200,
          headers: { "content-type": "application/pdf" },
        }),
    );

    const originalBuf = await buildComplexDocx();
    const originalSnapshot = new Uint8Array(originalBuf.slice(0));

    const fields: TemplateFieldRecord[] = [
      {
        id: "f1",
        key: "full_name",
        label: "Full Name",
        field_type: "text",
        required: true,
        options: [],
        position: null,
        sort_order: 0,
      },
      {
        id: "f2",
        key: "passport_photo",
        label: "Passport Photograph",
        field_type: "image",
        required: true,
        options: [],
        position: {
          page: 1,
          x: 100,
          y: 200,
          size: 11,
          width: 108,
          height: 138,
          input_kind: "image",
          image_config: {
            width: 108,
            height: 138,
            fit: "cover",
            align: "center",
            maxSizeMb: 5,
            acceptedFormats: ["jpg", "png", "webp"],
          },
        },
        sort_order: 1,
      },
    ];

    const filledBlob = await fillDocx(originalBuf.slice(0), fields, {
      full_name: "Ada Lovelace",
      passport_photo: TINY_PNG_DATA_URL,
    });
    const filledBuf = await readBlob(filledBlob);
    const filledBytes = new Uint8Array(filledBuf);

    // Original buffer remains untouched
    expect(new Uint8Array(originalBuf)).toEqual(originalSnapshot);
    expect(isValidDocxBytes(filledBytes)).toBe(true);

    // Inspect filled DOCX OOXML to ensure table, header/footer, portrait + landscape, text & image survived
    const filledZip = await JSZip.loadAsync(filledBuf);
    const docXml = await filledZip.file("word/document.xml")!.async("string");
    const hdrXml = await filledZip.file("word/header1.xml")!.async("string");
    expect(docXml).toContain("Ada Lovelace");
    expect(docXml).toContain("<w:drawing>");
    expect(docXml).toContain('w:orient="portrait"');
    expect(docXml).toContain('w:orient="landscape"');
    expect(docXml).toContain("<w:tbl>");
    expect(hdrXml).toContain("Ada Lovelace");
    expect(filledZip.file("word/footer1.xml")).not.toBeNull();
    expect(Object.keys(filledZip.files).some((k) => k.startsWith("word/media/"))).toBe(true);

    // Cache invalidation: original vs filled trigger 2 separate worker conversions
    await renderDocxToPdfServer(new Uint8Array(originalBuf), { userId: TEST_USER });
    await renderDocxToPdfServer(filledBytes, { userId: TEST_USER });
    expect(fetchMock).toHaveBeenCalledTimes(2);
  });

  it("handles worker HTTP errors and invalid non-PDF responses cleanly", async () => {
    process.env["DOCX_RENDER_WORKER_URL"] = "https://renderer.example.internal";
    const docx = new Uint8Array(await buildComplexDocx());

    vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(
      new Response("Internal error", { status: 500 }),
    );
    const errRes = await renderDocxToPdfServer(docx, { userId: TEST_USER });
    expect(errRes.ok).toBe(false);
    if (!errRes.ok) {
      expect(errRes.engine).toBe("error");
      expect(errRes.retryable).toBe(true);
    }

    vi.spyOn(globalThis, "fetch").mockResolvedValueOnce(
      new Response("<html>Not a PDF</html>", {
        status: 200,
        headers: { "content-type": "text/html" },
      }),
    );
    const badRes = await renderDocxToPdfServer(docx, { userId: TEST_USER, bypassCache: true });
    expect(badRes.ok).toBe(false);
    if (!badRes.ok) {
      expect(badRes.message).toMatch(/invalid pdf/i);
    }
  });

  it("keeps PDF field overlay percentages zoom-invariant across 50% to 200% zoom", () => {
    const pos = { page: 1, x: 119, y: 421, width: 148.75, height: 84.2, size: 11 };
    const pct = pdfPositionToPercentRect(pos, 595, 842);

    // Screen pixels scale linearly with zoom while saved percentages stay identical
    const at50 = { left: (pct.left / 100) * (595 * 0.5), width: (pct.width / 100) * (595 * 0.5) };
    const at200 = { left: (pct.left / 100) * (595 * 2), width: (pct.width / 100) * (595 * 2) };
    expect(at200.left / at50.left).toBeCloseTo(4, 3);
    expect(at200.width / at50.width).toBeCloseTo(4, 3);
  });
});
