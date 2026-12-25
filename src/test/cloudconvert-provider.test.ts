import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import JSZip from "jszip";
import {
  CLOUDCONVERT_API_BASE,
  CloudConvertError,
  convertDocxViaCloudConvert,
  validateCloudConvertTransferUrl,
} from "@/lib/cloudconvert.server";
import {
  clearDocxRenderCache,
  renderDocxToPdfServer,
} from "@/lib/docx-render.server";

const SAMPLE_PDF_BYTES = new Uint8Array(
  Buffer.from("%PDF-1.7\n1 0 obj\n<< /Type /Catalog >>\nendobj\n%%EOF\n", "ascii"),
);
const FAKE_KEY = "cc_live_super_secret_test_key_123456";

async function buildTinyDocx(text = "Hello CloudConvert"): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8"?>
    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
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
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8"?>
    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body>
    </w:document>`,
  );
  return new Uint8Array(await zip.generateAsync({ type: "uint8array" }));
}

function makeJobCreateResponse(jobId: string) {
  return {
    data: {
      id: jobId,
      status: "waiting",
      tasks: [
        {
          id: "t-import",
          name: "import-docx",
          operation: "import/upload",
          status: "waiting",
          result: {
            form: {
              url: "https://upload.cloudconvert.com/files",
              parameters: { signature: "signed-param" },
            },
          },
        },
        {
          id: "t-convert",
          name: "convert-pdf",
          operation: "convert",
          status: "waiting",
        },
        {
          id: "t-export",
          name: "export-pdf",
          operation: "export/url",
          status: "waiting",
        },
      ],
    },
  };
}

describe("CloudConvert API v2 DOCX-to-PDF provider", () => {
  const originalEnv = { ...process.env };

  beforeEach(() => {
    clearDocxRenderCache();
    delete process.env["CLOUDCONVERT_API_KEY"];
    delete process.env["DOCX_RENDER_WORKER_URL"];
    delete process.env["DOCX_RENDER_WORKER_TOKEN"];
    delete process.env["DOCX_RENDER_TIMEOUT_MS"];
    delete process.env["DOCX_RENDER_MAX_MB"];
  });

  afterEach(() => {
    process.env = { ...originalEnv };
    vi.restoreAllMocks();
    clearDocxRenderCache();
  });

  it("blocks insecure, credentialed, private, and metadata transfer URLs", () => {
    expect(() => validateCloudConvertTransferUrl("http://upload.cloudconvert.com/a", "upload")).toThrow();
    expect(() => validateCloudConvertTransferUrl("https://u:p@upload.cloudconvert.com/a", "upload")).toThrow();
    expect(() => validateCloudConvertTransferUrl("https://127.0.0.1/a", "export")).toThrow();
    expect(() => validateCloudConvertTransferUrl("https://localhost/a", "export")).toThrow();
    expect(() => validateCloudConvertTransferUrl("https://169.254.169.254/latest", "export")).toThrow();
    expect(() => validateCloudConvertTransferUrl("https://10.0.0.5/internal", "export")).toThrow();
    expect(() => validateCloudConvertTransferUrl("https://192.168.1.10/a", "export")).toThrow();
    expect(() => validateCloudConvertTransferUrl("https://renderer.internal/a", "export")).toThrow();

    const valid = validateCloudConvertTransferUrl("https://storage.cloudconvert.com/out.pdf", "export");
    expect(valid.hostname).toBe("storage.cloudconvert.com");
  });

  it("executes job creation, binary upload, status polling, PDF download, and cleanup", async () => {
    const calls: string[] = [];
    let pollCount = 0;

    vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
      const target = String(url);
      const method = init?.method ?? "GET";
      calls.push(`${method} ${target}`);

      if (method === "POST" && target === `${CLOUDCONVERT_API_BASE}/jobs`) {
        const headers = (init?.headers ?? {}) as Record<string, string>;
        expect(headers["authorization"]).toBe(`Bearer ${FAKE_KEY}`);
        expect(init?.redirect).toBe("error");
        const body = JSON.parse(String(init?.body)) as {
          tasks: Record<string, { operation: string; input_format?: string; output_format?: string }>;
        };
        expect(body.tasks["import-docx"]?.operation).toBe("import/upload");
        expect(body.tasks["convert-pdf"]?.operation).toBe("convert");
        expect(body.tasks["convert-pdf"]?.input_format).toBe("docx");
        expect(body.tasks["convert-pdf"]?.output_format).toBe("pdf");
        expect(body.tasks["export-pdf"]?.operation).toBe("export/url");
        return new Response(JSON.stringify(makeJobCreateResponse("job-123")), { status: 201 });
      }

      if (method === "POST" && target === "https://upload.cloudconvert.com/files") {
        expect(init?.redirect).toBe("error");
        expect(init?.body).toBeInstanceOf(FormData);
        const fd = init?.body as FormData;
        expect(fd.get("signature")).toBe("signed-param");
        const file = fd.get("file");
        expect(file).toBeInstanceOf(Blob);
        return new Response(null, { status: 201 });
      }

      if (method === "GET" && target === `${CLOUDCONVERT_API_BASE}/jobs/job-123`) {
        pollCount += 1;
        if (pollCount === 1) {
          return new Response(
            JSON.stringify({ data: { id: "job-123", status: "processing", tasks: [] } }),
            { status: 200 },
          );
        }
        return new Response(
          JSON.stringify({
            data: {
              id: "job-123",
              status: "finished",
              tasks: [
                {
                  id: "t-export",
                  name: "export-pdf",
                  operation: "export/url",
                  status: "finished",
                  result: {
                    files: [{ filename: "document.pdf", url: "https://storage.cloudconvert.com/job-123/document.pdf" }],
                  },
                },
              ],
            },
          }),
          { status: 200 },
        );
      }

      if (method === "GET" && target === "https://storage.cloudconvert.com/job-123/document.pdf") {
        expect(init?.redirect).toBe("error");
        return new Response(SAMPLE_PDF_BYTES, {
          status: 200,
          headers: { "content-type": "application/pdf" },
        });
      }

      if (method === "DELETE" && target === `${CLOUDCONVERT_API_BASE}/jobs/job-123`) {
        return new Response(null, { status: 204 });
      }

      throw new Error(`Unexpected fetch: ${method} ${target}`);
    });

    const docx = await buildTinyDocx();
    const pdf = await convertDocxViaCloudConvert(docx, {
      apiKey: FAKE_KEY,
      timeoutMs: 10_000,
      pollIntervalMs: 50,
    });

    expect(pdf).toEqual(SAMPLE_PDF_BYTES);
    expect(pollCount).toBe(2);
    expect(calls).toContain(`POST ${CLOUDCONVERT_API_BASE}/jobs`);
    expect(calls).toContain("POST https://upload.cloudconvert.com/files");
    expect(calls).toContain(`GET ${CLOUDCONVERT_API_BASE}/jobs/job-123`);
    expect(calls).toContain("GET https://storage.cloudconvert.com/job-123/document.pdf");
    // Cleanup DELETE fired asynchronously
    await new Promise((r) => setTimeout(r, 20));
    expect(calls).toContain(`DELETE ${CLOUDCONVERT_API_BASE}/jobs/job-123`);
  });

  it("handles invalid API key (401/403) without leaking the secret or retrying", async () => {
    const fetchMock = vi.spyOn(globalThis, "fetch").mockResolvedValue(
      new Response(JSON.stringify({ message: `Bad token ${FAKE_KEY}` }), { status: 401 }),
    );
    const docx = await buildTinyDocx();

    await expect(
      convertDocxViaCloudConvert(docx, { apiKey: FAKE_KEY, timeoutMs: 5_000, pollIntervalMs: 50 }),
    ).rejects.toMatchObject({
      name: "CloudConvertError",
      retryable: false,
      status: 401,
    });
    expect(fetchMock).toHaveBeenCalledTimes(1);

    process.env["CLOUDCONVERT_API_KEY"] = FAKE_KEY;
    const res = await renderDocxToPdfServer(docx, { userId: "u1" });
    expect(res.ok).toBe(false);
    if (!res.ok) {
      expect(res.retryable).toBe(false);
      expect(res.message).not.toContain(FAKE_KEY);
      expect(res.message).toMatch(/invalid|permissions/i);
    }
  });

  it("reports missing secret cleanly when neither CloudConvert nor LibreOffice is configured", async () => {
    const docx = await buildTinyDocx();
    const res = await renderDocxToPdfServer(docx, { userId: "u1" });
    expect(res.ok).toBe(false);
    if (!res.ok) {
      expect(res.engine).toBe("unavailable");
      expect(res.message).toMatch(/CLOUDCONVERT_API_KEY/);
    }
  });

  it("handles failed CloudConvert jobs and sanitizes error text", async () => {
    vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
      const target = String(url);
      const method = init?.method ?? "GET";
      if (method === "POST" && target === `${CLOUDCONVERT_API_BASE}/jobs`) {
        return new Response(JSON.stringify(makeJobCreateResponse("job-err")), { status: 201 });
      }
      if (method === "POST" && target === "https://upload.cloudconvert.com/files") {
        return new Response(null, { status: 201 });
      }
      if (method === "GET" && target === `${CLOUDCONVERT_API_BASE}/jobs/job-err`) {
        return new Response(
          JSON.stringify({
            data: {
              id: "job-err",
              status: "error",
              tasks: [
                {
                  id: "t-convert",
                  name: "convert-pdf",
                  operation: "convert",
                  status: "error",
                  message: `Corrupt file near https://internal.secret/x?token=${FAKE_KEY}`,
                },
              ],
            },
          }),
          { status: 200 },
        );
      }
      return new Response(null, { status: 204 });
    });

    const docx = await buildTinyDocx();
    try {
      await convertDocxViaCloudConvert(docx, { apiKey: FAKE_KEY, timeoutMs: 5_000, pollIntervalMs: 50 });
      expect.fail("Expected CloudConvertError");
    } catch (err) {
      expect(err).toBeInstanceOf(CloudConvertError);
      const msg = (err as Error).message;
      expect(msg).not.toContain(FAKE_KEY);
      expect(msg).not.toContain("https://internal.secret");
      expect(msg).toMatch(/conversion failed/i);
    }
  });

  it("times out cleanly when CloudConvert stays stuck in processing", async () => {
    vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
      const target = String(url);
      const method = init?.method ?? "GET";
      if (method === "POST" && target === `${CLOUDCONVERT_API_BASE}/jobs`) {
        return new Response(JSON.stringify(makeJobCreateResponse("job-slow")), { status: 201 });
      }
      if (method === "POST" && target === "https://upload.cloudconvert.com/files") {
        return new Response(null, { status: 201 });
      }
      if (method === "GET" && target === `${CLOUDCONVERT_API_BASE}/jobs/job-slow`) {
        return new Response(
          JSON.stringify({ data: { id: "job-slow", status: "processing", tasks: [] } }),
          { status: 200 },
        );
      }
      return new Response(null, { status: 204 });
    });

    const docx = await buildTinyDocx();
    await expect(
      convertDocxViaCloudConvert(docx, { apiKey: FAKE_KEY, timeoutMs: 120, pollIntervalMs: 50 }),
    ).rejects.toMatchObject({
      name: "CloudConvertError",
      retryable: true,
      message: expect.stringMatching(/timed out/i),
    });
  });

  it("rejects unauthenticated calls with missing userId", async () => {
    const docx = await buildTinyDocx();
    const res = await renderDocxToPdfServer(docx, { userId: "" });
    expect(res.ok).toBe(false);
    if (!res.ok) {
      expect(res.retryable).toBe(false);
      expect(res.message).toMatch(/authentication/i);
    }
  });

  it("isolates cached PDFs per user and deduplicates concurrent requests per user", async () => {
    process.env["CLOUDCONVERT_API_KEY"] = FAKE_KEY;
    let jobCounter = 0;

    vi.spyOn(globalThis, "fetch").mockImplementation(async (url, init) => {
      const target = String(url);
      const method = init?.method ?? "GET";
      if (method === "POST" && target === `${CLOUDCONVERT_API_BASE}/jobs`) {
        jobCounter += 1;
        return new Response(JSON.stringify(makeJobCreateResponse(`job-${jobCounter}`)), { status: 201 });
      }
      if (method === "POST" && target === "https://upload.cloudconvert.com/files") {
        return new Response(null, { status: 201 });
      }
      if (method === "GET" && target.startsWith(`${CLOUDCONVERT_API_BASE}/jobs/`)) {
        return new Response(
          JSON.stringify({
            data: {
              id: "job-done",
              status: "finished",
              tasks: [
                {
                  id: "t-export",
                  name: "export-pdf",
                  operation: "export/url",
                  status: "finished",
                  result: { files: [{ url: "https://storage.cloudconvert.com/out.pdf" }] },
                },
              ],
            },
          }),
          { status: 200 },
        );
      }
      if (method === "GET" && target === "https://storage.cloudconvert.com/out.pdf") {
        return new Response(SAMPLE_PDF_BYTES, { status: 200 });
      }
      return new Response(null, { status: 204 });
    });

    const docx = await buildTinyDocx();

    // Concurrent calls for the same user share 1 job
    const [a1, a2] = await Promise.all([
      renderDocxToPdfServer(docx, { userId: "user-A", cloudConvertPollIntervalMs: 50 }),
      renderDocxToPdfServer(docx, { userId: "user-A", cloudConvertPollIntervalMs: 50 }),
    ]);
    expect(a1.ok && a2.ok).toBe(true);
    expect(jobCounter).toBe(1);
    if (a1.ok) expect(a1.engine).toBe("cloudconvert");

    // Subsequent call for user-A hits cache
    const a3 = await renderDocxToPdfServer(docx, { userId: "user-A", cloudConvertPollIntervalMs: 50 });
    expect(a3.ok).toBe(true);
    if (a3.ok) expect(a3.cached).toBe(true);
    expect(jobCounter).toBe(1);

    // Different user-B must NOT receive user-A's cached entry
    const b1 = await renderDocxToPdfServer(docx, { userId: "user-B", cloudConvertPollIntervalMs: 50 });
    expect(b1.ok).toBe(true);
    if (b1.ok) expect(b1.cached).toBe(false);
    expect(jobCounter).toBe(2);
  });

  it("falls back to optional LibreOffice worker when CloudConvert fails", async () => {
    process.env["CLOUDCONVERT_API_KEY"] = FAKE_KEY;
    process.env["DOCX_RENDER_WORKER_URL"] = "https://worker.example.internal";

    vi.spyOn(globalThis, "fetch").mockImplementation(async (url) => {
      const target = String(url);
      if (target.startsWith(CLOUDCONVERT_API_BASE)) {
        return new Response(JSON.stringify({ message: "Service unavailable" }), { status: 503 });
      }
      if (target === "https://worker.example.internal/render") {
        return new Response(SAMPLE_PDF_BYTES, { status: 200 });
      }
      throw new Error(`Unexpected URL: ${target}`);
    });

    const docx = await buildTinyDocx();
    const res = await renderDocxToPdfServer(docx, { userId: "user-fallback", cloudConvertPollIntervalMs: 50 });
    expect(res.ok).toBe(true);
    if (res.ok) {
      expect(res.engine).toBe("worker");
    }
  });
});
