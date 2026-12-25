// Server-only CloudConvert API v2 DOCX-to-PDF rendering provider.
//
// Security safeguards:
// - Reads `CLOUDCONVERT_API_KEY` exclusively from server-side `process.env`.
// - Never exposes API keys, signed upload/export URLs, or raw provider payloads.
// - Uses CloudConvert's `import/upload` workflow so private Supabase files are
//   never made public or passed as external URLs.
// - Validates outbound HTTPS upload/export URLs (blocks private/loopback/metadata
//   hosts and embedded credentials) and disables HTTP redirects (`redirect: "error"`).
// - Validates output `%PDF-` magic bytes and enforces bounded download sizes and timeouts.
// - Requests best-effort CloudConvert job deletion in `finally` to clean up temp files.

export const CLOUDCONVERT_API_BASE = "https://api.cloudconvert.com/v2";
const DEFAULT_POLL_INTERVAL_MS = 600;
const MAX_POLL_INTERVAL_MS = 2_000;
const MAX_TRANSIENT_RETRIES = 2;
const MAX_PDF_EXPORT_BYTES = 80 * 1024 * 1024; // 80 MB safety cap on exported PDFs

interface CloudConvertTask {
  id: string;
  name: string;
  operation: string;
  status: string;
  message?: string | null;
  code?: string | null;
  result?: {
    form?: {
      url?: string;
      parameters?: Record<string, string>;
    };
    files?: Array<{
      filename?: string;
      url?: string;
      size?: number;
    }>;
  };
}

interface CloudConvertJob {
  id: string;
  status: string;
  tasks: CloudConvertTask[];
}

export interface CloudConvertOptions {
  apiKey: string;
  timeoutMs: number;
  maxPdfBytes?: number;
  pollIntervalMs?: number;
}

export class CloudConvertError extends Error {
  readonly retryable: boolean;
  readonly status?: number | undefined;

  constructor(message: string, retryable: boolean, status?: number) {
    super(message);
    this.name = "CloudConvertError";
    this.retryable = retryable;
    this.status = status;
  }
}

function sanitizeMessage(raw: string, apiKey: string): string {
  let clean = raw;
  if (apiKey && apiKey.length >= 6) {
    clean = clean.split(apiKey).join("[redacted]");
  }
  // Strip query strings on any accidentally embedded URLs
  clean = clean.replace(/https?:\/\/[^\s"'<>]+/gi, "[external-url]");
  return clean.slice(0, 240);
}

function isBlockedHostname(host: string): boolean {
  const h = host.toLowerCase().replace(/^\[|\]$/g, "");
  if (
    h === "localhost" ||
    h === "127.0.0.1" ||
    h === "::1" ||
    h === "0.0.0.0" ||
    h === "169.254.169.254" ||
    h === "metadata.google.internal" ||
    h.endsWith(".local") ||
    h.endsWith(".internal")
  ) {
    return true;
  }
  // Block RFC1918 & link-local IPv4 ranges
  const ipv4 = /^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$/.exec(h);
  if (ipv4) {
    const a = Number(ipv4[1]);
    const b = Number(ipv4[2]);
    if (a === 10 || a === 127 || a === 0) return true;
    if (a === 169 && b === 254) return true;
    if (a === 172 && b >= 16 && b <= 31) return true;
    if (a === 192 && b === 168) return true;
  }
  return false;
}

/** Validates an HTTPS URL returned by CloudConvert for upload or PDF download. */
export function validateCloudConvertTransferUrl(raw: string, label: string): URL {
  let parsed: URL;
  try {
    parsed = new URL(raw);
  } catch {
    throw new CloudConvertError(`CloudConvert returned an invalid ${label} URL.`, false);
  }
  if (parsed.protocol !== "https:") {
    throw new CloudConvertError(`CloudConvert ${label} URL must use HTTPS.`, false);
  }
  if (parsed.username || parsed.password) {
    throw new CloudConvertError(`CloudConvert ${label} URL must not contain credentials.`, false);
  }
  if (isBlockedHostname(parsed.hostname)) {
    throw new CloudConvertError(`CloudConvert ${label} URL points to a blocked host.`, false);
  }
  return parsed;
}

function isPdfSignature(bytes: Uint8Array): boolean {
  return (
    bytes.length >= 8 &&
    bytes[0] === 0x25 && // %
    bytes[1] === 0x50 && // P
    bytes[2] === 0x44 && // D
    bytes[3] === 0x46 && // F
    bytes[4] === 0x2d // -
  );
}

function isTransientStatus(status: number): boolean {
  return status === 429 || status === 502 || status === 503 || status === 504;
}

function sleep(ms: number, signal: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    if (signal.aborted) {
      reject(signal.reason ?? new DOMException("Aborted", "AbortError"));
      return;
    }
    const timer = setTimeout(() => {
      signal.removeEventListener("abort", onAbort);
      resolve();
    }, ms);
    const onAbort = () => {
      clearTimeout(timer);
      reject(signal.reason ?? new DOMException("Aborted", "AbortError"));
    };
    signal.addEventListener("abort", onAbort, { once: true });
  });
}

async function fetchJsonWithAuth<T>(
  url: string,
  init: RequestInit,
  apiKey: string,
  signal: AbortSignal,
  allowRetry: boolean,
): Promise<T> {
  let attempt = 0;
  while (true) {
    let res: Response;
    try {
      res = await fetch(url, {
        ...init,
        redirect: "error",
        signal,
        headers: {
          authorization: `Bearer ${apiKey}`,
          accept: "application/json",
          ...(init.headers ?? {}),
        },
      });
    } catch (err) {
      if (signal.aborted) throw err;
      if (allowRetry && attempt < MAX_TRANSIENT_RETRIES) {
        attempt += 1;
        await sleep(350 * attempt, signal);
        continue;
      }
      throw new CloudConvertError("Could not reach CloudConvert API.", true);
    }

    if (res.status === 401 || res.status === 403) {
      throw new CloudConvertError(
        "CloudConvert API key is invalid or missing task.read / task.write permissions.",
        false,
        res.status,
      );
    }

    if (!res.ok) {
      if (allowRetry && isTransientStatus(res.status) && attempt < MAX_TRANSIENT_RETRIES) {
        attempt += 1;
        await sleep(450 * attempt, signal);
        continue;
      }
      let detail = "";
      try {
        const body = (await res.json()) as { message?: string };
        if (typeof body?.message === "string") {
          detail = `: ${sanitizeMessage(body.message, apiKey)}`;
        }
      } catch {
        // Ignore unparseable error body
      }
      throw new CloudConvertError(
        `CloudConvert request failed (HTTP ${res.status})${detail}`,
        isTransientStatus(res.status) || res.status >= 500,
        res.status,
      );
    }

    const payload = (await res.json()) as { data?: T };
    if (!payload || payload.data === undefined) {
      throw new CloudConvertError("CloudConvert returned an unexpected response.", true);
    }
    return payload.data;
  }
}

async function readResponseBytesBounded(res: Response, maxBytes: number): Promise<Uint8Array> {
  const lenHeader = res.headers.get("content-length");
  if (lenHeader) {
    const declared = Number(lenHeader);
    if (Number.isFinite(declared) && declared > maxBytes) {
      throw new CloudConvertError("Exported PDF exceeds the allowed size limit.", false);
    }
  }

  if (!res.body) {
    const buf = new Uint8Array(await res.arrayBuffer());
    if (buf.byteLength > maxBytes) {
      throw new CloudConvertError("Exported PDF exceeds the allowed size limit.", false);
    }
    return buf;
  }

  const reader = res.body.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  try {
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      if (!value) continue;
      total += value.byteLength;
      if (total > maxBytes) {
        await reader.cancel().catch(() => {});
        throw new CloudConvertError("Exported PDF exceeds the allowed size limit.", false);
      }
      chunks.push(value);
    }
  } finally {
    reader.releaseLock();
  }

  const merged = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    merged.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return merged;
}

async function deleteJobBestEffort(jobId: string, apiKey: string): Promise<void> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 5_000);
  try {
    await fetch(`${CLOUDCONVERT_API_BASE}/jobs/${encodeURIComponent(jobId)}`, {
      method: "DELETE",
      redirect: "error",
      signal: controller.signal,
      headers: {
        authorization: `Bearer ${apiKey}`,
      },
    });
  } catch {
    // Cleanup is strictly best-effort and must not mask conversion output or errors.
  } finally {
    clearTimeout(timer);
  }
}

/**
 * Converts DOCX bytes to a PDF using CloudConvert API v2 asynchronous Jobs:
 *   1. POST /v2/jobs (import/upload -> convert office -> export/url)
 *   2. Upload raw DOCX bytes server-side to the returned signed form URL
 *   3. Poll GET /v2/jobs/{id} until finished or error
 *   4. Download exported PDF bytes server-side and verify `%PDF-` signature
 *   5. Best-effort delete the temporary CloudConvert job in `finally`
 */
export async function convertDocxViaCloudConvert(
  docxBytes: Uint8Array,
  options: CloudConvertOptions,
): Promise<Uint8Array> {
  const apiKey = options.apiKey.trim();
  if (!apiKey) {
    throw new CloudConvertError(
      "CLOUDCONVERT_API_KEY is not configured on the server.",
      false,
    );
  }

  const maxPdfBytes = options.maxPdfBytes ?? MAX_PDF_EXPORT_BYTES;
  const basePollMs = Math.max(50, options.pollIntervalMs ?? DEFAULT_POLL_INTERVAL_MS);
  const controller = new AbortController();
  const deadlineTimer = setTimeout(() => controller.abort(), options.timeoutMs);
  let jobId: string | null = null;

  try {
    // Step 1: Create CloudConvert v2 job (requires task.write).
    const job = await fetchJsonWithAuth<CloudConvertJob>(
      `${CLOUDCONVERT_API_BASE}/jobs`,
      {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({
          tasks: {
            "import-docx": {
              operation: "import/upload",
            },
            "convert-pdf": {
              operation: "convert",
              input: "import-docx",
              input_format: "docx",
              output_format: "pdf",
              engine: "office",
            },
            "export-pdf": {
              operation: "export/url",
              input: "convert-pdf",
              inline: false,
              archive_multiple_files: false,
            },
          },
        }),
      },
      apiKey,
      controller.signal,
      true,
    );

    if (!job?.id || !Array.isArray(job.tasks)) {
      throw new CloudConvertError("CloudConvert did not return a valid job.", true);
    }
    jobId = job.id;

    const importTask = job.tasks.find((t) => t.name === "import-docx" || t.operation === "import/upload");
    const uploadForm = importTask?.result?.form;
    if (!uploadForm?.url) {
      throw new CloudConvertError("CloudConvert did not provide an upload target.", true);
    }

    const uploadUrl = validateCloudConvertTransferUrl(uploadForm.url, "upload");

    // Step 2: Upload raw DOCX bytes securely from the server (no public Supabase URLs).
    const formData = new FormData();
    if (uploadForm.parameters) {
      for (const [key, value] of Object.entries(uploadForm.parameters)) {
        formData.append(key, String(value));
      }
    }
    const uploadCopy = new Uint8Array(docxBytes.byteLength);
    uploadCopy.set(docxBytes);
    formData.append(
      "file",
      new Blob([uploadCopy], {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      }),
      "document.docx",
    );

    const uploadRes = await fetch(uploadUrl.toString(), {
      method: "POST",
      body: formData,
      redirect: "error",
      signal: controller.signal,
    });
    if (!uploadRes.ok) {
      throw new CloudConvertError(
        `CloudConvert upload failed (HTTP ${uploadRes.status}).`,
        uploadRes.status >= 500 || uploadRes.status === 429,
        uploadRes.status,
      );
    }

    // Step 3: Poll asynchronous job status until finished or failed (requires task.read).
    let finishedJob: CloudConvertJob | null = null;
    let pollAttempt = 0;
    while (true) {
      const waitMs = Math.min(MAX_POLL_INTERVAL_MS, Math.round(basePollMs * (1 + pollAttempt * 0.25)));
      if (pollAttempt > 0) {
        await sleep(waitMs, controller.signal);
      }
      pollAttempt += 1;

      const statusJob = await fetchJsonWithAuth<CloudConvertJob>(
        `${CLOUDCONVERT_API_BASE}/jobs/${encodeURIComponent(job.id)}`,
        { method: "GET" },
        apiKey,
        controller.signal,
        true,
      );

      if (statusJob.status === "finished") {
        finishedJob = statusJob;
        break;
      }

      if (statusJob.status === "error") {
        const failedTask = statusJob.tasks?.find((t) => t.status === "error");
        const reason = failedTask?.message
          ? `: ${sanitizeMessage(failedTask.message, apiKey)}`
          : "";
        throw new CloudConvertError(`CloudConvert conversion failed${reason}`, false);
      }
    }

    // Step 4: Securely retrieve exported PDF bytes (never return external URL to browser).
    const exportTask = finishedJob.tasks?.find(
      (t) => t.name === "export-pdf" || t.operation === "export/url",
    );
    const exportFile = exportTask?.result?.files?.[0];
    if (!exportFile?.url) {
      throw new CloudConvertError("CloudConvert finished without returning a PDF file.", true);
    }

    const exportUrl = validateCloudConvertTransferUrl(exportFile.url, "export");
    const pdfRes = await fetch(exportUrl.toString(), {
      method: "GET",
      redirect: "error",
      signal: controller.signal,
    });
    if (!pdfRes.ok) {
      throw new CloudConvertError(
        `Failed to download converted PDF from CloudConvert (HTTP ${pdfRes.status}).`,
        pdfRes.status >= 500 || pdfRes.status === 429,
        pdfRes.status,
      );
    }

    const pdfBytes = await readResponseBytesBounded(pdfRes, maxPdfBytes);
    if (!isPdfSignature(pdfBytes)) {
      throw new CloudConvertError("CloudConvert returned an invalid PDF payload.", true);
    }

    return pdfBytes;
  } catch (err) {
    if (err instanceof CloudConvertError) {
      throw err;
    }
    if (controller.signal.aborted || (err instanceof Error && err.name === "AbortError")) {
      throw new CloudConvertError(
        `CloudConvert conversion timed out after ${Math.round(options.timeoutMs / 1000)}s.`,
        true,
      );
    }
    throw new CloudConvertError(
      err instanceof Error ? sanitizeMessage(err.message, apiKey) : "CloudConvert conversion failed.",
      true,
    );
  } finally {
    clearTimeout(deadlineTimer);
    if (jobId) {
      // Best-effort cleanup so temporary CloudConvert files are not retained.
      void deleteJobBestEffort(jobId, apiKey);
    }
  }
}
