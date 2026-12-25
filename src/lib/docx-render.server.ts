// Server-only DOCX-to-PDF rendering engine.
// Provider priority:
//   1. CloudConvert API v2 (`CLOUDCONVERT_API_KEY`) — preferred provider.
//   2. Self-hosted LibreOffice Docker worker (`DOCX_RENDER_WORKER_URL`) — optional fallback.
//   3. Local `libreoffice` / `soffice` binary — optional fallback.
//
// Security notes:
// - Per-user cache isolation: cache keys and in-flight maps are scoped by
//   `${userId}:${sha256}` so one user can never access another user's cached PDF.
// - Never exposes API keys, signed upload/export URLs, or private storage links.
// - Validates input DOCX ZIP magic bytes and output PDF `%PDF-` signature.
// - Local LibreOffice fallback uses `execFile` with `shell: false`, isolated
//   per-request temp directories, and cleanup in `finally`.

import { execFile } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve, sep } from "node:path";
import { promisify } from "node:util";
import { CloudConvertError, convertDocxViaCloudConvert } from "./cloudconvert.server";

const execFileAsync = promisify(execFile);

const DEFAULT_MAX_MB = 25;
const MAX_ALLOWED_MB = 50;
const DEFAULT_TIMEOUT_MS = 30_000;
const MIN_TIMEOUT_MS = 5_000;
const MAX_TIMEOUT_MS = 120_000;
const CACHE_MAX_ENTRIES = 24;
const CACHE_TTL_MS = 15 * 60_000;

export type ActiveDocxRenderEngine = "cloudconvert" | "worker" | "libreoffice";
export type DocxRenderEngine = ActiveDocxRenderEngine | "unavailable";

export interface DocxPdfConversionSuccess {
  ok: true;
  engine: ActiveDocxRenderEngine;
  cached: boolean;
  pdfBytes: Uint8Array;
  sha256: string;
  durationMs: number;
}

export interface DocxPdfConversionFailure {
  ok: false;
  engine: "unavailable" | "error";
  message: string;
  retryable: boolean;
}

export type DocxPdfConversionResult = DocxPdfConversionSuccess | DocxPdfConversionFailure;

export interface RenderDocxOptions {
  /** Authenticated user ID used to isolate cached PDFs per user. */
  userId: string;
  bypassCache?: boolean;
  /** Optional poll interval override for tests. */
  cloudConvertPollIntervalMs?: number;
}

interface CacheEntry {
  pdfBytes: Uint8Array;
  engine: ActiveDocxRenderEngine;
  expiresAt: number;
}

const pdfCache = new Map<string, CacheEntry>();
const inFlight = new Map<string, Promise<DocxPdfConversionResult>>();

let cachedBinaryPath: string | null | undefined;

export function getRenderMaxBytes(): number {
  const raw = Number(process.env["DOCX_RENDER_MAX_MB"]);
  const mb =
    Number.isFinite(raw) && raw > 0
      ? Math.min(MAX_ALLOWED_MB, raw)
      : DEFAULT_MAX_MB;
  return Math.round(mb * 1024 * 1024);
}

export function getRenderTimeoutMs(): number {
  const raw = Number(process.env["DOCX_RENDER_TIMEOUT_MS"]);
  if (!Number.isFinite(raw) || raw <= 0) return DEFAULT_TIMEOUT_MS;
  return Math.max(MIN_TIMEOUT_MS, Math.min(MAX_TIMEOUT_MS, Math.round(raw)));
}

export function computeDocxSha256(bytes: Uint8Array): string {
  return createHash("sha256").update(bytes).digest("hex");
}

/** Validates real ZIP/OOXML magic bytes (PK\x03\x04 or empty/spanned ZIP). */
export function isValidDocxBytes(bytes: Uint8Array): boolean {
  if (bytes.length < 22) return false;
  return (
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    (bytes[2] === 0x03 || bytes[2] === 0x05 || bytes[2] === 0x07) &&
    (bytes[3] === 0x04 || bytes[3] === 0x06 || bytes[3] === 0x08)
  );
}

export function isValidPdfBytes(bytes: Uint8Array): boolean {
  if (bytes.length < 8) return false;
  return (
    bytes[0] === 0x25 && // %
    bytes[1] === 0x50 && // P
    bytes[2] === 0x44 && // D
    bytes[3] === 0x46 && // F
    bytes[4] === 0x2d // -
  );
}

/** Validates an operator-configured worker base URL (blocks unsafe schemes & cloud metadata). */
export function validateWorkerUrl(raw: string): URL {
  let parsed: URL;
  try {
    parsed = new URL(raw.trim());
  } catch {
    throw new Error("DOCX_RENDER_WORKER_URL is not a valid URL.");
  }
  if (parsed.protocol !== "http:" && parsed.protocol !== "https:") {
    throw new Error("DOCX_RENDER_WORKER_URL must use http:// or https://.");
  }
  if (parsed.username || parsed.password) {
    throw new Error("DOCX_RENDER_WORKER_URL must not contain embedded credentials.");
  }
  const host = parsed.hostname.toLowerCase();
  if (host === "169.254.169.254" || host === "metadata.google.internal") {
    throw new Error("DOCX_RENDER_WORKER_URL cannot target cloud metadata endpoints.");
  }
  return parsed;
}

function getCached(cacheKey: string): CacheEntry | null {
  const entry = pdfCache.get(cacheKey);
  if (!entry) return null;
  if (Date.now() > entry.expiresAt) {
    pdfCache.delete(cacheKey);
    return null;
  }
  // Refresh LRU order
  pdfCache.delete(cacheKey);
  pdfCache.set(cacheKey, entry);
  return entry;
}

function setCached(cacheKey: string, entry: CacheEntry): void {
  if (pdfCache.size >= CACHE_MAX_ENTRIES) {
    const oldestKey = pdfCache.keys().next().value;
    if (oldestKey) pdfCache.delete(oldestKey);
  }
  pdfCache.set(cacheKey, entry);
}

export function clearDocxRenderCache(): void {
  pdfCache.clear();
  inFlight.clear();
}

async function detectLocalLibreOfficeBinary(): Promise<string | null> {
  if (cachedBinaryPath !== undefined) return cachedBinaryPath;
  for (const bin of ["libreoffice", "soffice"]) {
    try {
      await execFileAsync(bin, ["--version"], { timeout: 3_000 });
      cachedBinaryPath = bin;
      return bin;
    } catch {
      // Try next candidate
    }
  }
  cachedBinaryPath = null;
  return null;
}

async function convertViaWorker(
  docxBytes: Uint8Array,
  workerUrl: URL,
  timeoutMs: number,
  workerToken?: string,
): Promise<Uint8Array> {
  const endpoint = new URL("/render", workerUrl.origin + workerUrl.pathname.replace(/\/+$/, "") + "/");
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);

  try {
    const headers: Record<string, string> = {
      "content-type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      accept: "application/pdf",
    };
    if (workerToken?.trim()) {
      headers["authorization"] = `Bearer ${workerToken.trim()}`;
    }

    const bodyCopy = new Uint8Array(docxBytes.byteLength);
    bodyCopy.set(docxBytes);
    const res = await fetch(endpoint.toString(), {
      method: "POST",
      headers,
      body: bodyCopy,
      redirect: "error",
      signal: controller.signal,
    });

    if (!res.ok) {
      let detail = "";
      try {
        const text = await res.text();
        detail = text.slice(0, 200);
      } catch {
        // Ignore unreadable error body
      }
      throw new Error(
        `Rendering worker returned HTTP ${res.status}${detail ? `: ${detail}` : ""}`,
      );
    }

    const pdfBuf = new Uint8Array(await res.arrayBuffer());
    if (!isValidPdfBytes(pdfBuf)) {
      throw new Error("Rendering worker returned an invalid PDF payload.");
    }
    return pdfBuf;
  } finally {
    clearTimeout(timer);
  }
}

async function convertViaLocalLibreOffice(
  binary: string,
  docxBytes: Uint8Array,
  timeoutMs: number,
): Promise<Uint8Array> {
  const workDir = await mkdtemp(join(tmpdir(), "aylee-docx-"));
  const safeBase = resolve(workDir);
  const fileId = randomUUID();
  const inputPath = resolve(safeBase, `${fileId}.docx`);
  const outputPath = resolve(safeBase, `${fileId}.pdf`);
  const profileDir = resolve(safeBase, "lo-profile");

  if (
    !inputPath.startsWith(safeBase + sep) ||
    !outputPath.startsWith(safeBase + sep) ||
    !profileDir.startsWith(safeBase + sep)
  ) {
    await rm(safeBase, { recursive: true, force: true });
    throw new Error("Invalid temporary conversion path.");
  }

  try {
    await writeFile(inputPath, docxBytes, { mode: 0o600 });
    await execFileAsync(
      binary,
      [
        "--headless",
        "--nologo",
        "--nodefault",
        "--nolockcheck",
        "--nofirststartwizard",
        "--norestore",
        `-env:UserInstallation=file://${profileDir}`,
        "--convert-to",
        "pdf:writer_pdf_Export",
        "--outdir",
        safeBase,
        inputPath,
      ],
      {
        timeout: timeoutMs,
        killSignal: "SIGKILL",
        maxBuffer: 10 * 1024 * 1024,
      },
    );

    const outBytes = new Uint8Array(await readFile(outputPath));
    if (!isValidPdfBytes(outBytes)) {
      throw new Error("LibreOffice produced an invalid PDF output.");
    }
    return outBytes;
  } finally {
    await rm(safeBase, { recursive: true, force: true }).catch((err) => {
      console.error("[DOCX Render] Failed to clean temp directory:", safeBase, err);
    });
  }
}

export async function renderDocxToPdfServer(
  docxBytes: Uint8Array,
  options: RenderDocxOptions,
): Promise<DocxPdfConversionResult> {
  const userId = options?.userId?.trim();
  if (!userId) {
    return {
      ok: false,
      engine: "error",
      message: "Authentication is required to convert DOCX documents.",
      retryable: false,
    };
  }

  const maxBytes = getRenderMaxBytes();
  if (docxBytes.byteLength === 0) {
    return {
      ok: false,
      engine: "error",
      message: "The DOCX payload is empty.",
      retryable: false,
    };
  }
  if (docxBytes.byteLength > maxBytes) {
    return {
      ok: false,
      engine: "error",
      message: `DOCX exceeds the server preview limit of ${Math.round(maxBytes / (1024 * 1024))} MB.`,
      retryable: false,
    };
  }
  if (!isValidDocxBytes(docxBytes)) {
    return {
      ok: false,
      engine: "error",
      message: "Invalid DOCX file signature. Upload a valid Microsoft Word .docx file.",
      retryable: false,
    };
  }

  const sha256 = computeDocxSha256(docxBytes);
  const cacheKey = `${userId}:${sha256}`;

  if (!options.bypassCache) {
    const cached = getCached(cacheKey);
    if (cached) {
      return {
        ok: true,
        engine: cached.engine,
        cached: true,
        pdfBytes: cached.pdfBytes.slice(),
        sha256,
        durationMs: 0,
      };
    }
  }

  const existingJob = inFlight.get(cacheKey);
  if (existingJob && !options.bypassCache) {
    return existingJob;
  }

  const job = (async (): Promise<DocxPdfConversionResult> => {
    const started = Date.now();
    const timeoutMs = getRenderTimeoutMs();
    const cloudConvertKey = process.env["CLOUDCONVERT_API_KEY"]?.trim();
    const rawWorkerUrl = process.env["DOCX_RENDER_WORKER_URL"]?.trim();
    const workerToken = process.env["DOCX_RENDER_WORKER_TOKEN"]?.trim();

    let cloudConvertFailure: DocxPdfConversionFailure | null = null;

    // 1. Preferred provider: CloudConvert API v2 (server-only import/upload workflow).
    if (cloudConvertKey) {
      try {
        const pdfBytes = await convertDocxViaCloudConvert(docxBytes, {
          apiKey: cloudConvertKey,
          timeoutMs,
          ...(options.cloudConvertPollIntervalMs !== undefined
            ? { pollIntervalMs: options.cloudConvertPollIntervalMs }
            : {}),
        });
        setCached(cacheKey, {
          pdfBytes,
          engine: "cloudconvert",
          expiresAt: Date.now() + CACHE_TTL_MS,
        });
        return {
          ok: true,
          engine: "cloudconvert",
          cached: false,
          pdfBytes: pdfBytes.slice(),
          sha256,
          durationMs: Date.now() - started,
        };
      } catch (e) {
        if (e instanceof CloudConvertError) {
          cloudConvertFailure = {
            ok: false,
            engine: "error",
            message: e.message,
            retryable: e.retryable,
          };
        } else {
          cloudConvertFailure = {
            ok: false,
            engine: "error",
            message: e instanceof Error ? e.message : "CloudConvert conversion failed.",
            retryable: true,
          };
        }
        // If no fallback provider is configured, surface the CloudConvert error directly.
      }
    }

    // 2. Optional fallback: self-hosted LibreOffice Docker worker.
    if (rawWorkerUrl) {
      let parsedUrl: URL;
      try {
        parsedUrl = validateWorkerUrl(rawWorkerUrl);
      } catch (e) {
        return (
          cloudConvertFailure ?? {
            ok: false,
            engine: "error",
            message: e instanceof Error ? e.message : "Invalid rendering worker configuration.",
            retryable: false,
          }
        );
      }

      try {
        const pdfBytes = await convertViaWorker(docxBytes, parsedUrl, timeoutMs, workerToken);
        setCached(cacheKey, {
          pdfBytes,
          engine: "worker",
          expiresAt: Date.now() + CACHE_TTL_MS,
        });
        return {
          ok: true,
          engine: "worker",
          cached: false,
          pdfBytes: pdfBytes.slice(),
          sha256,
          durationMs: Date.now() - started,
        };
      } catch (e) {
        if (cloudConvertFailure) {
          return cloudConvertFailure;
        }
        const isAbort = e instanceof Error && e.name === "AbortError";
        return {
          ok: false,
          engine: "error",
          message: isAbort
            ? `Document conversion timed out after ${Math.round(timeoutMs / 1000)}s.`
            : e instanceof Error
              ? e.message
              : "Could not convert DOCX via rendering worker.",
          retryable: true,
        };
      }
    }

    // 3. Optional fallback: local LibreOffice binary if installed on this host.
    const localBin = await detectLocalLibreOfficeBinary();
    if (localBin) {
      try {
        const pdfBytes = await convertViaLocalLibreOffice(localBin, docxBytes, timeoutMs);
        setCached(cacheKey, {
          pdfBytes,
          engine: "libreoffice",
          expiresAt: Date.now() + CACHE_TTL_MS,
        });
        return {
          ok: true,
          engine: "libreoffice",
          cached: false,
          pdfBytes: pdfBytes.slice(),
          sha256,
          durationMs: Date.now() - started,
        };
      } catch (e) {
        if (cloudConvertFailure) {
          return cloudConvertFailure;
        }
        const timedOut =
          typeof e === "object" && e !== null && "killed" in e && Boolean((e as { killed?: boolean }).killed);
        return {
          ok: false,
          engine: "error",
          message: timedOut
            ? `LibreOffice conversion timed out after ${Math.round(timeoutMs / 1000)}s.`
            : e instanceof Error
              ? e.message
              : "LibreOffice failed to convert the DOCX file.",
          retryable: true,
        };
      }
    }

    if (cloudConvertFailure) {
      return cloudConvertFailure;
    }

    return {
      ok: false,
      engine: "unavailable",
      message:
        "CloudConvert is not configured in this environment. Set CLOUDCONVERT_API_KEY in server secrets (or configure DOCX_RENDER_WORKER_URL for an optional LibreOffice worker).",
      retryable: false,
    };
  })();

  inFlight.set(cacheKey, job);
  try {
    return await job;
  } finally {
    inFlight.delete(cacheKey);
  }
}
