// Client-side DOCX-to-PDF preview client with SHA-256 content-addressed caching
// and in-flight deduplication so unchanged documents are never converted twice.

import { convertDocxToPdf } from "./docx-render.functions";

const CLIENT_CACHE_LIMIT = 12;

export type ClientDocxRenderResult =
  | {
      ok: true;
      engine: "worker" | "libreoffice";
      cached: boolean;
      pdfBuffer: ArrayBuffer;
      sha256: string;
      durationMs: number;
    }
  | {
      ok: false;
      engine: "unavailable" | "error";
      message: string;
      retryable: boolean;
    };

interface ClientCacheEntry {
  pdfBuffer: ArrayBuffer;
  engine: "worker" | "libreoffice";
  sha256: string;
}

const clientPdfCache = new Map<string, ClientCacheEntry>();
const clientInFlight = new Map<string, Promise<ClientDocxRenderResult>>();

function bytesToBase64(bytes: Uint8Array): string {
  let binary = "";
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function base64ToArrayBuffer(b64: string): ArrayBuffer {
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

export async function hashArrayBufferSha256(buffer: ArrayBuffer): Promise<string> {
  if (typeof crypto !== "undefined" && crypto.subtle) {
    const digest = await crypto.subtle.digest("SHA-256", buffer.slice(0));
    return [...new Uint8Array(digest)]
      .map((b) => b.toString(16).padStart(2, "0"))
      .join("");
  }
  // Deterministic fallback hash only for environments without WebCrypto.
  const view = new Uint8Array(buffer);
  let h = 2166136261;
  for (let i = 0; i < view.length; i++) {
    h ^= view[i]!;
    h = Math.imul(h, 16777619);
  }
  return `fallback-${view.length}-${(h >>> 0).toString(16)}`;
}

export function clearClientDocxPdfCache(): void {
  clientPdfCache.clear();
  clientInFlight.clear();
}

/**
 * Converts a DOCX ArrayBuffer or Blob into a Print-Layout PDF via the server
 * LibreOffice pipeline, caching results in memory by SHA-256 content hash.
 */
export async function requestDocxPdfPreview(
  input: ArrayBuffer | Blob,
  options?: { bypassCache?: boolean },
): Promise<ClientDocxRenderResult> {
  const buffer = input instanceof ArrayBuffer ? input.slice(0) : await input.arrayBuffer();
  const sha256 = await hashArrayBufferSha256(buffer);

  if (!options?.bypassCache) {
    const hit = clientPdfCache.get(sha256);
    if (hit) {
      // Refresh LRU ordering
      clientPdfCache.delete(sha256);
      clientPdfCache.set(sha256, hit);
      return {
        ok: true,
        engine: hit.engine,
        cached: true,
        pdfBuffer: hit.pdfBuffer.slice(0),
        sha256: hit.sha256,
        durationMs: 0,
      };
    }
  }

  const existing = clientInFlight.get(sha256);
  if (existing && !options?.bypassCache) {
    return existing;
  }

  const task = (async (): Promise<ClientDocxRenderResult> => {
    try {
      const docxBase64 = bytesToBase64(new Uint8Array(buffer));
      const res = await convertDocxToPdf({
        data: {
          docxBase64,
          ...(options?.bypassCache !== undefined ? { bypassCache: options.bypassCache } : {}),
        },
      });

      if (!res.ok) {
        return res;
      }

      const pdfBuffer = base64ToArrayBuffer(res.pdfBase64);
      if (clientPdfCache.size >= CLIENT_CACHE_LIMIT) {
        const oldest = clientPdfCache.keys().next().value;
        if (oldest) clientPdfCache.delete(oldest);
      }
      clientPdfCache.set(sha256, {
        pdfBuffer: pdfBuffer.slice(0),
        engine: res.engine,
        sha256: res.sha256,
      });

      return {
        ok: true,
        engine: res.engine,
        cached: res.cached,
        pdfBuffer,
        sha256: res.sha256,
        durationMs: res.durationMs,
      };
    } catch (e) {
      return {
        ok: false,
        engine: "error",
        message:
          e instanceof Error
            ? e.message
            : "Could not reach the document rendering service.",
        retryable: true,
      };
    }
  })();

  clientInFlight.set(sha256, task);
  try {
    return await task;
  } finally {
    clientInFlight.delete(sha256);
  }
}
