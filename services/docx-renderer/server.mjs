// Standalone LibreOffice headless DOCX-to-PDF rendering worker.
// Zero external npm dependencies (uses only Node.js built-in modules).
//
// Security safeguards:
// - Optional-by-default-off Bearer auth: requires RENDER_WORKER_TOKEN unless
//   ALLOW_UNAUTHENTICATED=true is explicitly set for private internal networks.
// - Constant-time token verification (`crypto.timingSafeEqual`).
// - Uses `execFile` with `shell: false` and explicit argument arrays.
// - Per-request isolated temporary directory and LibreOffice user profile,
//   cleaned up unconditionally in `finally`.
// - Validates ZIP/OOXML magic bytes on input and `%PDF-` signature on output.
// - Bounded body size, request timeout with SIGKILL, and bounded concurrency queue.
// - Sets `Cache-Control: no-store` and `X-Content-Type-Options: nosniff`.

import { execFile } from "node:child_process";
import { randomUUID, timingSafeEqual } from "node:crypto";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import http from "node:http";
import { tmpdir } from "node:os";
import { join, resolve, sep } from "node:path";
import { promisify } from "node:util";

const execFileAsync = promisify(execFile);

const PORT = Math.max(1, Math.min(65535, Number(process.env.PORT) || 8080));
const HOST = process.env.HOST || "0.0.0.0";
const MAX_BYTES = Math.max(1, Math.min(50, Number(process.env.MAX_MB) || 25)) * 1024 * 1024;
const TIMEOUT_MS = Math.max(5_000, Math.min(120_000, Number(process.env.TIMEOUT_MS) || 30_000));
const MAX_CONCURRENT = Math.max(1, Math.min(8, Number(process.env.MAX_CONCURRENT) || 2));
const MAX_QUEUE = Math.max(1, Math.min(50, Number(process.env.MAX_QUEUE) || 12));
const RENDER_TOKEN = (process.env.RENDER_WORKER_TOKEN || "").trim();
const ALLOW_UNAUTHENTICATED = process.env.ALLOW_UNAUTHENTICATED === "true";

let activeJobs = 0;
const waitQueue = [];
let libreOfficeBinary = null;

function setSecurityHeaders(res) {
  res.setHeader("X-Content-Type-Options", "nosniff");
  res.setHeader("Cache-Control", "no-store");
  res.setHeader("Cross-Origin-Resource-Policy", "same-origin");
}

function sendJson(res, status, payload) {
  setSecurityHeaders(res);
  res.statusCode = status;
  res.setHeader("Content-Type", "application/json; charset=utf-8");
  res.end(JSON.stringify(payload));
}

function isAuthorized(req) {
  if (!RENDER_TOKEN) {
    return ALLOW_UNAUTHENTICATED;
  }
  const authHeader = req.headers.authorization;
  if (typeof authHeader !== "string" || !authHeader.startsWith("Bearer ")) {
    return false;
  }
  const provided = Buffer.from(authHeader.slice(7).trim(), "utf8");
  const expected = Buffer.from(RENDER_TOKEN, "utf8");
  if (provided.length !== expected.length) {
    return false;
  }
  return timingSafeEqual(provided, expected);
}

function isValidZipDocx(bytes) {
  if (bytes.length < 22) return false;
  return (
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    (bytes[2] === 0x03 || bytes[2] === 0x05 || bytes[2] === 0x07) &&
    (bytes[3] === 0x04 || bytes[3] === 0x06 || bytes[3] === 0x08)
  );
}

function isValidPdf(bytes) {
  if (bytes.length < 8) return false;
  return (
    bytes[0] === 0x25 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x44 &&
    bytes[3] === 0x46 &&
    bytes[4] === 0x2d
  );
}

async function detectBinary() {
  for (const bin of ["libreoffice", "soffice"]) {
    try {
      await execFileAsync(bin, ["--version"], { timeout: 5_000 });
      return bin;
    } catch {
      // Try next binary name
    }
  }
  return null;
}

function readRequestBody(req, maxBytes) {
  return new Promise((resolveBody, rejectBody) => {
    const chunks = [];
    let total = 0;
    let settled = false;

    const fail = (err) => {
      if (settled) return;
      settled = true;
      rejectBody(err);
    };

    req.on("data", (chunk) => {
      total += chunk.length;
      if (total > maxBytes) {
        const err = new Error(`Payload exceeds ${Math.round(maxBytes / (1024 * 1024))} MB limit.`);
        err.statusCode = 413;
        fail(err);
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });

    req.on("end", () => {
      if (settled) return;
      settled = true;
      resolveBody(Buffer.concat(chunks, total));
    });

    req.on("error", fail);
    req.on("aborted", () => fail(Object.assign(new Error("Request aborted."), { statusCode: 400 })));
  });
}

function acquireSlot() {
  if (activeJobs < MAX_CONCURRENT) {
    activeJobs += 1;
    return Promise.resolve();
  }
  if (waitQueue.length >= MAX_QUEUE) {
    const err = new Error("Rendering queue is full. Please retry shortly.");
    err.statusCode = 503;
    return Promise.reject(err);
  }
  return new Promise((resolveSlot) => {
    waitQueue.push(() => {
      activeJobs += 1;
      resolveSlot();
    });
  });
}

function releaseSlot() {
  activeJobs = Math.max(0, activeJobs - 1);
  const next = waitQueue.shift();
  if (next) next();
}

async function convertDocx(docxBuffer) {
  const workDir = await mkdtemp(join(tmpdir(), "docx-worker-"));
  const safeBase = resolve(workDir);
  const id = randomUUID();
  const inputPath = resolve(safeBase, `${id}.docx`);
  const outputPath = resolve(safeBase, `${id}.pdf`);
  const profileDir = resolve(safeBase, "lo-profile");

  if (
    !inputPath.startsWith(safeBase + sep) ||
    !outputPath.startsWith(safeBase + sep) ||
    !profileDir.startsWith(safeBase + sep)
  ) {
    await rm(safeBase, { recursive: true, force: true });
    throw new Error("Invalid temporary path.");
  }

  try {
    await writeFile(inputPath, docxBuffer, { mode: 0o600 });
    await execFileAsync(
      libreOfficeBinary,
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
        timeout: TIMEOUT_MS,
        killSignal: "SIGKILL",
        maxBuffer: 10 * 1024 * 1024,
        env: {
          ...process.env,
          HOME: safeBase,
        },
      },
    );

    const pdfBytes = await readFile(outputPath);
    if (!isValidPdf(pdfBytes)) {
      throw new Error("LibreOffice produced an invalid PDF output.");
    }
    return pdfBytes;
  } finally {
    await rm(safeBase, { recursive: true, force: true }).catch((err) => {
      console.error("[docx-renderer] Temp cleanup failed:", err);
    });
  }
}

const server = http.createServer(async (req, res) => {
  const urlPath = (req.url || "/").split("?")[0];

  if (req.method === "GET" && urlPath === "/health") {
    sendJson(res, libreOfficeBinary ? 200 : 503, {
      ok: Boolean(libreOfficeBinary),
      engine: libreOfficeBinary ? "libreoffice" : "missing",
      active: activeJobs,
      queued: waitQueue.length,
      authConfigured: Boolean(RENDER_TOKEN),
    });
    return;
  }

  if (req.method !== "POST" || urlPath !== "/render") {
    sendJson(res, 404, { error: "Not found." });
    return;
  }

  if (!RENDER_TOKEN && !ALLOW_UNAUTHENTICATED) {
    sendJson(res, 503, {
      error: "Worker authentication is not configured. Set RENDER_WORKER_TOKEN.",
    });
    return;
  }

  if (!isAuthorized(req)) {
    sendJson(res, 401, { error: "Unauthorized." });
    return;
  }

  if (!libreOfficeBinary) {
    sendJson(res, 503, { error: "LibreOffice binary is not available." });
    return;
  }

  let body;
  try {
    body = await readRequestBody(req, MAX_BYTES);
  } catch (err) {
    sendJson(res, err.statusCode || 400, { error: err.message || "Invalid request body." });
    return;
  }

  if (body.length === 0) {
    sendJson(res, 400, { error: "Empty DOCX payload." });
    return;
  }

  if (!isValidZipDocx(body)) {
    sendJson(res, 415, { error: "Unsupported or invalid DOCX file signature." });
    return;
  }

  try {
    await acquireSlot();
  } catch (err) {
    sendJson(res, err.statusCode || 503, { error: err.message });
    return;
  }

  try {
    const pdfBytes = await convertDocx(body);
    setSecurityHeaders(res);
    res.statusCode = 200;
    res.setHeader("Content-Type", "application/pdf");
    res.setHeader("Content-Length", String(pdfBytes.byteLength));
    res.end(pdfBytes);
  } catch (err) {
    const timedOut = Boolean(err && err.killed);
    sendJson(res, timedOut ? 504 : 500, {
      error: timedOut
        ? `LibreOffice conversion timed out after ${Math.round(TIMEOUT_MS / 1000)}s.`
        : "Failed to convert DOCX to PDF.",
    });
  } finally {
    releaseSlot();
  }
});

server.requestTimeout = TIMEOUT_MS + 10_000;
server.headersTimeout = 15_000;

async function start() {
  libreOfficeBinary = await detectBinary();
  if (!libreOfficeBinary) {
    console.error("[docx-renderer] ERROR: libreoffice / soffice binary not found in PATH.");
  }
  if (!RENDER_TOKEN && !ALLOW_UNAUTHENTICATED) {
    console.warn(
      "[docx-renderer] WARNING: RENDER_WORKER_TOKEN is not set. Requests to /render will return 503 until configured.",
    );
  }
  server.listen(PORT, HOST, () => {
    console.log(
      `[docx-renderer] Listening on http://${HOST}:${PORT} (libreoffice=${libreOfficeBinary || "missing"}, maxConcurrent=${MAX_CONCURRENT}, maxMb=${Math.round(MAX_BYTES / (1024 * 1024))})`,
    );
  });
}

start();
