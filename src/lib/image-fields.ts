// Shared image field types, magic-byte validation, aspect-ratio/crop math,
// and safe data-URL conversion utilities for DOCX and PDF generation.

export type ImageFitMode = "contain" | "cover";
export type ImageAlignment = "left" | "center" | "right";
export type AcceptedImageFormat = "jpg" | "png" | "webp";

export interface ImageFieldConfig {
  /** Target box width in PDF points (1 pt = 12,700 EMU in DOCX). */
  width: number;
  /** Target box height in PDF points (1 pt = 12,700 EMU in DOCX). */
  height: number;
  /** `contain` keeps the full image; `cover` fills the box and crops excess. */
  fit: ImageFitMode;
  /** Horizontal alignment inside the target box (and paragraph alignment in DOCX). */
  align: ImageAlignment;
  /** Maximum permitted upload size in megabytes. */
  maxSizeMb: number;
  /** Permitted image formats checked against actual file magic bytes. */
  acceptedFormats: AcceptedImageFormat[];
}

export const DEFAULT_IMAGE_FIELD_CONFIG: ImageFieldConfig = {
  width: 110,
  height: 135,
  fit: "cover",
  align: "center",
  maxSizeMb: 5,
  acceptedFormats: ["jpg", "png", "webp"],
};

export const IMAGE_MIME_BY_FORMAT: Record<AcceptedImageFormat, string> = {
  jpg: "image/jpeg",
  png: "image/png",
  webp: "image/webp",
};

export const ALL_IMAGE_FORMATS: { value: AcceptedImageFormat; label: string; accept: string }[] = [
  { value: "jpg", label: "JPG / JPEG", accept: ".jpg,.jpeg,image/jpeg" },
  { value: "png", label: "PNG", accept: ".png,image/png" },
  { value: "webp", label: "WEBP", accept: ".webp,image/webp" },
];

export type PartialImageConfig = {
  [K in keyof ImageFieldConfig]?: ImageFieldConfig[K] | undefined;
};

export function resolveImageConfig(raw?: PartialImageConfig | null): ImageFieldConfig {
  const accepted =
    raw?.acceptedFormats && raw.acceptedFormats.length > 0
      ? raw.acceptedFormats.filter(
          (f): f is AcceptedImageFormat => f === "jpg" || f === "png" || f === "webp",
        )
      : [...DEFAULT_IMAGE_FIELD_CONFIG.acceptedFormats];

  return {
    width: Math.max(20, Math.min(800, Number(raw?.width) || DEFAULT_IMAGE_FIELD_CONFIG.width)),
    height: Math.max(20, Math.min(800, Number(raw?.height) || DEFAULT_IMAGE_FIELD_CONFIG.height)),
    fit: raw?.fit === "contain" ? "contain" : "cover",
    align:
      raw?.align === "left" || raw?.align === "right" ? raw.align : "center",
    maxSizeMb: Math.max(0.5, Math.min(20, Number(raw?.maxSizeMb) || DEFAULT_IMAGE_FIELD_CONFIG.maxSizeMb)),
    acceptedFormats: accepted.length > 0 ? accepted : [...DEFAULT_IMAGE_FIELD_CONFIG.acceptedFormats],
  };
}

export function imageAcceptAttribute(config?: PartialImageConfig | null): string {
  const resolved = resolveImageConfig(config);
  return resolved.acceptedFormats
    .map((f) => ALL_IMAGE_FORMATS.find((item) => item.value === f)?.accept ?? "")
    .filter(Boolean)
    .join(",");
}

/**
 * Detects real image format from magic bytes (never trusts filename extension or MIME alone).
 * Returns null for SVG, HTML, executables, text, or unsupported binary files.
 */
export function detectImageFormatFromBytes(bytes: Uint8Array): AcceptedImageFormat | null {
  if (bytes.length < 12) return null;

  // JPEG: FF D8 FF
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return "jpg";
  }

  // PNG: 89 50 4E 47 0D 0A 1A 0A
  if (
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47 &&
    bytes[4] === 0x0d &&
    bytes[5] === 0x0a &&
    bytes[6] === 0x1a &&
    bytes[7] === 0x0a
  ) {
    return "png";
  }

  // WEBP: "RIFF" .... "WEBP"
  if (
    bytes[0] === 0x52 &&
    bytes[1] === 0x49 &&
    bytes[2] === 0x46 &&
    bytes[3] === 0x46 &&
    bytes[8] === 0x57 &&
    bytes[9] === 0x45 &&
    bytes[10] === 0x42 &&
    bytes[11] === 0x50
  ) {
    return "webp";
  }

  return null;
}

export interface ValidatedImageResult {
  format: AcceptedImageFormat;
  mimeType: string;
  sizeBytes: number;
  width: number;
  height: number;
}

/** Reads intrinsic pixel dimensions directly from JPEG, PNG, or WEBP binary headers. */
export function readImageDimensionsFromBytes(
  bytes: Uint8Array,
  format: AcceptedImageFormat,
): { width: number; height: number } | null {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

  if (format === "png" && bytes.length >= 24) {
    const width = view.getUint32(16, false);
    const height = view.getUint32(20, false);
    if (width > 0 && height > 0) return { width, height };
    return null;
  }

  if (format === "jpg") {
    let offset = 2;
    while (offset + 8 < bytes.length) {
      if (bytes[offset] !== 0xff) {
        offset++;
        continue;
      }
      const marker = bytes[offset + 1]!;
      // Skip padding FF bytes
      if (marker === 0xff) {
        offset++;
        continue;
      }
      // Standalone markers without length (SOI, EOI, RST0-7, TEM)
      if (marker === 0xd8 || marker === 0xd9 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
        offset += 2;
        continue;
      }
      if (offset + 4 > bytes.length) break;
      const segLen = view.getUint16(offset + 2, false);
      // SOF0..SOF3, SOF5..SOF7, SOF9..SOF11, SOF13..SOF15
      if (
        (marker >= 0xc0 && marker <= 0xc3) ||
        (marker >= 0xc5 && marker <= 0xc7) ||
        (marker >= 0xc9 && marker <= 0xcb) ||
        (marker >= 0xcd && marker <= 0xcf)
      ) {
        if (offset + 9 <= bytes.length) {
          const height = view.getUint16(offset + 5, false);
          const width = view.getUint16(offset + 7, false);
          if (width > 0 && height > 0) return { width, height };
        }
        return null;
      }
      if (segLen < 2) break;
      offset += 2 + segLen;
    }
    return null;
  }

  if (format === "webp" && bytes.length >= 30) {
    const chunk = String.fromCharCode(
      bytes[12]!,
      bytes[13]!,
      bytes[14]!,
      bytes[15]!,
    );
    if (chunk === "VP8X" && bytes.length >= 30) {
      const width = 1 + (bytes[24]! | (bytes[25]! << 8) | (bytes[26]! << 16));
      const height = 1 + (bytes[27]! | (bytes[28]! << 8) | (bytes[29]! << 16));
      return { width, height };
    }
    if (chunk === "VP8L" && bytes.length >= 25) {
      const b0 = bytes[21]!;
      const b1 = bytes[22]!;
      const b2 = bytes[23]!;
      const b3 = bytes[24]!;
      const width = 1 + (((b1 & 0x3f) << 8) | b0);
      const height = 1 + (((b3 & 0x0f) << 10) | (b2 << 2) | ((b1 & 0xc0) >> 6));
      return { width, height };
    }
    if (chunk === "VP8 " && bytes.length >= 30) {
      const width = view.getUint16(26, true) & 0x3fff;
      const height = view.getUint16(28, true) & 0x3fff;
      if (width > 0 && height > 0) return { width, height };
    }
  }

  return null;
}

/** Validates raw image bytes against format allowlist and max file size. */
export function validateImageBytes(
  bytes: Uint8Array,
  config?: PartialImageConfig | null,
): ValidatedImageResult {
  const resolved = resolveImageConfig(config);
  if (bytes.length === 0) {
    throw new Error("The selected image file is empty.");
  }

  const maxBytes = Math.round(resolved.maxSizeMb * 1024 * 1024);
  if (bytes.length > maxBytes) {
    throw new Error(
      `Image exceeds the maximum allowed size of ${resolved.maxSizeMb} MB.`,
    );
  }

  const format = detectImageFormatFromBytes(bytes);
  if (!format) {
    throw new Error(
      "Unsupported or invalid image file. Upload a real JPG, JPEG, PNG, or WEBP image.",
    );
  }

  if (!resolved.acceptedFormats.includes(format)) {
    const allowed = resolved.acceptedFormats.map((f) => f.toUpperCase()).join(", ");
    throw new Error(
      `${format.toUpperCase()} images are not allowed for this field. Accepted: ${allowed}.`,
    );
  }

  const dims = readImageDimensionsFromBytes(bytes, format);
  return {
    format,
    mimeType: IMAGE_MIME_BY_FORMAT[format],
    sizeBytes: bytes.length,
    width: dims?.width ?? 0,
    height: dims?.height ?? 0,
  };
}

/** Validates a browser File object using its actual binary content. */
export async function validateImageFile(
  file: File,
  config?: PartialImageConfig | null,
): Promise<{ validation: ValidatedImageResult; dataUrl: string }> {
  const resolved = resolveImageConfig(config);
  const maxBytes = Math.round(resolved.maxSizeMb * 1024 * 1024);
  if (file.size === 0) {
    throw new Error("The selected image file is empty.");
  }
  if (file.size > maxBytes) {
    throw new Error(
      `Image exceeds the maximum allowed size of ${resolved.maxSizeMb} MB.`,
    );
  }

  const buffer = await file.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  const validation = validateImageBytes(bytes, resolved);
  const dataUrl = bytesToDataUrl(bytes, validation.mimeType);
  return { validation, dataUrl };
}

export function isImageDataUrl(value: string | null | undefined): boolean {
  if (!value) return false;
  return /^data:image\/(?:jpeg|jpg|png|webp);base64,[A-Za-z0-9+/=]+$/.test(
    value.trim(),
  );
}

export function bytesToDataUrl(bytes: Uint8Array, mimeType: string): string {
  let binary = "";
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return `data:${mimeType};base64,${btoa(binary)}`;
}

export function decodeImageDataUrl(dataUrl: string): {
  bytes: Uint8Array;
  format: AcceptedImageFormat;
  mimeType: string;
  width: number;
  height: number;
} | null {
  const trimmed = dataUrl.trim();
  const match = /^data:image\/(jpeg|jpg|png|webp);base64,([A-Za-z0-9+/=]+)$/.exec(
    trimmed,
  );
  if (!match) return null;

  const binary = atob(match[2]!);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }

  // Always verify magic bytes even on data URLs.
  const format = detectImageFormatFromBytes(bytes);
  if (!format) return null;
  const dims = readImageDimensionsFromBytes(bytes, format);
  return {
    bytes,
    format,
    mimeType: IMAGE_MIME_BY_FORMAT[format],
    width: dims?.width ?? 100,
    height: dims?.height ?? 100,
  };
}

export interface ImagePlacementRect {
  /** Drawn width inside box (for `contain`) or full box width (for `cover`). */
  drawWidth: number;
  /** Drawn height inside box (for `contain`) or full box height (for `cover`). */
  drawHeight: number;
  /** Horizontal offset from target box left edge. */
  offsetX: number;
  /** Vertical offset from target box bottom edge (PDF coordinates) or top. */
  offsetY: number;
  /** Source crop ratios [0..1] for `cover` mode (0 when uncropped in `contain`). */
  cropLeft: number;
  cropRight: number;
  cropTop: number;
  cropBottom: number;
}

/**
 * Computes exact aspect-ratio-preserving image placement for `contain` and `cover`
 * modes without stretching photographs.
 */
export function computeImagePlacement(opts: {
  srcWidth: number;
  srcHeight: number;
  boxWidth: number;
  boxHeight: number;
  fit: ImageFitMode;
  align: ImageAlignment;
}): ImagePlacementRect {
  const srcW = Math.max(1, opts.srcWidth);
  const srcH = Math.max(1, opts.srcHeight);
  const boxW = Math.max(1, opts.boxWidth);
  const boxH = Math.max(1, opts.boxHeight);

  const srcAspect = srcW / srcH;
  const boxAspect = boxW / boxH;

  if (opts.fit === "contain") {
    let drawW = boxW;
    let drawH = boxH;
    if (srcAspect > boxAspect) {
      drawH = boxW / srcAspect;
    } else {
      drawW = boxH * srcAspect;
    }
    const freeX = Math.max(0, boxW - drawW);
    const freeY = Math.max(0, boxH - drawH);
    const offsetX =
      opts.align === "left" ? 0 : opts.align === "right" ? freeX : freeX / 2;
    const offsetY = freeY / 2;

    return {
      drawWidth: round2(drawW),
      drawHeight: round2(drawH),
      offsetX: round2(offsetX),
      offsetY: round2(offsetY),
      cropLeft: 0,
      cropRight: 0,
      cropTop: 0,
      cropBottom: 0,
    };
  }

  // `cover`: fill entire box while cropping excess symmetrically (horizontally honoring align).
  let cropLeft = 0;
  let cropRight = 0;
  let cropTop = 0;
  let cropBottom = 0;

  if (srcAspect > boxAspect) {
    // Source is wider than target box -> crop left/right
    const visibleFraction = boxAspect / srcAspect;
    const excess = Math.max(0, 1 - visibleFraction);
    if (opts.align === "left") {
      cropRight = excess;
    } else if (opts.align === "right") {
      cropLeft = excess;
    } else {
      cropLeft = excess / 2;
      cropRight = excess / 2;
    }
  } else if (srcAspect < boxAspect) {
    // Source is taller than target box -> crop top/bottom (keep slight head bias for portraits)
    const visibleFraction = srcAspect / boxAspect;
    const excess = Math.max(0, 1 - visibleFraction);
    cropTop = excess * 0.35;
    cropBottom = excess * 0.65;
  }

  return {
    drawWidth: round2(boxW),
    drawHeight: round2(boxH),
    offsetX: 0,
    offsetY: 0,
    cropLeft: round4(cropLeft),
    cropRight: round4(cropRight),
    cropTop: round4(cropTop),
    cropBottom: round4(cropBottom),
  };
}

export interface PreparedImageBytes {
  bytes: Uint8Array;
  format: "jpg" | "png";
  mimeType: "image/jpeg" | "image/png";
  width: number;
  height: number;
  placement: ImagePlacementRect;
}

/**
 * Prepares an uploaded image for DOCX/PDF embedding:
 * - In browsers: converts WEBP -> PNG and applies pixel-exact `cover` crop via Canvas
 *   so Word, LibreOffice, PDF.js, and Acrobat all display identical unstretched output.
 * - In headless Node/Vitest (no Canvas): falls back cleanly to original JPG/PNG bytes
 *   with exact `cropLeft/Right/Top/Bottom` metadata for OOXML `<a:srcRect>` / PDF clip.
 */
export async function prepareImageForEmbedding(
  dataUrl: string,
  config?: PartialImageConfig | null,
): Promise<PreparedImageBytes> {
  const decoded = decodeImageDataUrl(dataUrl);
  if (!decoded) {
    throw new Error("Invalid image data. Please upload a JPG, PNG, or WEBP photograph.");
  }

  const resolved = resolveImageConfig(config);
  const placement = computeImagePlacement({
    srcWidth: decoded.width,
    srcHeight: decoded.height,
    boxWidth: resolved.width,
    boxHeight: resolved.height,
    fit: resolved.fit,
    align: resolved.align,
  });

  const canUseCanvas =
    typeof document !== "undefined" && typeof HTMLImageElement !== "undefined";

  const needsRasterize =
    decoded.format === "webp" ||
    (resolved.fit === "cover" &&
      (placement.cropLeft > 0 ||
        placement.cropRight > 0 ||
        placement.cropTop > 0 ||
        placement.cropBottom > 0));

  if (canUseCanvas && needsRasterize) {
    try {
      const rendered = await rasterizeCroppedImageInBrowser(
        dataUrl,
        decoded.format === "jpg" ? "jpg" : "png",
        placement,
      );
      if (rendered) {
        return {
          bytes: rendered.bytes,
          format: rendered.format,
          mimeType: rendered.format === "jpg" ? "image/jpeg" : "image/png",
          width: rendered.width,
          height: rendered.height,
          placement: {
            ...placement,
            cropLeft: 0,
            cropRight: 0,
            cropTop: 0,
            cropBottom: 0,
          },
        };
      }
    } catch {
      // Fall through cleanly if canvas decoding fails in a restricted environment.
    }
  }

  if (decoded.format === "webp") {
    throw new Error(
      "WEBP conversion requires a browser canvas. Please upload a JPG or PNG image.",
    );
  }

  return {
    bytes: decoded.bytes,
    format: decoded.format,
    mimeType: decoded.format === "jpg" ? "image/jpeg" : "image/png",
    width: decoded.width,
    height: decoded.height,
    placement,
  };
}

async function rasterizeCroppedImageInBrowser(
  dataUrl: string,
  targetFormat: "jpg" | "png",
  placement: ImagePlacementRect,
): Promise<{ bytes: Uint8Array; format: "jpg" | "png"; width: number; height: number } | null> {
  const canvas = document.createElement("canvas");
  const ctx = typeof canvas.getContext === "function" ? canvas.getContext("2d") : null;
  if (!ctx) return null;

  const img = new Image();
  if (!dataUrl.startsWith("data:")) {
    img.crossOrigin = "anonymous";
  }
  await new Promise<void>((resolve, reject) => {
    const timer = window.setTimeout(() => reject(new Error("Image decode timed out")), 1500);
    img.onload = () => {
      window.clearTimeout(timer);
      resolve();
    };
    img.onerror = () => {
      window.clearTimeout(timer);
      reject(new Error("Could not decode image"));
    };
    img.src = dataUrl;
  });

  const naturalW = img.naturalWidth || img.width;
  const naturalH = img.naturalHeight || img.height;
  if (!naturalW || !naturalH) return null;

  const sx = Math.round(naturalW * placement.cropLeft);
  const sy = Math.round(naturalH * placement.cropTop);
  const sw = Math.max(1, Math.round(naturalW * (1 - placement.cropLeft - placement.cropRight)));
  const sh = Math.max(1, Math.round(naturalH * (1 - placement.cropTop - placement.cropBottom)));

  canvas.width = sw;
  canvas.height = sh;

  if (targetFormat === "jpg") {
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, sw, sh);
  }
  ctx.drawImage(img, sx, sy, sw, sh, 0, 0, sw, sh);

  const mime = targetFormat === "jpg" ? "image/jpeg" : "image/png";
  const blob = await new Promise<Blob | null>((resolve) =>
    canvas.toBlob(resolve, mime, targetFormat === "jpg" ? 0.92 : undefined),
  );
  if (!blob) return null;
  const buffer = await blob.arrayBuffer();
  return {
    bytes: new Uint8Array(buffer),
    format: targetFormat,
    width: sw,
    height: sh,
  };
}

/**
 * Replaces raw image data URLs with compact metadata strings before persisting
 * `document_data` in PostgreSQL so database rows stay small and clean.
 */
export function sanitizeDocumentDataForStorage(
  fields: { key: string; field_type: string }[],
  values: Record<string, string>,
): Record<string, string> {
  const imageKeys = new Set(
    fields.filter((f) => f.field_type === "image").map((f) => f.key),
  );
  const out: Record<string, string> = {};
  for (const [k, v] of Object.entries(values)) {
    if (imageKeys.has(k) || (typeof v === "string" && v.startsWith("data:image/"))) {
      if (!v) {
        out[k] = "";
        continue;
      }
      const decoded = decodeImageDataUrl(v);
      out[k] = decoded
        ? `[Embedded ${decoded.format.toUpperCase()} image, ${Math.round(decoded.bytes.length / 1024)} KB]`
        : "[Embedded image]";
    } else {
      out[k] = v;
    }
  }
  return out;
}

function round2(n: number): number {
  return Math.round(n * 100) / 100;
}

function round4(n: number): number {
  return Math.round(n * 10000) / 10000;
}
