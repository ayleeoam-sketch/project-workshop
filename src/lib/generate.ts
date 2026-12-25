import { injectImagesIntoDocxZip, type DocxImageInsertion } from "./docx-image";
import {
  isImageDataUrl,
  prepareImageForEmbedding,
  resolveImageConfig,
} from "./image-fields";
import { resolveFieldType, slugifyKey, type PdfPosition } from "./recognition";

export interface FieldDef {
  key: string;
  label: string;
  field_type: string;
  required: boolean;
  options: string[];
  position: PdfPosition | null;
}

export const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

export function isTruthyCheckbox(raw: string): boolean {
  const v = String(raw ?? "").trim().toLowerCase();
  return v === "true" || v === "yes" || v === "1" || v === "checked" || v === "x" || v === "on";
}

export function missingRequired(fields: FieldDef[], values: Record<string, string>) {
  return fields
    .filter((f) => {
      if (!f.required) return false;
      const type = resolveFieldType(f.field_type, f.position);
      if (type === "checkbox") return !isTruthyCheckbox(values[f.key] ?? "");
      if (type === "image") return !isImageDataUrl(values[f.key] ?? "");
      return !String(values[f.key] ?? "").trim();
    })
    .map((f) => f.label);
}

export function formatValue(field: FieldDef, raw: string) {
  const v = String(raw ?? "").trim();
  const type = resolveFieldType(field.field_type, field.position);
  if (type === "image") return isImageDataUrl(v) ? v : "";
  if (type === "checkbox") return isTruthyCheckbox(v) ? "Yes" : v ? "No" : "";
  if (!v) return "";
  if (type === "date" && /^\d{4}-\d{2}-\d{2}$/.test(v)) {
    return new Date(v + "T00:00:00").toLocaleDateString("en-GB", {
      day: "numeric",
      month: "long",
      year: "numeric",
    });
  }
  if (type === "number" && !isNaN(Number(v))) return Number(v).toLocaleString("en-NG");
  return v;
}

/**
 * Fill {{key}} text placeholders AND designated image placeholders in a DOCX.
 * Preserves Word logos, unrelated images, tables, borders, letterheads, headers,
 * footers, and styles. Never mutates the caller's ArrayBuffer.
 */
export async function fillDocx(
  template: ArrayBuffer,
  fields: FieldDef[],
  values: Record<string, string>,
) {
  const PizZip = (await import("pizzip")).default;
  const Docxtemplater = (await import("docxtemplater")).default;
  const zip = new PizZip(template.slice(0));

  const data: Record<string, string> = {};
  const imageInsertions: DocxImageInsertion[] = [];

  for (const f of fields) {
    const type = resolveFieldType(f.field_type, f.position);
    if (type === "image") {
      const rawUrl = values[f.key] ?? "";
      if (!isImageDataUrl(rawUrl)) {
        // Optional missing image -> clear placeholder cleanly
        data[f.key] = "";
        data[slugifyKey(f.key)] = "";
        data[f.label.toLowerCase()] = "";
        continue;
      }

      const config = resolveImageConfig(f.position?.image_config ?? {
        width: f.position?.width,
        height: f.position?.height,
      });
      const prepared = await prepareImageForEmbedding(rawUrl, config);
      const sentinel = `__AYLEE_IMG_${slugifyKey(f.key).toUpperCase()}_${imageInsertions.length}__`;

      imageInsertions.push({
        sentinel,
        bytes: prepared.bytes,
        format: prepared.format,
        placement: prepared.placement,
        align: config.align,
        altText: f.label || f.key,
      });

      data[f.key] = sentinel;
      data[slugifyKey(f.key)] = sentinel;
      data[f.label.toLowerCase()] = sentinel;
      continue;
    }

    const formatted = formatValue(f, values[f.key] ?? "");
    data[f.key] = formatted;
    data[slugifyKey(f.key)] = formatted;
    data[f.label.toLowerCase()] = formatted;
  }

  const doc = new Docxtemplater(zip, {
    paragraphLoop: true,
    linebreaks: true,
    delimiters: { start: "{{", end: "}}" },
    nullGetter: () => "",
    parser: (tag: string) => ({
      get: (scope: Record<string, string>) => {
        const trimmed = tag.trim();
        return (
          scope[trimmed] ??
          scope[slugifyKey(trimmed)] ??
          scope[trimmed.toLowerCase()] ??
          ""
        );
      },
    }),
  });

  doc.render(data);
  const outZip = doc.getZip();
  if (imageInsertions.length > 0) {
    injectImagesIntoDocxZip(outZip, imageInsertions);
  }

  return outZip.generate({ type: "blob", mimeType: DOCX_MIME }) as Blob;
}

function wrapTextToWidth(
  text: string,
  maxWidth: number,
  font: { widthOfTextAtSize: (t: string, s: number) => number },
  size: number,
): string[] {
  const lines: string[] = [];
  for (const rawLine of text.split(/\r?\n/)) {
    const words = rawLine.split(/\s+/).filter(Boolean);
    if (words.length === 0) {
      lines.push("");
      continue;
    }
    let current = words[0]!;
    for (let i = 1; i < words.length; i++) {
      const candidate = `${current} ${words[i]!}`;
      if (font.widthOfTextAtSize(candidate, size) <= maxWidth) {
        current = candidate;
      } else {
        lines.push(current);
        current = words[i]!;
      }
    }
    lines.push(current);
  }
  return lines;
}

/**
 * Draw values and embedded images at each field's page-relative PDF coordinates
 * (points, origin bottom-left). Supports single-line text, wrapped multiline
 * address/textarea, vector checkboxes, styled italic signatures, and cropped/fit images.
 * Never mutates the caller's ArrayBuffer.
 */
export async function fillPdf(
  template: ArrayBuffer,
  fields: FieldDef[],
  values: Record<string, string>,
) {
  const {
    PDFDocument,
    StandardFonts,
    rgb,
    pushGraphicsState,
    popGraphicsState,
    rectangle,
    clip,
    endPath,
  } = await import("pdf-lib");
  const pdf = await PDFDocument.load(template.slice(0));
  const regularFont = await pdf.embedFont(StandardFonts.Helvetica);
  const signatureFont = await pdf.embedFont(StandardFonts.TimesRomanItalic);
  const pages = pdf.getPages();

  for (const f of fields) {
    if (!f.position) continue;
    const page = pages[f.position.page - 1];
    if (!page) continue;

    const type = resolveFieldType(f.field_type, f.position);
    const raw = values[f.key] ?? "";
    const pos = f.position;
    const size = Math.max(7, Math.min(36, pos.size || 11));

    if (type === "image") {
      if (!isImageDataUrl(raw)) continue;

      const boxW = Math.max(16, pos.width ?? pos.image_config?.width ?? 110);
      const boxH = Math.max(16, pos.height ?? pos.image_config?.height ?? 135);
      const imgConfig = resolveImageConfig({
        ...pos.image_config,
        width: boxW,
        height: boxH,
      });

      const prepared = await prepareImageForEmbedding(raw, imgConfig);
      const embedded =
        prepared.format === "jpg"
          ? await pdf.embedJpg(prepared.bytes)
          : await pdf.embedPng(prepared.bytes);

      const { placement } = prepared;
      const hasUncroppedCover =
        imgConfig.fit === "cover" &&
        (placement.cropLeft > 0 ||
          placement.cropRight > 0 ||
          placement.cropTop > 0 ||
          placement.cropBottom > 0);

      if (hasUncroppedCover) {
        // Fallback clip path when uncropped bytes are used (e.g. headless Node tests).
        const visibleWFrac = Math.max(0.01, 1 - placement.cropLeft - placement.cropRight);
        const visibleHFrac = Math.max(0.01, 1 - placement.cropTop - placement.cropBottom);
        const scaledW = boxW / visibleWFrac;
        const scaledH = boxH / visibleHFrac;
        const drawX = pos.x - scaledW * placement.cropLeft;
        const drawY = pos.y - scaledH * placement.cropBottom;

        page.pushOperators(
          pushGraphicsState(),
          rectangle(pos.x, pos.y, boxW, boxH),
          clip(),
          endPath(),
        );
        page.drawImage(embedded, {
          x: drawX,
          y: drawY,
          width: scaledW,
          height: scaledH,
        });
        page.pushOperators(popGraphicsState());
      } else {
        page.drawImage(embedded, {
          x: pos.x + placement.offsetX,
          y: pos.y + placement.offsetY,
          width: placement.drawWidth,
          height: placement.drawHeight,
        });
      }
      continue;
    }

    if (type === "checkbox") {
      const boxSize = Math.max(10, Math.min(pos.width ?? 14, pos.height ?? 14));
      page.drawRectangle({
        x: pos.x,
        y: pos.y,
        width: boxSize,
        height: boxSize,
        borderColor: rgb(0.15, 0.15, 0.15),
        borderWidth: 1,
        color: rgb(1, 1, 1),
      });
      if (isTruthyCheckbox(raw)) {
        page.drawLine({
          start: { x: pos.x + boxSize * 0.2, y: pos.y + boxSize * 0.48 },
          end: { x: pos.x + boxSize * 0.42, y: pos.y + boxSize * 0.24 },
          thickness: 1.5,
          color: rgb(0.1, 0.1, 0.1),
        });
        page.drawLine({
          start: { x: pos.x + boxSize * 0.42, y: pos.y + boxSize * 0.24 },
          end: { x: pos.x + boxSize * 0.82, y: pos.y + boxSize * 0.78 },
          thickness: 1.5,
          color: rgb(0.1, 0.1, 0.1),
        });
      }
      continue;
    }

    const text = formatValue(f, raw).replace(/₦/g, "N");
    if (!text) continue;

    if (type === "signature") {
      const sigSize = Math.max(size, 14);
      const yOffset = pos.height ? pos.y + Math.max(2, (pos.height - sigSize) / 2) : pos.y;
      page.drawText(text, {
        x: pos.x + 2,
        y: yOffset,
        size: sigSize,
        font: signatureFont,
        color: rgb(0.08, 0.12, 0.3),
      });
      continue;
    }

    const isMultiline = (type === "address" || type === "textarea") && pos.width && pos.width > 30;
    if (isMultiline) {
      const lineHeight = size * 1.25;
      const lines = wrapTextToWidth(text, pos.width! - 4, regularFont, size);
      const startY = pos.height ? pos.y + pos.height - size - 2 : pos.y;
      lines.forEach((line, idx) => {
        const y = startY - idx * lineHeight;
        if (pos.height && y < pos.y - 2) return;
        page.drawText(line, {
          x: pos.x + 2,
          y,
          size,
          font: regularFont,
          color: rgb(0.1, 0.1, 0.1),
        });
      });
      continue;
    }

    // Single-line field: vertically centered inside height when box metadata is saved.
    const yBaseline = pos.height
      ? pos.y + Math.max(1, (pos.height - size * 0.75) / 2)
      : pos.y;
    page.drawText(text, {
      x: pos.x + (pos.width ? 2 : 0),
      y: yBaseline,
      size,
      font: regularFont,
      color: rgb(0.1, 0.1, 0.1),
    });
  }

  const bytes = await pdf.save();
  return new Blob([bytes as BlobPart], { type: "application/pdf" });
}

export async function fillTemplate(
  fileType: string,
  template: ArrayBuffer,
  fields: FieldDef[],
  values: Record<string, string>,
) {
  return fileType === "pdf"
    ? fillPdf(template, fields, values)
    : fillDocx(template, fields, values);
}

export function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

export function safeFileName(s: string) {
  return s.replace(/[^\w\- ]+/g, "").trim().replace(/\s+/g, "_").slice(0, 80) || "document";
}
