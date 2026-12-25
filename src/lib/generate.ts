import { injectImagesIntoDocxZipDetailed, type DocxImageInsertion } from "./docx-image";
import { analyzeFieldSmartFit } from "./docx-layout-analysis";
import {
  applyTextFitPatchesToDocxZip,
  replaceEmbeddedDocxImagesDetailed,
  type DocxMediaReplacement,
  type DocxTextFitPatch,
} from "./docx-text-fit";
import {
  isImageDataUrl,
  prepareImageForEmbedding,
  resolveImageConfig,
} from "./image-fields";
import { defaultDimensionsForType, resolveFieldType, slugifyKey, type PdfPosition } from "./recognition";
import {
  buildDocxSafeTextSegments,
  fitTextInBox,
  formatOverflowWarning,
  resolveTextFitConfig,
  type TextFitResult,
} from "./text-fit";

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
 * Enriches fields that have no manual override (or have `smartAuto: true`) with
 * real cell widths, available space, original font sizes, and semantic profiles
 * measured directly from the DOCX template package.
 */
export async function enrichFieldsWithDocxLayout(
  template: ArrayBuffer,
  fields: FieldDef[],
): Promise<FieldDef[]> {
  const PizZip = (await import("pizzip")).default;
  const zip = new PizZip(template.slice(0));

  return fields.map((f) => {
    const type = resolveFieldType(f.field_type, f.position);
    if (type === "image" || type === "checkbox") return f;
    // Respect explicit manual Advanced Settings / legacy explicit text_fit overrides
    if (f.position?.text_fit && f.position.text_fit.smartAuto !== true) return f;

    const candidateTokens = [
      ...(f.position?.placeholder_text ? [f.position.placeholder_text] : []),
      `{{${f.key}}}`,
      `{{${f.label}}}`,
      `[${f.label}]`,
    ];
    const analysis = analyzeFieldSmartFit(zip, {
      key: f.key,
      label: f.label,
      fieldType: type,
      tokens: candidateTokens,
    });

    return {
      ...f,
      position: {
        page: f.position?.page ?? 1,
        x: f.position?.x ?? 0,
        y: f.position?.y ?? 0,
        size: analysis.layout.fontSizePt,
        width: Math.round(analysis.layout.availableWidthPt),
        height: Math.round(analysis.layout.availableHeightPt),
        ...(f.position?.source ? { source: f.position.source } : {}),
        input_kind: type,
        ...(f.position?.placeholder_text
          ? { placeholder_text: f.position.placeholder_text }
          : {}),
        text_fit: analysis.textFit,
      },
    };
  });
}

/** Evaluates text-fit status for a single field without mutating anything. */
export function evaluateFieldTextFit(field: FieldDef, rawValue: string): TextFitResult | null {
  const type = resolveFieldType(field.field_type, field.position);
  if (type === "image" || type === "checkbox") return null;
  const defaults = defaultDimensionsForType(type);
  const boxW = Math.max(16, field.position?.width ?? defaults.width);
  const boxH = Math.max(12, field.position?.height ?? defaults.height);
  const config = resolveTextFitConfig(field.position?.text_fit, type, field.position?.size);
  const formatted = formatValue(field, rawValue);
  return fitTextInBox(formatted, Math.max(8, boxW - 4), Math.max(6, boxH - 2), config);
}

/** Returns user-facing overflow warnings across all configured fields. */
export function collectTextFitWarnings(
  fields: FieldDef[],
  values: Record<string, string>,
): Array<{ key: string; label: string; message: string; strict: boolean }> {
  const warnings: Array<{ key: string; label: string; message: string; strict: boolean }> = [];
  for (const f of fields) {
    const type = resolveFieldType(f.field_type, f.position);
    if (type === "image" || type === "checkbox") continue;
    const config = resolveTextFitConfig(f.position?.text_fit, type, f.position?.size);
    const res = evaluateFieldTextFit(f, values[f.key] ?? "");
    if (!res?.overflows) continue;
    const msg = formatOverflowWarning(res, config.minFontSize, config.mode);
    if (!msg) continue;
    warnings.push({
      key: f.key,
      label: f.label || f.key,
      message: msg,
      strict: config.overflow === "strict" || (config.strictMaxChars && res.charsExceeded),
    });
  }
  return warnings;
}

/**
 * Fill {{key}} text placeholders AND designated/linked image objects in a DOCX.
 * Preserves Word logos, unrelated images, tables, borders, letterheads, headers,
 * footers, and styles. Automatically runs layout-aware smart fitting on fields
 * unless the user explicitly configured manual Advanced Settings. Never mutates
 * the caller's ArrayBuffer.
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
  const mediaReplacements: DocxMediaReplacement[] = [];
  const textFitPatches: DocxTextFitPatch[] = [];

  for (const f of fields) {
    const type = resolveFieldType(f.field_type, f.position);
    if (type === "image") {
      const rawUrl = values[f.key] ?? "";
      if (!isImageDataUrl(rawUrl)) {
        // Optional missing image: keep original embedded media intact if linked,
        // or clear placeholder cleanly if placeholder-based.
        if (!f.position?.source_object) {
          data[f.key] = "";
          data[slugifyKey(f.key)] = "";
          data[f.label.toLowerCase()] = "";
        }
        continue;
      }

      const config = resolveImageConfig(f.position?.image_config ?? {
        width: f.position?.width,
        height: f.position?.height,
      });
      const prepared = await prepareImageForEmbedding(rawUrl, config);

      const srcObj = f.position?.source_object;
      if (srcObj && (srcObj.mediaPath || (srcObj.partName && srcObj.rId))) {
        mediaReplacements.push({
          mediaPath: srcObj.mediaPath ?? "",
          bytes: prepared.bytes,
          format: prepared.format,
          placement: prepared.placement,
          partName: srcObj.partName,
          rId: srcObj.rId,
          fieldLabel: f.label || f.key,
        });
        continue;
      }

      const sentinel = `__AYLEE_IMG_${slugifyKey(f.key).toUpperCase()}_${imageInsertions.length}__`;
      imageInsertions.push({
        sentinel,
        bytes: prepared.bytes,
        format: prepared.format,
        placement: prepared.placement,
        align: config.align,
        altText: f.label || f.key,
        fieldLabel: f.label || f.key,
      });

      data[f.key] = sentinel;
      data[slugifyKey(f.key)] = sentinel;
      data[f.label.toLowerCase()] = sentinel;
      continue;
    }

    const formatted = formatValue(f, values[f.key] ?? "");
    if (!formatted) {
      data[f.key] = "";
      data[slugifyKey(f.key)] = "";
      data[f.label.toLowerCase()] = "";
      continue;
    }

    const explicitManual =
      Boolean(f.position?.text_fit) && f.position?.text_fit?.smartAuto !== true;

    if (explicitManual) {
      // Honor explicit manual Advanced Settings / legacy explicit text_fit config verbatim
      const fitConfig = resolveTextFitConfig(f.position!.text_fit, type, f.position!.size);
      const defaults = defaultDimensionsForType(type);
      const boxW = Math.max(16, f.position!.width ?? defaults.width);
      const boxH = Math.max(12, f.position!.height ?? defaults.height);
      const innerW = Math.max(8, boxW - 4);
      const innerH = Math.max(6, boxH - 2);
      const fitRes = fitTextInBox(formatted, innerW, innerH, fitConfig);
      const allowWrap =
        fitConfig.mode === "wrap" ||
        fitConfig.mode === "wrap-auto-fit" ||
        (fitConfig.mode !== "auto-fit" && fitConfig.wrap);
      const segments = buildDocxSafeTextSegments(
        formatted,
        innerW,
        fitRes.fontSize,
        allowWrap,
      );
      const sentinel = `__AYLEE_FIT_${slugifyKey(f.key).toUpperCase()}_${textFitPatches.length}__`;

      textFitPatches.push({
        sentinel,
        text: formatted,
        segments,
        fontSizePt: fitRes.fontSize,
        textAlign: fitConfig.textAlign,
        verticalAlign: fitConfig.verticalAlign,
        lineSpacing: fitConfig.lineSpacing,
        clip: fitConfig.mode === "clip" || fitConfig.overflow === "clip",
        widthPt: boxW,
        heightPt: boxH,
      });

      data[f.key] = sentinel;
      data[slugifyKey(f.key)] = sentinel;
      data[f.label.toLowerCase()] = sentinel;
    } else if (type !== "checkbox") {
      // Automatic Smart Fit (default): analyze actual DOCX layout around this placeholder
      const candidateTokens = [
        ...(f.position?.placeholder_text ? [f.position.placeholder_text] : []),
        `{{${f.key}}}`,
        `{{${f.label}}}`,
        `{{ ${f.key} }}`,
      ];
      const analysis = analyzeFieldSmartFit(zip, {
        key: f.key,
        label: f.label,
        fieldType: type,
        tokens: candidateTokens,
      });
      const boxW = Math.max(16, analysis.layout.availableWidthPt);
      const boxH = Math.max(12, analysis.layout.availableHeightPt);
      const innerW = Math.max(8, boxW - 4);
      const innerH = Math.max(6, boxH - 2);
      const fitRes = fitTextInBox(formatted, innerW, innerH, analysis.textFit);
      const allowWrap =
        analysis.textFit.mode === "wrap" ||
        analysis.textFit.mode === "wrap-auto-fit" ||
        (analysis.textFit.mode !== "auto-fit" && analysis.textFit.wrap);
      const segments = buildDocxSafeTextSegments(
        formatted,
        innerW,
        fitRes.fontSize,
        allowWrap,
      );
      const needsShrink = fitRes.fontSize < analysis.layout.fontSizePt - 0.01;
      const hasExplicitBreaks = segments.length > 1;
      const needsWordWrapLock =
        analysis.layout.inTableCell && (needsShrink || fitRes.lines.length > 1 || hasExplicitBreaks);

      if (!needsShrink && !hasExplicitBreaks && !needsWordWrapLock) {
        // Short/normal text already fits cleanly: insert directly with zero unnecessary XML mutation!
        data[f.key] = formatted;
        data[slugifyKey(f.key)] = formatted;
        data[f.label.toLowerCase()] = formatted;
      } else {
        const sentinel = `__AYLEE_FIT_${slugifyKey(f.key).toUpperCase()}_${textFitPatches.length}__`;
        textFitPatches.push({
          sentinel,
          text: formatted,
          segments,
          fontSizePt: fitRes.fontSize,
          preserveFontSize: !needsShrink,
          // Never overwrite original template alignment, spacing, or vertical align during Smart Fit
          clip: analysis.layout.rowHeightRule === "exact",
          lockTableLayout: needsWordWrapLock,
          widthPt: boxW,
          heightPt: boxH,
        });

        data[f.key] = sentinel;
        data[slugifyKey(f.key)] = sentinel;
        data[f.label.toLowerCase()] = sentinel;
      }
    } else {
      data[f.key] = formatted;
      data[slugifyKey(f.key)] = formatted;
      data[f.label.toLowerCase()] = formatted;
    }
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

  if (textFitPatches.length > 0) {
    applyTextFitPatchesToDocxZip(outZip, textFitPatches);
  }
  if (imageInsertions.length > 0) {
    const insertResult = injectImagesIntoDocxZipDetailed(outZip, imageInsertions);
    if (insertResult.missingLabels.length > 0) {
      throw new Error(
        `Could not place uploaded image(s) in this DOCX: ${insertResult.missingLabels.join(", ")}. Link the field to an embedded image in Field Studio → Objects or add its {{placeholder}} tag to the template.`,
      );
    }
  }
  if (mediaReplacements.length > 0) {
    const result = replaceEmbeddedDocxImagesDetailed(outZip, mediaReplacements);
    if (result.missingLabels.length > 0 || result.replacedCount < mediaReplacements.length) {
      const details =
        result.missingLabels.length > 0
          ? result.missingLabels.join(", ")
          : `${mediaReplacements.length - result.replacedCount} image field(s)`;
      throw new Error(
        `Could not replace embedded image(s) in this DOCX: ${details}. Open Field Studio → Objects to re-link the image.`,
      );
    }
  }

  return outZip.generate({ type: "blob", mimeType: DOCX_MIME }) as Blob;
}

/**
 * Draw values and embedded images at each field's page-relative PDF coordinates
 * (points, origin bottom-left) using real PDF font metrics for intelligent
 * wrapping, auto font-size shrinking, alignment, line spacing, and optional clipping.
 * Never mutates the caller's ArrayBuffer or content outside designated fields.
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
    const baseSize = Math.max(6, Math.min(72, pos.size || 11));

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

    const defaults = defaultDimensionsForType(type);
    const hasBox = Boolean(pos.width && pos.width > 12);
    const boxW = Math.max(16, pos.width ?? defaults.width);
    const boxH = Math.max(12, pos.height ?? defaults.height);
    const paddingX = hasBox ? 2 : 0;
    const paddingY = 1.5;

    const font = type === "signature" ? signatureFont : regularFont;
    const textColor = type === "signature" ? rgb(0.08, 0.12, 0.3) : rgb(0.1, 0.1, 0.1);
    const initialSize = type === "signature" && !pos.text_fit ? Math.max(baseSize, 14) : baseSize;

    const fitConfig = resolveTextFitConfig(pos.text_fit, type, initialSize);
    const fit = fitTextInBox(
      text,
      Math.max(8, boxW - paddingX * 2),
      Math.max(6, boxH - paddingY * 2),
      fitConfig,
      (t, sz) => font.widthOfTextAtSize(t, sz),
    );

    const shouldClip = fitConfig.mode === "clip" || fitConfig.overflow === "clip";
    if (shouldClip && hasBox) {
      page.pushOperators(
        pushGraphicsState(),
        rectangle(pos.x, pos.y, boxW, boxH),
        clip(),
        endPath(),
      );
    }

    const totalTextHeight =
      fit.lines.length === 0 ? 0 : fit.fontSize + Math.max(0, fit.lines.length - 1) * fit.lineHeight;

    let firstBaselineY: number;
    if (fitConfig.verticalAlign === "top") {
      firstBaselineY = pos.y + boxH - paddingY - fit.fontSize * 0.85;
    } else if (fitConfig.verticalAlign === "bottom") {
      firstBaselineY = pos.y + paddingY + (totalTextHeight - fit.fontSize * 0.85);
    } else {
      firstBaselineY = pos.y + (boxH + totalTextHeight) / 2 - fit.fontSize * 0.82;
    }

    fit.lines.forEach((line, idx) => {
      const y = firstBaselineY - idx * fit.lineHeight;
      // When clipping is explicitly enabled, skip lines strictly outside the bottom bound
      if (shouldClip && y < pos.y - fit.fontSize) return;
      if (fitConfig.maxLines !== null && shouldClip && idx >= fitConfig.maxLines) return;

      const lineW = font.widthOfTextAtSize(line, fit.fontSize);
      let x = pos.x + paddingX;
      if (fitConfig.textAlign === "center") {
        x = pos.x + (boxW - lineW) / 2;
      } else if (fitConfig.textAlign === "right") {
        x = pos.x + boxW - paddingX - lineW;
      }

      page.drawText(line, {
        x,
        y,
        size: fit.fontSize,
        font,
        color: textColor,
      });
    });

    if (shouldClip && hasBox) {
      page.pushOperators(popGraphicsState());
    }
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
