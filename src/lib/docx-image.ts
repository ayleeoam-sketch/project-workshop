// Pure OOXML image insertion for DOCX templates.
// Inserts uploaded images into designated placeholder locations across document
// body, tables, headers, and footers without disturbing unrelated images or layout.

import type PizZip from "pizzip";
import type { ImageAlignment, ImagePlacementRect } from "./image-fields";

const EMU_PER_POINT = 12700;

const REL_IMAGE_TYPE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

export interface DocxImageInsertion {
  /** Exact placeholder sentinel string inside `<w:t>` XML nodes. */
  sentinel: string;
  /** Binary image bytes (JPEG or PNG). */
  bytes: Uint8Array;
  /** Format extension without leading dot. */
  format: "jpg" | "png";
  /** Calculated aspect-ratio-safe placement rectangle in PDF points. */
  placement: ImagePlacementRect;
  /** Paragraph alignment when placeholder is on its own line. */
  align: ImageAlignment;
  /** Accessible title/alt text for the inserted image. */
  altText: string;
  /** Optional field label used when reporting missing placeholders. */
  fieldLabel?: string | undefined;
}

export interface DocxImageInsertResult {
  insertedCount: number;
  missingLabels: string[];
}

function escapeAttr(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/"/g, "&quot;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function ensureContentTypeForExt(zip: PizZip, ext: "png" | "jpg"): void {
  const file = zip.file("[Content_Types].xml");
  if (!file) return;
  const xml = file.asText();
  const contentType = ext === "jpg" ? "image/jpeg" : "image/png";
  // Match the exact extension (e.g. "jpeg" does NOT satisfy a ".jpg" media filename).
  const hasExt = new RegExp(`\\bExtension=["']${ext}["']`, "i").test(xml);
  if (hasExt) return;
  const tag = `<Default Extension="${ext}" ContentType="${contentType}"/>`;
  zip.file("[Content_Types].xml", xml.replace(/<\/(?:\w+:)?Types\s*>/, `${tag}$&`));
}

function relsPathForPart(partName: string): string {
  const slash = partName.lastIndexOf("/");
  if (slash === -1) return `_rels/${partName}.rels`;
  const dir = partName.slice(0, slash);
  const name = partName.slice(slash + 1);
  return `${dir}/_rels/${name}.rels`;
}

function addImageRelationship(
  zip: PizZip,
  partName: string,
  mediaFileName: string,
): string {
  const relsPath = relsPathForPart(partName);
  const existing = zip.file(relsPath)?.asText();
  const target = `media/${mediaFileName}`;

  if (!existing) {
    const rId = "rIdAylee1";
    const xml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="${rId}" Type="${REL_IMAGE_TYPE}" Target="${target}"/>` +
      `</Relationships>`;
    zip.file(relsPath, xml);
    return rId;
  }

  let maxNum = 0;
  for (const m of existing.matchAll(/Id=["']rId(\d+)["']/g)) {
    const n = Number(m[1]);
    if (Number.isFinite(n) && n > maxNum) maxNum = n;
  }
  const rId = `rId${maxNum + 1}`;
  const relTag = `<Relationship Id="${rId}" Type="${REL_IMAGE_TYPE}" Target="${target}"/>`;
  zip.file(relsPath, existing.replace("</Relationships>", `${relTag}</Relationships>`));
  return rId;
}

function nextUniqueDrawingId(zip: PizZip, startRef: { value: number }): number {
  if (startRef.value === 0) {
    let maxId = 100;
    for (const name of Object.keys(zip.files)) {
      if (!/^word\/(document|header\d*|footer\d*)\.xml$/.test(name)) continue;
      const xml = zip.file(name)?.asText() ?? "";
      for (const m of xml.matchAll(/\bid="(\d+)"/g)) {
        const n = Number(m[1]);
        if (Number.isFinite(n) && n > maxId) maxId = n;
      }
    }
    startRef.value = maxId + 1;
  }
  return startRef.value++;
}

function buildInlineDrawingXml(opts: {
  rId: string;
  docPrId: number;
  mediaFileName: string;
  altText: string;
  widthEmu: number;
  heightEmu: number;
  placement: ImagePlacementRect;
}): string {
  const safeAlt = escapeAttr(opts.altText || "Inserted image");
  const safeName = escapeAttr(opts.mediaFileName);

  // OOXML srcRect crop percentages are expressed in thousandths of a percent (0..100000).
  const l = Math.round(opts.placement.cropLeft * 100000);
  const t = Math.round(opts.placement.cropTop * 100000);
  const r = Math.round(opts.placement.cropRight * 100000);
  const b = Math.round(opts.placement.cropBottom * 100000);
  const hasCrop = l > 0 || t > 0 || r > 0 || b > 0;
  const srcRectXml = hasCrop
    ? `<a:srcRect l="${l}" t="${t}" r="${r}" b="${b}"/>`
    : `<a:srcRect/>`;

  return (
    `<w:drawing>` +
    `<wp:inline distT="0" distB="0" distL="0" distR="0" ` +
    `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">` +
    `<wp:extent cx="${opts.widthEmu}" cy="${opts.heightEmu}"/>` +
    `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${opts.docPrId}" name="${safeName}" descr="${safeAlt}"/>` +
    `<wp:cNvGraphicFramePr>` +
    `<a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>` +
    `</wp:cNvGraphicFramePr>` +
    `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
    `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:nvPicPr>` +
    `<pic:cNvPr id="${opts.docPrId}" name="${safeName}" descr="${safeAlt}"/>` +
    `<pic:cNvPicPr><a:picLocks noChangeAspect="1"/></pic:cNvPicPr>` +
    `</pic:nvPicPr>` +
    `<pic:blipFill>` +
    `<a:blip r:embed="${opts.rId}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>` +
    srcRectXml +
    `<a:stretch><a:fillRect/></a:stretch>` +
    `</pic:blipFill>` +
    `<pic:spPr>` +
    `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${opts.widthEmu}" cy="${opts.heightEmu}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `</pic:spPr>` +
    `</pic:pic>` +
    `</a:graphicData>` +
    `</a:graphic>` +
    `</wp:inline>` +
    `</w:drawing>`
  );
}

/**
 * Replaces image placeholder sentinels inside `<w:t>` text runs with valid
 * inline `<w:drawing>` OOXML nodes across body, tables, headers, and footers.
 * Reports which uploaded image placeholders could not be found.
 */
export function injectImagesIntoDocxZipDetailed(
  zip: PizZip,
  insertions: DocxImageInsertion[],
): DocxImageInsertResult {
  if (insertions.length === 0) return { insertedCount: 0, missingLabels: [] };

  const partNames = Object.keys(zip.files).filter((name) =>
    /^word\/(document|header\d*|footer\d*)\.xml$/.test(name),
  );
  if (partNames.length === 0) {
    return {
      insertedCount: 0,
      missingLabels: insertions.map((ins, i) => ins.fieldLabel || ins.altText || `image_${i + 1}`),
    };
  }

  const drawingIdRef = { value: 0 };
  let totalInserted = 0;
  const missingLabels: string[] = [];

  for (let i = 0; i < insertions.length; i++) {
    const ins = insertions[i]!;
    const uniqueSuffix = `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
    const mediaFileName = `aylee_img_${uniqueSuffix}_${i + 1}.${ins.format}`;
    let mediaWritten = false;
    let insHits = 0;

    const widthEmu = Math.max(12700, Math.round(ins.placement.drawWidth * EMU_PER_POINT));
    const heightEmu = Math.max(12700, Math.round(ins.placement.drawHeight * EMU_PER_POINT));

    for (const partName of partNames) {
      const partFile = zip.file(partName);
      if (!partFile) continue;
      let xml = partFile.asText();
      if (!xml.includes(ins.sentinel)) continue;

      if (!mediaWritten) {
        zip.file(`word/media/${mediaFileName}`, new Uint8Array(ins.bytes), { binary: true });
        ensureContentTypeForExt(zip, ins.format);
        mediaWritten = true;
      }

      const rId = addImageRelationship(zip, partName, mediaFileName);

      // Replace sentinel strictly inside <w:t>...</w:t> runs by splitting the text node
      // cleanly so <w:drawing> is never nested inside <w:t>.
      const textNodeRe = /(<w:t(?:\s[^>]*)?>)([^<]*)(<\/w:t>)/g;
      let partHits = 0;
      xml = xml.replace(textNodeRe, (full, openTag: string, inner: string, closeTag: string) => {
        if (!inner.includes(ins.sentinel)) return full;
        const segments = inner.split(ins.sentinel);
        const rebuilt: string[] = [];
        for (let sIdx = 0; sIdx < segments.length; sIdx++) {
          const seg = segments[sIdx]!;
          if (seg.length > 0) {
            const safeOpen =
              /^\s|\s$|\s{2,}/.test(seg) && !/xml:space=/.test(openTag)
                ? openTag.replace(/>$/, ' xml:space="preserve">')
                : openTag;
            rebuilt.push(`${safeOpen}${seg}${closeTag}`);
          }
          if (sIdx < segments.length - 1) {
            const docPrId = nextUniqueDrawingId(zip, drawingIdRef);
            const drawing = buildInlineDrawingXml({
              rId,
              docPrId,
              mediaFileName,
              altText: ins.altText,
              widthEmu,
              heightEmu,
              placement: ins.placement,
            });
            rebuilt.push(`</w:r><w:r>${drawing}</w:r><w:r>`);
            partHits++;
          }
        }
        return rebuilt.join("");
      });

      if (partHits > 0) {
        // Strip empty adjacent <w:r></w:r> wrappers created by run splitting.
        xml = xml.replace(/<w:r><\/w:r>/g, "");
        // Apply alignment when a paragraph contains our inserted drawing directly.
        if (ins.align !== "left") {
          const alignVal = ins.align === "right" ? "right" : "center";
          xml = xml.replace(
            /(<w:p\b[^>]*>)([\s\S]*?<\/w:p>)/g,
            (pFull, pOpen: string, pInner: string) => {
              if (!pInner.includes(`r:embed="${rId}"`)) return pFull;
              if (/<w:jc\b/.test(pInner)) return pFull;
              if (/<w:pPr\b/.test(pInner)) {
                return `${pOpen}${pInner.replace("<w:pPr>", `<w:pPr><w:jc w:val="${alignVal}"/>`)}`;
              }
              return `${pOpen}<w:pPr><w:jc w:val="${alignVal}"/></w:pPr>${pInner}`;
            },
          );
        }
        zip.file(partName, xml);
        totalInserted += partHits;
        insHits += partHits;
      }
    }

    if (insHits === 0) {
      missingLabels.push(ins.fieldLabel || ins.altText || `image_${i + 1}`);
    }
  }

  return { insertedCount: totalInserted, missingLabels };
}

/**
 * Replaces image placeholder sentinels inside `<w:t>` text runs with valid
 * inline `<w:drawing>` OOXML nodes across body, tables, headers, and footers.
 */
export function injectImagesIntoDocxZip(
  zip: PizZip,
  insertions: DocxImageInsertion[],
): number {
  return injectImagesIntoDocxZipDetailed(zip, insertions).insertedCount;
}
