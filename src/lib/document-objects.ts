// Embedded object & image detection for uploaded DOCX and PDF templates.
// Uses the original DOCX ZIP/OOXML relationships as the source of truth for Word
// templates, and PDF.js graphics operator matrices for PDF image regions.
// Nothing here mutates the original uploaded document.

import type { PdfPosition } from "./recognition";

export type EmbeddedObjectCategory =
  | "passport_photo"
  | "logo"
  | "signature"
  | "stamp"
  | "image";

export interface DetectedDocxObject {
  id: string;
  kind: "docx-image";
  partName: string; // e.g. word/document.xml, word/header1.xml
  area: "body" | "header" | "footer";
  rId: string;
  mediaPath: string; // e.g. word/media/image1.png
  fileName: string;
  name: string;
  altText: string;
  placement: "inline" | "floating";
  widthPt: number;
  heightPt: number;
  mimeType: string;
  previewDataUrl: string | null;
  category: EmbeddedObjectCategory;
  /** Optional OOXML position offset hints for floating images (points). */
  offsetXPt?: number | undefined;
  offsetYPt?: number | undefined;
}

export interface DetectedPdfImageRegion {
  id: string;
  kind: "pdf-image";
  page: number;
  index: number;
  label: string;
  position: PdfPosition;
  category: EmbeddedObjectCategory;
}

export type DetectedDocumentObject = DetectedDocxObject | DetectedPdfImageRegion;

const EMU_PER_POINT = 12700;
const MAX_PREVIEW_BYTES = 3 * 1024 * 1024; // 3 MB cap for sidebar thumbnail previews

const MIME_BY_EXT: Record<string, string> = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  webp: "image/webp",
  gif: "image/gif",
  svg: "image/svg+xml",
  bmp: "image/bmp",
};

function guessCategory(hint: string, widthPt: number, heightPt: number): EmbeddedObjectCategory {
  const lower = hint.toLowerCase();
  if (/passport|portrait|headshot|photo|applicant|avatar|face/.test(lower)) return "passport_photo";
  if (/sign|autograph/.test(lower)) return "signature";
  if (/stamp|seal|badge|watermark|crest/.test(lower)) return "stamp";
  if (/logo|brand|letterhead|emblem/.test(lower)) return "logo";

  const ratio = widthPt / Math.max(1, heightPt);
  if (ratio >= 0.65 && ratio <= 0.92 && widthPt >= 60 && widthPt <= 180) return "passport_photo";
  if (ratio >= 2.2 && heightPt <= 65) return "signature";
  if (ratio >= 0.88 && ratio <= 1.12 && widthPt >= 40 && widthPt <= 130) return "stamp";
  return "image";
}

function relsPathForPart(partName: string): string {
  const slash = partName.lastIndexOf("/");
  if (slash === -1) return `_rels/${partName}.rels`;
  const dir = partName.slice(0, slash);
  const name = partName.slice(slash + 1);
  return `${dir}/_rels/${name}.rels`;
}

function resolveMediaPath(partName: string, target: string): string {
  const normalizedTarget = target.replace(/^\/+/, "");
  if (normalizedTarget.startsWith("word/")) return normalizedTarget;
  const dir = partName.includes("/") ? partName.slice(0, partName.lastIndexOf("/")) : "";
  const joined = dir ? `${dir}/${normalizedTarget}` : normalizedTarget;
  const segments: string[] = [];
  for (const seg of joined.split("/")) {
    if (!seg || seg === ".") continue;
    if (seg === "..") segments.pop();
    else segments.push(seg);
  }
  return segments.join("/");
}

function parseRelationships(xml: string): Map<string, string> {
  const map = new Map<string, string>();
  for (const match of xml.matchAll(/<Relationship\b[^>]*>/g)) {
    const tag = match[0];
    const id = /\bId=["']([^"']+)["']/.exec(tag)?.[1];
    const target = /\bTarget=["']([^"']+)["']/.exec(tag)?.[1];
    const type = /\bType=["']([^"']+)["']/.exec(tag)?.[1] ?? "";
    if (!id || !target) continue;
    if (/\/image$/i.test(type) || /\.(png|jpe?g|webp|gif|bmp|svg)$/i.test(target)) {
      map.set(id, target);
    }
  }
  return map;
}

function bytesToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== "undefined") {
    return Buffer.from(bytes).toString("base64");
  }
  let binary = "";
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function extractAttr(fragment: string, attr: string): string {
  const re = new RegExp(`\\b${attr}=["']([^"']*)["']`);
  return re.exec(fragment)?.[1] ?? "";
}

/**
 * Inspects the original DOCX ZIP package and extracts all embedded drawing
 * objects (inline & floating) and VML images with their OOXML relationship IDs,
 * media paths, dimensions, and preview thumbnails.
 */
export async function detectDocxEmbeddedObjects(
  buffer: ArrayBuffer,
): Promise<DetectedDocxObject[]> {
  const PizZip = (await import("pizzip")).default;
  const zip = new PizZip(buffer.slice(0));
  const partNames = Object.keys(zip.files).filter((n) =>
    /^word\/(document|header\d*|footer\d*)\.xml$/.test(n),
  );

  const objects: DetectedDocxObject[] = [];
  const seenKey = new Set<string>();

  for (const partName of partNames) {
    const partXml = zip.file(partName)?.asText();
    if (!partXml) continue;

    const relsXml = zip.file(relsPathForPart(partName))?.asText() ?? "";
    const rels = parseRelationships(relsXml);
    const area: DetectedDocxObject["area"] = partName.startsWith("word/header")
      ? "header"
      : partName.startsWith("word/footer")
        ? "footer"
        : "body";

    const pushObj = (params: {
      rId: string;
      placement: "inline" | "floating";
      widthEmu: number;
      heightEmu: number;
      name: string;
      altText: string;
      offsetXPt?: number | undefined;
      offsetYPt?: number | undefined;
    }) => {
      const target = rels.get(params.rId);
      if (!target) return;
      const mediaPath = resolveMediaPath(partName, target);
      const uniqueKey = `${partName}:${params.rId}:${objects.length}`;
      if (seenKey.has(uniqueKey)) return;
      seenKey.add(uniqueKey);

      const mediaFile = zip.file(mediaPath);
      const fileName = mediaPath.split("/").pop() ?? mediaPath;
      const ext = (fileName.split(".").pop() ?? "").toLowerCase();
      const mimeType = MIME_BY_EXT[ext] ?? "application/octet-stream";

      let previewDataUrl: string | null = null;
      if (mediaFile && mimeType.startsWith("image/") && mimeType !== "image/svg+xml") {
        try {
          const bytes = mediaFile.asUint8Array();
          if (bytes.byteLength > 0 && bytes.byteLength <= MAX_PREVIEW_BYTES) {
            previewDataUrl = `data:${mimeType};base64,${bytesToBase64(bytes)}`;
          }
        } catch {
          previewDataUrl = null;
        }
      }

      const widthPt = Math.max(16, Math.round((params.widthEmu / EMU_PER_POINT) * 10) / 10);
      const heightPt = Math.max(16, Math.round((params.heightEmu / EMU_PER_POINT) * 10) / 10);
      const labelSource = `${params.altText} ${params.name} ${fileName}`;
      const category = guessCategory(labelSource, widthPt, heightPt);

      objects.push({
        id: `docx-obj-${objects.length + 1}-${params.rId}`,
        kind: "docx-image",
        partName,
        area,
        rId: params.rId,
        mediaPath,
        fileName,
        name: params.name || params.altText || fileName,
        altText: params.altText,
        placement: params.placement,
        widthPt: Number.isFinite(widthPt) && widthPt > 0 ? widthPt : 110,
        heightPt: Number.isFinite(heightPt) && heightPt > 0 ? heightPt : 135,
        mimeType,
        previewDataUrl,
        category,
        ...(params.offsetXPt !== undefined ? { offsetXPt: params.offsetXPt } : {}),
        ...(params.offsetYPt !== undefined ? { offsetYPt: params.offsetYPt } : {}),
      });
    };

    // 1. Modern DrawingML <w:drawing> (inline & floating anchor)
    for (const drawingMatch of partXml.matchAll(/<w:drawing\b[^>]*>([\s\S]*?)<\/w:drawing>/g)) {
      const inner = drawingMatch[1] ?? "";
      const isFloating = /<wp:anchor\b/.test(inner);
      const extMatch = /<wp:extent\b[^>]*\bcx=["'](\d+)["'][^>]*\bcy=["'](\d+)["']/.exec(inner);
      const altExtMatch = /<a:ext\b[^>]*\bcx=["'](\d+)["'][^>]*\bcy=["'](\d+)["']/.exec(inner);
      const widthEmu = Number(extMatch?.[1] ?? altExtMatch?.[1] ?? 110 * EMU_PER_POINT);
      const heightEmu = Number(extMatch?.[2] ?? altExtMatch?.[2] ?? 135 * EMU_PER_POINT);

      const docPrTag = /<wp:docPr\b[^>]*>/.exec(inner)?.[0] ?? "";
      const name = extractAttr(docPrTag, "name");
      const altText = extractAttr(docPrTag, "descr") || extractAttr(docPrTag, "title");

      let offsetXPt: number | undefined;
      let offsetYPt: number | undefined;
      if (isFloating) {
        const posH = /<wp:positionH\b[^>]*>[\s\S]*?<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(inner)?.[1];
        const posV = /<wp:positionV\b[^>]*>[\s\S]*?<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(inner)?.[1];
        if (posH !== undefined) offsetXPt = Math.round((Number(posH) / EMU_PER_POINT) * 10) / 10;
        if (posV !== undefined) offsetYPt = Math.round((Number(posV) / EMU_PER_POINT) * 10) / 10;
      }

      const rId =
        /<a:blip\b[^>]*\br:embed=["']([^"']+)["']/.exec(inner)?.[1] ??
        /<a:blip\b[^>]*\br:link=["']([^"']+)["']/.exec(inner)?.[1];
      if (!rId) continue;

      pushObj({
        rId,
        placement: isFloating ? "floating" : "inline",
        widthEmu,
        heightEmu,
        name,
        altText,
        offsetXPt,
        offsetYPt,
      });
    }

    // 2. Legacy VML <v:imagedata r:id="..."/> inside <w:pict>
    for (const pictMatch of partXml.matchAll(/<w:pict\b[^>]*>([\s\S]*?)<\/w:pict>/g)) {
      const inner = pictMatch[1] ?? "";
      const rId = /<v:imagedata\b[^>]*\br:id=["']([^"']+)["']/.exec(inner)?.[1];
      if (!rId) continue;
      const wPt = Number(/width:\s*([\d.]+)pt/i.exec(inner)?.[1] ?? 110);
      const hPt = Number(/height:\s*([\d.]+)pt/i.exec(inner)?.[1] ?? 135);
      const title = extractAttr(/<v:imagedata\b[^>]*>/.exec(inner)?.[0] ?? "", "o:title");
      pushObj({
        rId,
        placement: "inline",
        widthEmu: wPt * EMU_PER_POINT,
        heightEmu: hPt * EMU_PER_POINT,
        name: title,
        altText: title,
      });
    }
  }

  return objects;
}

// ---------- PDF.js operator-list image region detection ----------

type Matrix = [number, number, number, number, number, number];

function multiplyMatrix(m1: Matrix, m2: Matrix): Matrix {
  return [
    m1[0] * m2[0] + m1[2] * m2[1],
    m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3],
    m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
    m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ];
}

function applyMatrix(m: Matrix, x: number, y: number): [number, number] {
  return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
}

/**
 * Computes the axis-aligned PDF bounding box (in points, bottom-left origin)
 * for an image painted onto the unit square [0,0]..[1,1] under transform `ctm`.
 */
export function imageUnitBoxFromCtm(
  ctm: Matrix,
  pageWidth: number,
  pageHeight: number,
): { x: number; y: number; width: number; height: number } | null {
  const corners = [
    applyMatrix(ctm, 0, 0),
    applyMatrix(ctm, 1, 0),
    applyMatrix(ctm, 0, 1),
    applyMatrix(ctm, 1, 1),
  ];
  const xs = corners.map((c) => c[0]);
  const ys = corners.map((c) => c[1]);
  const rawMinX = Math.min(...xs);
  const rawMaxX = Math.max(...xs);
  const rawMinY = Math.min(...ys);
  const rawMaxY = Math.max(...ys);

  const minX = Math.max(0, Math.min(pageWidth, rawMinX));
  const maxX = Math.max(0, Math.min(pageWidth, rawMaxX));
  const minY = Math.max(0, Math.min(pageHeight, rawMinY));
  const maxY = Math.max(0, Math.min(pageHeight, rawMaxY));

  const width = Math.round((maxX - minX) * 10) / 10;
  const height = Math.round((maxY - minY) * 10) / 10;

  // Ignore tiny hairline rules / bullet specks and full-page background scans
  if (width < 16 || height < 16) return null;
  if (width >= pageWidth * 0.97 && height >= pageHeight * 0.97) return null;

  return {
    x: Math.round(minX * 10) / 10,
    y: Math.round(minY * 10) / 10,
    width,
    height,
  };
}

/**
 * Pure helper extracting image regions from a PDF.js operator list + OPS map.
 * Testable without a browser canvas.
 */
export function extractImageRegionsFromOperatorList(opts: {
  pageNumber: number;
  pageWidth: number;
  pageHeight: number;
  fnArray: number[];
  argsArray: unknown[];
  ops: Record<string, number>;
}): DetectedPdfImageRegion[] {
  const { pageNumber, pageWidth, pageHeight, fnArray, argsArray, ops } = opts;
  const saveOp = ops["save"];
  const restoreOp = ops["restore"];
  const transformOp = ops["transform"];
  const paintOps = new Set(
    [
      ops["paintImageXObject"],
      ops["paintImageXObjectRepeat"],
      ops["paintInlineImageXObject"],
      ops["paintJpegXObject"],
    ].filter((v): v is number => typeof v === "number"),
  );

  let ctm: Matrix = [1, 0, 0, 1, 0, 0];
  const stack: Matrix[] = [];
  const regions: DetectedPdfImageRegion[] = [];
  const seenRects = new Set<string>();

  for (let i = 0; i < fnArray.length; i++) {
    const fn = fnArray[i];
    if (fn === saveOp) {
      stack.push([...ctm]);
      continue;
    }
    if (fn === restoreOp) {
      ctm = stack.pop() ?? [1, 0, 0, 1, 0, 0];
      continue;
    }
    if (fn === transformOp) {
      const a = argsArray[i];
      if (Array.isArray(a) && a.length >= 6) {
        const next: Matrix = [
          Number(a[0]) || 0,
          Number(a[1]) || 0,
          Number(a[2]) || 0,
          Number(a[3]) || 0,
          Number(a[4]) || 0,
          Number(a[5]) || 0,
        ];
        ctm = multiplyMatrix(ctm, next);
      }
      continue;
    }
    if (fn !== undefined && paintOps.has(fn)) {
      const box = imageUnitBoxFromCtm(ctm, pageWidth, pageHeight);
      if (!box) continue;
      const dedupeKey = `${Math.round(box.x)}:${Math.round(box.y)}:${Math.round(box.width)}:${Math.round(box.height)}`;
      if (seenRects.has(dedupeKey)) continue;
      seenRects.add(dedupeKey);

      const category = guessCategory("", box.width, box.height);
      const index = regions.length + 1;
      regions.push({
        id: `pdf-img-p${pageNumber}-${index}`,
        kind: "pdf-image",
        page: pageNumber,
        index,
        label:
          category === "passport_photo"
            ? `Photo region ${index} (P${pageNumber})`
            : category === "signature"
              ? `Signature region ${index} (P${pageNumber})`
              : category === "stamp"
                ? `Stamp/seal ${index} (P${pageNumber})`
                : `Image ${index} (P${pageNumber})`,
        category,
        position: {
          page: pageNumber,
          x: box.x,
          y: box.y,
          size: 11,
          width: box.width,
          height: box.height,
          pageWidth: Math.round(pageWidth * 10) / 10,
          pageHeight: Math.round(pageHeight * 10) / 10,
          source: "auto",
          input_kind: "image",
        },
      });
    }
  }

  return regions;
}

/** Scans a PDF document via PDF.js and returns clickable embedded image regions per page. */
export async function detectPdfImageRegions(
  buffer: ArrayBuffer,
): Promise<DetectedPdfImageRegion[]> {
  const { loadPdfjs } = await import("./recognition");
  const pdfjs = await loadPdfjs();
  const doc = await pdfjs.getDocument({ data: new Uint8Array(buffer.slice(0)) }).promise;
  const ops = pdfjs.OPS as unknown as Record<string, number>;
  const results: DetectedPdfImageRegion[] = [];

  try {
    for (let p = 1; p <= doc.numPages; p++) {
      const page = await doc.getPage(p);
      const vp = page.getViewport({ scale: 1 });
      const opList = await page.getOperatorList();
      const pageRegions = extractImageRegionsFromOperatorList({
        pageNumber: p,
        pageWidth: vp.width,
        pageHeight: vp.height,
        fnArray: opList.fnArray,
        argsArray: opList.argsArray,
        ops,
      });
      results.push(...pageRegions);
    }
  } finally {
    const destroyable = doc as { destroy?: () => Promise<void> };
    await destroyable.destroy?.();
  }

  return results;
}
