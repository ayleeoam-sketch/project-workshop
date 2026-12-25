// Pure PDF coordinate conversion helpers.
// PDF coordinates are stored in intrinsic PDF points with origin at bottom-left,
// making saved placements invariant to zoom level and viewport size.

import type { PdfPosition } from "./recognition";

export interface PercentRect {
  left: number;
  top: number;
  width: number;
  height: number;
}

export function clamp(value: number, min: number, max: number): number {
  if (max < min) return min;
  return Math.min(max, Math.max(min, value));
}

/** Converts intrinsic PDF-point position (bottom-left origin) into CSS percentages (top-left origin). */
export function pdfPositionToPercentRect(
  pos: PdfPosition,
  pageWidth: number,
  pageHeight: number,
): PercentRect {
  const safeW = Math.max(1, pageWidth);
  const safeH = Math.max(1, pageHeight);
  const w = Math.max(8, pos.width ?? 140);
  const h = Math.max(8, pos.height ?? Math.max(18, (pos.size || 11) * 1.7));

  const left = (pos.x / safeW) * 100;
  const top = ((safeH - pos.y - h) / safeH) * 100;
  const width = (w / safeW) * 100;
  const height = (h / safeH) * 100;

  return {
    left: clamp(left, 0, 100),
    top: clamp(top, 0, 100),
    width: clamp(width, 0.5, 100),
    height: clamp(height, 0.5, 100),
  };
}

/** Converts a screen-space click offset (inside the rendered page box) to PDF points. */
export function screenPointToPdfPosition(opts: {
  clientX: number;
  clientY: number;
  containerRect: { left: number; top: number; width: number; height: number };
  pageWidth: number;
  pageHeight: number;
  fieldWidth: number;
  fieldHeight: number;
  size: number;
  page: number;
}): PdfPosition {
  const safeCw = Math.max(1, opts.containerRect.width);
  const safeCh = Math.max(1, opts.containerRect.height);

  const relX = clamp((opts.clientX - opts.containerRect.left) / safeCw, 0, 1);
  const relY = clamp((opts.clientY - opts.containerRect.top) / safeCh, 0, 1);

  const x = clamp(relX * opts.pageWidth, 0, opts.pageWidth - opts.fieldWidth);
  const topPdf = relY * opts.pageHeight;
  const y = clamp(opts.pageHeight - topPdf - opts.fieldHeight / 2, 0, opts.pageHeight - opts.fieldHeight);

  return {
    page: opts.page,
    x: round1(x),
    y: round1(y),
    size: opts.size,
    width: round1(opts.fieldWidth),
    height: round1(opts.fieldHeight),
    pageWidth: round1(opts.pageWidth),
    pageHeight: round1(opts.pageHeight),
  };
}

/** Applies a screen pixel drag delta to an existing PDF-point position. */
export function applyScreenDragDelta(opts: {
  origin: PdfPosition;
  deltaPxX: number;
  deltaPxY: number;
  containerWidth: number;
  containerHeight: number;
  pageWidth: number;
  pageHeight: number;
}): PdfPosition {
  const safeCw = Math.max(1, opts.containerWidth);
  const safeCh = Math.max(1, opts.containerHeight);
  const w = opts.origin.width ?? 140;
  const h = opts.origin.height ?? 22;

  const dxPts = (opts.deltaPxX / safeCw) * opts.pageWidth;
  // Screen Y increases downward; PDF Y increases upward.
  const dyPts = -(opts.deltaPxY / safeCh) * opts.pageHeight;

  return {
    ...opts.origin,
    x: round1(clamp(opts.origin.x + dxPts, 0, opts.pageWidth - w)),
    y: round1(clamp(opts.origin.y + dyPts, 0, opts.pageHeight - h)),
    width: round1(w),
    height: round1(h),
    pageWidth: round1(opts.pageWidth),
    pageHeight: round1(opts.pageHeight),
  };
}

/** Applies a screen pixel resize delta (bottom-right handle) keeping top-left anchored in PDF space. */
export function applyScreenResizeDelta(opts: {
  origin: PdfPosition;
  deltaPxX: number;
  deltaPxY: number;
  containerWidth: number;
  containerHeight: number;
  pageWidth: number;
  pageHeight: number;
  minWidth?: number;
  minHeight?: number;
}): PdfPosition {
  const safeCw = Math.max(1, opts.containerWidth);
  const safeCh = Math.max(1, opts.containerHeight);
  const minW = opts.minWidth ?? 16;
  const minH = opts.minHeight ?? 14;
  const startW = opts.origin.width ?? 140;
  const startH = opts.origin.height ?? 22;
  const topY = opts.origin.y + startH;

  const dwPts = (opts.deltaPxX / safeCw) * opts.pageWidth;
  const dhPts = (opts.deltaPxY / safeCh) * opts.pageHeight;

  const nextW = round1(clamp(startW + dwPts, minW, opts.pageWidth - opts.origin.x));
  const nextH = round1(clamp(startH + dhPts, minH, topY));
  const nextY = round1(Math.max(0, topY - nextH));

  return {
    ...opts.origin,
    y: nextY,
    width: nextW,
    height: nextH,
    pageWidth: round1(opts.pageWidth),
    pageHeight: round1(opts.pageHeight),
  };
}

function round1(n: number): number {
  return Math.round(n * 10) / 10;
}
