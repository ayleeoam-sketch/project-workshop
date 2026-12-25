import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import {
  ChevronLeft,
  ChevronRight,
  Loader2,
  Maximize2,
  Minimize2,
  ZoomIn,
  ZoomOut,
} from "lucide-react";
import { Button } from "@/components/ui/button";
import { loadPdfjs } from "@/lib/recognition";
import { cn } from "@/lib/utils";

export interface PdfPageDimensions {
  width: number;
  height: number;
}

export type PdfZoomMode = "fit-width" | "fit-page" | "manual";

interface PdfMultiPageViewerProps {
  /** PDF binary buffer or Blob. Rendered read-only without mutating the source. */
  data: ArrayBuffer | Blob | null;
  /** Optional controls inserted at the start of the toolbar (e.g., mode tabs). */
  toolbarExtra?: ReactNode;
  /** Optional trailing toolbar controls (e.g., Retry / Fallback toggle). */
  toolbarRight?: ReactNode;
  /** Optional status text shown in the bottom bar. */
  badgeLabel?: string;
  /** Optional controlled current page number (1-indexed). */
  activePage?: number;
  onActivePageChange?: (page: number) => void;
  /** Empty state message when `data` is null. */
  emptyMessage?: string;
  /** Enable text selection overlays (for Field Studio placeholder conversion). */
  selectable?: boolean;
  onTextSelect?: (text: string) => void;
  /** Optional overlay renderer positioned strictly within each PDF page's exact bounds. */
  renderPageOverlay?: (
    pageNumber: number,
    pageDims: PdfPageDimensions,
    renderedWidthPx: number,
  ) => ReactNode;
  /** Optional className override for the outer container. */
  className?: string;
}

type PdfJsPageHandle = {
  getViewport: (opts: { scale: number }) => { width: number; height: number };
  render: (opts: {
    canvasContext: CanvasRenderingContext2D;
    viewport: { width: number; height: number };
  }) => { promise: Promise<void>; cancel: () => void };
  getTextContent: () => Promise<{ items: unknown[] }>;
};

type PdfJsDocHandle = {
  numPages: number;
  destroy?: () => Promise<void>;
  getPage: (n: number) => Promise<PdfJsPageHandle>;
};

interface TextSpanItem {
  str: string;
  leftPct: number;
  topPct: number;
  widthPct: number;
  heightPct: number;
}

const ZOOM_STEPS = [0.5, 0.65, 0.75, 0.9, 1, 1.25, 1.5, 1.75, 2];
const MAX_CANVAS_SIDE_PX = 4096;
const DEFAULT_PAGE_DIMS: PdfPageDimensions = { width: 595, height: 842 };

interface PdfPageSheetProps {
  pdfDoc: PdfJsDocHandle;
  pageNumber: number;
  dims: PdfPageDimensions;
  displayWidthPx: number;
  displayHeightPx: number;
  zoom: number;
  scrollRoot: HTMLDivElement | null;
  selectable: boolean;
  onTextSelect?: (text: string) => void;
  renderPageOverlay?: PdfMultiPageViewerProps["renderPageOverlay"];
  registerRef: (pageNumber: number, el: HTMLDivElement | null) => void;
}

function PdfPageSheet({
  pdfDoc,
  pageNumber,
  dims,
  displayWidthPx,
  displayHeightPx,
  zoom,
  scrollRoot,
  selectable,
  onTextSelect,
  renderPageOverlay,
  registerRef,
}: PdfPageSheetProps) {
  const hostRef = useRef<HTMLDivElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const [inView, setInView] = useState(pageNumber <= 2);
  const [rendered, setRendered] = useState(false);
  const [textSpans, setTextSpans] = useState<TextSpanItem[]>([]);

  const setRefs = useCallback(
    (el: HTMLDivElement | null) => {
      hostRef.current = el;
      registerRef(pageNumber, el);
    },
    [pageNumber, registerRef],
  );

  // Lazy-render pages as they approach the scroll viewport.
  useEffect(() => {
    const el = hostRef.current;
    if (!el || typeof IntersectionObserver === "undefined") {
      setInView(true);
      return;
    }
    const observer = new IntersectionObserver(
      (entries) => {
        if (entries.some((entry) => entry.isIntersecting)) {
          setInView(true);
        }
      },
      {
        root: scrollRoot,
        rootMargin: "480px 0px",
      },
    );
    observer.observe(el);
    return () => observer.disconnect();
  }, [scrollRoot]);

  // Render PDF page canvas on demand when visible or zoom changes.
  useEffect(() => {
    if (!inView || !canvasRef.current) return;
    let cancelled = false;
    let renderTask: { promise: Promise<void>; cancel: () => void } | null = null;

    (async () => {
      try {
        const page = await pdfDoc.getPage(pageNumber);
        if (cancelled) return;
        const canvas = canvasRef.current;
        if (!canvas) return;

        const baseVp = page.getViewport({ scale: 1 });
        const dpr = Math.min(window.devicePixelRatio || 1, 2);
        const desiredScale = Math.max(1.0, zoom * dpr);
        const maxScale = Math.min(
          MAX_CANVAS_SIDE_PX / Math.max(1, baseVp.width),
          MAX_CANVAS_SIDE_PX / Math.max(1, baseVp.height),
        );
        const renderScale = Math.max(0.5, Math.min(desiredScale, maxScale));
        const renderVp = page.getViewport({ scale: renderScale });

        canvas.width = Math.ceil(renderVp.width);
        canvas.height = Math.ceil(renderVp.height);
        const ctx = canvas.getContext("2d");
        if (!ctx) return;

        // Crisp white paper backdrop isolated from app CSS/dark mode.
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, canvas.width, canvas.height);

        renderTask = page.render({ canvasContext: ctx, viewport: renderVp });
        await renderTask.promise;
        if (cancelled) return;
        setRendered(true);

        if (selectable) {
          const content = await page.getTextContent();
          if (cancelled) return;
          const items: TextSpanItem[] = [];
          for (const raw of content.items) {
            const it = raw as {
              str?: string;
              transform?: number[];
              width?: number;
              height?: number;
            };
            if (!it.str || !it.str.trim() || !it.transform) continue;
            const x = it.transform[4] ?? 0;
            const y = it.transform[5] ?? 0;
            const h = it.height || Math.abs(it.transform[3] ?? 0) || 11;
            const w = Math.max(6, it.width ?? 0);
            const leftPct = Math.max(0, Math.min(100, (x / Math.max(1, baseVp.width)) * 100));
            const topPct = Math.max(
              0,
              Math.min(100, ((baseVp.height - y - h) / Math.max(1, baseVp.height)) * 100),
            );
            const widthPct = Math.max(0.5, Math.min(100 - leftPct, (w / Math.max(1, baseVp.width)) * 100));
            const heightPct = Math.max(
              0.8,
              Math.min(100 - topPct, ((h * 1.15) / Math.max(1, baseVp.height)) * 100),
            );
            items.push({ str: it.str, leftPct, topPct, widthPct, heightPct });
          }
          setTextSpans(items);
        } else {
          setTextSpans([]);
        }
      } catch (e) {
        if (!cancelled && (e as { name?: string })?.name !== "RenderingCancelledException") {
          setRendered(true);
        }
      }
    })();

    return () => {
      cancelled = true;
      renderTask?.cancel();
    };
  }, [inView, pdfDoc, pageNumber, zoom, selectable]);

  const handleTextMouseUp = () => {
    if (!selectable || !onTextSelect) return;
    const sel = window.getSelection()?.toString().trim() ?? "";
    if (sel.length >= 2 && sel.length <= 120) {
      onTextSelect(sel);
    }
  };

  return (
    <div
      ref={setRefs}
      data-page-number={pageNumber}
      className="relative mx-auto shrink-0 overflow-hidden bg-white shadow-[0_2px_14px_rgba(15,23,42,0.14),0_0_0_1px_rgba(15,23,42,0.08)]"
      style={{
        width: `${displayWidthPx}px`,
        height: `${displayHeightPx}px`,
        colorScheme: "light",
      }}
      onMouseUp={selectable ? handleTextMouseUp : undefined}
    >
      <canvas
        ref={canvasRef}
        className="block h-full w-full pointer-events-none"
        aria-label={`Page ${pageNumber}`}
      />

      {!rendered && (
        <div className="pointer-events-none absolute inset-0 grid place-items-center bg-white text-xs text-slate-400">
          Page {pageNumber}
        </div>
      )}

      {selectable && textSpans.length > 0 && (
        <div className="absolute inset-0">
          {textSpans.map((span, idx) => (
            <span
              key={idx}
              title={`Click or select "${span.str}" to create a field`}
              onClick={() => onTextSelect?.(span.str.trim())}
              style={{
                left: `${span.leftPct}%`,
                top: `${span.topPct}%`,
                width: `${span.widthPct}%`,
                height: `${span.heightPct}%`,
              }}
              className="absolute cursor-text rounded-[2px] text-transparent transition-colors hover:bg-primary/10 select-text"
            >
              {span.str}
            </span>
          ))}
        </div>
      )}

      {renderPageOverlay && (
        <div className="pointer-events-none absolute inset-0">
          {renderPageOverlay(pageNumber, dims, displayWidthPx)}
        </div>
      )}
    </div>
  );
}

/**
 * Multi-page Print-Layout PDF viewer backed by PDF.js.
 * Preserves exact per-page dimensions and mixed portrait/landscape orientations,
 * isolates document sheets from app CSS/dark mode, supports 50%–200% zoom,
 * Fit to Width / Fit to Page, lazy page rendering, and scroll-synced navigation.
 */
export function PdfMultiPageViewer({
  data,
  toolbarExtra,
  toolbarRight,
  badgeLabel,
  activePage: controlledPage,
  onActivePageChange,
  emptyMessage = "No document preview available.",
  selectable = false,
  onTextSelect,
  renderPageOverlay,
  className,
}: PdfMultiPageViewerProps) {
  const scrollRef = useRef<HTMLDivElement>(null);
  const pageRefs = useRef<Map<number, HTMLDivElement>>(new Map());

  const [pdfDoc, setPdfDoc] = useState<PdfJsDocHandle | null>(null);
  const [pageDims, setPageDims] = useState<PdfPageDimensions[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const [internalPage, setInternalPage] = useState(1);
  const [pageInput, setPageInput] = useState("1");
  const [zoomMode, setZoomMode] = useState<PdfZoomMode>("fit-width");
  const [manualZoom, setManualZoom] = useState(1);
  const [viewportSize, setViewportSize] = useState({ width: 0, height: 0 });

  const numPages = pageDims.length || pdfDoc?.numPages || 1;
  const activePage = Math.min(numPages, Math.max(1, controlledPage ?? internalPage));

  useEffect(() => {
    setPageInput(String(activePage));
  }, [activePage]);

  const setActivePage = useCallback(
    (next: number) => {
      const clamped = Math.min(numPages, Math.max(1, next));
      setInternalPage(clamped);
      onActivePageChange?.(clamped);
    },
    [numPages, onActivePageChange],
  );

  const registerPageRef = useCallback((pageNum: number, el: HTMLDivElement | null) => {
    if (el) {
      pageRefs.current.set(pageNum, el);
    } else {
      pageRefs.current.delete(pageNum);
    }
  }, []);

  // Track viewport size for Fit Width / Fit Page calculations.
  useEffect(() => {
    const el = scrollRef.current;
    if (!el || typeof ResizeObserver === "undefined") return;
    const ro = new ResizeObserver((entries) => {
      const rect = entries[0]?.contentRect;
      if (!rect) return;
      setViewportSize({ width: rect.width, height: rect.height });
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  // Load PDF document & inspect every page's exact dimensions (supports mixed orientations).
  useEffect(() => {
    if (!data) {
      setPdfDoc(null);
      setPageDims([]);
      setError(null);
      setLoading(false);
      return;
    }

    let cancelled = false;
    let loadedDoc: PdfJsDocHandle | null = null;
    setLoading(true);
    setError(null);

    (async () => {
      try {
        const buffer = data instanceof ArrayBuffer ? data.slice(0) : await data.arrayBuffer();
        if (cancelled) return;

        const pdfjs = await loadPdfjs();
        const doc = (await pdfjs.getDocument({
          data: new Uint8Array(buffer),
        }).promise) as unknown as PdfJsDocHandle;
        if (cancelled) {
          void doc.destroy?.();
          return;
        }
        loadedDoc = doc;

        const dimsList: PdfPageDimensions[] = [];
        for (let i = 1; i <= doc.numPages; i++) {
          const page = await doc.getPage(i);
          if (cancelled) {
            void doc.destroy?.();
            return;
          }
          const vp = page.getViewport({ scale: 1 });
          dimsList.push({ width: vp.width, height: vp.height });
        }

        setPdfDoc(doc);
        setPageDims(dimsList);
        setInternalPage((prev) => Math.min(doc.numPages, Math.max(1, prev)));
      } catch (e) {
        if (!cancelled) {
          setPdfDoc(null);
          setPageDims([]);
          setError(e instanceof Error ? e.message : "Could not render PDF document.");
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    })();

    return () => {
      cancelled = true;
      if (loadedDoc) void loadedDoc.destroy?.();
    };
  }, [data]);

  // Compute active zoom (50%–200% clamped).
  const currentDims = useMemo(
    () => pageDims[activePage - 1] ?? pageDims[0] ?? DEFAULT_PAGE_DIMS,
    [pageDims, activePage],
  );
  const widestPage = useMemo(
    () => pageDims.reduce((max, d) => Math.max(max, d.width), currentDims.width),
    [pageDims, currentDims.width],
  );

  const zoom = useMemo(() => {
    const availW = Math.max(220, viewportSize.width - 48);
    const availH = Math.max(220, viewportSize.height - 48);

    if (zoomMode === "fit-width") {
      if (viewportSize.width <= 0) return 1;
      return Math.max(0.5, Math.min(2, availW / Math.max(1, widestPage)));
    }
    if (zoomMode === "fit-page") {
      if (viewportSize.width <= 0 || viewportSize.height <= 0) return 1;
      const byW = availW / Math.max(1, currentDims.width);
      const byH = availH / Math.max(1, currentDims.height);
      return Math.max(0.5, Math.min(2, Math.min(byW, byH)));
    }
    return Math.max(0.5, Math.min(2, manualZoom));
  }, [zoomMode, manualZoom, viewportSize, widestPage, currentDims]);

  const jumpToPage = useCallback(
    (target: number) => {
      const clamped = Math.min(numPages, Math.max(1, target));
      setActivePage(clamped);
      const el = pageRefs.current.get(clamped);
      if (el) {
        el.scrollIntoView({ behavior: "smooth", block: "start" });
      }
    },
    [numPages, setActivePage],
  );

  // Track which page is closest to the viewport center as the user scrolls.
  useEffect(() => {
    const root = scrollRef.current;
    if (!root || numPages <= 1) return;

    let rafId = 0;
    const handleScroll = () => {
      if (rafId) return;
      rafId = window.requestAnimationFrame(() => {
        rafId = 0;
        const rootRect = root.getBoundingClientRect();
        const midY = rootRect.top + rootRect.height * 0.4;
        let bestPage = activePage;
        let bestDist = Infinity;

        pageRefs.current.forEach((el, pNum) => {
          const r = el.getBoundingClientRect();
          const dist =
            midY >= r.top && midY <= r.bottom
              ? 0
              : Math.min(Math.abs(midY - r.top), Math.abs(midY - r.bottom));
          if (dist < bestDist) {
            bestDist = dist;
            bestPage = pNum;
          }
        });
        if (bestPage !== activePage) {
          setInternalPage(bestPage);
          onActivePageChange?.(bestPage);
        }
      });
    };

    root.addEventListener("scroll", handleScroll, { passive: true });
    return () => {
      root.removeEventListener("scroll", handleScroll);
      if (rafId) window.cancelAnimationFrame(rafId);
    };
  }, [numPages, activePage, onActivePageChange]);

  function stepZoom(direction: -1 | 1) {
    const idx = ZOOM_STEPS.findIndex((z) => z >= zoom - 0.01);
    const baseIdx = idx === -1 ? ZOOM_STEPS.indexOf(1) : idx;
    const nextIdx = Math.min(ZOOM_STEPS.length - 1, Math.max(0, baseIdx + direction));
    setZoomMode("manual");
    setManualZoom(ZOOM_STEPS[nextIdx]!);
  }

  return (
    <div className={cn("flex h-full min-h-0 flex-col bg-muted/50", className)}>
      {/* Toolbar */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-b bg-card px-3 py-1.5">
        <div className="flex flex-wrap items-center gap-2">
          {toolbarExtra}

          {pdfDoc && numPages > 1 && (
            <div className="inline-flex items-center gap-1 text-xs text-muted-foreground tabular-nums">
              <Button
                type="button"
                variant="ghost"
                size="icon"
                className="h-7 w-7"
                disabled={activePage <= 1}
                onClick={() => jumpToPage(activePage - 1)}
                aria-label="Previous page"
              >
                <ChevronLeft className="h-4 w-4" />
              </Button>
              <input
                type="text"
                inputMode="numeric"
                aria-label="Current page number"
                value={pageInput}
                onChange={(e) => setPageInput(e.target.value.replace(/[^0-9]/g, ""))}
                onBlur={() => {
                  const parsed = parseInt(pageInput, 10);
                  if (Number.isFinite(parsed) && parsed >= 1 && parsed <= numPages) {
                    jumpToPage(parsed);
                  } else {
                    setPageInput(String(activePage));
                  }
                }}
                onKeyDown={(e) => {
                  if (e.key === "Enter") {
                    const parsed = parseInt(pageInput, 10);
                    if (Number.isFinite(parsed)) jumpToPage(parsed);
                    e.currentTarget.blur();
                  }
                }}
                className="h-7 w-10 rounded border bg-background px-1 text-center text-xs text-foreground focus-visible:outline-none focus-visible:ring-1 focus-visible:ring-ring"
              />
              <span>/ {numPages}</span>
              <Button
                type="button"
                variant="ghost"
                size="icon"
                className="h-7 w-7"
                disabled={activePage >= numPages}
                onClick={() => jumpToPage(activePage + 1)}
                aria-label="Next page"
              >
                <ChevronRight className="h-4 w-4" />
              </Button>
            </div>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-1 text-xs tabular-nums">
          {toolbarRight}
          <Button
            type="button"
            variant="ghost"
            size="icon"
            className="h-7 w-7"
            disabled={zoom <= ZOOM_STEPS[0]!}
            onClick={() => stepZoom(-1)}
            aria-label="Zoom out"
          >
            <ZoomOut className="h-3.5 w-3.5" />
          </Button>
          <span className="min-w-[3rem] text-center text-muted-foreground">
            {Math.round(zoom * 100)}%
          </span>
          <Button
            type="button"
            variant="ghost"
            size="icon"
            className="h-7 w-7"
            disabled={zoom >= ZOOM_STEPS[ZOOM_STEPS.length - 1]!}
            onClick={() => stepZoom(1)}
            aria-label="Zoom in"
          >
            <ZoomIn className="h-3.5 w-3.5" />
          </Button>
          <Button
            type="button"
            variant={zoomMode === "fit-width" ? "secondary" : "ghost"}
            size="sm"
            className="h-7 px-2 text-xs"
            onClick={() => setZoomMode("fit-width")}
          >
            <Maximize2 className="h-3 w-3" />
            Fit width
          </Button>
          <Button
            type="button"
            variant={zoomMode === "fit-page" ? "secondary" : "ghost"}
            size="sm"
            className="h-7 px-2 text-xs"
            onClick={() => setZoomMode("fit-page")}
          >
            <Minimize2 className="h-3 w-3" />
            Fit page
          </Button>
        </div>
      </div>

      {/* Document desk surface */}
      <div
        ref={scrollRef}
        className="flex-1 overflow-auto p-4 sm:p-6"
        aria-label="Document pages"
      >
        {!data ? (
          <div className="grid h-64 place-items-center text-sm text-muted-foreground">
            {emptyMessage}
          </div>
        ) : error ? (
          <div className="mx-auto max-w-xl rounded-lg border border-destructive/40 bg-destructive/10 px-4 py-3 text-sm text-destructive">
            {error}
          </div>
        ) : loading ? (
          <div className="grid h-72 place-items-center text-sm text-muted-foreground">
            <div className="flex items-center gap-2">
              <Loader2 className="h-4 w-4 animate-spin text-primary" />
              <span>Rendering print-layout pages…</span>
            </div>
          </div>
        ) : pdfDoc ? (
          <div className="flex flex-col items-center gap-5 pb-4">
            {pageDims.map((dims, idx) => {
              const pageNumber = idx + 1;
              const widthPx = Math.round(dims.width * zoom);
              const heightPx = Math.round(dims.height * zoom);
              return (
                <PdfPageSheet
                  key={`${pageNumber}-${dims.width}x${dims.height}`}
                  pdfDoc={pdfDoc}
                  pageNumber={pageNumber}
                  dims={dims}
                  displayWidthPx={widthPx}
                  displayHeightPx={heightPx}
                  zoom={zoom}
                  scrollRoot={scrollRef.current}
                  selectable={selectable}
                  {...(onTextSelect ? { onTextSelect } : {})}
                  {...(renderPageOverlay ? { renderPageOverlay } : {})}
                  registerRef={registerPageRef}
                />
              );
            })}
          </div>
        ) : null}
      </div>

      {/* Footer status bar */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-t bg-card px-3 py-1.5 text-[11px] text-muted-foreground tabular-nums">
        <span className="truncate">
          {badgeLabel ?? "Print-layout PDF preview (original file preserved)"}
        </span>
        {pdfDoc && (
          <span className="shrink-0">
            Page {activePage} of {numPages}
            <span aria-hidden="true"> · </span>
            {Math.round(currentDims.width)} × {Math.round(currentDims.height)} pt
            {currentDims.width > currentDims.height ? " (Landscape)" : " (Portrait)"}
          </span>
        )}
      </div>
    </div>
  );
}
