import { useEffect, useRef, useState } from "react";
import {
  ChevronLeft,
  ChevronRight,
  Crosshair,
  Eye,
  FileText,
  Image as ImageIcon,
  Layers,
  Loader2,
  Maximize2,
  Minimize2,
  MousePointer2,
  Plus,
  ZoomIn,
  ZoomOut,
} from "lucide-react";
import { Button } from "@/components/ui/button";
import type { DetectedPdfImageRegion } from "@/lib/document-objects";
import { fillPdf } from "@/lib/generate";
import { DEFAULT_IMAGE_FIELD_CONFIG, resolveImageConfig } from "@/lib/image-fields";
import {
  applyScreenDragDelta,
  applyScreenResizeDelta,
  pdfPositionToPercentRect,
} from "@/lib/pdf-coords";
import {
  loadPdfjs,
  type PdfPosition,
  type PdfTextSpan,
} from "@/lib/recognition";
import type { TemplateFieldRecord } from "@/lib/templates";
import { cn } from "@/lib/utils";
import type { PreviewViewMode } from "./DocxFieldEditor";

interface PdfFieldEditorProps {
  buffer: ArrayBuffer;
  fields: TemplateFieldRecord[];
  selectedIndex: number | null;
  activePage: number;
  viewMode: PreviewViewMode;
  previewValues: Record<string, string>;
  drawImageRequest?: number;
  detectedImageRegions?: DetectedPdfImageRegion[];
  onCreateFieldFromImageRegion?: (region: DetectedPdfImageRegion) => void;
  onViewModeChange: (mode: PreviewViewMode) => void;
  onActivePageChange: (page: number) => void;
  onSelectField: (index: number | null) => void;
  onUpdateFieldPosition: (index: number, position: PdfPosition) => void;
  onPlaceNewField: (position: PdfPosition, textHint?: string) => void;
  onPlaceImageField: (position: PdfPosition) => void;
}

type PdfJsDocHandle = {
  numPages: number;
  destroy?: () => Promise<void>;
  getPage: (n: number) => Promise<{
    getViewport: (opts: { scale: number }) => { width: number; height: number };
    render: (opts: {
      canvasContext: CanvasRenderingContext2D;
      viewport: { width: number; height: number };
    }) => { promise: Promise<void>; cancel: () => void };
    getTextContent: () => Promise<{ items: unknown[] }>;
  }>;
};

type InteractionState =
  | {
      mode: "drag" | "resize";
      index: number;
      startX: number;
      startY: number;
      origin: PdfPosition;
      containerWidth: number;
      containerHeight: number;
      pageWidth: number;
      pageHeight: number;
    }
  | null;

const ZOOM_STEPS = [0.5, 0.65, 0.75, 0.9, 1, 1.25, 1.5, 1.75, 2];
const MAX_CANVAS_SIDE_PX = 4096;

export function PdfFieldEditor({
  buffer,
  fields,
  selectedIndex,
  activePage,
  viewMode,
  previewValues,
  drawImageRequest = 0,
  detectedImageRegions = [],
  onCreateFieldFromImageRegion,
  onViewModeChange,
  onActivePageChange,
  onSelectField,
  onUpdateFieldPosition,
  onPlaceNewField,
  onPlaceImageField,
}: PdfFieldEditorProps) {
  const scrollRef = useRef<HTMLDivElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const pageBoxRef = useRef<HTMLDivElement>(null);
  const activePageRef = useRef(activePage);
  const onActivePageChangeRef = useRef(onActivePageChange);

  useEffect(() => {
    activePageRef.current = activePage;
    onActivePageChangeRef.current = onActivePageChange;
  }, [activePage, onActivePageChange]);

  const [filledBuffer, setFilledBuffer] = useState<ArrayBuffer | null>(null);
  const [filling, setFilling] = useState(false);
  const [fillError, setFillError] = useState<string | null>(null);

  const [pdfDoc, setPdfDoc] = useState<PdfJsDocHandle | null>(null);
  const [numPages, setNumPages] = useState(1);
  const [zoomMode, setZoomMode] = useState<"fit-width" | "fit-page" | "manual">("fit-width");
  const [manualZoom, setManualZoom] = useState(1);
  const [viewportWidth, setViewportWidth] = useState(0);
  const [viewportHeight, setViewportHeight] = useState(0);
  const [loadingDoc, setLoadingDoc] = useState(true);
  const [renderError, setRenderError] = useState<string | null>(null);
  const [pageDims, setPageDims] = useState<{ width: number; height: number }>({
    width: 595,
    height: 842,
  });
  const [renderedBoxWidth, setRenderedBoxWidth] = useState(595);
  const [textSpans, setTextSpans] = useState<PdfTextSpan[]>([]);
  const [tool, setTool] = useState<"select" | "place" | "draw-image">("select");
  const [drawDraft, setDrawDraft] = useState<{
    kind: "image" | "text";
    startRelX: number;
    startRelY: number;
    currRelX: number;
    currRelY: number;
  } | null>(null);
  const [interaction, setInteraction] = useState<InteractionState>(null);
  const [selectedTextAction, setSelectedTextAction] = useState<{
    text: string;
    position: PdfPosition;
  } | null>(null);

  useEffect(() => {
    if (drawImageRequest > 0) {
      setTool("draw-image");
      setSelectedTextAction(null);
    }
  }, [drawImageRequest]);

  // Measure scroll viewport for Fit-width and Fit-page scaling
  useEffect(() => {
    const el = scrollRef.current;
    if (!el || typeof ResizeObserver === "undefined") return;
    const ro = new ResizeObserver((entries) => {
      const rect = entries[0]?.contentRect;
      if (!rect) return;
      if (rect.width > 0) setViewportWidth(rect.width);
      if (rect.height > 0) setViewportHeight(rect.height);
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  // Measure rendered page box width so overlay preview text scales identically to PDF points.
  useEffect(() => {
    const el = pageBoxRef.current;
    if (!el || typeof ResizeObserver === "undefined") return;
    const ro = new ResizeObserver((entries) => {
      const w = entries[0]?.contentRect.width ?? 0;
      if (w > 0) setRenderedBoxWidth(w);
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, [loadingDoc, pdfDoc]);

  // Generate filled PDF strictly from a cloned buffer when Filled preview is active.
  useEffect(() => {
    if (viewMode !== "filled") {
      setFilledBuffer(null);
      setFillError(null);
      return;
    }
    let cancelled = false;
    setFilling(true);
    setFillError(null);

    const timer = window.setTimeout(() => {
      fillPdf(buffer.slice(0), fields, previewValues)
        .then((blob) => blob.arrayBuffer())
        .then((buf) => {
          if (!cancelled) setFilledBuffer(buf);
        })
        .catch((e) => {
          if (!cancelled) {
            setFilledBuffer(null);
            setFillError(
              e instanceof Error
                ? e.message
                : "Could not build filled PDF preview.",
            );
          }
        })
        .finally(() => {
          if (!cancelled) setFilling(false);
        });
    }, 180);

    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [viewMode, buffer, fields, previewValues]);

  // Active source buffer: original immutable PDF, or cloned generated PDF in filled preview.
  const activeSourceBuffer = viewMode === "filled" ? filledBuffer : buffer;

  // Load PDF document ONLY when the underlying source buffer changes (never on page change!).
  useEffect(() => {
    if (!activeSourceBuffer) {
      return;
    }

    let cancelled = false;
    let loadedDoc: PdfJsDocHandle | null = null;
    setLoadingDoc((prev) => (viewMode === "filled" && pdfDoc ? false : prev || true));
    setRenderError(null);

    (async () => {
      try {
        const pdfjs = await loadPdfjs();
        const doc = (await pdfjs.getDocument({
          data: new Uint8Array(activeSourceBuffer.slice(0)),
        }).promise) as unknown as PdfJsDocHandle;
        if (cancelled) {
          void doc.destroy?.();
          return;
        }
        loadedDoc = doc;
        setPdfDoc(doc);
        setNumPages(doc.numPages);
        if (activePageRef.current > doc.numPages) {
          onActivePageChangeRef.current(1);
        }
      } catch (e) {
        if (!cancelled) {
          setRenderError(e instanceof Error ? e.message : "Could not load PDF preview.");
        }
      } finally {
        if (!cancelled) setLoadingDoc(false);
      }
    })();

    return () => {
      cancelled = true;
      if (loadedDoc) void loadedDoc.destroy?.();
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeSourceBuffer]);

  const availableWidth = Math.max(240, viewportWidth - 48);
  const availableHeight = Math.max(240, viewportHeight - 48);
  const fitWidthScale = Math.max(0.5, Math.min(2, availableWidth / Math.max(1, pageDims.width)));
  const fitPageScale = Math.max(
    0.5,
    Math.min(
      2,
      Math.min(
        availableWidth / Math.max(1, pageDims.width),
        availableHeight / Math.max(1, pageDims.height),
      ),
    ),
  );
  const zoom =
    zoomMode === "fit-width"
      ? viewportWidth > 0
        ? fitWidthScale
        : 1
      : zoomMode === "fit-page"
        ? viewportWidth > 0 && viewportHeight > 0
          ? fitPageScale
          : 1
        : Math.max(0.5, Math.min(2, manualZoom));

  // Render active page from the original/filled PDF via PDF.js at crisp resolution.
  useEffect(() => {
    const canvas = canvasRef.current;
    if (!pdfDoc || !canvas) return;

    let cancelled = false;
    let renderTask: { promise: Promise<void>; cancel: () => void } | null = null;

    (async () => {
      try {
        const safePage = Math.min(Math.max(1, activePage), pdfDoc.numPages);
        const page = await pdfDoc.getPage(safePage);
        if (cancelled) return;

        const baseViewport = page.getViewport({ scale: 1 });
        setPageDims({ width: baseViewport.width, height: baseViewport.height });

        // Render at high density (capped safely to prevent canvas limit errors).
        const dpr = Math.min(window.devicePixelRatio || 1, 2);
        const desiredScale = Math.max(1.25, zoom * dpr);
        const maxScale = Math.min(
          MAX_CANVAS_SIDE_PX / Math.max(1, baseViewport.width),
          MAX_CANVAS_SIDE_PX / Math.max(1, baseViewport.height),
        );
        const renderScale = Math.max(0.5, Math.min(desiredScale, maxScale));
        const renderViewport = page.getViewport({ scale: renderScale });

        canvas.width = Math.ceil(renderViewport.width);
        canvas.height = Math.ceil(renderViewport.height);
        const ctx = canvas.getContext("2d");
        if (!ctx) return;

        // Ensure opaque white paper backdrop even for transparent PDF pages.
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, canvas.width, canvas.height);

        renderTask = page.render({ canvasContext: ctx, viewport: renderViewport });
        await renderTask.promise;
        if (cancelled) return;

        // Extract selectable text spans only in Field placement mode.
        if (viewMode === "fields") {
          const content = await page.getTextContent();
          if (cancelled) return;

          const spans: PdfTextSpan[] = [];
          for (const rawItem of content.items) {
            const it = rawItem as {
              str?: string;
              transform?: number[];
              width?: number;
              height?: number;
            };
            if (!it.str || !it.str.trim() || !it.transform) continue;
            const t = it.transform;
            spans.push({
              str: it.str,
              page: safePage,
              x: t[4] ?? 0,
              y: t[5] ?? 0,
              w: it.width ?? 0,
              h: it.height || Math.abs(t[3] ?? 0) || 11,
              pageWidth: baseViewport.width,
              pageHeight: baseViewport.height,
            });
          }
          setTextSpans(spans);
        } else {
          setTextSpans([]);
        }
        setSelectedTextAction(null);
      } catch (e) {
        if (!cancelled && (e as { name?: string })?.name !== "RenderingCancelledException") {
          setRenderError(e instanceof Error ? e.message : "Could not render PDF page.");
        }
      }
    })();

    return () => {
      cancelled = true;
      renderTask?.cancel();
    };
  }, [pdfDoc, activePage, zoom, viewMode]);

  // Global pointer listeners for smooth drag & resize
  useEffect(() => {
    if (!interaction) return;

    function handleMove(e: PointerEvent) {
      if (!interaction) return;
      const dx = e.clientX - interaction.startX;
      const dy = e.clientY - interaction.startY;
      const next =
        interaction.mode === "drag"
          ? applyScreenDragDelta({
              origin: interaction.origin,
              deltaPxX: dx,
              deltaPxY: dy,
              containerWidth: interaction.containerWidth,
              containerHeight: interaction.containerHeight,
              pageWidth: interaction.pageWidth,
              pageHeight: interaction.pageHeight,
            })
          : applyScreenResizeDelta({
              origin: interaction.origin,
              deltaPxX: dx,
              deltaPxY: dy,
              containerWidth: interaction.containerWidth,
              containerHeight: interaction.containerHeight,
              pageWidth: interaction.pageWidth,
              pageHeight: interaction.pageHeight,
            });
      const merged: PdfPosition = {
        ...next,
        source: interaction.origin.source ?? "manual",
        ...(interaction.origin.image_config
          ? {
              image_config: {
                ...interaction.origin.image_config,
                width: Math.round(next.width ?? interaction.origin.image_config.width),
                height: Math.round(next.height ?? interaction.origin.image_config.height),
              },
            }
          : {}),
      };
      onUpdateFieldPosition(interaction.index, merged);
    }

    function handleUp() {
      setInteraction(null);
    }

    window.addEventListener("pointermove", handleMove);
    window.addEventListener("pointerup", handleUp);
    return () => {
      window.removeEventListener("pointermove", handleMove);
      window.removeEventListener("pointerup", handleUp);
    };
  }, [interaction, onUpdateFieldPosition]);

  function startInteraction(
    e: React.PointerEvent,
    mode: "drag" | "resize",
    index: number,
    origin: PdfPosition,
  ) {
    e.stopPropagation();
    e.preventDefault();
    const box = pageBoxRef.current?.getBoundingClientRect();
    if (!box) return;
    onSelectField(index);
    setSelectedTextAction(null);
    setInteraction({
      mode,
      index,
      startX: e.clientX,
      startY: e.clientY,
      origin,
      containerWidth: box.width,
      containerHeight: box.height,
      pageWidth: pageDims.width,
      pageHeight: pageDims.height,
    });
  }

  function handlePagePointerDown(e: React.PointerEvent<HTMLDivElement>) {
    if (viewMode !== "fields" || (tool !== "draw-image" && tool !== "place")) return;
    const box = pageBoxRef.current?.getBoundingClientRect();
    if (!box) return;
    e.preventDefault();
    e.stopPropagation();
    const relX = Math.max(0, Math.min(1, (e.clientX - box.left) / Math.max(1, box.width)));
    const relY = Math.max(0, Math.min(1, (e.clientY - box.top) / Math.max(1, box.height)));
    setDrawDraft({
      kind: tool === "draw-image" ? "image" : "text",
      startRelX: relX,
      startRelY: relY,
      currRelX: relX,
      currRelY: relY,
    });
  }

  useEffect(() => {
    if (!drawDraft) return;
    function handleMove(e: PointerEvent) {
      const box = pageBoxRef.current?.getBoundingClientRect();
      if (!box) return;
      const relX = Math.max(0, Math.min(1, (e.clientX - box.left) / Math.max(1, box.width)));
      const relY = Math.max(0, Math.min(1, (e.clientY - box.top) / Math.max(1, box.height)));
      setDrawDraft((prev) => (prev ? { ...prev, currRelX: relX, currRelY: relY } : null));
    }
    function handleUp() {
      setDrawDraft((current) => {
        if (!current) return null;
        const leftRel = Math.min(current.startRelX, current.currRelX);
        const topRel = Math.min(current.startRelY, current.currRelY);
        const wRel = Math.abs(current.currRelX - current.startRelX);
        const hRel = Math.abs(current.currRelY - current.startRelY);
        const isImageDraft = current.kind === "image";

        const defaultW = isImageDraft ? DEFAULT_IMAGE_FIELD_CONFIG.width : 160;
        const defaultH = isImageDraft ? DEFAULT_IMAGE_FIELD_CONFIG.height : 24;

        let pos: PdfPosition;
        if (wRel * pageDims.width < 12 || hRel * pageDims.height < 12) {
          // Single click -> place default-sized field box centered at click.
          const x = Math.max(0, Math.min(pageDims.width - defaultW, current.startRelX * pageDims.width - defaultW / 2));
          const y = Math.max(
            0,
            Math.min(pageDims.height - defaultH, pageDims.height - current.startRelY * pageDims.height - defaultH / 2),
          );
          pos = {
            page: activePage,
            x: Math.round(x * 10) / 10,
            y: Math.round(y * 10) / 10,
            size: 11,
            width: defaultW,
            height: defaultH,
            pageWidth: Math.round(pageDims.width * 10) / 10,
            pageHeight: Math.round(pageDims.height * 10) / 10,
            source: "manual",
            ...(isImageDraft
              ? { input_kind: "image" as const, image_config: { ...DEFAULT_IMAGE_FIELD_CONFIG } }
              : {}),
          };
        } else {
          const w = Math.max(20, Math.round(wRel * pageDims.width * 10) / 10);
          const h = Math.max(isImageDraft ? 20 : 14, Math.round(hRel * pageDims.height * 10) / 10);
          const x = Math.max(0, Math.min(pageDims.width - w, Math.round(leftRel * pageDims.width * 10) / 10));
          const y = Math.max(
            0,
            Math.min(pageDims.height - h, Math.round((pageDims.height - (topRel + hRel) * pageDims.height) * 10) / 10),
          );
          pos = {
            page: activePage,
            x,
            y,
            size: 11,
            width: w,
            height: h,
            pageWidth: Math.round(pageDims.width * 10) / 10,
            pageHeight: Math.round(pageDims.height * 10) / 10,
            source: "manual",
            ...(isImageDraft
              ? {
                  input_kind: "image" as const,
                  image_config: {
                    ...DEFAULT_IMAGE_FIELD_CONFIG,
                    width: Math.round(w),
                    height: Math.round(h),
                  },
                }
              : {}),
          };
        }

        if (isImageDraft) {
          onPlaceImageField(pos);
        } else {
          onPlaceNewField(pos);
        }
        setTool("select");
        return null;
      });
    }
    window.addEventListener("pointermove", handleMove);
    window.addEventListener("pointerup", handleUp);
    return () => {
      window.removeEventListener("pointermove", handleMove);
      window.removeEventListener("pointerup", handleUp);
    };
  }, [drawDraft, activePage, pageDims.width, pageDims.height, onPlaceImageField, onPlaceNewField]);

  function handleCanvasClick() {
    if (viewMode !== "fields" || tool !== "select") return;
    onSelectField(null);
  }

  function handleSpanMouseUp(span: PdfTextSpan) {
    if (viewMode !== "fields" || tool !== "select") return;
    const selection = window.getSelection()?.toString().trim();
    const chosen = selection && selection.length > 0 ? selection : span.str.trim();
    if (!chosen) return;
    setSelectedTextAction({
      text: chosen.slice(0, 80),
      position: {
        page: span.page,
        x: Math.round(span.x * 10) / 10,
        y: Math.round(span.y * 10) / 10,
        size: Math.max(9, Math.min(16, Math.round(span.h) || 11)),
        width: Math.max(90, Math.round(span.w * 10) / 10),
        height: Math.max(20, Math.round((span.h || 11) * 1.8)),
        pageWidth: pageDims.width,
        pageHeight: pageDims.height,
        source: "manual",
        placeholder_text: chosen.slice(0, 120),
      },
    });
  }

  function stepZoom(direction: -1 | 1) {
    const idx = ZOOM_STEPS.findIndex((z) => z >= zoom - 0.01);
    const baseIdx = idx === -1 ? ZOOM_STEPS.indexOf(1) : idx;
    const nextIdx = Math.min(
      ZOOM_STEPS.length - 1,
      Math.max(0, baseIdx + direction),
    );
    setZoomMode("manual");
    setManualZoom(ZOOM_STEPS[nextIdx]!);
  }

  const pageFields = fields
    .map((field, index) => ({ field, index }))
    .filter(({ field }) => (field.position?.page ?? 1) === activePage && !!field.position);

  const displayWidthPx = Math.round(pageDims.width * zoom);
  const ptToPxScale = renderedBoxWidth / Math.max(1, pageDims.width);

  return (
    <div className="flex h-full min-h-0 flex-col bg-muted/50">
      <div className="flex flex-wrap items-center justify-between gap-2 border-b bg-card px-3 py-1.5">
        <div className="flex flex-wrap items-center gap-2">
          <div className="inline-flex rounded-md bg-muted p-0.5" role="tablist" aria-label="PDF preview mode">
            <button
              type="button"
              role="tab"
              aria-selected={viewMode === "original"}
              onClick={() => {
                setSelectedTextAction(null);
                onViewModeChange("original");
              }}
              className={cn(
                "inline-flex items-center gap-1.5 rounded px-2.5 py-1 text-xs font-medium whitespace-nowrap transition-colors",
                viewMode === "original"
                  ? "bg-card text-foreground shadow-sm"
                  : "text-muted-foreground hover:text-foreground",
              )}
            >
              <FileText className="h-3.5 w-3.5" />
              Original
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={viewMode === "fields"}
              onClick={() => onViewModeChange("fields")}
              className={cn(
                "inline-flex items-center gap-1.5 rounded px-2.5 py-1 text-xs font-medium whitespace-nowrap transition-colors",
                viewMode === "fields"
                  ? "bg-card text-foreground shadow-sm"
                  : "text-muted-foreground hover:text-foreground",
              )}
            >
              <Layers className="h-3.5 w-3.5" />
              Field placement
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={viewMode === "filled"}
              onClick={() => {
                setSelectedTextAction(null);
                onViewModeChange("filled");
              }}
              className={cn(
                "inline-flex items-center gap-1.5 rounded px-2.5 py-1 text-xs font-medium whitespace-nowrap transition-colors",
                viewMode === "filled"
                  ? "bg-card text-foreground shadow-sm"
                  : "text-muted-foreground hover:text-foreground",
              )}
            >
              <Eye className="h-3.5 w-3.5" />
              Filled preview
            </button>
          </div>

          {viewMode === "fields" && (
            <div className="inline-flex rounded border bg-card p-0.5">
              <button
                type="button"
                onClick={() => setTool("select")}
                className={cn(
                  "inline-flex items-center gap-1 rounded px-2 py-0.5 text-[11px] font-medium whitespace-nowrap transition-colors",
                  tool === "select"
                    ? "bg-muted text-foreground"
                    : "text-muted-foreground hover:text-foreground",
                )}
              >
                <MousePointer2 className="h-3 w-3" />
                Select / Move
              </button>
              <button
                type="button"
                onClick={() => {
                  setTool("place");
                  setSelectedTextAction(null);
                }}
                className={cn(
                  "inline-flex items-center gap-1 rounded px-2 py-0.5 text-[11px] font-medium whitespace-nowrap transition-colors",
                  tool === "place"
                    ? "bg-primary text-primary-foreground"
                    : "text-muted-foreground hover:text-foreground",
                )}
              >
                <Crosshair className="h-3 w-3" />
                Place field
              </button>
              <button
                type="button"
                onClick={() => {
                  setTool("draw-image");
                  setSelectedTextAction(null);
                }}
                className={cn(
                  "inline-flex items-center gap-1 rounded px-2 py-0.5 text-[11px] font-medium whitespace-nowrap transition-colors",
                  tool === "draw-image"
                    ? "bg-primary text-primary-foreground"
                    : "text-muted-foreground hover:text-foreground",
                )}
              >
                <ImageIcon className="h-3 w-3" />
                Draw image
              </button>
            </div>
          )}

          {viewMode === "filled" && filling && (
            <Loader2 className="h-3.5 w-3.5 animate-spin text-primary" aria-label="Updating preview" />
          )}

          {numPages > 1 && (
            <div className="inline-flex items-center gap-1 text-xs text-muted-foreground tabular-nums">
              <Button
                type="button"
                variant="ghost"
                size="icon"
                className="h-7 w-7"
                disabled={activePage <= 1}
                onClick={() => onActivePageChange(activePage - 1)}
                aria-label="Previous page"
              >
                <ChevronLeft className="h-4 w-4" />
              </Button>
              <span>
                {activePage} / {numPages}
              </span>
              <Button
                type="button"
                variant="ghost"
                size="icon"
                className="h-7 w-7"
                disabled={activePage >= numPages}
                onClick={() => onActivePageChange(activePage + 1)}
                aria-label="Next page"
              >
                <ChevronRight className="h-4 w-4" />
              </Button>
            </div>
          )}
        </div>

        <div className="flex items-center gap-1 text-xs tabular-nums">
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

      {viewMode === "fields" && tool === "place" && (
        <div className="border-b bg-primary-soft px-3 py-1.5 text-xs text-foreground">
          Click anywhere on the PDF page below to drop a new fillable field at that exact location.
        </div>
      )}

      {viewMode === "fields" && tool === "draw-image" && (
        <div className="border-b bg-primary-soft px-3 py-1.5 text-xs text-foreground">
          Click and drag on the PDF page to draw an image placeholder rectangle (or click once for a passport-sized box).
        </div>
      )}

      {viewMode === "fields" && selectedTextAction && (
        <div className="flex flex-wrap items-center justify-between gap-2 border-b bg-primary-soft px-3 py-2 text-xs">
          <span className="truncate text-foreground">
            Selected text: <strong className="font-semibold">"{selectedTextAction.text}"</strong>
          </span>
          <div className="flex items-center gap-2 shrink-0">
            <Button
              type="button"
              size="sm"
              className="h-7 text-xs"
              onClick={() => {
                onPlaceNewField(selectedTextAction.position, selectedTextAction.text);
                setSelectedTextAction(null);
                window.getSelection()?.removeAllRanges();
              }}
            >
              <Plus className="h-3.5 w-3.5" />
              Convert to field
            </Button>
            <Button
              type="button"
              size="sm"
              variant="ghost"
              className="h-7 text-xs"
              onClick={() => setSelectedTextAction(null)}
            >
              Dismiss
            </Button>
          </div>
        </div>
      )}

      <div ref={scrollRef} className="flex-1 overflow-auto p-4 sm:p-6">
        {fillError && viewMode === "filled" ? (
          <div className="rounded-lg border border-destructive/40 bg-destructive/10 px-4 py-3 text-sm text-destructive">
            {fillError}
          </div>
        ) : renderError ? (
          <div className="rounded-lg border border-destructive/40 bg-destructive/10 px-4 py-3 text-sm text-destructive">
            {renderError}
          </div>
        ) : loadingDoc || (viewMode === "filled" && !filledBuffer && filling) ? (
          <div className="grid h-80 place-items-center text-sm text-muted-foreground">
            <div className="flex items-center gap-2">
              <Loader2 className="h-4 w-4 animate-spin text-primary" />
              <span>{viewMode === "filled" ? "Generating filled PDF preview…" : "Rendering original PDF…"}</span>
            </div>
          </div>
        ) : (
          <div className="mx-auto" style={{ width: `${displayWidthPx}px`, maxWidth: "100%" }}>
            <div
              ref={pageBoxRef}
              onClick={handleCanvasClick}
              onPointerDown={handlePagePointerDown}
              className={cn(
                "relative w-full overflow-hidden rounded-sm bg-white shadow-[0_2px_14px_rgba(15,23,42,0.14),0_0_0_1px_rgba(15,23,42,0.08)] select-none",
                viewMode === "fields" && (tool === "place" || tool === "draw-image")
                  ? "cursor-crosshair"
                  : "cursor-default",
              )}
              style={{ aspectRatio: `${pageDims.width} / ${pageDims.height}` }}
            >
              <canvas ref={canvasRef} className="block h-full w-full pointer-events-none" />

              {drawDraft && (
                <div
                  className="pointer-events-none absolute z-30 rounded-[3px] border-2 border-dashed border-primary bg-primary/15"
                  style={{
                    left: `${Math.min(drawDraft.startRelX, drawDraft.currRelX) * 100}%`,
                    top: `${Math.min(drawDraft.startRelY, drawDraft.currRelY) * 100}%`,
                    width: `${Math.abs(drawDraft.currRelX - drawDraft.startRelX) * 100}%`,
                    height: `${Math.abs(drawDraft.currRelY - drawDraft.startRelY) * 100}%`,
                  }}
                />
              )}

              {/* Selectable PDF text spans (Field placement mode only) */}
              {viewMode === "fields" && tool === "select" && (
                <div className="absolute inset-0">
                  {textSpans.map((span, idx) => {
                    const rect = pdfPositionToPercentRect(
                      {
                        page: span.page,
                        x: span.x,
                        y: span.y,
                        size: span.h,
                        width: Math.max(12, span.w),
                        height: Math.max(10, span.h * 1.15),
                      },
                      pageDims.width,
                      pageDims.height,
                    );
                    return (
                      <span
                        key={idx}
                        title={`Click or select "${span.str}" to create a field`}
                        onClick={(e) => {
                          e.stopPropagation();
                          handleSpanMouseUp(span);
                        }}
                        onMouseUp={(e) => {
                          e.stopPropagation();
                          handleSpanMouseUp(span);
                        }}
                        style={{
                          left: `${rect.left}%`,
                          top: `${rect.top}%`,
                          width: `${rect.width}%`,
                          height: `${rect.height}%`,
                        }}
                        className="absolute cursor-text rounded-[2px] text-transparent transition-colors hover:bg-primary/10 select-text"
                      >
                        {span.str}
                      </span>
                    );
                  })}
                </div>
              )}

              {/* Detected embedded PDF image regions (strictly behind field overlays so text fields always win hit-testing) */}
              {viewMode === "fields" && tool === "select" && onCreateFieldFromImageRegion && (
                <div className="pointer-events-none absolute inset-0 z-[5]">
                  {detectedImageRegions
                    .filter((r) => r.page === activePage)
                    .filter(
                      (r) =>
                        !pageFields.some(
                          ({ field }) =>
                            field.field_type === "image" &&
                            field.position &&
                            Math.abs(field.position.x - r.position.x) <= 6 &&
                            Math.abs(field.position.y - r.position.y) <= 6,
                        ),
                    )
                    .map((region) => {
                      const rect = pdfPositionToPercentRect(
                        region.position,
                        pageDims.width,
                        pageDims.height,
                      );
                      return (
                        <button
                          key={region.id}
                          type="button"
                          title={`Click to select "${region.label}" as an image field`}
                          onClick={(e) => {
                            e.stopPropagation();
                            onCreateFieldFromImageRegion(region);
                          }}
                          style={{
                            left: `${rect.left}%`,
                            top: `${rect.top}%`,
                            width: `${rect.width}%`,
                            height: `${rect.height}%`,
                          }}
                          className="pointer-events-auto absolute cursor-pointer rounded-[2px] border border-dashed border-transparent transition-colors hover:border-primary/80 hover:bg-primary/10 focus-visible:border-primary focus-visible:outline-none"
                        >
                          <span className="sr-only">{region.label}</span>
                        </button>
                      );
                    })}
                </div>
              )}

              {/* Separate field overlays above the original rendered PDF (Field placement mode only) */}
              {viewMode === "fields" &&
                pageFields.map(({ field, index }) => {
                  const pos = field.position!;
                  const rect = pdfPositionToPercentRect(pos, pageDims.width, pageDims.height);
                  const isSelected = selectedIndex === index;
                  const isCheckbox = field.field_type === "checkbox";
                  const isImage = field.field_type === "image";
                  const imgCfg = isImage
                    ? resolveImageConfig({
                        ...pos.image_config,
                        width: pos.width,
                        height: pos.height,
                      })
                    : null;
                  const scaledFontPx = Math.max(8, Math.min(28, (pos.size || 11) * ptToPxScale * 0.85));
                  const textAlign = pos.text_fit?.textAlign ?? "left";

                  return (
                    <div
                      key={field.id ?? `pdf-field-${index}`}
                      role="button"
                      tabIndex={0}
                      data-testid={`pdf-overlay-${field.key}`}
                      onClick={(e) => {
                        e.stopPropagation();
                        onSelectField(index);
                      }}
                      onKeyDown={(e) => {
                        if (e.key === "Enter" || e.key === " ") {
                          e.preventDefault();
                          onSelectField(index);
                        }
                      }}
                      onPointerDown={(e) => startInteraction(e, "drag", index, pos)}
                      style={{
                        left: `${rect.left}%`,
                        top: `${rect.top}%`,
                        width: `${rect.width}%`,
                        height: `${rect.height}%`,
                        fontSize: isImage ? "10px" : `${scaledFontPx}px`,
                      }}
                      className={cn(
                        "absolute flex cursor-move overflow-hidden rounded-[3px] font-medium leading-none transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring",
                        isImage
                          ? "flex-col items-center justify-center gap-1 border-2 border-dashed p-1.5 text-center"
                          : cn(
                              "items-center border px-1",
                              textAlign === "center"
                                ? "justify-center"
                                : textAlign === "right"
                                  ? "justify-end"
                                  : "justify-start",
                            ),
                        isSelected
                          ? "z-20 border-primary bg-primary/20 text-primary shadow-sm ring-1 ring-primary/40"
                          : "z-10 border-primary/60 bg-primary/10 text-foreground hover:border-primary hover:bg-primary/15",
                      )}
                    >
                      {isImage && imgCfg ? (
                        <div className="flex flex-col items-center justify-center gap-0.5 pointer-events-none max-w-full">
                          <ImageIcon className="h-4 w-4 shrink-0 text-primary" />
                          <span className="truncate max-w-full text-[10px] font-semibold">
                            {field.label || field.key}
                          </span>
                          <span className="text-[9px] text-muted-foreground tabular-nums">
                            {Math.round(imgCfg.width)}×{Math.round(imgCfg.height)} pt · {imgCfg.fit}
                          </span>
                        </div>
                      ) : (
                        <span className="truncate pointer-events-none">
                          {isCheckbox ? "☐" : field.label || field.key}
                        </span>
                      )}

                      {isSelected && (
                        <>
                          <span className="pointer-events-none absolute left-0 top-0 h-1.5 w-1.5 rounded-br-[1px] bg-primary" />
                          <span className="pointer-events-none absolute right-0 top-0 h-1.5 w-1.5 rounded-bl-[1px] bg-primary" />
                          <span className="pointer-events-none absolute bottom-0 left-0 h-1.5 w-1.5 rounded-tr-[1px] bg-primary" />
                        </>
                      )}

                      {/* Bottom-right resize handle */}
                      <span
                        aria-label={`Resize ${field.label || field.key}`}
                        onPointerDown={(e) => startInteraction(e, "resize", index, pos)}
                        className="absolute bottom-0 right-0 h-2.5 w-2.5 cursor-nwse-resize rounded-tl-[2px] bg-primary"
                      />
                    </div>
                  );
                })}
            </div>
          </div>
        )}
      </div>

      <div className="border-t bg-card px-3 py-1.5 text-[11px] text-muted-foreground tabular-nums">
        {viewMode === "filled"
          ? "Exact PDF.js rendering of a live generated copy (matches downloaded PDF output)."
          : "Exact PDF.js rendering of the original uploaded PDF."}
        <span aria-hidden="true"> · </span>
        Page {Math.round(pageDims.width)} × {Math.round(pageDims.height)} pt
        {viewMode === "fields" && (
          <>
            <span aria-hidden="true"> · </span>
            Overlays locked to page-relative coordinates.
          </>
        )}
      </div>
    </div>
  );
}
