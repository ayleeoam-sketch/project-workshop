import { useEffect, useRef, useState } from "react";
import { Loader2, Maximize2, ZoomIn, ZoomOut } from "lucide-react";
import { Button } from "@/components/ui/button";
import {
  getShadowSelectionText,
  renderDocxIntoShadowHost,
} from "@/lib/docx-preview-renderer";
import { cn } from "@/lib/utils";

interface FaithfulDocxCanvasProps {
  data: ArrayBuffer | Blob | null;
  selectable?: boolean;
  onTextSelect?: (text: string) => void;
  showToolbar?: boolean;
  compact?: boolean;
  className?: string;
  toolbarExtra?: React.ReactNode;
  badgeLabel?: string;
  emptyMessage?: string;
}

const ZOOM_STEPS = [0.5, 0.65, 0.75, 0.85, 1, 1.15, 1.25, 1.5, 1.75, 2];

/**
 * Renders a DOCX faithfully inside an isolated Shadow DOM at native Word page
 * dimensions and scales visually via CSS transform so fonts, tables, margins,
 * and line breaks never reflow when the pane resizes or zooms.
 */
export function FaithfulDocxCanvas({
  data,
  selectable = false,
  onTextSelect,
  showToolbar = true,
  compact = false,
  className,
  toolbarExtra,
  badgeLabel,
  emptyMessage = "No document loaded.",
}: FaithfulDocxCanvasProps) {
  const scrollRef = useRef<HTMLDivElement>(null);
  const hostRef = useRef<HTMLDivElement>(null);
  const shadowRef = useRef<ShadowRoot | null>(null);

  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [pageCount, setPageCount] = useState(0);
  const [naturalWidth, setNaturalWidth] = useState(794);
  const [naturalHeight, setNaturalHeight] = useState(1123);
  const [viewportWidth, setViewportWidth] = useState(0);
  const [zoomMode, setZoomMode] = useState<"fit" | "manual">("fit");
  const [manualZoom, setManualZoom] = useState(1);

  useEffect(() => {
    const el = scrollRef.current;
    if (!el || typeof ResizeObserver === "undefined") return;
    const ro = new ResizeObserver((entries) => {
      const width = entries[0]?.contentRect.width ?? 0;
      if (width > 0) setViewportWidth(width);
    });
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  useEffect(() => {
    if (!data || !hostRef.current) {
      setPageCount(0);
      setError(null);
      return;
    }

    let cancelled = false;
    let measureTimer: number | null = null;
    setLoading(true);
    setError(null);

    renderDocxIntoShadowHost(hostRef.current, data)
      .then((metrics) => {
        if (cancelled) return;
        shadowRef.current = metrics.shadowRoot;
        setPageCount(metrics.pageCount);
        setNaturalWidth(metrics.maxPageWidthPx);
        setNaturalHeight(metrics.totalHeightPx);

        // Re-measure after embedded images, fonts, and experimental tab stops settle.
        measureTimer = window.setTimeout(() => {
          if (cancelled || !metrics.shadowRoot) return;
          const body = metrics.shadowRoot.querySelector<HTMLElement>(
            ".aylee-docx-body-host",
          );
          const wrapper =
            metrics.shadowRoot.querySelector<HTMLElement>(".docx-wrapper");
          const sections = Array.from(
            metrics.shadowRoot.querySelectorAll<HTMLElement>("section.docx"),
          );
          const nextMaxW = sections.reduce(
            (max, el) => Math.max(max, el.offsetWidth || 0),
            0,
          );
          const nextH = wrapper?.scrollHeight ?? body?.scrollHeight ?? 0;
          if (sections.length > 0) setPageCount(sections.length);
          if (nextMaxW > 0) setNaturalWidth(nextMaxW);
          if (nextH > 0) setNaturalHeight(nextH);
        }, 120);
      })
      .catch((e) => {
        if (!cancelled) {
          setError(
            e instanceof Error
              ? e.message
              : "Could not render DOCX preview.",
          );
        }
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });

    return () => {
      cancelled = true;
      if (measureTimer !== null) window.clearTimeout(measureTimer);
    };
  }, [data]);

  const availableWidth = Math.max(240, viewportWidth - 24);
  const fitScale = Math.min(1, availableWidth / Math.max(1, naturalWidth + 32));
  const scale = zoomMode === "fit" ? (viewportWidth > 0 ? fitScale : 1) : manualZoom;
  const contentWidth = Math.max(naturalWidth + 32, 320);
  const scaledWidth = Math.round(contentWidth * scale);
  const scaledHeight = Math.round(Math.max(naturalHeight, 200) * scale);

  function stepZoom(direction: -1 | 1) {
    const current = scale;
    const idx = ZOOM_STEPS.findIndex((z) => z >= current - 0.01);
    const baseIdx = idx === -1 ? ZOOM_STEPS.indexOf(1) : idx;
    const nextIdx = Math.min(
      ZOOM_STEPS.length - 1,
      Math.max(0, baseIdx + direction),
    );
    setZoomMode("manual");
    setManualZoom(ZOOM_STEPS[nextIdx]!);
  }

  function handleMouseUp() {
    if (!selectable || !onTextSelect) return;
    const text = getShadowSelectionText(shadowRef.current);
    if (text.length >= 2 && text.length <= 120) {
      onTextSelect(text);
    }
  }

  return (
    <div className={cn("flex min-h-0 flex-1 flex-col bg-muted/50", className)}>
      {showToolbar && (
        <div className="flex flex-wrap items-center justify-between gap-2 border-b bg-card px-3 py-1.5 text-xs">
          <div className="flex flex-wrap items-center gap-2">
            {toolbarExtra}
            {badgeLabel && (
              <span className="rounded bg-muted px-2 py-0.5 text-[11px] font-medium text-muted-foreground">
                {badgeLabel}
              </span>
            )}
            {pageCount > 0 && (
              <span className="text-muted-foreground tabular-nums">
                {pageCount} {pageCount === 1 ? "page" : "pages"}
              </span>
            )}
          </div>

          <div className="flex items-center gap-1 tabular-nums">
            <Button
              type="button"
              variant="ghost"
              size="icon"
              className="h-7 w-7"
              disabled={scale <= ZOOM_STEPS[0]!}
              onClick={() => stepZoom(-1)}
              aria-label="Zoom out"
            >
              <ZoomOut className="h-3.5 w-3.5" />
            </Button>
            <span className="min-w-[3rem] text-center text-muted-foreground">
              {Math.round(scale * 100)}%
            </span>
            <Button
              type="button"
              variant="ghost"
              size="icon"
              className="h-7 w-7"
              disabled={scale >= ZOOM_STEPS[ZOOM_STEPS.length - 1]!}
              onClick={() => stepZoom(1)}
              aria-label="Zoom in"
            >
              <ZoomIn className="h-3.5 w-3.5" />
            </Button>
            <Button
              type="button"
              variant={zoomMode === "fit" ? "secondary" : "ghost"}
              size="sm"
              className="h-7 px-2 text-xs"
              onClick={() => setZoomMode("fit")}
            >
              <Maximize2 className="h-3 w-3" />
              Fit
            </Button>
          </div>
        </div>
      )}

      <div
        ref={scrollRef}
        onMouseUp={handleMouseUp}
        className={cn(
          "relative flex-1 overflow-auto",
          compact ? "p-2" : "p-3",
        )}
      >
        {!data ? (
          <div className="grid h-64 place-items-center text-sm text-muted-foreground">
            {emptyMessage}
          </div>
        ) : error ? (
          <div className="m-3 rounded-lg border border-destructive/40 bg-destructive/10 px-4 py-3 text-sm text-destructive">
            {error}
          </div>
        ) : (
          <>
            {loading && (
              <div className="pointer-events-none sticky top-2 z-10 flex justify-center">
                <span className="inline-flex items-center gap-2 rounded-md border bg-card px-3 py-1.5 text-xs text-muted-foreground shadow-sm">
                  <Loader2 className="h-3.5 w-3.5 animate-spin text-primary" />
                  Rendering DOCX layout…
                </span>
              </div>
            )}
            <div
              className="mx-auto"
              style={{
                width: `${scaledWidth}px`,
                minHeight: `${scaledHeight}px`,
              }}
            >
              <div
                ref={hostRef}
                data-testid="faithful-docx-shadow-host"
                style={{
                  width: `${contentWidth}px`,
                  transform: `scale(${scale})`,
                  transformOrigin: "top left",
                }}
              />
            </div>
          </>
        )}
      </div>

      <div className="border-t bg-card px-3 py-1.5 text-[11px] text-muted-foreground">
        Browser layout approximation of the original DOCX (preserves page size, margins, fonts, tables, images, headers, footers, lists, and breaks). Final downloaded DOCX files remain untouched Word documents.
      </div>
    </div>
  );
}
