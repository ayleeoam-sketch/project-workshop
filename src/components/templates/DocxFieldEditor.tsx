import { useCallback, useEffect, useMemo, useState } from "react";
import { Eye, FileText, Layers, Loader2, Plus, RefreshCw, Replace } from "lucide-react";
import { FaithfulDocxCanvas } from "@/components/app/FaithfulDocxCanvas";
import { PdfMultiPageViewer } from "@/components/app/PdfMultiPageViewer";
import { Button } from "@/components/ui/button";
import { extractDocxStructure, type DocxBlock } from "@/lib/docx-edit";
import {
  requestDocxPdfPreview,
  type ActiveClientDocxEngine,
} from "@/lib/docx-render-client";
import { fillDocx } from "@/lib/generate";
import { slugifyKey } from "@/lib/recognition";
import type { TemplateFieldRecord } from "@/lib/templates";
import { cn } from "@/lib/utils";

export type PreviewViewMode = "original" | "fields" | "filled";

interface DocxFieldEditorProps {
  buffer: ArrayBuffer;
  templateId?: string | undefined;
  fields: TemplateFieldRecord[];
  selectedIndex: number | null;
  viewMode: PreviewViewMode;
  previewValues: Record<string, string>;
  busyReplacing: boolean;
  onViewModeChange: (mode: PreviewViewMode) => void;
  onSelectField: (index: number | null) => void;
  onConvertTextToPlaceholder: (targetText: string) => void;
}

type RenderState =
  | { status: "idle" }
  | { status: "converting" }
  | { status: "pdf"; pdfBuffer: ArrayBuffer; engine: ActiveClientDocxEngine; cached: boolean }
  | { status: "fallback"; reason: string };

function providerLabel(engine: ActiveClientDocxEngine): string {
  return engine === "cloudconvert" ? "CloudConvert" : "LibreOffice";
}

const AREA_LABEL: Record<"header" | "body" | "footer", string> = {
  header: "Header",
  body: "Body",
  footer: "Footer",
};

function highlightTokens(
  text: string,
  knownKeys: Set<string>,
): React.ReactNode {
  const tokenRe = /(\{\{[^}]+\}\}|\[[^\]]{2,48}\]|_{4,})/g;
  const parts = text.split(tokenRe);
  return parts.map((part, idx) => {
    if (/^\{\{[^}]+\}\}$/.test(part)) {
      const inner = part.slice(2, -2).trim();
      const matched = knownKeys.has(slugifyKey(inner));
      return (
        <span
          key={idx}
          className={cn(
            "rounded px-1 font-mono text-[0.9em]",
            matched
              ? "bg-success/15 text-success font-medium"
              : "bg-primary-soft text-primary font-medium",
          )}
        >
          {part}
        </span>
      );
    }
    if (/^\[[^\]]{2,48}\]$/.test(part) || /^_{4,}$/.test(part)) {
      return (
        <span
          key={idx}
          className="rounded bg-warning/20 px-1 font-mono text-[0.9em] text-foreground"
        >
          {part}
        </span>
      );
    }
    return <span key={idx}>{part}</span>;
  });
}

function useDocxPdfRender(
  source: ArrayBuffer | Blob | null,
  enabled: boolean,
  retryTick: number,
  templateId?: string,
): RenderState {
  const [state, setState] = useState<RenderState>({ status: "idle" });

  useEffect(() => {
    if (!enabled || !source) {
      setState({ status: "idle" });
      return;
    }

    let cancelled = false;
    setState({ status: "converting" });

    requestDocxPdfPreview(source, {
      ...(templateId ? { templateId } : {}),
      ...(retryTick > 0 ? { bypassCache: true } : {}),
    })
      .then((res) => {
        if (cancelled) return;
        if (res.ok) {
          setState({
            status: "pdf",
            pdfBuffer: res.pdfBuffer,
            engine: res.engine,
            cached: res.cached,
          });
        } else {
          setState({
            status: "fallback",
            reason:
              res.engine === "unavailable"
                ? "CloudConvert is not configured in this environment."
                : res.message,
          });
        }
      })
      .catch(() => {
        if (!cancelled) {
          setState({
            status: "fallback",
            reason: "Could not reach the document rendering service.",
          });
        }
      });

    return () => {
      cancelled = true;
    };
  }, [source, enabled, retryTick, templateId]);

  return state;
}

export function DocxFieldEditor({
  buffer,
  templateId,
  fields,
  viewMode,
  previewValues,
  busyReplacing,
  onViewModeChange,
  onConvertTextToPlaceholder,
}: DocxFieldEditorProps) {
  const [placementSubView, setPlacementSubView] = useState<"page" | "structure">("page");
  const [blocks, setBlocks] = useState<DocxBlock[]>([]);
  const [loadingBlocks, setLoadingBlocks] = useState(false);
  const [blocksError, setBlocksError] = useState<string | null>(null);
  const [selectionText, setSelectionText] = useState<string>("");

  const [filledBlob, setFilledBlob] = useState<Blob | null>(null);
  const [filling, setFilling] = useState(false);
  const [fillError, setFillError] = useState<string | null>(null);
  const [retryTick, setRetryTick] = useState(0);

  const retryConversion = useCallback(() => setRetryTick((n) => n + 1), []);
  const knownKeys = useMemo(() => new Set(fields.map((f) => slugifyKey(f.key))), [fields]);

  const originalPdfState = useDocxPdfRender(
    buffer,
    viewMode === "original" || (viewMode === "fields" && placementSubView === "page"),
    retryTick,
    templateId,
  );
  const filledPdfState = useDocxPdfRender(
    filledBlob,
    viewMode === "filled" && !!filledBlob,
    retryTick,
    templateId,
  );

  // Load structured text/tables lazily only when the user opens the fallback mapper sub-view.
  useEffect(() => {
    if (viewMode !== "fields" || placementSubView !== "structure") return;
    let cancelled = false;
    setLoadingBlocks(true);
    setBlocksError(null);
    extractDocxStructure(buffer.slice(0))
      .then((res) => {
        if (!cancelled) setBlocks(res);
      })
      .catch((e) => {
        if (!cancelled) {
          setBlocksError(e instanceof Error ? e.message : "Could not inspect DOCX file.");
        }
      })
      .finally(() => {
        if (!cancelled) setLoadingBlocks(false);
      });
    return () => {
      cancelled = true;
    };
  }, [buffer, viewMode, placementSubView]);

  // Build filled preview strictly from a cloned buffer so the original template is never mutated.
  // Supports both text replacement and passport/image field replacement.
  useEffect(() => {
    if (viewMode !== "filled") return;
    let cancelled = false;
    setFilling(true);
    setFillError(null);

    const timer = window.setTimeout(() => {
      fillDocx(buffer.slice(0), fields, previewValues)
        .then((blob) => {
          if (!cancelled) setFilledBlob(blob);
        })
        .catch((e) => {
          if (!cancelled) {
            setFilledBlob(null);
            setFillError(
              e instanceof Error
                ? e.message
                : "Could not build filled DOCX preview.",
            );
          }
        })
        .finally(() => {
          if (!cancelled) setFilling(false);
        });
    }, 200);

    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [viewMode, buffer, fields, previewValues]);

  function captureDomSelection() {
    const sel = window.getSelection()?.toString().trim() ?? "";
    if (sel.length >= 2 && sel.length <= 120) {
      setSelectionText(sel);
    }
  }

  const modeTabs = (
    <div className="inline-flex rounded-md bg-muted p-0.5" role="tablist" aria-label="Document preview mode">
      <button
        type="button"
        role="tab"
        aria-selected={viewMode === "original"}
        onClick={() => {
          setSelectionText("");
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
          setSelectionText("");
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
  );

  const placementSubSwitch =
    viewMode === "fields" ? (
      <div className="inline-flex rounded border bg-card p-0.5 text-[11px]">
        <button
          type="button"
          onClick={() => setPlacementSubView("page")}
          className={cn(
            "rounded px-2 py-0.5 font-medium whitespace-nowrap transition-colors",
            placementSubView === "page"
              ? "bg-muted text-foreground"
              : "text-muted-foreground hover:text-foreground",
          )}
        >
          Page layout
        </button>
        <button
          type="button"
          onClick={() => setPlacementSubView("structure")}
          className={cn(
            "rounded px-2 py-0.5 font-medium whitespace-nowrap transition-colors",
            placementSubView === "structure"
              ? "bg-muted text-foreground"
              : "text-muted-foreground hover:text-foreground",
          )}
        >
          Text &amp; tables
        </button>
      </div>
    ) : null;

  const selectionBanner =
    viewMode === "fields" && selectionText ? (
      <div className="flex flex-wrap items-center justify-between gap-2 border-b bg-primary-soft px-3 py-2 text-xs">
        <span className="truncate text-foreground">
          Selected text: <strong className="font-semibold">"{selectionText}"</strong>
        </span>
        <div className="flex items-center gap-2 shrink-0">
          <Button
            type="button"
            size="sm"
            className="h-7 text-xs"
            disabled={busyReplacing}
            onClick={() => {
              onConvertTextToPlaceholder(selectionText);
              setSelectionText("");
              window.getSelection()?.removeAllRanges();
            }}
          >
            {busyReplacing ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
            ) : (
              <Replace className="h-3.5 w-3.5" />
            )}
            Replace with placeholder
          </Button>
          <Button
            type="button"
            size="sm"
            variant="ghost"
            className="h-7 text-xs"
            onClick={() => setSelectionText("")}
          >
            Dismiss
          </Button>
        </div>
      </div>
    ) : null;

  const renderFallbackNotice = (reason: string) => (
    <div className="flex flex-wrap items-center justify-between gap-2 border-b bg-warning/10 px-3 py-1.5 text-xs text-foreground">
      <span>
        Approximate browser preview — {reason} Original DOCX downloads are unaffected.
      </span>
      <Button
        type="button"
        variant="ghost"
        size="sm"
        className="h-6 px-2 text-xs"
        onClick={retryConversion}
      >
        <RefreshCw className="h-3 w-3" />
        Retry
      </Button>
    </div>
  );

  // --- Original Mode ---
  if (viewMode === "original") {
    if (originalPdfState.status === "pdf") {
      return (
        <div className="flex h-full min-h-0 flex-col">
          <PdfMultiPageViewer
            data={originalPdfState.pdfBuffer}
            toolbarExtra={modeTabs}
            badgeLabel={`Print-layout PDF preview via ${providerLabel(originalPdfState.engine)} (original DOCX preserved)`}
          />
        </div>
      );
    }

    if (originalPdfState.status === "fallback") {
      return (
        <div className="flex h-full min-h-0 flex-col">
          {renderFallbackNotice(originalPdfState.reason)}
          <div className="min-h-0 flex-1">
            <FaithfulDocxCanvas
              data={buffer}
              toolbarExtra={modeTabs}
              badgeLabel="Approximate browser preview (layout may differ from Word)"
            />
          </div>
        </div>
      );
    }

    return (
      <div className="flex h-full min-h-0 flex-col">
        <div className="flex flex-wrap items-center justify-between gap-2 border-b bg-card px-3 py-1.5">
          {modeTabs}
        </div>
        <div className="grid flex-1 place-items-center bg-muted/40 text-sm text-muted-foreground">
          <div className="flex items-center gap-2">
            <Loader2 className="h-4 w-4 animate-spin text-primary" />
            <span>Converting DOCX to print-layout PDF…</span>
          </div>
        </div>
      </div>
    );
  }

  // --- Filled Preview Mode ---
  if (viewMode === "filled") {
    return (
      <div className="flex h-full min-h-0 flex-col">
        {fillError ? (
          <>
            <div className="flex flex-wrap items-center justify-between gap-2 border-b bg-card px-3 py-2">
              {modeTabs}
            </div>
            <div className="m-6 rounded-lg border border-destructive/40 bg-destructive/10 px-4 py-3 text-sm text-destructive">
              {fillError}
            </div>
          </>
        ) : (filling && !filledBlob) || (filledBlob && (filledPdfState.status === "idle" || filledPdfState.status === "converting")) ? (
          <>
            <div className="flex flex-wrap items-center justify-between gap-2 border-b bg-card px-3 py-2">
              {modeTabs}
            </div>
            <div className="grid flex-1 place-items-center bg-muted/40 text-sm text-muted-foreground">
              <div className="flex items-center gap-2">
                <Loader2 className="h-4 w-4 animate-spin text-primary" />
                <span>
                  {filling
                    ? "Building filled DOCX copy with text and images…"
                    : "Converting filled DOCX to print-layout PDF…"}
                </span>
              </div>
            </div>
          </>
        ) : filledPdfState.status === "pdf" ? (
          <PdfMultiPageViewer
            data={filledPdfState.pdfBuffer}
            toolbarExtra={
              <>
                {modeTabs}
                {filling && (
                  <Loader2 className="h-3.5 w-3.5 animate-spin text-primary" aria-label="Updating preview" />
                )}
              </>
            }
            badgeLabel={`Live filled print-layout preview via ${providerLabel(filledPdfState.engine)} (downloaded file remains DOCX)`}
          />
        ) : (
          <div className="flex h-full min-h-0 flex-col">
            {filledPdfState.status === "fallback" && renderFallbackNotice(filledPdfState.reason)}
            <div className="min-h-0 flex-1">
              <FaithfulDocxCanvas
                data={filledBlob}
                toolbarExtra={
                  <>
                    {modeTabs}
                    {filling && (
                      <Loader2 className="h-3.5 w-3.5 animate-spin text-primary" aria-label="Updating preview" />
                    )}
                  </>
                }
                badgeLabel="Approximate filled browser preview (layout may differ from Word)"
              />
            </div>
          </div>
        )}
      </div>
    );
  }

  // --- Field Placement Mode: Page Layout ---
  if (placementSubView === "page") {
    if (originalPdfState.status === "pdf") {
      return (
        <div className="flex h-full min-h-0 flex-col">
          {selectionBanner}
          <PdfMultiPageViewer
            data={originalPdfState.pdfBuffer}
            selectable
            onTextSelect={(txt) => setSelectionText(txt)}
            toolbarExtra={
              <>
                {modeTabs}
                {placementSubSwitch}
              </>
            }
            badgeLabel={`Print-layout PDF via ${providerLabel(originalPdfState.engine)} — select text to convert into a DOCX placeholder`}
          />
        </div>
      );
    }

    if (originalPdfState.status === "fallback") {
      return (
        <div className="flex h-full min-h-0 flex-col">
          {renderFallbackNotice(originalPdfState.reason)}
          {selectionBanner}
          <div className="min-h-0 flex-1">
            <FaithfulDocxCanvas
              data={buffer}
              selectable
              onTextSelect={(txt) => setSelectionText(txt)}
              toolbarExtra={
                <>
                  {modeTabs}
                  {placementSubSwitch}
                </>
              }
              badgeLabel="Select text to convert (approximate browser preview)"
            />
          </div>
        </div>
      );
    }

    return (
      <div className="flex h-full min-h-0 flex-col">
        <div className="flex flex-wrap items-center gap-2 border-b bg-card px-3 py-1.5">
          {modeTabs}
          {placementSubSwitch}
        </div>
        <div className="grid flex-1 place-items-center bg-muted/40 text-sm text-muted-foreground">
          <div className="flex items-center gap-2">
            <Loader2 className="h-4 w-4 animate-spin text-primary" />
            <span>Converting DOCX to print-layout PDF…</span>
          </div>
        </div>
      </div>
    );
  }

  // --- Field Placement Mode: Text & Tables Helper ---
  return (
    <div className="flex h-full min-h-0 flex-col bg-muted/40">
      <div className="flex flex-wrap items-center justify-between gap-2 border-b bg-card px-3 py-1.5">
        <div className="flex flex-wrap items-center gap-2">
          {modeTabs}
          {placementSubSwitch}
        </div>
        <p className="text-[11px] text-muted-foreground">
          Extracted text helper for quick <code className="rounded bg-muted px-1">{"{{field}}"}</code> mapping (not a visual layout preview).
        </p>
      </div>

      {selectionBanner}

      <div className="flex-1 overflow-auto p-4 sm:p-6" onMouseUp={captureDomSelection}>
        {blocksError ? (
          <div className="rounded-lg border border-destructive/40 bg-destructive/10 px-4 py-3 text-sm text-destructive">
            {blocksError}
          </div>
        ) : loadingBlocks ? (
          <div className="grid h-64 place-items-center text-sm text-muted-foreground">
            <div className="flex items-center gap-2">
              <Loader2 className="h-4 w-4 animate-spin text-primary" />
              <span>Reading DOCX paragraphs, tables, headers and footers…</span>
            </div>
          </div>
        ) : blocks.length === 0 ? (
          <div className="rounded-lg border border-dashed bg-card px-6 py-10 text-center text-sm text-muted-foreground">
            No readable text blocks found in this DOCX file.
          </div>
        ) : (
          <div className="mx-auto max-w-3xl space-y-4 rounded-md border bg-card p-6 shadow-card">
            {blocks.map((block, bIdx) => {
              const showArea =
                bIdx === 0 || blocks[bIdx - 1]?.area !== block.area;
              return (
                <div key={bIdx} className="space-y-2">
                  {showArea && (
                    <p className="border-b pb-1 text-xs font-medium text-muted-foreground">
                      {AREA_LABEL[block.area]}
                    </p>
                  )}

                  {block.kind === "paragraph" ? (
                    <p className="whitespace-pre-wrap text-sm leading-relaxed text-foreground selection:bg-primary/20">
                      {highlightTokens(block.text, knownKeys)}
                    </p>
                  ) : (
                    <div className="overflow-x-auto">
                      <table className="w-full border-collapse border border-border text-sm">
                        <tbody>
                          {block.rows.map((row, rIdx) => (
                            <tr key={rIdx}>
                              {row.map((cell, cIdx) => (
                                <td
                                  key={cIdx}
                                  className="border border-border px-3 py-2 align-top text-foreground selection:bg-primary/20"
                                >
                                  {cell ? (
                                    highlightTokens(cell, knownKeys)
                                  ) : (
                                    <span className="text-xs text-muted-foreground">Empty cell</span>
                                  )}
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              );
            })}

            <div className="flex items-center justify-between border-t pt-4 text-xs text-muted-foreground">
              <span>
                Converting selected text creates a new DOCX version while preserving Word formatting and tables.
              </span>
              {selectionText && (
                <Button
                  type="button"
                  size="sm"
                  variant="outline"
                  className="shrink-0"
                  disabled={busyReplacing}
                  onClick={() => {
                    onConvertTextToPlaceholder(selectionText);
                    setSelectionText("");
                  }}
                >
                  <Plus className="h-3.5 w-3.5" />
                  Add field
                </Button>
              )}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
