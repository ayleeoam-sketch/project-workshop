import { useCallback, useEffect, useState } from "react";
import { Loader2, RefreshCw } from "lucide-react";
import { Button } from "@/components/ui/button";
import {
  requestDocxPdfPreview,
  type ActiveClientDocxEngine,
} from "@/lib/docx-render-client";
import { FaithfulDocxCanvas } from "./FaithfulDocxCanvas";
import { PdfMultiPageViewer } from "./PdfMultiPageViewer";

type DocxPreviewState =
  | { status: "idle" }
  | { status: "loading" }
  | { status: "pdf"; buffer: ArrayBuffer; engine: ActiveClientDocxEngine }
  | { status: "fallback"; reason: string; retryable: boolean };

function providerLabel(engine: ActiveClientDocxEngine): string {
  return engine === "cloudconvert" ? "CloudConvert" : "LibreOffice";
}

/**
 * Renders generated DOCX (via CloudConvert -> PDF.js, with optional LibreOffice
 * fallback and honest browser fallback) or PDF (via PDF.js multi-page viewer).
 */
export function DocPreview({
  blob,
  fileType,
  templateId,
}: {
  blob: Blob | null;
  fileType: string;
  templateId?: string | undefined;
}) {
  const [docxState, setDocxState] = useState<DocxPreviewState>({ status: "idle" });
  const [retryTick, setRetryTick] = useState(0);

  const retry = useCallback(() => {
    setRetryTick((n) => n + 1);
  }, []);

  useEffect(() => {
    if (!blob || fileType === "pdf") {
      setDocxState({ status: "idle" });
      return;
    }

    let cancelled = false;
    setDocxState({ status: "loading" });

    requestDocxPdfPreview(blob, {
      ...(templateId ? { templateId } : {}),
      ...(retryTick > 0 ? { bypassCache: true } : {}),
    })
      .then((res) => {
        if (cancelled) return;
        if (res.ok) {
          setDocxState({ status: "pdf", buffer: res.pdfBuffer, engine: res.engine });
        } else {
          setDocxState({
            status: "fallback",
            reason:
              res.engine === "unavailable"
                ? "CloudConvert is not configured in this environment."
                : res.message,
            retryable: true,
          });
        }
      })
      .catch(() => {
        if (!cancelled) {
          setDocxState({
            status: "fallback",
            reason: "Could not reach the document rendering service.",
            retryable: true,
          });
        }
      });

    return () => {
      cancelled = true;
    };
  }, [blob, fileType, templateId, retryTick]);

  if (!blob) {
    return (
      <div className="grid h-[70vh] place-items-center rounded-xl border text-sm text-muted-foreground">
        Preview appears here
      </div>
    );
  }

  if (fileType === "pdf") {
    return (
      <div className="flex h-[70vh] flex-col overflow-hidden rounded-xl border">
        <PdfMultiPageViewer
          data={blob}
          badgeLabel="Generated PDF preview (matches downloaded file)"
          emptyMessage="Preview appears here"
        />
      </div>
    );
  }

  if (docxState.status === "pdf") {
    return (
      <div className="flex h-[70vh] flex-col overflow-hidden rounded-xl border">
        <PdfMultiPageViewer
          data={docxState.buffer}
          badgeLabel={`Print-layout PDF preview via ${providerLabel(docxState.engine)} (downloaded file remains DOCX)`}
          emptyMessage="Preview appears here"
        />
      </div>
    );
  }

  if (docxState.status === "loading" || docxState.status === "idle") {
    return (
      <div className="grid h-[70vh] place-items-center rounded-xl border bg-muted/40 text-sm text-muted-foreground">
        <div className="flex items-center gap-2">
          <Loader2 className="h-4 w-4 animate-spin text-primary" />
          <span>Converting DOCX to print-layout PDF…</span>
        </div>
      </div>
    );
  }

  return (
    <div className="flex h-[70vh] flex-col overflow-hidden rounded-xl border">
      <div className="flex flex-wrap items-center justify-between gap-2 border-b bg-warning/10 px-3 py-1.5 text-xs text-foreground">
        <span>
          Approximate browser preview — {docxState.reason} Downloaded file remains your original DOCX.
        </span>
        {docxState.retryable && (
          <Button
            type="button"
            variant="ghost"
            size="sm"
            className="h-6 px-2 text-xs"
            onClick={retry}
          >
            <RefreshCw className="h-3 w-3" />
            Retry
          </Button>
        )}
      </div>
      <div className="min-h-0 flex-1">
        <FaithfulDocxCanvas
          data={blob}
          badgeLabel="Approximate browser preview (layout may differ from Word)"
          emptyMessage="Preview appears here"
        />
      </div>
    </div>
  );
}
