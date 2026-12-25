import { useRef, useState } from "react";
import { AlertCircle, FileText, Loader2, Upload, X } from "lucide-react";
import { toast } from "sonner";
import { Button } from "@/components/ui/button";
import { Checkbox } from "@/components/ui/checkbox";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Textarea } from "@/components/ui/textarea";
import { analyseDocx, analysePdf, type FieldSuggestion } from "@/lib/recognition";
import {
  createTemplateWithVersion,
  formatFileSize,
  getEffectiveMaxUploadMb,
  validateTemplateFile,
  type TemplateFieldRecord,
  type TemplateFileType,
} from "@/lib/templates";
import { cn } from "@/lib/utils";

interface UploadTemplateDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  userId: string;
  maxUploadMb: number;
  onUploaded: (templateId: string) => void;
}

interface AnalyzedFileState {
  file: File;
  fileType: TemplateFileType;
  mimeType: string;
  buffer: ArrayBuffer;
  extractedText: string;
  suggestions: FieldSuggestion[];
  selectedKeys: Set<string>;
  scannedPdf: boolean;
  numPages?: number | undefined;
}

export function UploadTemplateDialog({
  open,
  onOpenChange,
  userId,
  maxUploadMb,
  onUploaded,
}: UploadTemplateDialogProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [name, setName] = useState("");
  const [description, setDescription] = useState("");
  const [initialStatus, setInitialStatus] = useState<"draft" | "active">("draft");
  const [analyzed, setAnalyzed] = useState<AnalyzedFileState | null>(null);
  const [analyzing, setAnalyzing] = useState(false);
  const [submitting, setSubmitting] = useState(false);
  const [dragging, setDragging] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const effectiveLimitMb = getEffectiveMaxUploadMb(maxUploadMb);

  function resetState() {
    setName("");
    setDescription("");
    setInitialStatus("draft");
    setAnalyzed(null);
    setAnalyzing(false);
    setSubmitting(false);
    setDragging(false);
    setError(null);
    if (inputRef.current) inputRef.current.value = "";
  }

  function handleOpenChange(next: boolean) {
    if (submitting) return;
    if (!next) resetState();
    onOpenChange(next);
  }

  async function processFile(file: File) {
    setError(null);
    setAnalyzing(true);
    setAnalyzed(null);
    try {
      const validated = await validateTemplateFile(file, effectiveLimitMb);
      let extractedText = "";
      let suggestions: FieldSuggestion[] = [];
      let scannedPdf = false;
      let numPages: number | undefined;

      try {
        if (validated.fileType === "docx") {
          const res = await analyseDocx(validated.buffer.slice(0));
          extractedText = res.text;
          suggestions = res.suggestions;
        } else {
          const res = await analysePdf(validated.buffer.slice(0));
          extractedText = res.text;
          suggestions = res.suggestions;
          scannedPdf = res.scanned;
          numPages = res.numPages;
        }
      } catch (analysisErr) {
        console.warn("[Template Analysis] Could not inspect template text:", analysisErr);
      }

      const defaultSelected = new Set(
        suggestions
          .filter((s) => s.source === "placeholder" || s.source === "bracket")
          .map((s) => s.key),
      );

      setAnalyzed({
        file,
        fileType: validated.fileType,
        mimeType: validated.mimeType,
        buffer: validated.buffer,
        extractedText,
        suggestions,
        selectedKeys: defaultSelected,
        scannedPdf,
        numPages,
      });

      setName((prev) => {
        if (prev.trim()) return prev;
        return file.name
          .replace(/\.(docx|pdf)$/i, "")
          .replace(/[_-]+/g, " ")
          .replace(/\s+/g, " ")
          .trim()
          .slice(0, 120);
      });
    } catch (e) {
      setError(e instanceof Error ? e.message : "Could not read this file.");
    } finally {
      setAnalyzing(false);
    }
  }

  function toggleSuggestion(key: string) {
    setAnalyzed((prev) => {
      if (!prev) return prev;
      const next = new Set(prev.selectedKeys);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return { ...prev, selectedKeys: next };
    });
  }

  async function handleSubmit(e: React.FormEvent) {
    e.preventDefault();
    setError(null);

    if (!name.trim()) {
      setError("Enter a template name.");
      return;
    }
    if (!analyzed) {
      setError("Select a valid .docx or .pdf template file.");
      return;
    }

    const initialFields: TemplateFieldRecord[] = analyzed.suggestions
      .filter((s) => analyzed.selectedKeys.has(s.key))
      .map((s, idx) => ({
        key: s.key,
        label: s.label,
        field_type: s.field_type,
        required: s.source === "placeholder",
        options: s.field_type === "checkbox" ? ["Yes", "No"] : [],
        sort_order: idx,
        origin: "auto",
        placeholder_text: s.rawMatch,
        position: s.position
          ? { ...s.position, source: "auto", input_kind: s.field_type }
          : null,
      }));

    setSubmitting(true);
    try {
      const result = await createTemplateWithVersion({
        name,
        description,
        status: initialStatus,
        fileName: analyzed.file.name,
        fileType: analyzed.fileType,
        mimeType: analyzed.mimeType,
        buffer: analyzed.buffer,
        extractedText: analyzed.extractedText,
        uploadedBy: userId,
        initialFields,
      });

      if (result.fieldsError) {
        toast.warning(`Template uploaded, but initial fields could not be saved: ${result.fieldsError}`);
      } else if (result.auditError) {
        toast.warning("Template uploaded, but activity logging failed.");
      } else {
        toast.success(`Template "${name.trim()}" uploaded`);
      }

      resetState();
      onOpenChange(false);
      onUploaded(result.id);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Could not upload template.");
    } finally {
      setSubmitting(false);
    }
  }

  return (
    <Dialog open={open} onOpenChange={handleOpenChange}>
      <DialogContent className="max-h-[90vh] overflow-y-auto sm:max-w-xl">
        <DialogHeader>
          <DialogTitle>Upload template</DialogTitle>
          <DialogDescription>
            Files are stored privately and restricted to administrators and assigned staff.
          </DialogDescription>
        </DialogHeader>

        <form onSubmit={handleSubmit} className="space-y-5">
          {error && (
            <div
              role="alert"
              className="flex items-start gap-2.5 rounded-lg border border-destructive/40 bg-destructive/10 px-3.5 py-2.5 text-sm text-destructive"
            >
              <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
              <span>{error}</span>
            </div>
          )}

          <div
            onDragOver={(e) => {
              e.preventDefault();
              setDragging(true);
            }}
            onDragLeave={() => setDragging(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragging(false);
              const file = e.dataTransfer.files?.[0];
              if (file) void processFile(file);
            }}
            className={cn(
              "rounded-xl border border-dashed p-5 text-center transition-colors",
              dragging
                ? "border-primary bg-primary-soft/60"
                : "border-border bg-muted/40 hover:bg-muted/70",
            )}
          >
            <input
              ref={inputRef}
              type="file"
              accept=".docx,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
              className="sr-only"
              id="template-file-input"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) void processFile(file);
              }}
            />

            {analyzing ? (
              <div className="flex flex-col items-center gap-2 py-3 text-sm text-muted-foreground">
                <Loader2 className="h-5 w-5 animate-spin text-primary" />
                <span>Validating and scanning template…</span>
              </div>
            ) : analyzed ? (
              <div className="flex items-center justify-between gap-3 text-left">
                <div className="flex min-w-0 items-center gap-3">
                  <div className="grid h-10 w-10 shrink-0 place-items-center rounded-lg bg-primary-soft text-primary">
                    <FileText className="h-5 w-5" />
                  </div>
                  <div className="min-w-0">
                    <p className="truncate text-sm font-medium text-foreground">{analyzed.file.name}</p>
                    <p className="text-xs text-muted-foreground tabular-nums">
                      {analyzed.fileType.toUpperCase()}
                      <span aria-hidden="true"> · </span>
                      {formatFileSize(analyzed.file.size)}
                      {analyzed.numPages ? (
                        <>
                          <span aria-hidden="true"> · </span>
                          {analyzed.numPages} {analyzed.numPages === 1 ? "page" : "pages"}
                        </>
                      ) : null}
                    </p>
                  </div>
                </div>
                <Button
                  type="button"
                  variant="ghost"
                  size="icon"
                  aria-label="Remove selected file"
                  onClick={() => {
                    setAnalyzed(null);
                    if (inputRef.current) inputRef.current.value = "";
                  }}
                >
                  <X className="h-4 w-4" />
                </Button>
              </div>
            ) : (
              <div className="flex flex-col items-center gap-2 py-2">
                <Upload className="h-5 w-5 text-muted-foreground" />
                <div className="space-y-1">
                  <label
                    htmlFor="template-file-input"
                    className="cursor-pointer text-sm font-medium text-primary hover:underline"
                  >
                    Choose a .docx or .pdf file
                  </label>
                  <span className="text-sm text-muted-foreground"> or drop it here</span>
                  <p className="text-xs text-muted-foreground tabular-nums">
                    Maximum size: {effectiveLimitMb} MB
                  </p>
                </div>
              </div>
            )}
          </div>

          {analyzed?.scannedPdf && (
            <div className="rounded-lg border border-warning/40 bg-warning/10 px-3.5 py-2.5 text-xs text-foreground">
              This PDF appears to contain no selectable text (scanned image). You can still upload it and configure field coordinates manually later.
            </div>
          )}

          <div className="space-y-2">
            <Label htmlFor="tpl-upload-name">Template name</Label>
            <Input
              id="tpl-upload-name"
              value={name}
              onChange={(e) => setName(e.target.value)}
              placeholder="e.g. Student Clearance Letter"
              maxLength={120}
              required
            />
          </div>

          <div className="space-y-2">
            <Label htmlFor="tpl-upload-description">Description</Label>
            <Textarea
              id="tpl-upload-description"
              value={description}
              onChange={(e) => setDescription(e.target.value)}
              placeholder="Brief note explaining when staff should use this template."
              rows={3}
              maxLength={1000}
            />
          </div>

          <div className="space-y-2">
            <Label>Initial status</Label>
            <div className="grid grid-cols-2 gap-2 rounded-lg bg-muted p-1">
              <button
                type="button"
                onClick={() => setInitialStatus("draft")}
                className={cn(
                  "rounded-md px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap",
                  initialStatus === "draft"
                    ? "bg-card text-foreground shadow-sm"
                    : "text-muted-foreground hover:text-foreground",
                )}
              >
                Draft (admin only)
              </button>
              <button
                type="button"
                onClick={() => setInitialStatus("active")}
                className={cn(
                  "rounded-md px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap",
                  initialStatus === "active"
                    ? "bg-card text-foreground shadow-sm"
                    : "text-muted-foreground hover:text-foreground",
                )}
              >
                Active immediately
              </button>
            </div>
          </div>

          {analyzed && analyzed.suggestions.length > 0 && (
            <div className="space-y-2 border-t pt-4">
              <div className="flex items-baseline justify-between gap-2">
                <p className="text-sm font-medium text-foreground">Detected field suggestions</p>
                <span className="text-xs text-muted-foreground tabular-nums">
                  {analyzed.selectedKeys.size} of {analyzed.suggestions.length} selected
                </span>
              </div>
              <p className="text-xs text-muted-foreground">
                Exact <code className="rounded bg-muted px-1">{"{{placeholder}}"}</code> matches are pre-selected. You can edit or add fields anytime in template details.
              </p>
              <div className="max-h-44 divide-y overflow-y-auto rounded-lg border">
                {analyzed.suggestions.map((s) => {
                  const checked = analyzed.selectedKeys.has(s.key);
                  return (
                    <label
                      key={s.key}
                      className="flex cursor-pointer items-start gap-3 px-3 py-2.5 text-sm hover:bg-muted/50"
                    >
                      <Checkbox
                        checked={checked}
                        onCheckedChange={() => toggleSuggestion(s.key)}
                        className="mt-0.5"
                      />
                      <div className="min-w-0 flex-1">
                        <p className="font-medium text-foreground">{s.label}</p>
                        <p className="truncate text-xs text-muted-foreground">
                          <span className="font-mono">{s.key}</span>
                          <span aria-hidden="true"> · </span>
                          {s.field_type}
                          <span aria-hidden="true"> · </span>
                          {s.source === "placeholder"
                            ? "{{placeholder}}"
                            : s.source === "bracket"
                              ? "[Bracket]"
                              : s.source === "blank"
                                ? "Labeled blank"
                                : "Label guess"}
                          {s.area && (
                            <>
                              <span aria-hidden="true"> · </span>
                              <span className="capitalize">{s.area}</span>
                            </>
                          )}
                        </p>
                      </div>
                    </label>
                  );
                })}
              </div>
            </div>
          )}

          <DialogFooter className="gap-2 sm:gap-0">
            <Button
              type="button"
              variant="outline"
              disabled={submitting}
              onClick={() => handleOpenChange(false)}
            >
              Cancel
            </Button>
            <Button type="submit" disabled={submitting || analyzing || !analyzed}>
              {submitting ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  Uploading…
                </>
              ) : (
                <>
                  <Upload className="h-4 w-4" />
                  Upload template
                </>
              )}
            </Button>
          </DialogFooter>
        </form>
      </DialogContent>
    </Dialog>
  );
}
