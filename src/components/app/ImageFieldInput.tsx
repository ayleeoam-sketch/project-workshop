import { useRef, useState } from "react";
import { AlertCircle, ImagePlus, RefreshCw, Trash2 } from "lucide-react";
import { Button } from "@/components/ui/button";
import { Label } from "@/components/ui/label";
import type { FieldDef } from "@/lib/generate";
import {
  decodeImageDataUrl,
  imageAcceptAttribute,
  isImageDataUrl,
  resolveImageConfig,
  validateImageFile,
} from "@/lib/image-fields";
import { cn } from "@/lib/utils";

interface ImageFieldInputProps {
  field: FieldDef;
  value: string;
  onChange: (dataUrl: string) => void;
  invalid?: boolean | undefined;
}

export function ImageFieldInput({
  field,
  value,
  onChange,
  invalid,
}: ImageFieldInputProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

  const config = resolveImageConfig(field.position?.image_config ?? {
    width: field.position?.width,
    height: field.position?.height,
  });
  const hasImage = isImageDataUrl(value);
  const meta = hasImage ? decodeImageDataUrl(value) : null;
  const acceptedText = config.acceptedFormats.map((f) => f.toUpperCase()).join(", ");
  const id = `f-img-${field.key}`;

  async function handleFileChange(file: File | null) {
    if (!file) return;
    setError(null);
    setBusy(true);
    try {
      const { dataUrl } = await validateImageFile(file, config);
      onChange(dataUrl);
    } catch (e) {
      setError(e instanceof Error ? e.message : "Could not read image file.");
    } finally {
      setBusy(false);
      if (inputRef.current) inputRef.current.value = "";
    }
  }

  return (
    <div className="sm:col-span-2 space-y-1.5">
      <div className="flex flex-wrap items-baseline justify-between gap-2">
        <Label htmlFor={id}>
          {field.label}
          {field.required && <span className="text-primary"> *</span>}
        </Label>
        <span className="text-[11px] text-muted-foreground">
          {field.position?.source_object
            ? `Replaces embedded image (${field.position.source_object.placement})`
            : "Image upload"}
        </span>
      </div>

      <input
        ref={inputRef}
        id={id}
        type="file"
        accept={imageAcceptAttribute(config)}
        className="sr-only"
        onChange={(e) => void handleFileChange(e.target.files?.[0] ?? null)}
      />

      {hasImage && meta ? (
        <div
          className={cn(
            "flex flex-wrap items-center gap-3 rounded-lg border bg-card p-3",
            invalid && "border-destructive",
          )}
        >
          <div
            className="flex h-24 w-24 shrink-0 items-center justify-center overflow-hidden rounded-md border bg-muted/50"
          >
            <img
              src={value}
              alt={`${field.label} preview`}
              className={cn(
                "h-full w-full",
                config.fit === "cover" ? "object-cover" : "object-contain",
                config.align === "left"
                  ? "object-left"
                  : config.align === "right"
                    ? "object-right"
                    : "object-center",
              )}
            />
          </div>

          <div className="min-w-0 flex-1 space-y-1 text-xs">
            <p className="font-medium text-foreground truncate">
              {meta.format.toUpperCase()} image uploaded
            </p>
            <p className="text-muted-foreground tabular-nums">
              {meta.width} × {meta.height} px
              <span aria-hidden="true"> · </span>
              {Math.max(1, Math.round(meta.bytes.length / 1024))} KB
            </p>
            <p className="text-muted-foreground tabular-nums">
              Target box: {Math.round(config.width)} × {Math.round(config.height)} pt
              <span aria-hidden="true"> · </span>
              Fit: {config.fit}
            </p>
            <div className="flex flex-wrap gap-2 pt-1">
              <Button
                type="button"
                size="sm"
                variant="outline"
                className="h-7 text-xs"
                disabled={busy}
                onClick={() => inputRef.current?.click()}
              >
                <RefreshCw className="h-3 w-3" />
                Replace
              </Button>
              <Button
                type="button"
                size="sm"
                variant="ghost"
                className="h-7 text-xs text-destructive hover:text-destructive"
                disabled={busy}
                onClick={() => {
                  setError(null);
                  onChange("");
                }}
              >
                <Trash2 className="h-3 w-3" />
                Remove
              </Button>
            </div>
          </div>
        </div>
      ) : (
        <button
          type="button"
          disabled={busy}
          onClick={() => inputRef.current?.click()}
          onDragOver={(e) => e.preventDefault()}
          onDrop={(e) => {
            e.preventDefault();
            const dropped = e.dataTransfer.files?.[0] ?? null;
            void handleFileChange(dropped);
          }}
          className={cn(
            "flex w-full items-center gap-3 rounded-lg border border-dashed bg-card px-4 py-4 text-left transition-colors hover:border-primary/60 hover:bg-muted/40",
            invalid ? "border-destructive" : "border-input",
          )}
        >
          <span className="grid h-10 w-10 shrink-0 place-items-center rounded-md bg-muted text-muted-foreground">
            <ImagePlus className="h-5 w-5" />
          </span>
          <span className="min-w-0 flex-1 text-xs">
            <span className="block font-medium text-foreground">
              {busy ? "Validating image…" : "Click or drop an image to upload"}
            </span>
            <span className="mt-0.5 block text-muted-foreground tabular-nums">
              {acceptedText}
              <span aria-hidden="true"> · </span>
              Max {config.maxSizeMb} MB
              <span aria-hidden="true"> · </span>
              {Math.round(config.width)} × {Math.round(config.height)} pt ({config.fit})
            </span>
          </span>
        </button>
      )}

      {(error || invalid) && (
        <p className="flex items-center gap-1.5 text-xs text-destructive" role="alert">
          <AlertCircle className="h-3.5 w-3.5 shrink-0" />
          <span>{error ?? "This image is required."}</span>
        </p>
      )}
    </div>
  );
}
