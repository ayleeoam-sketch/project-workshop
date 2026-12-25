import { useEffect, useState } from "react";
import { AlertCircle, Image as ImageIcon, Layers, Loader2, Plus, Trash2 } from "lucide-react";
import { Button } from "@/components/ui/button";
import { Checkbox } from "@/components/ui/checkbox";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import type {
  DetectedDocxObject,
  DetectedPdfImageRegion,
  EmbeddedObjectCategory,
} from "@/lib/document-objects";
import { slugifyKey } from "@/lib/recognition";
import type { TemplateFieldRecord } from "@/lib/templates";
import { cn } from "@/lib/utils";

const CATEGORY_LABEL: Record<EmbeddedObjectCategory, string> = {
  passport_photo: "Passport photo",
  logo: "Logo",
  signature: "Signature",
  stamp: "Stamp / seal",
  image: "Image",
};

const SUGGESTED_LABEL_BY_CATEGORY: Record<EmbeddedObjectCategory, string> = {
  passport_photo: "Passport Photograph",
  logo: "Company Logo",
  signature: "Signature",
  stamp: "Official Stamp",
  image: "Document Image",
};

export interface CreateImageFieldInput {
  label: string;
  key: string;
  required: boolean;
}

export type PendingImageObject =
  | { kind: "docx"; obj: DetectedDocxObject }
  | { kind: "pdf"; region: DetectedPdfImageRegion };

interface DocumentObjectsPanelProps {
  isPdf: boolean;
  loading: boolean;
  docxObjects: DetectedDocxObject[];
  pdfRegions: DetectedPdfImageRegion[];
  fields: TemplateFieldRecord[];
  selectedIndex: number | null;
  pendingObject: PendingImageObject | null;
  onPendingObjectChange: (next: PendingImageObject | null) => void;
  onSelectField: (index: number) => void;
  onCreateFromDocxObject: (obj: DetectedDocxObject, input: CreateImageFieldInput) => void;
  onCreateFromPdfRegion: (region: DetectedPdfImageRegion, input: CreateImageFieldInput) => void;
  onStartDrawImage: () => void;
  onDeleteField: (index: number) => void;
}

function defaultLabelForObject(pending: PendingImageObject): string {
  if (pending.kind === "docx") {
    const raw = pending.obj.altText?.trim() || pending.obj.name?.trim() || "";
    const isGeneric =
      !raw || /^(picture|image|graphic|object)\s*\d*$/i.test(raw);
    if (!isGeneric) return raw;
    return SUGGESTED_LABEL_BY_CATEGORY[pending.obj.category];
  }
  return SUGGESTED_LABEL_BY_CATEGORY[pending.region.category] || pending.region.label;
}

function makeUniqueSlug(base: string, existingKeys: Set<string>): string {
  const slug = slugifyKey(base || "image_field");
  if (!existingKeys.has(slug)) return slug;
  let n = 2;
  while (existingKeys.has(`${slug}_${n}`)) n += 1;
  return `${slug}_${n}`;
}

export function DocumentObjectsPanel({
  isPdf,
  loading,
  docxObjects,
  pdfRegions,
  fields,
  selectedIndex,
  pendingObject,
  onPendingObjectChange,
  onSelectField,
  onCreateFromDocxObject,
  onCreateFromPdfRegion,
  onStartDrawImage,
  onDeleteField,
}: DocumentObjectsPanelProps) {
  const [draftLabel, setDraftLabel] = useState("");
  const [draftKey, setDraftKey] = useState("");
  const [keyTouched, setKeyTouched] = useState(false);
  const [draftRequired, setDraftRequired] = useState(true);
  const [draftError, setDraftError] = useState<string | null>(null);

  const existingKeys = new Set(fields.map((f) => slugifyKey(f.key)));

  useEffect(() => {
    if (!pendingObject) {
      setDraftLabel("");
      setDraftKey("");
      setKeyTouched(false);
      setDraftRequired(true);
      setDraftError(null);
      return;
    }
    const label = defaultLabelForObject(pendingObject);
    const taken = new Set(fields.map((f) => slugifyKey(f.key)));
    setDraftLabel(label);
    setDraftKey(makeUniqueSlug(label, taken));
    setKeyTouched(false);
    setDraftRequired(true);
    setDraftError(null);
  }, [pendingObject, fields]);

  const imageFields = fields
    .map((field, index) => ({ field, index }))
    .filter(({ field }) => field.field_type === "image");

  const linkedDocxKey = (obj: DetectedDocxObject) => `${obj.partName}:${obj.rId}`;
  const linkedDocxMap = new Map<string, number>();
  for (const { field, index } of imageFields) {
    const src = field.position?.source_object;
    if (src) linkedDocxMap.set(`${src.partName}:${src.rId}`, index);
  }

  const findLinkedPdfFieldIndex = (region: DetectedPdfImageRegion): number | undefined => {
    const pos = region.position;
    return imageFields.find(({ field }) => {
      const fp = field.position;
      if (!fp || fp.page !== pos.page) return false;
      return Math.abs(fp.x - pos.x) <= 6 && Math.abs(fp.y - pos.y) <= 6;
    })?.index;
  };

  function handleLabelChange(nextLabel: string) {
    setDraftLabel(nextLabel);
    setDraftError(null);
    if (!keyTouched) {
      setDraftKey(makeUniqueSlug(nextLabel, existingKeys));
    }
  }

  function handleConfirmCreate() {
    if (!pendingObject) return;
    const cleanLabel = draftLabel.trim();
    const cleanKey = slugifyKey(draftKey.trim() || cleanLabel);
    if (!cleanLabel) {
      setDraftError("Enter a human-readable label (e.g. Passport Photograph).");
      return;
    }
    if (!/^[a-zA-Z][a-zA-Z0-9_]{0,63}$/.test(cleanKey)) {
      setDraftError("Internal name must start with a letter and use only letters, numbers, or underscores.");
      return;
    }
    if (existingKeys.has(cleanKey)) {
      setDraftError(`Field name "${cleanKey}" is already used. Choose a unique name.`);
      return;
    }
    const payload: CreateImageFieldInput = {
      label: cleanLabel,
      key: cleanKey,
      required: draftRequired,
    };
    if (pendingObject.kind === "docx") {
      onCreateFromDocxObject(pendingObject.obj, payload);
    } else {
      onCreateFromPdfRegion(pendingObject.region, payload);
    }
    onPendingObjectChange(null);
  }

  return (
    <div className="flex-1 space-y-4 overflow-y-auto p-4 text-xs">
      <div className="flex items-start justify-between gap-2">
        <p className="text-muted-foreground">
          {isPdf
            ? "Select detected image regions or draw a box directly on the PDF page to create a named image field."
            : "Detected embedded images from the original DOCX package. Map any image to a named field for in-place replacement."}
        </p>
        {isPdf && (
          <Button
            type="button"
            size="sm"
            variant="outline"
            className="h-7 shrink-0 text-xs"
            onClick={onStartDrawImage}
          >
            <Plus className="h-3 w-3" />
            Draw box
          </Button>
        )}
      </div>

      {/* Inline Create Image Field mapping form */}
      {pendingObject && (
        <div className="space-y-3 rounded-lg border border-primary/40 bg-primary-soft/60 p-3.5 text-xs">
          <div className="flex items-center gap-2.5">
            <div className="grid h-12 w-12 shrink-0 place-items-center overflow-hidden rounded border bg-white">
              {pendingObject.kind === "docx" && pendingObject.obj.previewDataUrl ? (
                <img
                  src={pendingObject.obj.previewDataUrl}
                  alt={pendingObject.obj.altText || pendingObject.obj.name}
                  className="h-full w-full object-contain"
                />
              ) : (
                <ImageIcon className="h-5 w-5 text-slate-400" />
              )}
            </div>
            <div className="min-w-0 flex-1">
              <p className="font-semibold text-foreground">Create image field</p>
              <p className="truncate text-[11px] text-muted-foreground tabular-nums">
                {pendingObject.kind === "docx"
                  ? `${CATEGORY_LABEL[pendingObject.obj.category]} · ${pendingObject.obj.area} · ${pendingObject.obj.placement} · ${pendingObject.obj.rId}`
                  : `${CATEGORY_LABEL[pendingObject.region.category]} · Page ${pendingObject.region.page} · ${Math.round(pendingObject.region.position.width ?? 0)} × ${Math.round(pendingObject.region.position.height ?? 0)} pt`}
              </p>
            </div>
          </div>

          <div className="space-y-2">
            <div>
              <Label htmlFor="obj-field-label" className="text-xs">
                Label
              </Label>
              <Input
                id="obj-field-label"
                className="mt-1 h-8 bg-card text-xs"
                placeholder="e.g. Passport Photograph"
                value={draftLabel}
                onChange={(e) => handleLabelChange(e.target.value)}
                autoFocus
              />
            </div>
            <div>
              <Label htmlFor="obj-field-key" className="text-xs">
                Internal field name
              </Label>
              <Input
                id="obj-field-key"
                className="mt-1 h-8 bg-card font-mono text-xs"
                placeholder="e.g. passport_photo"
                value={draftKey}
                onChange={(e) => {
                  setKeyTouched(true);
                  setDraftError(null);
                  setDraftKey(e.target.value);
                }}
              />
              <p className="mt-1 text-[10px] text-muted-foreground">
                {pendingObject.kind === "docx"
                  ? "Not used as a text placeholder — linked directly to this embedded image."
                  : "Used to identify this image upload on the Generate page."}
              </p>
            </div>
            <label className="flex cursor-pointer items-center gap-2 text-xs text-foreground">
              <Checkbox
                checked={draftRequired}
                onCheckedChange={(v) => setDraftRequired(v === true)}
              />
              Required during document generation
            </label>
          </div>

          {draftError && (
            <p className="flex items-start gap-1.5 text-[11px] text-destructive" role="alert">
              <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
              <span>{draftError}</span>
            </p>
          )}

          <div className="flex justify-end gap-2">
            <Button
              type="button"
              size="sm"
              variant="ghost"
              className="h-7 text-xs"
              onClick={() => onPendingObjectChange(null)}
            >
              Cancel
            </Button>
            <Button
              type="button"
              size="sm"
              className="h-7 text-xs"
              onClick={handleConfirmCreate}
            >
              <Plus className="h-3 w-3" />
              Create image field
            </Button>
          </div>
        </div>
      )}

      {/* Detected embedded objects */}
      <div className="space-y-2">
        <div className="flex items-center gap-1.5 font-semibold text-foreground">
          <Layers className="h-3.5 w-3.5 text-primary" />
          <span>
            Detected objects ({isPdf ? pdfRegions.length : docxObjects.length})
          </span>
        </div>

        {loading ? (
          <div className="flex items-center gap-2 rounded-lg border bg-muted/30 px-3 py-5 text-muted-foreground">
            <Loader2 className="h-3.5 w-3.5 animate-spin text-primary" />
            <span>Scanning document for embedded images and objects…</span>
          </div>
        ) : !isPdf && docxObjects.length === 0 ? (
          <div className="rounded-lg border border-dashed px-4 py-6 text-center text-muted-foreground">
            No embedded images found in this DOCX file. You can still add an image field with a{" "}
            <code className="rounded bg-muted px-1 font-mono">{"{{placeholder}}"}</code>.
          </div>
        ) : isPdf && pdfRegions.length === 0 ? (
          <div className="rounded-lg border border-dashed px-4 py-6 text-center text-muted-foreground">
            No raster image regions were automatically identified on these PDF pages. Use{" "}
            <strong className="text-foreground">Draw box</strong> to select any area manually.
          </div>
        ) : !isPdf ? (
          <ul className="space-y-2">
            {docxObjects.map((obj) => {
              const mappedIndex = linkedDocxMap.get(linkedDocxKey(obj));
              const mappedField = mappedIndex !== undefined ? fields[mappedIndex] : null;
              const isSelected = mappedIndex !== undefined && selectedIndex === mappedIndex;
              const isPending =
                pendingObject?.kind === "docx" &&
                pendingObject.obj.partName === obj.partName &&
                pendingObject.obj.rId === obj.rId;
              return (
                <li
                  key={obj.id}
                  className={cn(
                    "flex items-start gap-2.5 rounded-lg border p-2.5 transition-colors",
                    isSelected || isPending
                      ? "border-primary bg-primary-soft/60"
                      : "bg-card hover:bg-muted/30",
                  )}
                >
                  <div className="grid h-12 w-12 shrink-0 place-items-center overflow-hidden rounded border bg-white">
                    {obj.previewDataUrl ? (
                      <img
                        src={obj.previewDataUrl}
                        alt={obj.altText || obj.name}
                        className="h-full w-full object-contain"
                      />
                    ) : (
                      <ImageIcon className="h-5 w-5 text-slate-400" />
                    )}
                  </div>
                  <div className="min-w-0 flex-1 space-y-1">
                    <p className="truncate font-medium text-foreground">
                      {mappedField ? mappedField.label : obj.name}
                    </p>
                    <p className="text-[11px] text-muted-foreground tabular-nums">
                      {CATEGORY_LABEL[obj.category]} · {obj.placement} · {obj.area}
                      <br />
                      {Math.round(obj.widthPt)} × {Math.round(obj.heightPt)} pt · {obj.rId}
                      {mappedField && (
                        <>
                          {" · "}
                          <span className="font-mono text-foreground">{mappedField.key}</span>
                        </>
                      )}
                    </p>
                    <div className="flex flex-wrap gap-1.5 pt-1">
                      {mappedIndex !== undefined ? (
                        <Button
                          type="button"
                          size="sm"
                          variant="secondary"
                          className="h-6 px-2 text-[11px]"
                          onClick={() => onSelectField(mappedIndex)}
                        >
                          Edit image field
                        </Button>
                      ) : (
                        <Button
                          type="button"
                          size="sm"
                          className="h-6 px-2 text-[11px]"
                          onClick={() => onPendingObjectChange({ kind: "docx", obj })}
                        >
                          <Plus className="h-3 w-3" />
                          Create image field
                        </Button>
                      )}
                    </div>
                  </div>
                </li>
              );
            })}
          </ul>
        ) : (
          <ul className="space-y-2">
            {pdfRegions.map((region) => {
              const mappedIndex = findLinkedPdfFieldIndex(region);
              const mappedField = mappedIndex !== undefined ? fields[mappedIndex] : null;
              const isSelected = mappedIndex !== undefined && selectedIndex === mappedIndex;
              const isPending =
                pendingObject?.kind === "pdf" && pendingObject.region.id === region.id;
              return (
                <li
                  key={region.id}
                  className={cn(
                    "flex items-center justify-between gap-2 rounded-lg border p-2.5 transition-colors",
                    isSelected || isPending
                      ? "border-primary bg-primary-soft/60"
                      : "bg-card hover:bg-muted/30",
                  )}
                >
                  <div className="min-w-0">
                    <p className="truncate font-medium text-foreground">
                      {mappedField ? mappedField.label : region.label}
                    </p>
                    <p className="text-[11px] text-muted-foreground tabular-nums">
                      {CATEGORY_LABEL[region.category]} · Page {region.page} ·{" "}
                      {Math.round(region.position.width ?? 0)} ×{" "}
                      {Math.round(region.position.height ?? 0)} pt
                      {mappedField && (
                        <>
                          {" · "}
                          <span className="font-mono text-foreground">{mappedField.key}</span>
                        </>
                      )}
                    </p>
                  </div>
                  {mappedIndex !== undefined ? (
                    <Button
                      type="button"
                      size="sm"
                      variant="secondary"
                      className="h-6 shrink-0 px-2 text-[11px]"
                      onClick={() => onSelectField(mappedIndex)}
                    >
                      Edit
                    </Button>
                  ) : (
                    <Button
                      type="button"
                      size="sm"
                      className="h-6 shrink-0 px-2 text-[11px]"
                      onClick={() => onPendingObjectChange({ kind: "pdf", region })}
                    >
                      <Plus className="h-3 w-3" />
                      Create field
                    </Button>
                  )}
                </li>
              );
            })}
          </ul>
        )}
      </div>

      {/* Existing image fields */}
      <div className="space-y-2 border-t pt-3">
        <p className="font-semibold text-foreground">
          Configured image fields ({imageFields.length})
        </p>
        {imageFields.length === 0 ? (
          <p className="text-[11px] text-muted-foreground">
            No image fields configured yet.
          </p>
        ) : (
          <ul className="divide-y rounded-lg border bg-card">
            {imageFields.map(({ field, index }) => (
              <li
                key={field.id ?? `img-field-${index}`}
                onClick={() => onSelectField(index)}
                className={cn(
                  "flex cursor-pointer items-center justify-between gap-2 px-2.5 py-2 transition-colors",
                  selectedIndex === index ? "bg-primary-soft/70" : "hover:bg-muted/40",
                )}
              >
                <div className="min-w-0">
                  <p className="truncate font-medium text-foreground">
                    {field.label || field.key}
                    {field.required && <span className="ml-1 text-primary">*</span>}
                  </p>
                  <p className="truncate font-mono text-[10px] text-muted-foreground">
                    {field.key}
                    {field.position?.source_object
                      ? ` · linked (${field.position.source_object.rId})`
                      : isPdf && field.position
                        ? ` · P${field.position.page}`
                        : " · placeholder"}
                  </p>
                </div>
                <Button
                  type="button"
                  size="icon"
                  variant="ghost"
                  className="h-7 w-7 shrink-0"
                  aria-label={`Remove image field ${field.label || field.key}`}
                  onClick={(e) => {
                    e.stopPropagation();
                    onDeleteField(index);
                  }}
                >
                  <Trash2 className="h-3.5 w-3.5 text-destructive" />
                </Button>
              </li>
            ))}
          </ul>
        )}
      </div>
    </div>
  );
}
