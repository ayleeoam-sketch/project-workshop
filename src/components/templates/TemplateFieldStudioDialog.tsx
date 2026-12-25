import { useEffect, useMemo, useState } from "react";
import { useQueryClient } from "@tanstack/react-query";
import {
  AlertCircle,
  AlertTriangle,
  Check,
  Copy,
  Image as ImageIcon,
  ImagePlus,
  Loader2,
  Plus,
  RefreshCw,
  Save,
  Trash2,
} from "lucide-react";
import { toast } from "sonner";
import { Button } from "@/components/ui/button";
import { Checkbox } from "@/components/ui/checkbox";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogTitle,
} from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { downloadFromStorage } from "@/lib/data";
import {
  detectDocxEmbeddedObjects,
  detectPdfImageRegions,
  type DetectedDocxObject,
  type DetectedPdfImageRegion,
} from "@/lib/document-objects";
import { replaceTextInDocxBuffer } from "@/lib/docx-edit";
import { collectTextFitWarnings, DOCX_MIME } from "@/lib/generate";
import {
  ALL_IMAGE_FORMATS,
  DEFAULT_IMAGE_FIELD_CONFIG,
  resolveImageConfig,
  type AcceptedImageFormat,
  type ImageAlignment,
  type ImageFieldConfig,
  type ImageFitMode,
} from "@/lib/image-fields";
import {
  analyseDocx,
  analysePdf,
  defaultDimensionsForType,
  FIELD_TYPE_OPTIONS,
  inferFieldType,
  keyToLabel,
  slugifyKey,
  type FieldSuggestion,
  type FieldType,
  type PdfPosition,
} from "@/lib/recognition";
import {
  fetchTemplateDetails,
  saveTemplateFields,
  uploadTemplateVersion,
  type AdminTemplateRecord,
  type TemplateFieldRecord,
} from "@/lib/templates";
import { FieldInput } from "@/components/app/FieldInput";
import { cn } from "@/lib/utils";
import { DocxFieldEditor, type PreviewViewMode } from "./DocxFieldEditor";
import {
  DocumentObjectsPanel,
  type CreateImageFieldInput,
  type PendingImageObject,
} from "./DocumentObjectsPanel";
import { PdfFieldEditor } from "./PdfFieldEditor";
import { TextFitSettingsPanel } from "./TextFitSettingsPanel";

interface TemplateFieldStudioDialogProps {
  template: AdminTemplateRecord | null;
  userId: string;
  onOpenChange: (open: boolean) => void;
  onSaved: () => void;
}

const SOURCE_LABELS: Record<FieldSuggestion["source"], string> = {
  placeholder: "{{placeholder}}",
  bracket: "[Bracket]",
  blank: "Labeled blank",
  label: "Label guess",
};

const AREA_LABELS: Record<NonNullable<FieldSuggestion["area"]>, string> = {
  body: "Body",
  table: "Table",
  header: "Header",
  footer: "Footer",
  pdf: "PDF",
};

export function TemplateFieldStudioDialog({
  template,
  userId,
  onOpenChange,
  onSaved,
}: TemplateFieldStudioDialogProps) {
  const qc = useQueryClient();
  const [buffer, setBuffer] = useState<ArrayBuffer | null>(null);
  const [currentVersion, setCurrentVersion] = useState<number>(1);
  const [loading, setLoading] = useState(false);
  const [loadError, setLoadError] = useState<string | null>(null);

  const [fields, setFields] = useState<TemplateFieldRecord[]>([]);
  const [selectedIndex, setSelectedIndex] = useState<number | null>(null);
  const [activePage, setActivePage] = useState(1);
  const [mobileTab, setMobileTab] = useState<"document" | "fields">("document");
  const [viewMode, setViewMode] = useState<PreviewViewMode>("fields");
  const [sideTab, setSideTab] = useState<"manage" | "objects" | "preview">("manage");
  const [previewValues, setPreviewValues] = useState<Record<string, string>>({});
  const [drawImageRequest, setDrawImageRequest] = useState(0);
  const [docxObjects, setDocxObjects] = useState<DetectedDocxObject[]>([]);
  const [pdfRegions, setPdfRegions] = useState<DetectedPdfImageRegion[]>([]);
  const [loadingObjects, setLoadingObjects] = useState(false);
  const [pendingImageObject, setPendingImageObject] = useState<PendingImageObject | null>(null);

  const [detecting, setDetecting] = useState(false);
  const [suggestions, setSuggestions] = useState<FieldSuggestion[] | null>(null);
  const [selectedSuggestionKeys, setSelectedSuggestionKeys] = useState<Set<string>>(new Set());

  const [pendingDocxReplace, setPendingDocxReplace] = useState<{
    targetText: string;
    label: string;
    key: string;
    fieldType: FieldType;
    required: boolean;
    replaceAll: boolean;
  } | null>(null);
  const [replacingDocx, setReplacingDocx] = useState(false);

  const [saving, setSaving] = useState(false);
  const [dirty, setDirty] = useState(false);
  const [panelError, setPanelError] = useState<string | null>(null);

  useEffect(() => {
    if (!template) {
      setBuffer(null);
      setFields([]);
      setSelectedIndex(null);
      setSuggestions(null);
      setPendingDocxReplace(null);
      setPanelError(null);
      setDocxObjects([]);
      setPdfRegions([]);
      setLoadingObjects(false);
      setPendingImageObject(null);
      setDirty(false);
      return;
    }

    let cancelled = false;
    setLoading(true);
    setLoadError(null);
    setPanelError(null);
    setSuggestions(null);
    setPendingDocxReplace(null);
    setActivePage(1);
    setViewMode("fields");
    setSideTab("manage");
    setPreviewValues({});
    setCurrentVersion(template.current_version);

    Promise.all([
      downloadFromStorage("templates", template.storage_path).then((b) => b.arrayBuffer()),
      fetchTemplateDetails(template.id, []),
    ])
      .then(([buf, details]) => {
        if (cancelled) return;
        setBuffer(buf);
        setFields(details.fields);
        setSelectedIndex(details.fields.length > 0 ? 0 : null);
        setDirty(false);
      })
      .catch((e) => {
        if (!cancelled) {
          setLoadError(e instanceof Error ? e.message : "Could not open template editor.");
        }
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [template]);

  useEffect(() => {
    if (!template || !buffer) {
      setDocxObjects([]);
      setPdfRegions([]);
      setLoadingObjects(false);
      return;
    }
    let cancelled = false;
    setLoadingObjects(true);
    const task =
      template.file_type === "pdf"
        ? detectPdfImageRegions(buffer.slice(0)).then((regions) => {
            if (!cancelled) {
              setPdfRegions(regions);
              setDocxObjects([]);
            }
          })
        : detectDocxEmbeddedObjects(buffer.slice(0)).then((objects) => {
            if (!cancelled) {
              setDocxObjects(objects);
              setPdfRegions([]);
            }
          });
    task
      .catch(() => {
        if (!cancelled) {
          setDocxObjects([]);
          setPdfRegions([]);
        }
      })
      .finally(() => {
        if (!cancelled) setLoadingObjects(false);
      });
    return () => {
      cancelled = true;
    };
  }, [template, buffer]);

  const duplicateKeys = useMemo(() => {
    const counts = new Map<string, number>();
    for (const f of fields) {
      const k = f.key.trim();
      if (!k) continue;
      counts.set(k, (counts.get(k) ?? 0) + 1);
    }
    return new Set([...counts.entries()].filter(([, c]) => c > 1).map(([k]) => k));
  }, [fields]);

  function makeUniqueKey(base: string): string {
    const slug = slugifyKey(base);
    const existing = new Set(fields.map((f) => f.key));
    if (!existing.has(slug)) return slug;
    let n = 2;
    while (existing.has(`${slug}_${n}`)) n++;
    return `${slug}_${n}`;
  }

  function addManualField(position?: PdfPosition | null, textHint?: string) {
    const suggestedLabel = textHint ? keyToLabel(textHint.replace(/[{}[\]_]+/g, " ")) : "";
    const label = suggestedLabel && suggestedLabel !== "Field" ? suggestedLabel : `New field ${fields.length + 1}`;
    const fieldType = textHint ? inferFieldType(textHint) : "text";
    const key = makeUniqueKey(suggestedLabel || `field_${fields.length + 1}`);
    const dims = defaultDimensionsForType(fieldType);

    const nextPosition: PdfPosition | null =
      template?.file_type === "pdf"
        ? position
          ? {
              ...position,
              width: position.width ?? dims.width,
              height: position.height ?? dims.height,
              source: "manual",
              input_kind: fieldType,
            }
          : {
              page: activePage,
              x: 60,
              y: 680 - (fields.length % 10) * 34,
              size: 11,
              width: dims.width,
              height: dims.height,
              source: "manual",
              input_kind: fieldType,
            }
        : null;

    const next: TemplateFieldRecord = {
      key,
      label,
      field_type: fieldType,
      required: false,
      options: fieldType === "checkbox" ? ["Yes", "No"] : [],
      sort_order: fields.length,
      origin: "manual",
      placeholder_text: textHint,
      position: nextPosition,
    };

    setFields((prev) => [...prev, next]);
    setSelectedIndex(fields.length);
    setDirty(true);
    setMobileTab("fields");
  }

  function addImageField(position?: PdfPosition | null) {
    const label = fields.some((f) => f.key === "passport_photo")
      ? `Image ${fields.filter((f) => f.field_type === "image").length + 1}`
      : "Passport Photograph";
    const key = makeUniqueKey(fields.some((f) => f.key === "passport_photo") ? `image_${fields.length + 1}` : "passport_photo");
    const cfg: ImageFieldConfig = resolveImageConfig(
      position
        ? {
            ...DEFAULT_IMAGE_FIELD_CONFIG,
            width: position.width ?? DEFAULT_IMAGE_FIELD_CONFIG.width,
            height: position.height ?? DEFAULT_IMAGE_FIELD_CONFIG.height,
          }
        : DEFAULT_IMAGE_FIELD_CONFIG,
    );

    const nextPosition: PdfPosition = position
      ? {
          ...position,
          width: cfg.width,
          height: cfg.height,
          source: "manual",
          input_kind: "image",
          image_config: cfg,
        }
      : {
          page: activePage,
          x: 60,
          y: 600,
          size: 11,
          width: cfg.width,
          height: cfg.height,
          source: "manual",
          input_kind: "image",
          image_config: cfg,
        };

    const next: TemplateFieldRecord = {
      key,
      label,
      field_type: "image",
      required: true,
      options: [],
      sort_order: fields.length,
      origin: "manual",
      placeholder_text: template?.file_type === "docx" ? `{{${key}}}` : undefined,
      position: nextPosition,
    };

    setFields((prev) => [...prev, next]);
    setSelectedIndex(fields.length);
    setDirty(true);
    setSideTab("manage");
    setMobileTab("fields");
  }

  function triggerAddImageField() {
    if (template?.file_type === "pdf") {
      setViewMode("fields");
      setDrawImageRequest((n) => n + 1);
      setMobileTab("document");
      toast.info("Drag on the PDF page to draw the image placeholder rectangle.");
      return;
    }
    addImageField(null);
    toast.success("Added image field — copy its {{tag}} into your DOCX template.");
  }

  function createFieldFromDocxObject(obj: DetectedDocxObject, input: CreateImageFieldInput) {
    const existingIdx = fields.findIndex(
      (f) =>
        f.position?.source_object?.partName === obj.partName &&
        f.position?.source_object?.rId === obj.rId,
    );
    if (existingIdx >= 0) {
      setSelectedIndex(existingIdx);
      setSideTab("manage");
      setMobileTab("fields");
      return;
    }

    const baseLabel = input.label.trim() || obj.altText?.trim() || obj.name || "Embedded Image";
    const key = makeUniqueKey(input.key || baseLabel);
    const cfg: ImageFieldConfig = resolveImageConfig({
      ...DEFAULT_IMAGE_FIELD_CONFIG,
      width: Math.max(20, Math.round(obj.widthPt)),
      height: Math.max(20, Math.round(obj.heightPt)),
    });
    const next: TemplateFieldRecord = {
      key,
      label: baseLabel,
      field_type: "image",
      required: input.required,
      options: [],
      sort_order: fields.length,
      origin: "manual",
      placeholder_text: undefined,
      position: {
        page: 1,
        x: 0,
        y: 0,
        size: 11,
        width: cfg.width,
        height: cfg.height,
        source: "manual",
        input_kind: "image",
        image_config: cfg,
        source_object: {
          partName: obj.partName,
          rId: obj.rId,
          mediaPath: obj.mediaPath,
          placement: obj.placement,
        },
      },
    };
    setFields((prev) => [...prev, next]);
    setSelectedIndex(fields.length);
    setDirty(true);
    setSideTab("manage");
    setMobileTab("fields");
    toast.success(`Created image field "${baseLabel}" linked to ${obj.rId}.`);
  }

  function createFieldFromPdfRegion(region: DetectedPdfImageRegion, input: CreateImageFieldInput) {
    const existingIdx = fields.findIndex((f) => {
      if (f.field_type !== "image" || !f.position) return false;
      return (
        f.position.page === region.page &&
        Math.abs(f.position.x - region.position.x) <= 6 &&
        Math.abs(f.position.y - region.position.y) <= 6
      );
    });
    if (existingIdx >= 0) {
      setSelectedIndex(existingIdx);
      setActivePage(region.page);
      setSideTab("manage");
      setMobileTab("fields");
      return;
    }

    const baseLabel = input.label.trim() || region.label || "PDF Image";
    const key = makeUniqueKey(input.key || baseLabel);
    const width = Math.max(20, Math.round(region.position.width ?? DEFAULT_IMAGE_FIELD_CONFIG.width));
    const height = Math.max(20, Math.round(region.position.height ?? DEFAULT_IMAGE_FIELD_CONFIG.height));
    const cfg: ImageFieldConfig = resolveImageConfig({
      ...DEFAULT_IMAGE_FIELD_CONFIG,
      width,
      height,
    });
    const next: TemplateFieldRecord = {
      key,
      label: baseLabel,
      field_type: "image",
      required: input.required,
      options: [],
      sort_order: fields.length,
      origin: "manual",
      position: {
        ...region.position,
        width: cfg.width,
        height: cfg.height,
        source: "manual",
        input_kind: "image",
        image_config: cfg,
      },
    };
    setFields((prev) => [...prev, next]);
    setSelectedIndex(fields.length);
    setActivePage(region.page);
    setDirty(true);
    setSideTab("manage");
    setMobileTab("fields");
    toast.success(`Created image field "${baseLabel}" from detected region.`);
  }

  function updateImageConfig(index: number, patch: Partial<ImageFieldConfig>) {
    setFields((prev) =>
      prev.map((f, i) => {
        if (i !== index) return f;
        const currentCfg = resolveImageConfig(
          f.position?.image_config ?? {
            width: f.position?.width,
            height: f.position?.height,
          },
        );
        const nextCfg = resolveImageConfig({ ...currentCfg, ...patch });
        const basePos: PdfPosition = f.position ?? {
          page: activePage,
          x: 60,
          y: 600,
          size: 11,
          source: "manual",
          input_kind: "image",
        };
        return {
          ...f,
          position: {
            ...basePos,
            width: nextCfg.width,
            height: nextCfg.height,
            input_kind: "image",
            image_config: nextCfg,
          },
        };
      }),
    );
    setDirty(true);
  }

  function updateField(index: number, patch: Partial<TemplateFieldRecord>) {
    setFields((prev) =>
      prev.map((f, i) => {
        if (i !== index) return f;
        const nextType = patch.field_type ?? f.field_type;
        let nextPos = patch.position !== undefined ? patch.position : f.position;
        if (patch.field_type && patch.field_type !== f.field_type) {
          const dims = defaultDimensionsForType(nextType);
          if (nextType === "image") {
            const cfg = resolveImageConfig({
              ...nextPos?.image_config,
              width: dims.width,
              height: dims.height,
            });
            nextPos = {
              ...(nextPos ?? { page: activePage, x: 60, y: 600, size: 11, source: "manual" }),
              width: cfg.width,
              height: cfg.height,
              input_kind: "image",
              image_config: cfg,
            };
          } else if (nextPos) {
            nextPos = {
              ...nextPos,
              width: nextType === "checkbox" ? dims.width : nextPos.width,
              height: nextType === "checkbox" ? dims.height : Math.max(nextPos.height ?? 0, dims.height),
              input_kind: nextType,
            };
          }
        }
        return {
          ...f,
          ...patch,
          position: nextPos,
          ...(patch.field_type === "checkbox" ? { options: ["Yes", "No"] } : {}),
        };
      }),
    );
    setDirty(true);
  }

  function deleteField(index: number) {
    setFields((prev) => prev.filter((_, i) => i !== index));
    setSelectedIndex((prev) => {
      if (prev === null) return null;
      if (prev === index) return null;
      return prev > index ? prev - 1 : prev;
    });
    setDirty(true);
  }

  async function handleDetectFields() {
    if (!template || !buffer) return;
    setDetecting(true);
    setPanelError(null);
    try {
      const res =
        template.file_type === "docx"
          ? await analyseDocx(buffer.slice(0))
          : await analysePdf(buffer.slice(0));

      const existingKeys = new Set(fields.map((f) => slugifyKey(f.key)));
      const fresh = res.suggestions.filter((s) => !existingKeys.has(s.key));

      if (fresh.length === 0) {
        toast.info(
          template.file_type === "pdf" && "scanned" in res && res.scanned
            ? "No selectable text found in this PDF. Use Place Field to add overlays manually."
            : "No new fields detected in this document.",
        );
        return;
      }

      setSuggestions(fresh);
      setSelectedSuggestionKeys(
        new Set(
          fresh
            .filter((s) => s.source === "placeholder" || s.source === "bracket")
            .map((s) => s.key),
        ),
      );
      setMobileTab("fields");
    } catch (e) {
      setPanelError(e instanceof Error ? e.message : "Could not analyze template.");
    } finally {
      setDetecting(false);
    }
  }

  function applyApprovedSuggestions() {
    if (!suggestions) return;
    const chosen = suggestions.filter((s) => selectedSuggestionKeys.has(s.key));
    if (chosen.length === 0) {
      toast.info("Select at least one suggestion to add.");
      return;
    }

    const toAppend: TemplateFieldRecord[] = chosen.map((s, idx) => ({
      key: makeUniqueKey(s.key),
      label: s.label,
      field_type: s.field_type,
      required: s.source === "placeholder",
      options: s.field_type === "checkbox" ? ["Yes", "No"] : [],
      sort_order: fields.length + idx,
      origin: "auto",
      placeholder_text: s.rawMatch,
      position: s.position
        ? { ...s.position, source: "auto", input_kind: s.field_type }
        : null,
    }));

    setFields((prev) => [...prev, ...toAppend]);
    setSelectedIndex(fields.length);
    setSuggestions(null);
    setSelectedSuggestionKeys(new Set());
    setDirty(true);
    toast.success(`Added ${toAppend.length} detected field(s) — click Save fields to persist.`);
  }

  async function handleConfirmDocxReplace() {
    if (!template || !buffer || !pendingDocxReplace) return;
    const key = slugifyKey(pendingDocxReplace.key);
    if (!pendingDocxReplace.label.trim()) {
      setPanelError("Enter a label for the new placeholder field.");
      return;
    }
    if (fields.some((f) => f.key === key)) {
      setPanelError(`Field key "${key}" already exists. Choose a unique internal key.`);
      return;
    }

    setReplacingDocx(true);
    setPanelError(null);
    try {
      const replaced = await replaceTextInDocxBuffer(buffer, pendingDocxReplace.targetText, key, {
        replaceAll: pendingDocxReplace.replaceAll,
      });

      if (replaced.replacements === 0) {
        throw new Error(
          `Could not locate "${pendingDocxReplace.targetText}" in the DOCX file. Try selecting a shorter exact phrase.`,
        );
      }

      const analyzed = await analyseDocx(replaced.buffer.slice(0));
      const versionRes = await uploadTemplateVersion({
        templateId: template.id,
        templateName: template.name,
        currentVersion,
        fileName: template.file_name,
        fileType: "docx",
        mimeType: DOCX_MIME,
        buffer: replaced.buffer,
        extractedText: analyzed.text,
        uploadedBy: userId,
      });

      const newField: TemplateFieldRecord = {
        key,
        label: pendingDocxReplace.label.trim(),
        field_type: pendingDocxReplace.fieldType,
        required: pendingDocxReplace.required,
        options: pendingDocxReplace.fieldType === "checkbox" ? ["Yes", "No"] : [],
        sort_order: fields.length,
        origin: "manual",
        placeholder_text: replaced.placeholder,
        position: null,
      };
      const nextFields = [...fields, newField];
      await saveTemplateFields(template.id, nextFields);

      setBuffer(replaced.buffer);
      setCurrentVersion(versionRes.version);
      setFields(nextFields);
      setSelectedIndex(nextFields.length - 1);
      setPendingDocxReplace(null);
      setDirty(false);

      await qc.invalidateQueries({ queryKey: ["admin-template-details", template.id] });
      onSaved();
      toast.success(
        `Replaced ${replaced.replacements} occurrence(s) with ${replaced.placeholder} (saved as v${versionRes.version})`,
      );
    } catch (e) {
      setPanelError(e instanceof Error ? e.message : "Could not replace text in DOCX.");
    } finally {
      setReplacingDocx(false);
    }
  }

  async function handleSaveFields() {
    if (!template) return;
    setPanelError(null);
    if (duplicateKeys.size > 0) {
      setPanelError(`Duplicate field key(s): ${[...duplicateKeys].join(", ")}.`);
      return;
    }

    setSaving(true);
    try {
      const result = await saveTemplateFields(template.id, fields);
      setDirty(false);
      await qc.invalidateQueries({ queryKey: ["admin-template-details", template.id] });
      onSaved();
      if (result.auditError) {
        toast.warning("Fields saved, but activity logging failed.");
      } else {
        toast.success("Field placements saved");
      }
    } catch (e) {
      setPanelError(e instanceof Error ? e.message : "Could not save field placements.");
    } finally {
      setSaving(false);
    }
  }

  const selectedField = selectedIndex !== null ? fields[selectedIndex] : null;
  const isPdf = template?.file_type === "pdf";

  function handleViewModeChange(nextMode: PreviewViewMode) {
    setViewMode(nextMode);
    if (nextMode === "filled") {
      setSideTab("preview");
    } else if (sideTab === "preview") {
      setSideTab("manage");
    }
  }

  function sampleValueForField(field: TemplateFieldRecord): string {
    switch (field.field_type) {
      case "email":
        return "ada.obi@example.com";
      case "phone":
        return "+234 800 123 4567";
      case "date":
        return "2026-12-24";
      case "number":
        return "25000";
      case "address":
        return "14 Broad Street, Marina, Lagos Island, Lagos";
      case "checkbox":
        return "Yes";
      case "signature":
        return "Ada Obi";
      case "image":
        return "";
      case "select":
        return field.options[0] ?? "Option A";
      case "textarea":
        return `Sample ${field.label || field.key} paragraph for live layout preview.`;
      default:
        return field.label ? `Sample ${field.label}` : "Sample text";
    }
  }

  function fillSampleValues() {
    const next: Record<string, string> = {};
    for (const f of fields) {
      if (!f.key.trim()) continue;
      next[f.key] = sampleValueForField(f);
    }
    setPreviewValues(next);
    setViewMode("filled");
    setSideTab("preview");
  }

  return (
    <Dialog
      open={!!template}
      onOpenChange={(next) => {
        if (saving || replacingDocx) return;
        onOpenChange(next);
      }}
    >
      <DialogContent className="flex h-[94vh] max-h-[94vh] w-[96vw] max-w-[1440px] flex-col gap-0 overflow-hidden p-0">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b bg-card px-5 py-3.5 pr-12">
          <div className="min-w-0">
            <DialogTitle className="truncate text-lg">
              Field Studio — {template?.name}
            </DialogTitle>
            <DialogDescription className="truncate text-xs tabular-nums">
              {isPdf ? "PDF coordinate overlay editor" : "DOCX placeholder editor"}
              <span aria-hidden="true"> · </span>
              Version {currentVersion}
              <span aria-hidden="true"> · </span>
              {fields.length} {fields.length === 1 ? "field" : "fields"}
              {dirty && (
                <>
                  <span aria-hidden="true"> · </span>
                  <span className="font-medium text-warning">Unsaved changes</span>
                </>
              )}
            </DialogDescription>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <Button
              type="button"
              size="sm"
              variant="outline"
              disabled={loading || !buffer}
              onClick={triggerAddImageField}
            >
              <ImagePlus className="h-4 w-4" />
              Add Image Field
            </Button>
            <Button
              type="button"
              size="sm"
              variant="outline"
              disabled={loading || detecting || !buffer}
              onClick={handleDetectFields}
            >
              {detecting ? (
                <Loader2 className="h-4 w-4 animate-spin" />
              ) : (
                <RefreshCw className="h-4 w-4" />
              )}
              Detect fields
            </Button>
            <Button
              type="button"
              size="sm"
              disabled={loading || saving || duplicateKeys.size > 0}
              onClick={handleSaveFields}
            >
              {saving ? (
                <Loader2 className="h-4 w-4 animate-spin" />
              ) : (
                <Save className="h-4 w-4" />
              )}
              Save fields
            </Button>
          </div>
        </div>

        {/* Mobile view switch */}
        <div className="flex border-b bg-card p-1 lg:hidden">
          <button
            type="button"
            onClick={() => setMobileTab("document")}
            className={cn(
              "flex-1 rounded px-3 py-1.5 text-xs font-medium",
              mobileTab === "document" ? "bg-muted text-foreground" : "text-muted-foreground",
            )}
          >
            Document
          </button>
          <button
            type="button"
            onClick={() => setMobileTab("fields")}
            className={cn(
              "flex-1 rounded px-3 py-1.5 text-xs font-medium tabular-nums",
              mobileTab === "fields" ? "bg-muted text-foreground" : "text-muted-foreground",
            )}
          >
            Fields ({fields.length})
          </button>
        </div>

        <div className="flex min-h-0 flex-1 flex-col lg:flex-row">
          {/* Document Editor Canvas */}
          <div
            className={cn(
              "min-h-0 flex-1 border-b lg:border-b-0 lg:border-r",
              mobileTab !== "document" ? "hidden lg:flex lg:flex-col" : "flex flex-col",
            )}
          >
            {loadError ? (
              <div className="m-6 flex items-start gap-2.5 rounded-lg border border-destructive/40 bg-destructive/10 px-4 py-3 text-sm text-destructive">
                <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
                <span>{loadError}</span>
              </div>
            ) : loading || !buffer ? (
              <div className="grid flex-1 place-items-center text-sm text-muted-foreground">
                <div className="flex items-center gap-2">
                  <Loader2 className="h-5 w-5 animate-spin text-primary" />
                  <span>Loading template file…</span>
                </div>
              </div>
            ) : isPdf ? (
              <PdfFieldEditor
                buffer={buffer}
                fields={fields}
                selectedIndex={selectedIndex}
                activePage={activePage}
                viewMode={viewMode}
                previewValues={previewValues}
                drawImageRequest={drawImageRequest}
                detectedImageRegions={pdfRegions}
                onViewModeChange={handleViewModeChange}
                onActivePageChange={setActivePage}
                onSelectField={(idx) => setSelectedIndex(idx)}
                onUpdateFieldPosition={(idx, pos) => updateField(idx, { position: pos })}
                onPlaceNewField={(pos, hint) => addManualField(pos, hint)}
                onPlaceImageField={(pos) => addImageField(pos)}
                onCreateFieldFromImageRegion={(region) => {
                  setPendingImageObject({ kind: "pdf", region });
                  setSideTab("objects");
                  setMobileTab("fields");
                }}
              />
            ) : (
              <DocxFieldEditor
                buffer={buffer}
                templateId={template?.id}
                fields={fields}
                selectedIndex={selectedIndex}
                viewMode={viewMode}
                previewValues={previewValues}
                busyReplacing={replacingDocx}
                onViewModeChange={handleViewModeChange}
                onSelectField={(idx) => setSelectedIndex(idx)}
                onConvertTextToPlaceholder={(targetText) => {
                  const cleaned = targetText.replace(/[{}[\]_]+/g, " ").trim();
                  const label = cleaned ? keyToLabel(cleaned) : "New field";
                  setPendingDocxReplace({
                    targetText,
                    label,
                    key: makeUniqueKey(cleaned || `field_${fields.length + 1}`),
                    fieldType: inferFieldType(cleaned || targetText),
                    required: true,
                    replaceAll: false,
                  });
                  setSideTab("manage");
                  setMobileTab("fields");
                }}
              />
            )}
          </div>

          {/* Field Management Panel */}
          <aside
            className={cn(
              "flex min-h-0 w-full flex-col bg-card lg:w-[380px] lg:shrink-0",
              mobileTab !== "fields" ? "hidden lg:flex" : "flex",
            )}
          >
            <div className="flex items-center justify-between gap-2 border-b px-3 py-2.5">
              <div className="inline-flex rounded-md bg-muted p-0.5 text-xs">
                <button
                  type="button"
                  onClick={() => setSideTab("manage")}
                  className={cn(
                    "rounded px-2 py-1 font-medium transition-colors",
                    sideTab === "manage"
                      ? "bg-card text-foreground shadow-sm"
                      : "text-muted-foreground hover:text-foreground",
                  )}
                >
                  Fields ({fields.length})
                </button>
                <button
                  type="button"
                  onClick={() => setSideTab("objects")}
                  className={cn(
                    "rounded px-2 py-1 font-medium transition-colors tabular-nums",
                    sideTab === "objects"
                      ? "bg-card text-foreground shadow-sm"
                      : "text-muted-foreground hover:text-foreground",
                  )}
                >
                  Objects ({isPdf ? pdfRegions.length : docxObjects.length})
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setSideTab("preview");
                    setViewMode("filled");
                  }}
                  className={cn(
                    "rounded px-2 py-1 font-medium transition-colors",
                    sideTab === "preview"
                      ? "bg-card text-foreground shadow-sm"
                      : "text-muted-foreground hover:text-foreground",
                  )}
                >
                  Test values
                </button>
              </div>
              {sideTab === "manage" ? (
                <Button
                  type="button"
                  size="sm"
                  variant="outline"
                  className="h-8 text-xs"
                  onClick={() => addManualField()}
                >
                  <Plus className="h-3.5 w-3.5" />
                  Add
                </Button>
              ) : sideTab === "preview" ? (
                <Button
                  type="button"
                  size="sm"
                  variant="outline"
                  className="h-8 text-xs"
                  disabled={fields.length === 0}
                  onClick={fillSampleValues}
                >
                  Fill sample
                </Button>
              ) : null}
            </div>

            {sideTab === "objects" ? (
              <DocumentObjectsPanel
                isPdf={isPdf}
                loading={loadingObjects}
                docxObjects={docxObjects}
                pdfRegions={pdfRegions}
                fields={fields}
                selectedIndex={selectedIndex}
                pendingObject={pendingImageObject}
                onPendingObjectChange={setPendingImageObject}
                onSelectField={(idx) => {
                  setSelectedIndex(idx);
                  const targetPage = fields[idx]?.position?.page;
                  if (isPdf && targetPage) setActivePage(targetPage);
                  setSideTab("manage");
                }}
                onCreateFromDocxObject={createFieldFromDocxObject}
                onCreateFromPdfRegion={createFieldFromPdfRegion}
                onStartDrawImage={triggerAddImageField}
                onDeleteField={deleteField}
              />
            ) : sideTab === "preview" ? (
              <div className="flex-1 space-y-4 overflow-y-auto p-4">
                <div className="flex items-center justify-between gap-2 text-xs text-muted-foreground">
                  <span>Enter temporary values to test the live filled preview. The original template is never modified.</span>
                  {Object.keys(previewValues).length > 0 && (
                    <button
                      type="button"
                      onClick={() => setPreviewValues({})}
                      className="shrink-0 font-medium text-primary hover:underline"
                    >
                      Clear
                    </button>
                  )}
                </div>
                {(() => {
                  const previewWarnings = collectTextFitWarnings(fields, previewValues);
                  if (previewWarnings.length === 0) return null;
                  return (
                    <div
                      role="status"
                      className="space-y-1 rounded-lg border border-warning/40 bg-warning/10 px-3 py-2 text-[11px] text-warning"
                    >
                      <p className="flex items-center gap-1.5 font-semibold">
                        <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                        <span>
                          {previewWarnings.length} field{previewWarnings.length === 1 ? "" : "s"} exceed boundary limits
                        </span>
                      </p>
                      <ul className="space-y-0.5 pl-5 list-disc">
                        {previewWarnings.map((w) => (
                          <li key={w.key}>
                            <strong className="font-medium">{w.label}:</strong> {w.message}
                          </li>
                        ))}
                      </ul>
                    </div>
                  );
                })()}
                {fields.length === 0 ? (
                  <div className="rounded-lg border border-dashed px-4 py-8 text-center text-xs text-muted-foreground">
                    Add or detect fields first to test live document filling.
                  </div>
                ) : (
                  <div className="space-y-3">
                    {fields.map((field, idx) => (
                      <FieldInput
                        key={field.id ?? `preview-input-${field.key}-${idx}`}
                        field={{
                          key: field.key,
                          label: field.label || field.key,
                          field_type: field.field_type,
                          required: field.required,
                          options: field.options,
                          position: field.position,
                        }}
                        value={previewValues[field.key] ?? ""}
                        onChange={(v) =>
                          setPreviewValues((prev) => ({ ...prev, [field.key]: v }))
                        }
                      />
                    ))}
                  </div>
                )}
              </div>
            ) : (
            <div className="flex-1 space-y-4 overflow-y-auto p-4">
              {panelError && (
                <div
                  role="alert"
                  className="flex items-start gap-2 rounded-lg border border-destructive/40 bg-destructive/10 px-3 py-2.5 text-xs text-destructive"
                >
                  <AlertCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" />
                  <span>{panelError}</span>
                </div>
              )}

              {/* Pending DOCX text-to-placeholder confirmation */}
              {pendingDocxReplace && !isPdf && (
                <div className="space-y-3 rounded-lg border border-primary/40 bg-primary-soft/60 p-3.5 text-xs">
                  <p className="font-semibold text-foreground">
                    Convert text to DOCX placeholder
                  </p>
                  <p className="truncate text-muted-foreground">
                    Target: <span className="font-mono text-foreground">"{pendingDocxReplace.targetText}"</span>
                  </p>
                  <div className="space-y-2">
                    <div>
                      <Label className="text-xs">Label</Label>
                      <Input
                        className="mt-1 h-8 text-xs"
                        value={pendingDocxReplace.label}
                        onChange={(e) =>
                          setPendingDocxReplace((p) => (p ? { ...p, label: e.target.value } : p))
                        }
                      />
                    </div>
                    <div>
                      <Label className="text-xs">Internal field name</Label>
                      <Input
                        className="mt-1 h-8 font-mono text-xs"
                        value={pendingDocxReplace.key}
                        onChange={(e) =>
                          setPendingDocxReplace((p) => (p ? { ...p, key: e.target.value } : p))
                        }
                      />
                    </div>
                    <div className="grid grid-cols-2 gap-2">
                      <div>
                        <Label className="text-xs">Type</Label>
                        <select
                          value={pendingDocxReplace.fieldType}
                          onChange={(e) =>
                            setPendingDocxReplace((p) =>
                              p ? { ...p, fieldType: e.target.value as FieldType } : p,
                            )
                          }
                          className="mt-1 h-8 w-full rounded-md border border-input bg-card px-2 text-xs"
                        >
                          {FIELD_TYPE_OPTIONS.map((opt) => (
                            <option key={opt.value} value={opt.value}>
                              {opt.label}
                            </option>
                          ))}
                        </select>
                      </div>
                      <label className="mt-5 flex cursor-pointer items-center gap-2 text-xs">
                        <Checkbox
                          checked={pendingDocxReplace.required}
                          onCheckedChange={(v) =>
                            setPendingDocxReplace((p) => (p ? { ...p, required: v === true } : p))
                          }
                        />
                        Required
                      </label>
                    </div>
                    <label className="flex cursor-pointer items-center gap-2 text-xs text-muted-foreground">
                      <Checkbox
                        checked={pendingDocxReplace.replaceAll}
                        onCheckedChange={(v) =>
                          setPendingDocxReplace((p) => (p ? { ...p, replaceAll: v === true } : p))
                        }
                      />
                      Replace all identical occurrences
                    </label>
                  </div>
                  <div className="flex justify-end gap-2">
                    <Button
                      type="button"
                      size="sm"
                      variant="ghost"
                      className="h-7 text-xs"
                      disabled={replacingDocx}
                      onClick={() => setPendingDocxReplace(null)}
                    >
                      Cancel
                    </Button>
                    <Button
                      type="button"
                      size="sm"
                      className="h-7 text-xs"
                      disabled={replacingDocx}
                      onClick={handleConfirmDocxReplace}
                    >
                      {replacingDocx ? (
                        <Loader2 className="h-3.5 w-3.5 animate-spin" />
                      ) : (
                        <Check className="h-3.5 w-3.5" />
                      )}
                      Insert {"{{" + slugifyKey(pendingDocxReplace.key) + "}}"}
                    </Button>
                  </div>
                </div>
              )}

              {/* Auto-detection review queue */}
              {suggestions && (
                <div className="space-y-2.5 rounded-lg border bg-muted/40 p-3 text-xs">
                  <div className="flex items-center justify-between">
                    <p className="font-semibold text-foreground">
                      Review detected fields ({suggestions.length})
                    </p>
                    <button
                      type="button"
                      onClick={() => setSuggestions(null)}
                      className="text-muted-foreground hover:text-foreground"
                    >
                      Dismiss
                    </button>
                  </div>
                  <div className="max-h-48 divide-y overflow-y-auto rounded border bg-card">
                    {suggestions.map((s) => {
                      const checked = selectedSuggestionKeys.has(s.key);
                      return (
                        <label
                          key={s.key}
                          className="flex cursor-pointer items-start gap-2.5 px-2.5 py-2 hover:bg-muted/40"
                        >
                          <Checkbox
                            checked={checked}
                            onCheckedChange={() => {
                              setSelectedSuggestionKeys((prev) => {
                                const next = new Set(prev);
                                if (next.has(s.key)) next.delete(s.key);
                                else next.add(s.key);
                                return next;
                              });
                            }}
                            className="mt-0.5"
                          />
                          <div className="min-w-0 flex-1">
                            <p className="font-medium text-foreground">{s.label}</p>
                            <p className="truncate text-muted-foreground">
                              <span className="font-mono">{s.key}</span>
                              <span aria-hidden="true"> · </span>
                              {s.field_type}
                              <span aria-hidden="true"> · </span>
                              {SOURCE_LABELS[s.source]}
                              {s.area && (
                                <>
                                  <span aria-hidden="true"> · </span>
                                  {AREA_LABELS[s.area]}
                                </>
                              )}
                            </p>
                          </div>
                        </label>
                      );
                    })}
                  </div>
                  <Button
                    type="button"
                    size="sm"
                    className="h-7 w-full text-xs"
                    onClick={applyApprovedSuggestions}
                  >
                    Add {selectedSuggestionKeys.size} approved field(s)
                  </Button>
                </div>
              )}

              {/* Field list */}
              {fields.length === 0 ? (
                <div className="rounded-lg border border-dashed px-4 py-8 text-center text-xs text-muted-foreground">
                  No fields configured yet. Use <strong className="text-foreground">Detect fields</strong>,{" "}
                  {isPdf ? (
                    <>switch to <strong className="text-foreground">Place field</strong>,</>
                  ) : (
                    <>highlight text in the document,</>
                  )}{" "}
                  or click <strong className="text-foreground">Add field</strong>.
                </div>
              ) : (
                <ul className="divide-y border-y">
                  {fields.map((field, index) => {
                    const isSelected = selectedIndex === index;
                    const isDup = duplicateKeys.has(field.key.trim());
                    return (
                      <li
                        key={field.id ?? `studio-field-${index}`}
                        onClick={() => {
                          setSelectedIndex(index);
                          if (isPdf && field.position?.page) {
                            setActivePage(field.position.page);
                          }
                        }}
                        className={cn(
                          "cursor-pointer px-2.5 py-2.5 text-xs transition-colors",
                          isSelected ? "bg-primary-soft/80" : "hover:bg-muted/50",
                        )}
                      >
                        <div className="flex items-start justify-between gap-2">
                          <div className="min-w-0">
                            <p className="flex items-center gap-1.5 truncate font-semibold text-foreground">
                              {field.field_type === "image" && (
                                <ImageIcon className="h-3.5 w-3.5 shrink-0 text-primary" />
                              )}
                              <span className="truncate">{field.label || "Untitled field"}</span>
                              {field.required && <span className="text-primary">*</span>}
                            </p>
                            <p className="mt-0.5 truncate text-muted-foreground tabular-nums">
                              <span className={cn("font-mono", isDup && "text-destructive font-semibold")}>
                                {field.key}
                              </span>
                              <span aria-hidden="true"> · </span>
                              <span className="capitalize">{field.field_type}</span>
                              <span aria-hidden="true"> · </span>
                              <span>
                                {field.position?.source_object
                                  ? `Linked (${field.position.source_object.rId})`
                                  : field.origin === "manual"
                                    ? "Manual"
                                    : "Auto"}
                              </span>
                              {isPdf && field.position && (
                                <>
                                  <span aria-hidden="true"> · </span>
                                  <span>P{field.position.page}</span>
                                </>
                              )}
                            </p>
                          </div>
                          <div className="flex items-center gap-0.5 shrink-0">
                            {!isPdf && !field.position?.source_object && (
                              <Button
                                type="button"
                                size="icon"
                                variant="ghost"
                                className="h-7 w-7"
                                title={`Copy {{${field.key}}}`}
                                aria-label={`Copy tag for ${field.key}`}
                                onClick={(e) => {
                                  e.stopPropagation();
                                  void navigator.clipboard?.writeText(`{{${field.key}}}`);
                                  toast.success(`Copied {{${field.key}}}`);
                                }}
                              >
                                <Copy className="h-3.5 w-3.5" />
                              </Button>
                            )}
                            <Button
                              type="button"
                              size="icon"
                              variant="ghost"
                              className="h-7 w-7"
                              aria-label={`Delete ${field.label || field.key}`}
                              onClick={(e) => {
                                e.stopPropagation();
                                deleteField(index);
                              }}
                            >
                              <Trash2 className="h-3.5 w-3.5 text-destructive" />
                            </Button>
                          </div>
                        </div>
                      </li>
                    );
                  })}
                </ul>
              )}

              {/* Selected field editor */}
              {selectedField && selectedIndex !== null && (
                <div className="space-y-3 border-t pt-4">
                  <p className="text-xs font-semibold text-foreground">Edit selected field</p>
                  <div className="space-y-1">
                    <Label htmlFor="studio-label" className="text-xs">
                      Label
                    </Label>
                    <Input
                      id="studio-label"
                      className="h-9 text-sm"
                      value={selectedField.label}
                      onChange={(e) => updateField(selectedIndex, { label: e.target.value })}
                    />
                  </div>
                  <div className="space-y-1">
                    <Label htmlFor="studio-key" className="text-xs">
                      Internal field name
                    </Label>
                    <Input
                      id="studio-key"
                      className={cn(
                        "h-9 font-mono text-xs",
                        duplicateKeys.has(selectedField.key.trim()) && "border-destructive",
                      )}
                      value={selectedField.key}
                      onChange={(e) => updateField(selectedIndex, { key: e.target.value })}
                    />
                    {duplicateKeys.has(selectedField.key.trim()) && (
                      <p className="text-[11px] text-destructive">Duplicate key — must be unique.</p>
                    )}
                  </div>
                  <div className="grid grid-cols-2 gap-3">
                    <div className="space-y-1">
                      <Label htmlFor="studio-type" className="text-xs">
                        Field type
                      </Label>
                      <select
                        id="studio-type"
                        value={selectedField.field_type}
                        onChange={(e) =>
                          updateField(selectedIndex, { field_type: e.target.value as FieldType })
                        }
                        className="h-9 w-full rounded-md border border-input bg-card px-2.5 text-xs text-foreground"
                      >
                        {FIELD_TYPE_OPTIONS.map((opt) => (
                          <option key={opt.value} value={opt.value}>
                            {opt.label}
                          </option>
                        ))}
                      </select>
                    </div>
                    <label className="mt-6 flex cursor-pointer items-center gap-2 text-xs text-foreground">
                      <Checkbox
                        checked={selectedField.required}
                        onCheckedChange={(v) =>
                          updateField(selectedIndex, { required: v === true })
                        }
                      />
                      Required
                    </label>
                  </div>

                  {selectedField.field_type === "select" && (
                    <div className="space-y-1">
                      <Label htmlFor="studio-options" className="text-xs">
                        Dropdown options (comma separated)
                      </Label>
                      <Input
                        id="studio-options"
                        className="h-9 text-xs"
                        value={selectedField.options.join(", ")}
                        placeholder="Option A, Option B"
                        onChange={(e) =>
                          updateField(selectedIndex, {
                            options: e.target.value
                              .split(",")
                              .map((x) => x.trim())
                              .filter(Boolean),
                          })
                        }
                      />
                    </div>
                  )}

                  {selectedField.field_type === "image" && (() => {
                    const cfg = resolveImageConfig(
                      selectedField.position?.image_config ?? {
                        width: selectedField.position?.width,
                        height: selectedField.position?.height,
                      },
                    );
                    const toggleFormat = (fmt: AcceptedImageFormat) => {
                      const exists = cfg.acceptedFormats.includes(fmt);
                      const next = exists
                        ? cfg.acceptedFormats.filter((x) => x !== fmt)
                        : [...cfg.acceptedFormats, fmt];
                      if (next.length === 0) return;
                      updateImageConfig(selectedIndex, { acceptedFormats: next });
                    };
                    const linkedDocxObj = selectedField.position?.source_object
                      ? docxObjects.find(
                          (o) =>
                            o.partName === selectedField.position?.source_object?.partName &&
                            o.rId === selectedField.position?.source_object?.rId,
                        )
                      : undefined;
                    return (
                      <div className="space-y-3 rounded-lg border bg-muted/30 p-3 text-xs">
                        <div className="flex items-center justify-between gap-2">
                          <p className="font-semibold text-foreground">Image field settings</p>
                          {selectedField.position?.source_object && (
                            <span className="text-[10px] font-medium text-primary">
                              Linked · {selectedField.position.source_object.rId}
                            </span>
                          )}
                        </div>
                        {linkedDocxObj && (
                          <div className="flex items-center gap-2.5 rounded border bg-card p-2">
                            <div className="grid h-11 w-11 shrink-0 place-items-center overflow-hidden rounded border bg-white">
                              {linkedDocxObj.previewDataUrl ? (
                                <img
                                  src={linkedDocxObj.previewDataUrl}
                                  alt={selectedField.label}
                                  className="h-full w-full object-contain"
                                />
                              ) : (
                                <ImageIcon className="h-4 w-4 text-slate-400" />
                              )}
                            </div>
                            <div className="min-w-0 text-[11px] text-muted-foreground tabular-nums">
                              <p className="truncate font-medium text-foreground">{linkedDocxObj.name}</p>
                              <p className="truncate">
                                {linkedDocxObj.area} · {linkedDocxObj.placement} · {linkedDocxObj.rId}
                              </p>
                            </div>
                          </div>
                        )}
                        <div className="grid grid-cols-2 gap-2 tabular-nums">
                          <div>
                            <Label className="text-[11px] text-muted-foreground">Width (pt)</Label>
                            <Input
                              type="number"
                              min={20}
                              max={800}
                              className="mt-1 h-8 text-xs"
                              value={Math.round(cfg.width)}
                              onChange={(e) =>
                                updateImageConfig(selectedIndex, {
                                  width: Math.max(20, Math.min(800, Number(e.target.value) || 110)),
                                })
                              }
                            />
                          </div>
                          <div>
                            <Label className="text-[11px] text-muted-foreground">Height (pt)</Label>
                            <Input
                              type="number"
                              min={20}
                              max={800}
                              className="mt-1 h-8 text-xs"
                              value={Math.round(cfg.height)}
                              onChange={(e) =>
                                updateImageConfig(selectedIndex, {
                                  height: Math.max(20, Math.min(800, Number(e.target.value) || 135)),
                                })
                              }
                            />
                          </div>
                        </div>

                        <div className="grid grid-cols-2 gap-2">
                          <div>
                            <Label className="text-[11px] text-muted-foreground">Fit mode</Label>
                            <select
                              value={cfg.fit}
                              onChange={(e) =>
                                updateImageConfig(selectedIndex, {
                                  fit: e.target.value as ImageFitMode,
                                })
                              }
                              className="mt-1 h-8 w-full rounded-md border border-input bg-card px-2 text-xs text-foreground"
                            >
                              <option value="cover">Cover (crop to fill)</option>
                              <option value="contain">Contain (fit whole)</option>
                            </select>
                          </div>
                          <div>
                            <Label className="text-[11px] text-muted-foreground">Alignment</Label>
                            <select
                              value={cfg.align}
                              onChange={(e) =>
                                updateImageConfig(selectedIndex, {
                                  align: e.target.value as ImageAlignment,
                                })
                              }
                              className="mt-1 h-8 w-full rounded-md border border-input bg-card px-2 text-xs text-foreground"
                            >
                              <option value="left">Left</option>
                              <option value="center">Center</option>
                              <option value="right">Right</option>
                            </select>
                          </div>
                        </div>

                        <div>
                          <Label className="text-[11px] text-muted-foreground">Max file size (MB)</Label>
                          <Input
                            type="number"
                            min={0.5}
                            max={20}
                            step={0.5}
                            className="mt-1 h-8 text-xs tabular-nums"
                            value={cfg.maxSizeMb}
                            onChange={(e) =>
                              updateImageConfig(selectedIndex, {
                                maxSizeMb: Math.max(0.5, Math.min(20, Number(e.target.value) || 5)),
                              })
                            }
                          />
                        </div>

                        <div className="space-y-1.5">
                          <Label className="text-[11px] text-muted-foreground">Accepted formats</Label>
                          <div className="flex flex-wrap gap-3">
                            {ALL_IMAGE_FORMATS.map((fmt) => (
                              <label key={fmt.value} className="flex cursor-pointer items-center gap-1.5 text-xs">
                                <Checkbox
                                  checked={cfg.acceptedFormats.includes(fmt.value)}
                                  onCheckedChange={() => toggleFormat(fmt.value)}
                                />
                                {fmt.label}
                              </label>
                            ))}
                          </div>
                        </div>

                        {!isPdf && (
                          <p className="text-[11px] text-muted-foreground">
                            {selectedField.position?.source_object ? (
                              <>
                                Replaces embedded image{" "}
                                <code className="rounded bg-muted px-1 font-mono">
                                  {selectedField.position.source_object.rId}
                                </code>{" "}
                                ({selectedField.position.source_object.placement}) in place. Unrelated images remain untouched.
                              </>
                            ) : (
                              <>
                                Place{" "}
                                <code className="rounded bg-muted px-1 font-mono">
                                  {"{{" + selectedField.key + "}}"}
                                </code>{" "}
                                where this image should appear in your DOCX.
                              </>
                            )}
                          </p>
                        )}
                      </div>
                    );
                  })()}

                  {selectedField.field_type !== "image" &&
                    selectedField.field_type !== "checkbox" && (
                      <TextFitSettingsPanel
                        field={selectedField}
                        isPdf={isPdf}
                        sampleText={previewValues[selectedField.key]}
                        onUpdatePosition={(nextPos) =>
                          updateField(selectedIndex, { position: nextPos })
                        }
                      />
                    )}

                  {isPdf && selectedField.position && (
                    <div className="grid grid-cols-3 gap-2 border-t pt-3 text-xs tabular-nums">
                      <div>
                        <Label className="text-[11px] text-muted-foreground">Page</Label>
                        <Input
                          type="number"
                          min={1}
                          className="mt-1 h-8 text-xs"
                          value={selectedField.position.page}
                          onChange={(e) => {
                            const nextPage = Math.max(1, Number(e.target.value) || 1);
                            updateField(selectedIndex, {
                              position: { ...selectedField.position!, page: nextPage },
                            });
                            setActivePage(nextPage);
                          }}
                        />
                      </div>
                      {selectedField.field_type !== "image" && (
                        <div>
                          <Label className="text-[11px] text-muted-foreground">Font (pt)</Label>
                          <Input
                            type="number"
                            min={7}
                            max={36}
                            className="mt-1 h-8 text-xs"
                            value={selectedField.position.size}
                            onChange={(e) =>
                              updateField(selectedIndex, {
                                position: {
                                  ...selectedField.position!,
                                  size: Math.max(7, Math.min(36, Number(e.target.value) || 11)),
                                },
                              })
                            }
                          />
                        </div>
                      )}
                      <div>
                        <Label className="text-[11px] text-muted-foreground">Origin</Label>
                        <p className="mt-2.5 text-xs font-medium text-foreground">
                          {selectedField.origin === "manual" ? "Manual" : "Auto"}
                        </p>
                      </div>
                    </div>
                  )}
                </div>
              )}
            </div>
            )}
          </aside>
        </div>
      </DialogContent>
    </Dialog>
  );
}
