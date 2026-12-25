import { useEffect, useRef, useState } from "react";
import { useQuery, useQueryClient } from "@tanstack/react-query";
import {
  AlertCircle,
  Download,
  LayoutPanelLeft,
  Loader2,
  Plus,
  RefreshCw,
  Trash2,
  Upload,
  UserMinus,
  Users,
} from "lucide-react";
import { toast } from "sonner";
import { Button } from "@/components/ui/button";
import { Checkbox } from "@/components/ui/checkbox";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import {
  Sheet,
  SheetContent,
  SheetDescription,
  SheetHeader,
  SheetTitle,
} from "@/components/ui/sheet";
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs";
import { downloadFromStorage, fmtDate } from "@/lib/data";
import { downloadBlob } from "@/lib/generate";
import { analyseDocx, analysePdf, FIELD_TYPE_OPTIONS, slugifyKey, type FieldType } from "@/lib/recognition";
import {
  fetchTemplateDetails,
  getEffectiveMaxUploadMb,
  saveTemplateAssignments,
  saveTemplateFields,
  uploadTemplateVersion,
  validateTemplateFile,
  type AdminTemplateRecord,
  type StaffMember,
  type TemplateFieldRecord,
} from "@/lib/templates";

interface TemplateDetailsDrawerProps {
  template: AdminTemplateRecord | null;
  staff: StaffMember[];
  userId: string;
  maxUploadMb: number;
  onOpenChange: (open: boolean) => void;
  onOpenAssign: (template: AdminTemplateRecord) => void;
  onOpenFieldStudio: (template: AdminTemplateRecord) => void;
  onMutated: () => void;
}

const STATUS_LABEL: Record<AdminTemplateRecord["status"], string> = {
  active: "Active",
  draft: "Draft",
  archived: "Archived",
};

const STATUS_CLASS: Record<AdminTemplateRecord["status"], string> = {
  active: "text-success",
  draft: "text-warning",
  archived: "text-muted-foreground",
};

export function TemplateDetailsDrawer({
  template,
  staff,
  userId,
  maxUploadMb,
  onOpenChange,
  onOpenAssign,
  onOpenFieldStudio,
  onMutated,
}: TemplateDetailsDrawerProps) {
  const qc = useQueryClient();
  const versionInputRef = useRef<HTMLInputElement>(null);
  const [downloadingPath, setDownloadingPath] = useState<string | null>(null);
  const [uploadingVersion, setUploadingVersion] = useState(false);
  const [removingUserId, setRemovingUserId] = useState<string | null>(null);
  const [analyzing, setAnalyzing] = useState(false);
  const [savingFields, setSavingFields] = useState(false);
  const [fieldDrafts, setFieldDrafts] = useState<TemplateFieldRecord[]>([]);
  const [fieldsDirty, setFieldsDirty] = useState(false);
  const [fieldError, setFieldError] = useState<string | null>(null);

  const effectiveLimitMb = getEffectiveMaxUploadMb(maxUploadMb);

  const detailsQuery = useQuery({
    queryKey: ["admin-template-details", template?.id, template?.current_version],
    enabled: !!template,
    queryFn: () => fetchTemplateDetails(template!.id, staff),
  });

  useEffect(() => {
    if (detailsQuery.data) {
      setFieldDrafts(detailsQuery.data.fields);
      setFieldsDirty(false);
      setFieldError(null);
    }
  }, [detailsQuery.data, template?.id]);

  const assignedMembers = template
    ? staff.filter((s) => template.assigned_user_ids.includes(s.id))
    : [];

  async function handleDownload(path: string, fileName: string) {
    setDownloadingPath(path);
    try {
      const blob = await downloadFromStorage("templates", path);
      downloadBlob(blob, fileName);
    } catch (e) {
      toast.error(e instanceof Error ? e.message : "Could not download template file.");
    } finally {
      setDownloadingPath(null);
    }
  }

  async function handleRemoveAssignment(targetUserId: string, label: string) {
    if (!template) return;
    setRemovingUserId(targetUserId);
    try {
      const nextIds = template.assigned_user_ids.filter((id) => id !== targetUserId);
      const result = await saveTemplateAssignments(
        template.id,
        template.name,
        template.assigned_user_ids,
        nextIds,
      );
      if (result.auditError) {
        toast.warning(`Removed ${label}, but activity logging failed.`);
      } else {
        toast.success(`Removed ${label} from template`);
      }
      onMutated();
    } catch (e) {
      toast.error(e instanceof Error ? e.message : "Could not remove assignment.");
    } finally {
      setRemovingUserId(null);
    }
  }

  async function handleUploadVersion(file: File) {
    if (!template) return;
    setUploadingVersion(true);
    try {
      const validated = await validateTemplateFile(file, effectiveLimitMb);
      let extractedText = "";
      try {
        if (validated.fileType === "docx") {
          extractedText = (await analyseDocx(validated.buffer.slice(0))).text;
        } else {
          extractedText = (await analysePdf(validated.buffer.slice(0))).text;
        }
      } catch (analysisErr) {
        console.warn("[Template Version] Text analysis skipped:", analysisErr);
      }

      const result = await uploadTemplateVersion({
        templateId: template.id,
        templateName: template.name,
        currentVersion: template.current_version,
        fileName: file.name,
        fileType: validated.fileType,
        mimeType: validated.mimeType,
        buffer: validated.buffer,
        extractedText,
        uploadedBy: userId,
      });

      if (result.auditError) {
        toast.warning(`Uploaded version ${result.version}, but activity logging failed.`);
      } else {
        toast.success(`Uploaded version ${result.version}`);
      }

      await qc.invalidateQueries({ queryKey: ["admin-template-details", template.id] });
      onMutated();
    } catch (e) {
      toast.error(e instanceof Error ? e.message : "Could not upload new version.");
    } finally {
      setUploadingVersion(false);
      if (versionInputRef.current) versionInputRef.current.value = "";
    }
  }

  async function handleReanalyze() {
    if (!template) return;
    setAnalyzing(true);
    setFieldError(null);
    try {
      const blob = await downloadFromStorage("templates", template.storage_path);
      const buffer = await blob.arrayBuffer();
      const res =
        template.file_type === "docx"
          ? await analyseDocx(buffer)
          : await analysePdf(buffer);

      if (res.suggestions.length === 0) {
        toast.info(
          template.file_type === "pdf" && "scanned" in res && res.scanned
            ? "No selectable text found in this PDF. You can add fields manually."
            : "No placeholders or matching labels were detected in this file.",
        );
        return;
      }

      const existingKeys = new Set(fieldDrafts.map((f) => f.key));
      const newFields: TemplateFieldRecord[] = [];
      for (const s of res.suggestions) {
        if (existingKeys.has(s.key)) continue;
        newFields.push({
          key: s.key,
          label: s.label,
          field_type: s.field_type,
          required: s.source === "placeholder",
          options: [],
          sort_order: fieldDrafts.length + newFields.length,
          position: s.position ?? null,
        });
      }

      if (newFields.length === 0) {
        toast.info("All detected fields are already listed.");
        return;
      }

      setFieldDrafts((prev) => [...prev, ...newFields]);
      setFieldsDirty(true);
      toast.success(`Added ${newFields.length} suggested field(s) — review and click Save fields.`);
    } catch (e) {
      setFieldError(e instanceof Error ? e.message : "Could not analyze template file.");
    } finally {
      setAnalyzing(false);
    }
  }

  function addBlankField() {
    setFieldDrafts((prev) => [
      ...prev,
      {
        key: `field_${prev.length + 1}`,
        label: "",
        field_type: "text",
        required: false,
        options: [],
        sort_order: prev.length,
        position: null,
      },
    ]);
    setFieldsDirty(true);
  }

  function updateField(index: number, patch: Partial<TemplateFieldRecord>) {
    setFieldDrafts((prev) =>
      prev.map((f, i) => (i === index ? { ...f, ...patch } : f)),
    );
    setFieldsDirty(true);
  }

  function removeField(index: number) {
    setFieldDrafts((prev) => prev.filter((_, i) => i !== index));
    setFieldsDirty(true);
  }

  async function handleSaveFields() {
    if (!template) return;
    setFieldError(null);
    setSavingFields(true);
    try {
      const result = await saveTemplateFields(template.id, fieldDrafts);
      setFieldsDirty(false);
      if (result.auditError) {
        toast.warning("Fields saved, but activity logging failed.");
      } else {
        toast.success("Template fields saved");
      }
      await qc.invalidateQueries({ queryKey: ["admin-template-details", template.id] });
      onMutated();
    } catch (e) {
      setFieldError(e instanceof Error ? e.message : "Could not save fields.");
    } finally {
      setSavingFields(false);
    }
  }

  return (
    <Sheet open={!!template} onOpenChange={onOpenChange}>
      <SheetContent className="flex w-full flex-col gap-0 overflow-y-auto p-0 sm:max-w-xl">
        {template && (
          <>
            <SheetHeader className="border-b px-6 py-5 pr-12">
              <div className="flex flex-wrap items-center gap-2 text-xs text-muted-foreground tabular-nums">
                <span className={`font-semibold ${STATUS_CLASS[template.status]}`}>
                  {STATUS_LABEL[template.status]}
                </span>
                <span aria-hidden="true">·</span>
                <span>{template.file_type.toUpperCase()}</span>
                <span aria-hidden="true">·</span>
                <span>Version {template.current_version}</span>
              </div>
              <SheetTitle className="text-left text-xl">{template.name}</SheetTitle>
              <SheetDescription className="text-left">
                {template.description || "No description provided."}
              </SheetDescription>
            </SheetHeader>

            <div className="flex-1 px-6 py-5">
              <Tabs defaultValue="overview" className="w-full">
                <TabsList className="grid w-full grid-cols-3">
                  <TabsTrigger value="overview">Overview</TabsTrigger>
                  <TabsTrigger value="versions" className="tabular-nums">
                    Versions ({detailsQuery.data?.versions.length ?? template.version_count})
                  </TabsTrigger>
                  <TabsTrigger value="fields" className="tabular-nums">
                    Fields ({fieldDrafts.length || template.field_count})
                  </TabsTrigger>
                </TabsList>

                <TabsContent value="overview" className="mt-5 space-y-6">
                  <div className="flex flex-wrap gap-2">
                    <Button
                      size="sm"
                      variant="outline"
                      disabled={downloadingPath === template.storage_path}
                      onClick={() => handleDownload(template.storage_path, template.file_name)}
                    >
                      {downloadingPath === template.storage_path ? (
                        <Loader2 className="h-4 w-4 animate-spin" />
                      ) : (
                        <Download className="h-4 w-4" />
                      )}
                      Download current file
                    </Button>
                    <Button
                      size="sm"
                      variant="outline"
                      onClick={() => onOpenAssign(template)}
                    >
                      <Users className="h-4 w-4" />
                      Manage assignments
                    </Button>
                    <Button
                      size="sm"
                      onClick={() => onOpenFieldStudio(template)}
                    >
                      <LayoutPanelLeft className="h-4 w-4" />
                      Open Field Studio
                    </Button>
                  </div>

                  <dl className="divide-y border-y text-sm">
                    <div className="flex items-center justify-between gap-4 py-3">
                      <dt className="text-muted-foreground">Stored file</dt>
                      <dd className="truncate font-medium text-foreground">{template.file_name}</dd>
                    </div>
                    <div className="flex items-center justify-between gap-4 py-3">
                      <dt className="text-muted-foreground">Uploaded by</dt>
                      <dd className="font-medium text-foreground">{template.created_by_name}</dd>
                    </div>
                    <div className="flex items-center justify-between gap-4 py-3">
                      <dt className="text-muted-foreground">Created</dt>
                      <dd className="tabular-nums text-foreground">{fmtDate(template.created_at)}</dd>
                    </div>
                    <div className="flex items-center justify-between gap-4 py-3">
                      <dt className="text-muted-foreground">Last updated</dt>
                      <dd className="tabular-nums text-foreground">{fmtDate(template.updated_at)}</dd>
                    </div>
                    <div className="flex items-center justify-between gap-4 py-3">
                      <dt className="text-muted-foreground">Documents generated</dt>
                      <dd className="tabular-nums font-medium text-foreground">
                        {detailsQuery.data?.generatedCount ?? template.generated_count}
                      </dd>
                    </div>
                  </dl>

                  <div className="space-y-3">
                    <div className="flex items-center justify-between">
                      <h3 className="text-sm font-semibold text-foreground tabular-nums">
                        Assigned staff ({assignedMembers.length})
                      </h3>
                      <button
                        type="button"
                        onClick={() => onOpenAssign(template)}
                        className="text-xs font-medium text-primary hover:underline"
                      >
                        Edit list
                      </button>
                    </div>

                    {assignedMembers.length === 0 ? (
                      <p className="text-sm text-muted-foreground">
                        No staff members assigned yet. Only administrators can access this template.
                      </p>
                    ) : (
                      <ul className="divide-y border-y">
                        {assignedMembers.map((member) => {
                          const displayName = member.full_name.trim() || member.email;
                          return (
                            <li
                              key={member.id}
                              className="flex items-center justify-between gap-3 py-2.5 text-sm"
                            >
                              <div className="min-w-0">
                                <p className="truncate font-medium text-foreground">{displayName}</p>
                                <p className="truncate text-xs text-muted-foreground">
                                  {member.email}
                                  {member.status === "suspended" && (
                                    <>
                                      <span aria-hidden="true"> · </span>
                                      <span className="text-destructive">Suspended</span>
                                    </>
                                  )}
                                </p>
                              </div>
                              <Button
                                type="button"
                                size="sm"
                                variant="ghost"
                                disabled={removingUserId === member.id}
                                onClick={() => handleRemoveAssignment(member.id, displayName)}
                                aria-label={`Remove ${displayName}`}
                              >
                                {removingUserId === member.id ? (
                                  <Loader2 className="h-4 w-4 animate-spin" />
                                ) : (
                                  <UserMinus className="h-4 w-4" />
                                )}
                                Remove
                              </Button>
                            </li>
                          );
                        })}
                      </ul>
                    )}
                  </div>
                </TabsContent>

                <TabsContent value="versions" className="mt-5 space-y-5">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div>
                      <p className="text-sm font-medium text-foreground">File versions</p>
                      <p className="text-xs text-muted-foreground tabular-nums">
                        Upload a revised .docx or .pdf (max {effectiveLimitMb} MB).
                      </p>
                    </div>
                    <div>
                      <input
                        ref={versionInputRef}
                        type="file"
                        accept=".docx,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        className="sr-only"
                        id="template-version-file-input"
                        onChange={(e) => {
                          const file = e.target.files?.[0];
                          if (file) void handleUploadVersion(file);
                        }}
                      />
                      <Button
                        type="button"
                        size="sm"
                        disabled={uploadingVersion}
                        onClick={() => versionInputRef.current?.click()}
                      >
                        {uploadingVersion ? (
                          <Loader2 className="h-4 w-4 animate-spin" />
                        ) : (
                          <Upload className="h-4 w-4" />
                        )}
                        Upload new version
                      </Button>
                    </div>
                  </div>

                  {detailsQuery.isLoading ? (
                    <div className="space-y-3 py-4">
                      <div className="h-12 animate-pulse rounded-md bg-muted" />
                      <div className="h-12 animate-pulse rounded-md bg-muted" />
                    </div>
                  ) : detailsQuery.error ? (
                    <div className="rounded-lg border border-destructive/40 bg-destructive/10 px-3.5 py-2.5 text-sm text-destructive">
                      Failed to load versions: {detailsQuery.error.message}
                    </div>
                  ) : (detailsQuery.data?.versions.length ?? 0) === 0 ? (
                    <p className="py-6 text-center text-sm text-muted-foreground">
                      No version history records found.
                    </p>
                  ) : (
                    <ul className="divide-y border-y">
                      {detailsQuery.data!.versions.map((v) => {
                        const isCurrent = v.version === template.current_version;
                        return (
                          <li
                            key={v.id}
                            className="flex items-center justify-between gap-3 py-3 text-sm"
                          >
                            <div className="min-w-0">
                              <p className="truncate font-medium text-foreground tabular-nums">
                                Version {v.version}
                                {isCurrent && (
                                  <span className="ml-2 text-xs font-normal text-success">
                                    Current
                                  </span>
                                )}
                              </p>
                              <p className="truncate text-xs text-muted-foreground tabular-nums">
                                {v.file_name}
                                <span aria-hidden="true"> · </span>
                                {v.uploaded_by_name}
                                <span aria-hidden="true"> · </span>
                                {fmtDate(v.created_at)}
                              </p>
                            </div>
                            <Button
                              type="button"
                              size="sm"
                              variant="outline"
                              disabled={downloadingPath === v.storage_path}
                              onClick={() => handleDownload(v.storage_path, v.file_name)}
                            >
                              {downloadingPath === v.storage_path ? (
                                <Loader2 className="h-4 w-4 animate-spin" />
                              ) : (
                                <Download className="h-4 w-4" />
                              )}
                              Download
                            </Button>
                          </li>
                        );
                      })}
                    </ul>
                  )}
                </TabsContent>

                <TabsContent value="fields" className="mt-5 space-y-4">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <p className="text-xs text-muted-foreground">
                      Fields define the form inputs shown in Document Generator and Bulk Generator.
                    </p>
                    <div className="flex flex-wrap items-center gap-2">
                      <Button
                        type="button"
                        size="sm"
                        onClick={() => onOpenFieldStudio(template)}
                      >
                        <LayoutPanelLeft className="h-4 w-4" />
                        Visual editor
                      </Button>
                      <Button
                        type="button"
                        size="sm"
                        variant="outline"
                        disabled={analyzing}
                        onClick={handleReanalyze}
                      >
                        {analyzing ? (
                          <Loader2 className="h-4 w-4 animate-spin" />
                        ) : (
                          <RefreshCw className="h-4 w-4" />
                        )}
                        Detect fields
                      </Button>
                      <Button type="button" size="sm" variant="outline" onClick={addBlankField}>
                        <Plus className="h-4 w-4" />
                        Add field
                      </Button>
                    </div>
                  </div>

                  {fieldError && (
                    <div
                      role="alert"
                      className="flex items-start gap-2.5 rounded-lg border border-destructive/40 bg-destructive/10 px-3.5 py-2.5 text-sm text-destructive"
                    >
                      <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
                      <span>{fieldError}</span>
                    </div>
                  )}

                  {detailsQuery.isLoading ? (
                    <div className="space-y-3 py-4">
                      <div className="h-16 animate-pulse rounded-md bg-muted" />
                      <div className="h-16 animate-pulse rounded-md bg-muted" />
                    </div>
                  ) : detailsQuery.error ? (
                    <div className="rounded-lg border border-destructive/40 bg-destructive/10 px-3.5 py-2.5 text-sm text-destructive">
                      Failed to load fields: {detailsQuery.error.message}
                    </div>
                  ) : fieldDrafts.length === 0 ? (
                    <div className="rounded-lg border border-dashed px-4 py-8 text-center text-sm text-muted-foreground">
                      No fields configured yet. Click <span className="font-medium text-foreground">Detect fields</span> or <span className="font-medium text-foreground">Add field</span> to get started.
                    </div>
                  ) : (
                    <div className="divide-y border-y">
                      {fieldDrafts.map((field, index) => (
                        <div key={field.id ?? `draft-${index}`} className="space-y-3 py-3.5">
                          <div className="grid gap-3 sm:grid-cols-2">
                            <div className="space-y-1">
                              <Label htmlFor={`field-label-${index}`} className="text-xs">
                                Label
                              </Label>
                              <Input
                                id={`field-label-${index}`}
                                value={field.label}
                                placeholder="e.g. Full name"
                                onChange={(e) => {
                                  const nextLabel = e.target.value;
                                  updateField(index, {
                                    label: nextLabel,
                                    ...(!field.id && field.key.startsWith("field_")
                                      ? { key: slugifyKey(nextLabel) }
                                      : {}),
                                  });
                                }}
                              />
                            </div>
                            <div className="space-y-1">
                              <Label htmlFor={`field-key-${index}`} className="text-xs">
                                Key
                              </Label>
                              <Input
                                id={`field-key-${index}`}
                                value={field.key}
                                className="font-mono text-xs"
                                placeholder="full_name"
                                onChange={(e) => updateField(index, { key: e.target.value })}
                              />
                            </div>
                          </div>

                          <div className="flex flex-wrap items-center justify-between gap-3">
                            <div className="flex items-center gap-3">
                              <select
                                aria-label={`Field type for ${field.label || field.key}`}
                                value={field.field_type}
                                onChange={(e) =>
                                  updateField(index, { field_type: e.target.value as FieldType })
                                }
                                className="h-9 rounded-md border border-input bg-card px-2.5 text-xs text-foreground"
                              >
                                {FIELD_TYPE_OPTIONS.map((opt) => (
                                  <option key={opt.value} value={opt.value}>
                                    {opt.label}
                                  </option>
                                ))}
                              </select>
                              <label className="flex cursor-pointer items-center gap-2 text-xs text-muted-foreground">
                                <Checkbox
                                  checked={field.required}
                                  onCheckedChange={(v) =>
                                    updateField(index, { required: v === true })
                                  }
                                />
                                Required
                              </label>
                              <span className="text-xs text-muted-foreground">
                                {field.origin === "manual" ? "Manual" : "Auto"}
                              </span>
                            </div>
                            <Button
                              type="button"
                              size="sm"
                              variant="ghost"
                              aria-label={`Delete field ${field.label || field.key}`}
                              onClick={() => removeField(index)}
                            >
                              <Trash2 className="h-4 w-4 text-destructive" />
                            </Button>
                          </div>

                          {field.field_type === "select" && (
                            <div className="space-y-1">
                              <Label htmlFor={`field-opts-${index}`} className="text-xs">
                                Dropdown options (comma separated)
                              </Label>
                              <Input
                                id={`field-opts-${index}`}
                                value={field.options.join(", ")}
                                placeholder="Option A, Option B, Option C"
                                onChange={(e) =>
                                  updateField(index, {
                                    options: e.target.value
                                      .split(",")
                                      .map((item) => item.trim())
                                      .filter(Boolean),
                                  })
                                }
                              />
                            </div>
                          )}
                        </div>
                      ))}
                    </div>
                  )}

                  <div className="flex justify-end pt-1">
                    <Button
                      type="button"
                      disabled={savingFields || (!fieldsDirty && fieldDrafts.length > 0)}
                      onClick={handleSaveFields}
                    >
                      {savingFields ? (
                        <>
                          <Loader2 className="h-4 w-4 animate-spin" />
                          Saving fields…
                        </>
                      ) : (
                        "Save fields"
                      )}
                    </Button>
                  </div>
                </TabsContent>
              </Tabs>
            </div>
          </>
        )}
      </SheetContent>
    </Sheet>
  );
}
