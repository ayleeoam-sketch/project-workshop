import { queryOptions } from "@tanstack/react-query";
import { z } from "zod";
import { supabase } from "@/integrations/supabase/client";
import { logActivity } from "./data";
import { DOCX_MIME } from "./generate";
import {
  resolveFieldType,
  toDbFieldType,
  type FieldOrigin,
  type FieldType,
  type PdfPosition,
} from "./recognition";

export const PDF_MIME = "application/pdf";
export const MAX_ALLOWED_UPLOAD_MB = 50;

export type TemplateFileType = "docx" | "pdf";
export type TemplateStatus = "draft" | "active" | "archived";

export interface StaffMember {
  id: string;
  full_name: string;
  email: string;
  status: "active" | "suspended";
  role: "admin" | "staff";
}

export interface AdminTemplateRecord {
  id: string;
  name: string;
  description: string;
  file_type: TemplateFileType;
  status: TemplateStatus;
  current_version: number;
  storage_path: string;
  file_name: string;
  extracted_text: string;
  created_by: string | null;
  created_by_name: string;
  created_at: string;
  updated_at: string;
  assigned_user_ids: string[];
  version_count: number;
  field_count: number;
  generated_count: number;
}

export interface TemplateVersionRecord {
  id: string;
  template_id: string;
  version: number;
  storage_path: string;
  file_name: string;
  uploaded_by: string | null;
  uploaded_by_name: string;
  created_at: string;
}

export interface TemplateFieldRecord {
  id?: string | undefined;
  key: string;
  label: string;
  field_type: FieldType;
  required: boolean;
  options: string[];
  sort_order: number;
  origin?: FieldOrigin | undefined;
  placeholder_text?: string | undefined;
  position: PdfPosition | null;
}

export interface TemplateDetailsData {
  versions: TemplateVersionRecord[];
  fields: TemplateFieldRecord[];
  generatedCount: number;
}

export const templateStatusSchema = z.enum(["draft", "active", "archived"]);

export const templateMetaSchema = z.object({
  name: z
    .string()
    .trim()
    .min(1, "Enter a template name.")
    .max(120, "Template name must be at most 120 characters."),
  description: z
    .string()
    .trim()
    .max(1000, "Description must be at most 1,000 characters."),
});

export const templateFieldKeySchema = z
  .string()
  .trim()
  .regex(/^[a-zA-Z][a-zA-Z0-9_]{0,63}$/, "Field keys must start with a letter and use only letters, numbers, or underscores.");

export const templateFieldDraftSchema = z.object({
  key: templateFieldKeySchema,
  label: z
    .string()
    .trim()
    .min(1, "Every field needs a label.")
    .max(120, "Field labels must be at most 120 characters."),
  field_type: z.enum([
    "text",
    "number",
    "date",
    "email",
    "phone",
    "address",
    "select",
    "textarea",
    "checkbox",
    "signature",
    "image",
  ]),
  required: z.boolean(),
  options: z.array(z.string().trim().min(1)).default([]),
  origin: z.enum(["auto", "manual"]).optional(),
  placeholder_text: z.string().max(200).optional(),
  position: z
    .object({
      page: z.number().int().min(1),
      x: z.number().finite(),
      y: z.number().finite(),
      size: z.number().positive(),
      width: z.number().positive().optional(),
      height: z.number().positive().optional(),
      pageWidth: z.number().positive().optional(),
      pageHeight: z.number().positive().optional(),
      source: z.enum(["auto", "manual"]).optional(),
      input_kind: z
        .enum([
          "text",
          "number",
          "date",
          "email",
          "phone",
          "address",
          "select",
          "textarea",
          "checkbox",
          "signature",
          "image",
        ])
        .optional(),
      placeholder_text: z.string().max(200).optional(),
      image_config: z
        .object({
          width: z.number().positive().max(800),
          height: z.number().positive().max(800),
          fit: z.enum(["contain", "cover"]),
          align: z.enum(["left", "center", "right"]),
          maxSizeMb: z.number().positive().max(20),
          acceptedFormats: z.array(z.enum(["jpg", "png", "webp"])).min(1),
        })
        .optional(),
      source_object: z
        .object({
          partName: z.string().trim().min(1).max(200),
          rId: z.string().trim().min(1).max(100),
          mediaPath: z.string().trim().min(1).max(300),
          placement: z.enum(["inline", "floating"]),
        })
        .optional(),
      text_fit: z
        .object({
          smartAuto: z.boolean().optional(),
          mode: z.enum(["auto-fit", "wrap", "wrap-auto-fit", "fixed", "clip"]),
          minFontSize: z.number().positive().max(72),
          maxFontSize: z.number().positive().max(72),
          defaultFontSize: z.number().positive().max(72),
          maxChars: z.number().int().positive().max(10_000).nullable(),
          strictMaxChars: z.boolean(),
          maxLines: z.number().int().positive().max(100).nullable(),
          lineSpacing: z.number().positive().max(3.5),
          wrap: z.boolean(),
          textAlign: z.enum(["left", "center", "right"]),
          verticalAlign: z.enum(["top", "middle", "bottom"]),
          overflow: z.enum(["warn", "clip", "strict"]),
        })
        .optional(),
    })
    .nullable()
    .default(null),
});

export function isStorageNotFoundError(error: {
  message?: string | undefined;
  statusCode?: string | number | undefined;
  status?: number | undefined;
}): boolean {
  const code = String(error.statusCode ?? error.status ?? "");
  const msg = (error.message ?? "").toLowerCase();
  return code === "404" || msg.includes("not found") || msg.includes("nosuchkey") || msg.includes("does not exist");
}

export function detectFileTypeFromName(fileName: string): TemplateFileType | null {
  const lower = fileName.trim().toLowerCase();
  if (lower.endsWith(".docx")) return "docx";
  if (lower.endsWith(".pdf")) return "pdf";
  return null;
}

export function sanitizeTemplateFileName(fileName: string, fileType: TemplateFileType): string {
  const base = fileName.split(/[\\/]/).pop() ?? "template";
  const withoutExt = base.replace(/\.(docx|pdf)$/i, "");
  const cleaned = withoutExt
    .replace(/[^\w.\- ]+/g, "")
    .trim()
    .replace(/\s+/g, "_")
    .replace(/^\.+/, "")
    .slice(0, 80);
  return `${cleaned || "template"}.${fileType}`;
}

/**
 * First folder segment MUST be the template UUID so the hardened storage RLS
 * policy using public.try_cast_uuid((storage.foldername(name))[1]) allows
 * assigned active staff to read authorized active templates.
 */
export function buildTemplateStoragePath(
  templateId: string,
  version: number,
  fileName: string,
  fileType: TemplateFileType,
): string {
  const safeVersion = Math.max(1, Math.floor(version));
  const safeName = sanitizeTemplateFileName(fileName, fileType);
  return `${templateId}/v${safeVersion}/${safeName}`;
}

export function getEffectiveMaxUploadMb(configuredMb: number | undefined): number {
  if (!configuredMb || !Number.isFinite(configuredMb)) return 10;
  return Math.min(MAX_ALLOWED_UPLOAD_MB, Math.max(1, Math.floor(configuredMb)));
}

export function validateTemplateFileSync(
  file: { name: string; type: string; size: number },
  maxUploadMb: number,
): { fileType: TemplateFileType; mimeType: string } {
  const fileType = detectFileTypeFromName(file.name);
  if (!fileType) {
    throw new Error("Only .docx and .pdf template files are supported.");
  }

  const allowedMime = fileType === "docx" ? DOCX_MIME : PDF_MIME;
  const providedMime = file.type.trim().toLowerCase();
  if (providedMime && providedMime !== allowedMime.toLowerCase()) {
    throw new Error(
      fileType === "docx"
        ? "This file does not match a valid Word (.docx) document MIME type."
        : "This file does not match a valid PDF (.pdf) document MIME type.",
    );
  }

  if (file.size <= 0) {
    throw new Error("The selected file is empty.");
  }

  const limitMb = getEffectiveMaxUploadMb(maxUploadMb);
  const maxBytes = limitMb * 1024 * 1024;
  if (file.size > maxBytes) {
    throw new Error(`File exceeds the ${limitMb} MB upload limit.`);
  }

  return { fileType, mimeType: allowedMime };
}

export function verifyFileSignature(buffer: ArrayBuffer, fileType: TemplateFileType): boolean {
  const bytes = new Uint8Array(buffer);
  if (fileType === "pdf") {
    // "%PDF-"
    return (
      bytes.length >= 5 &&
      bytes[0] === 0x25 &&
      bytes[1] === 0x50 &&
      bytes[2] === 0x44 &&
      bytes[3] === 0x46 &&
      bytes[4] === 0x2d
    );
  }
  // DOCX is a ZIP container: PK\x03\x04 or PK\x05\x06
  return (
    bytes.length >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    ((bytes[2] === 0x03 && bytes[3] === 0x04) || (bytes[2] === 0x05 && bytes[3] === 0x06))
  );
}

export async function validateTemplateFile(
  file: File,
  maxUploadMb: number,
): Promise<{ fileType: TemplateFileType; mimeType: string; buffer: ArrayBuffer }> {
  const { fileType, mimeType } = validateTemplateFileSync(file, maxUploadMb);
  const buffer = await file.arrayBuffer();
  if (!verifyFileSignature(buffer, fileType)) {
    throw new Error(
      fileType === "pdf"
        ? "The uploaded file is not a valid PDF document."
        : "The uploaded file is not a valid Word (.docx) document.",
    );
  }
  return { fileType, mimeType, buffer };
}

export function computeAssignmentDiff(currentUserIds: string[], nextUserIds: string[]) {
  const current = new Set(currentUserIds);
  const next = new Set(nextUserIds);
  const toAdd = [...next].filter((id) => !current.has(id));
  const toRemove = [...current].filter((id) => !next.has(id));
  return { toAdd, toRemove };
}

export function formatFileSize(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return "0 B";
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export const adminTemplatesQuery = queryOptions({
  queryKey: ["admin-templates"],
  queryFn: async (): Promise<{ templates: AdminTemplateRecord[]; staff: StaffMember[] }> => {
    const [tplRes, assignRes, verRes, fieldRes, genRes, profRes, roleRes] = await Promise.all([
      supabase.from("templates").select("*").order("updated_at", { ascending: false }),
      supabase.from("template_assignments").select("template_id,user_id"),
      supabase.from("template_versions").select("id,template_id"),
      supabase.from("template_fields").select("id,template_id"),
      supabase.from("generated_documents").select("id,template_id"),
      supabase.from("profiles").select("id,full_name,email,status").order("full_name"),
      supabase.from("user_roles").select("user_id,role"),
    ]);

    const firstError =
      tplRes.error ??
      assignRes.error ??
      verRes.error ??
      fieldRes.error ??
      genRes.error ??
      profRes.error ??
      roleRes.error;
    if (firstError) throw new Error(firstError.message);

    const roleByUser = new Map<string, "admin" | "staff">();
    for (const r of roleRes.data ?? []) {
      const existing = roleByUser.get(r.user_id);
      if (r.role === "admin" || !existing) {
        roleByUser.set(r.user_id, r.role);
      }
    }

    const staff: StaffMember[] = (profRes.data ?? []).map((p) => ({
      id: p.id,
      full_name: p.full_name,
      email: p.email,
      status: p.status === "suspended" ? "suspended" : "active",
      role: roleByUser.get(p.id) ?? "staff",
    }));

    const nameById = new Map<string, string>(
      staff.map((p) => [p.id, p.full_name.trim() || p.email || "Unknown user"]),
    );

    const assignmentsByTpl = new Map<string, string[]>();
    for (const a of assignRes.data ?? []) {
      const list = assignmentsByTpl.get(a.template_id) ?? [];
      list.push(a.user_id);
      assignmentsByTpl.set(a.template_id, list);
    }

    const versionCountByTpl = new Map<string, number>();
    for (const v of verRes.data ?? []) {
      versionCountByTpl.set(v.template_id, (versionCountByTpl.get(v.template_id) ?? 0) + 1);
    }

    const fieldCountByTpl = new Map<string, number>();
    for (const f of fieldRes.data ?? []) {
      fieldCountByTpl.set(f.template_id, (fieldCountByTpl.get(f.template_id) ?? 0) + 1);
    }

    const generatedCountByTpl = new Map<string, number>();
    for (const g of genRes.data ?? []) {
      if (!g.template_id) continue;
      generatedCountByTpl.set(g.template_id, (generatedCountByTpl.get(g.template_id) ?? 0) + 1);
    }

    const templates: AdminTemplateRecord[] = (tplRes.data ?? []).map((t) => ({
      id: t.id,
      name: t.name,
      description: t.description,
      file_type: t.file_type === "pdf" ? "pdf" : "docx",
      status: t.status === "active" ? "active" : t.status === "archived" ? "archived" : "draft",
      current_version: t.current_version,
      storage_path: t.storage_path,
      file_name: t.file_name,
      extracted_text: t.extracted_text,
      created_by: t.created_by,
      created_by_name: t.created_by ? (nameById.get(t.created_by) ?? "Administrator") : "—",
      created_at: t.created_at,
      updated_at: t.updated_at,
      assigned_user_ids: assignmentsByTpl.get(t.id) ?? [],
      version_count: versionCountByTpl.get(t.id) ?? 0,
      field_count: fieldCountByTpl.get(t.id) ?? 0,
      generated_count: generatedCountByTpl.get(t.id) ?? 0,
    }));

    return { templates, staff };
  },
});

export async function fetchTemplateDetails(
  templateId: string,
  staffDirectory: StaffMember[],
): Promise<TemplateDetailsData> {
  const [verRes, fieldRes, genRes] = await Promise.all([
    supabase
      .from("template_versions")
      .select("*")
      .eq("template_id", templateId)
      .order("version", { ascending: false }),
    supabase
      .from("template_fields")
      .select("*")
      .eq("template_id", templateId)
      .order("sort_order", { ascending: true }),
    supabase
      .from("generated_documents")
      .select("id", { count: "exact", head: true })
      .eq("template_id", templateId),
  ]);

  const err = verRes.error ?? fieldRes.error ?? genRes.error;
  if (err) throw new Error(err.message);

  const nameById = new Map(
    staffDirectory.map((s) => [s.id, s.full_name.trim() || s.email || "Administrator"]),
  );

  const versions: TemplateVersionRecord[] = (verRes.data ?? []).map((v) => ({
    id: v.id,
    template_id: v.template_id,
    version: v.version,
    storage_path: v.storage_path,
    file_name: v.file_name,
    uploaded_by: v.uploaded_by,
    uploaded_by_name: v.uploaded_by ? (nameById.get(v.uploaded_by) ?? "Administrator") : "—",
    created_at: v.created_at,
  }));

  const fields: TemplateFieldRecord[] = (fieldRes.data ?? []).map((f) => {
    const pos = (f.position as unknown as PdfPosition | null) ?? null;
    const resolvedType = resolveFieldType(f.field_type, pos);
    return {
      id: f.id,
      key: f.key,
      label: f.label,
      field_type: resolvedType,
      required: f.required,
      options: f.options ?? [],
      sort_order: f.sort_order,
      origin: pos?.source ?? "auto",
      placeholder_text: pos?.placeholder_text,
      position: pos,
    };
  });

  return { versions, fields, generatedCount: genRes.count ?? 0 };
}

async function cleanupUploadedFile(path: string, reason: string): Promise<void> {
  const { data: removed, error: cleanupError } = await supabase.storage.from("templates").remove([path]);
  if (cleanupError) {
    console.error("[Template Storage Cleanup] Failed to remove file:", path, cleanupError.message);
    throw new Error(
      `${reason}. Also failed to remove uploaded file (${cleanupError.message}); an orphaned storage file may remain.`,
    );
  }
  if (!removed || removed.length === 0) {
    console.error("[Template Storage Cleanup] Empty removal result:", path);
    throw new Error(
      `${reason}. Uploaded file removal was not confirmed; an orphaned storage file may remain.`,
    );
  }
}

export async function createTemplateWithVersion(opts: {
  name: string;
  description: string;
  status: "draft" | "active";
  fileName: string;
  fileType: TemplateFileType;
  mimeType: string;
  buffer: ArrayBuffer;
  extractedText: string;
  uploadedBy: string;
  initialFields?: TemplateFieldRecord[] | undefined;
}): Promise<{ id: string; auditError: string | null; fieldsError: string | null }> {
  const parsed = templateMetaSchema.safeParse({ name: opts.name, description: opts.description });
  if (!parsed.success) {
    throw new Error(parsed.error.issues[0]?.message ?? "Invalid template details.");
  }

  const templateId = crypto.randomUUID();
  const safeName = sanitizeTemplateFileName(opts.fileName, opts.fileType);
  const storagePath = buildTemplateStoragePath(templateId, 1, safeName, opts.fileType);

  const blob = new Blob([opts.buffer], { type: opts.mimeType });
  const uploadRes = await supabase.storage.from("templates").upload(storagePath, blob, {
    contentType: opts.mimeType,
    upsert: false,
  });
  if (uploadRes.error) {
    throw new Error(`Could not upload template file: ${uploadRes.error.message}`);
  }

  const { error: tplError } = await supabase.from("templates").insert({
    id: templateId,
    name: parsed.data.name,
    description: parsed.data.description,
    file_type: opts.fileType,
    status: opts.status,
    current_version: 1,
    storage_path: storagePath,
    file_name: safeName,
    extracted_text: opts.extractedText,
    created_by: opts.uploadedBy,
  });

  if (tplError) {
    await cleanupUploadedFile(storagePath, `Could not create template record (${tplError.message})`);
    throw new Error(`Could not create template record: ${tplError.message}`);
  }

  const { error: verError } = await supabase.from("template_versions").insert({
    template_id: templateId,
    version: 1,
    storage_path: storagePath,
    file_name: safeName,
    uploaded_by: opts.uploadedBy,
  });

  if (verError) {
    const [dbRollback, storageRollback] = await Promise.all([
      supabase.from("templates").delete().eq("id", templateId).select("id"),
      supabase.storage.from("templates").remove([storagePath]),
    ]);
    const issues: string[] = [];
    if (dbRollback.error) {
      issues.push(`template record rollback failed (${dbRollback.error.message})`);
    } else if (!dbRollback.data || dbRollback.data.length !== 1) {
      issues.push(`template record deletion was not confirmed (deleted ${dbRollback.data?.length ?? 0} rows)`);
    }
    if (storageRollback.error) {
      issues.push(`file removal failed (${storageRollback.error.message})`);
    } else if (!storageRollback.data || storageRollback.data.length === 0) {
      issues.push("file removal was not confirmed");
    }
    if (issues.length > 0) {
      throw new Error(
        `Could not save template version (${verError.message}). Partial record may remain: ${issues.join("; ")}.`,
      );
    }
    throw new Error(`Could not save template version (${verError.message}). Upload was rolled back.`);
  }

  let fieldsError: string | null = null;
  if (opts.initialFields && opts.initialFields.length > 0) {
    try {
      await saveTemplateFields(templateId, opts.initialFields, false);
    } catch (e) {
      fieldsError = e instanceof Error ? e.message : "Could not save initial detected fields.";
    }
  }

  const audit = await logActivity("Created template", "template", templateId, {
    name: parsed.data.name,
    file_type: opts.fileType,
    file_name: safeName,
    status: opts.status,
  });

  return { id: templateId, auditError: audit.error, fieldsError };
}

export async function uploadTemplateVersion(opts: {
  templateId: string;
  templateName: string;
  currentVersion: number;
  fileName: string;
  fileType: TemplateFileType;
  mimeType: string;
  buffer: ArrayBuffer;
  extractedText: string;
  uploadedBy: string;
}): Promise<{ version: number; storagePath: string; auditError: string | null }> {
  const nextVersion = Math.max(1, opts.currentVersion) + 1;
  const safeName = sanitizeTemplateFileName(opts.fileName, opts.fileType);
  const storagePath = buildTemplateStoragePath(opts.templateId, nextVersion, safeName, opts.fileType);

  const blob = new Blob([opts.buffer], { type: opts.mimeType });
  const uploadRes = await supabase.storage.from("templates").upload(storagePath, blob, {
    contentType: opts.mimeType,
    upsert: false,
  });
  if (uploadRes.error) {
    throw new Error(`Could not upload new version: ${uploadRes.error.message}`);
  }

  const { data: insertedVersion, error: verError } = await supabase
    .from("template_versions")
    .insert({
      template_id: opts.templateId,
      version: nextVersion,
      storage_path: storagePath,
      file_name: safeName,
      uploaded_by: opts.uploadedBy,
    })
    .select("id")
    .single();

  if (verError || !insertedVersion) {
    await cleanupUploadedFile(
      storagePath,
      `Could not save version record (${verError?.message ?? "no row returned"})`,
    );
    throw new Error(`Could not save version record: ${verError?.message ?? "Unknown error"}`);
  }

  const { data: updatedRows, error: tplError } = await supabase
    .from("templates")
    .update({
      current_version: nextVersion,
      storage_path: storagePath,
      file_name: safeName,
      file_type: opts.fileType,
      extracted_text: opts.extractedText,
      updated_at: new Date().toISOString(),
    })
    .eq("id", opts.templateId)
    .select("id");

  if (tplError || !updatedRows || updatedRows.length !== 1) {
    const [verRollback, storageRollback] = await Promise.all([
      supabase.from("template_versions").delete().eq("id", insertedVersion.id).select("id"),
      supabase.storage.from("templates").remove([storagePath]),
    ]);
    const reason = tplError?.message ?? `updated ${updatedRows?.length ?? 0} rows`;
    const issues: string[] = [];
    if (verRollback.error || !verRollback.data || verRollback.data.length !== 1) {
      issues.push("version record rollback was not confirmed");
    }
    if (storageRollback.error || !storageRollback.data || storageRollback.data.length === 0) {
      issues.push("uploaded file removal was not confirmed");
    }
    if (issues.length > 0) {
      throw new Error(`Could not activate new version (${reason}). Partial state may remain: ${issues.join("; ")}.`);
    }
    throw new Error(`Could not activate new version (${reason}). Upload was rolled back.`);
  }

  const audit = await logActivity("Uploaded template version", "template", opts.templateId, {
    name: opts.templateName,
    version: nextVersion,
    file_name: safeName,
    file_type: opts.fileType,
  });

  return { version: nextVersion, storagePath, auditError: audit.error };
}

export async function updateTemplateMetadata(
  id: string,
  input: { name: string; description: string },
): Promise<{ auditError: string | null }> {
  const parsed = templateMetaSchema.safeParse(input);
  if (!parsed.success) {
    throw new Error(parsed.error.issues[0]?.message ?? "Invalid template details.");
  }

  const { data: updatedRows, error } = await supabase
    .from("templates")
    .update({
      name: parsed.data.name,
      description: parsed.data.description,
      updated_at: new Date().toISOString(),
    })
    .eq("id", id)
    .select("id");

  if (error) throw new Error(error.message);
  if (!updatedRows || updatedRows.length !== 1) {
    throw new Error("Template update was not confirmed. Make sure you have administrator permissions.");
  }

  const audit = await logActivity("Updated template", "template", id, {
    name: parsed.data.name,
  });
  return { auditError: audit.error };
}

export async function setTemplateStatus(
  id: string,
  status: TemplateStatus,
  templateName: string,
): Promise<{ auditError: string | null }> {
  const parsed = templateStatusSchema.safeParse(status);
  if (!parsed.success) throw new Error("Invalid template status.");

  const { data: updatedRows, error } = await supabase
    .from("templates")
    .update({ status: parsed.data, updated_at: new Date().toISOString() })
    .eq("id", id)
    .select("id");

  if (error) throw new Error(error.message);
  if (!updatedRows || updatedRows.length !== 1) {
    throw new Error("Template status change was not confirmed.");
  }

  const action =
    parsed.data === "active"
      ? "Activated template"
      : parsed.data === "archived"
        ? "Archived template"
        : "Updated template";

  const audit = await logActivity(action, "template", id, {
    name: templateName,
    status: parsed.data,
  });
  return { auditError: audit.error };
}

export async function saveTemplateAssignments(
  templateId: string,
  templateName: string,
  currentUserIds: string[],
  nextUserIds: string[],
): Promise<{ added: number; removed: number; auditError: string | null }> {
  const { toAdd, toRemove } = computeAssignmentDiff(currentUserIds, nextUserIds);
  if (toAdd.length === 0 && toRemove.length === 0) {
    return { added: 0, removed: 0, auditError: null };
  }

  if (toAdd.length > 0) {
    const { error: addError } = await supabase
      .from("template_assignments")
      .insert(toAdd.map((user_id) => ({ template_id: templateId, user_id })));
    if (addError) throw new Error(`Could not add staff assignments: ${addError.message}`);
  }

  if (toRemove.length > 0) {
    const { error: removeError } = await supabase
      .from("template_assignments")
      .delete()
      .eq("template_id", templateId)
      .in("user_id", toRemove);
    if (removeError) {
      throw new Error(
        toAdd.length > 0
          ? `Added ${toAdd.length} assignment(s), but failed to remove ${toRemove.length}: ${removeError.message}`
          : `Could not remove staff assignments: ${removeError.message}`,
      );
    }
  }

  const audit = await logActivity("Updated template assignments", "template", templateId, {
    name: templateName,
    added: toAdd.length,
    removed: toRemove.length,
    total_assigned: nextUserIds.length,
  });

  return { added: toAdd.length, removed: toRemove.length, auditError: audit.error };
}

export async function saveTemplateFields(
  templateId: string,
  fields: TemplateFieldRecord[],
  writeAudit = true,
): Promise<{ auditError: string | null }> {
  const seenKeys = new Set<string>();
  const validated = fields.map((f, index) => {
    const parsed = templateFieldDraftSchema.safeParse({
      key: f.key,
      label: f.label,
      field_type: f.field_type,
      required: f.required,
      options: f.options,
      origin: f.origin ?? f.position?.source,
      placeholder_text: f.placeholder_text ?? f.position?.placeholder_text,
      position: f.position ?? null,
    });
    if (!parsed.success) {
      throw new Error(parsed.error.issues[0]?.message ?? `Invalid field at row ${index + 1}.`);
    }
    if (seenKeys.has(parsed.data.key)) {
      throw new Error(`Duplicate field key "${parsed.data.key}". Each field key must be unique.`);
    }
    seenKeys.add(parsed.data.key);

    const dbType = toDbFieldType(parsed.data.field_type);
    const origin: FieldOrigin = parsed.data.origin ?? parsed.data.position?.source ?? "auto";
    const needsExtendedKind = dbType !== parsed.data.field_type;
    const rawPlaceholder = parsed.data.placeholder_text ?? parsed.data.position?.placeholder_text;

    const storedPosition: PdfPosition | null = parsed.data.position
      ? {
          ...parsed.data.position,
          source: origin,
          ...(needsExtendedKind ? { input_kind: parsed.data.field_type } : {}),
          ...(rawPlaceholder ? { placeholder_text: rawPlaceholder } : {}),
        }
      : needsExtendedKind || origin === "manual" || rawPlaceholder
        ? {
            page: 1,
            x: 0,
            y: 0,
            size: 11,
            source: origin,
            ...(needsExtendedKind ? { input_kind: parsed.data.field_type } : {}),
            ...(rawPlaceholder ? { placeholder_text: rawPlaceholder } : {}),
          }
        : null;

    const options =
      parsed.data.field_type === "select"
        ? parsed.data.options
        : parsed.data.field_type === "checkbox"
          ? ["Yes", "No"]
          : [];

    return {
      template_id: templateId,
      key: parsed.data.key,
      label: parsed.data.label,
      field_type: dbType,
      required: parsed.data.required,
      options,
      sort_order: index,
      position: storedPosition as never,
    };
  });

  const { data: existingRows, error: existingError } = await supabase
    .from("template_fields")
    .select("id,key")
    .eq("template_id", templateId);
  if (existingError) throw new Error(`Could not load existing fields: ${existingError.message}`);

  if (validated.length > 0) {
    const { error: upsertError } = await supabase
      .from("template_fields")
      .upsert(validated, { onConflict: "template_id,key" });
    if (upsertError) throw new Error(`Could not save template fields: ${upsertError.message}`);
  }

  const removedIds = (existingRows ?? [])
    .filter((row) => !seenKeys.has(row.key))
    .map((row) => row.id);

  if (removedIds.length > 0) {
    const { error: deleteError } = await supabase
      .from("template_fields")
      .delete()
      .eq("template_id", templateId)
      .in("id", removedIds);
    if (deleteError) {
      throw new Error(`Saved updated fields, but could not remove obsolete fields: ${deleteError.message}`);
    }
  }

  if (!writeAudit) return { auditError: null };

  const audit = await logActivity("Updated template fields", "template", templateId, {
    field_count: validated.length,
  });
  return { auditError: audit.error };
}

export interface DeleteTemplateResult {
  storageFilesRemoved: number;
  storageAlreadyMissing: boolean;
  auditError: string | null;
}

/**
 * Deletes every stored version file from private `templates` storage first,
 * verifies removal (or confirmed 404), then deletes the `templates` DB row
 * with .select("id") confirmation.
 */
export async function deleteTemplateCompletely(
  template: Pick<AdminTemplateRecord, "id" | "name" | "storage_path">,
): Promise<DeleteTemplateResult> {
  const { data: versions, error: verQueryError } = await supabase
    .from("template_versions")
    .select("storage_path")
    .eq("template_id", template.id);
  if (verQueryError) {
    throw new Error(`Could not load template version files (${verQueryError.message}). Nothing was deleted.`);
  }

  const uniquePaths = [...new Set([template.storage_path, ...(versions ?? []).map((v) => v.storage_path)].filter(Boolean))];
  let storageAlreadyMissing = false;
  let storageFilesRemoved = 0;

  if (uniquePaths.length > 0) {
    const { data: removedFiles, error: storageError } = await supabase.storage
      .from("templates")
      .remove(uniquePaths);

    if (storageError) {
      if (isStorageNotFoundError(storageError)) {
        storageAlreadyMissing = true;
      } else {
        throw new Error(
          `Could not remove stored template file(s) (${storageError.message}). The database record was kept intact.`,
        );
      }
    } else if (removedFiles && removedFiles.length > 0) {
      storageFilesRemoved = removedFiles.length;
    } else {
      throw new Error(
        "Could not confirm template file removal (storage returned an empty result). The database record was kept intact for safe retry.",
      );
    }
  }

  const { data: deletedRows, error: dbError } = await supabase
    .from("templates")
    .delete()
    .eq("id", template.id)
    .select("id");

  if (dbError) {
    const fileState = storageAlreadyMissing
      ? "Stored files were confirmed missing."
      : `Removed ${storageFilesRemoved} stored file(s) from storage.`;
    throw new Error(`Partial failure: could not delete template record (${dbError.message}). ${fileState}`);
  }

  if (!deletedRows || deletedRows.length !== 1) {
    const fileState = storageAlreadyMissing
      ? "Stored files were confirmed missing."
      : `WARNING: Removed ${storageFilesRemoved} stored file(s) from storage.`;
    throw new Error(
      `Partial failure: template deletion was not confirmed (deleted ${deletedRows?.length ?? 0} rows). ${fileState}`,
    );
  }

  const audit = await logActivity("Deleted template", "template", template.id, {
    name: template.name,
    removed_files: storageFilesRemoved,
    storage_already_missing: storageAlreadyMissing,
  });

  return { storageFilesRemoved, storageAlreadyMissing, auditError: audit.error };
}
