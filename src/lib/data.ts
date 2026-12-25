import { queryOptions } from "@tanstack/react-query";
import { supabase } from "@/integrations/supabase/client";
import type { FieldDef } from "./generate";
import { resolveFieldType, type PdfPosition } from "./recognition";

export const meQuery = queryOptions({
  queryKey: ["me"],
  staleTime: 60_000,
  queryFn: async () => {
    const { data: { user } } = await supabase.auth.getUser();
    if (!user) return null;
    const [{ data: profile }, { data: roles }] = await Promise.all([
      supabase.from("profiles").select("*").eq("id", user.id).maybeSingle(),
      supabase.from("user_roles").select("role").eq("user_id", user.id),
    ]);
    const isAdmin = !!roles?.some((r) => r.role === "admin") && profile?.status === "active";
    return { user, profile, isAdmin };
  },
});

export async function logActivity(
  action: string,
  entity_type: string,
  entity_id: string | null,
  details: Record<string, unknown> = {},
): Promise<{ error: string | null }> {
  const { error } = await supabase
    .from("activity_logs")
    .insert({ action, entity_type, entity_id, details: details as never });
  if (error) {
    console.error("[Activity Log] Failed to record activity:", error.message);
    return { error: error.message };
  }
  return { error: null };
}

export async function downloadFromStorage(bucket: "templates" | "generated", path: string) {
  const { data, error } = await supabase.storage.from(bucket).download(path);
  if (error || !data) throw new Error(error?.message ?? "Could not download file");
  return data;
}

export async function fetchTemplateFields(templateId: string): Promise<FieldDef[]> {
  const { data, error } = await supabase
    .from("template_fields")
    .select("*")
    .eq("template_id", templateId)
    .order("sort_order");
  if (error) throw error;
  return (data ?? []).map((f) => {
    const position = (f.position as unknown as PdfPosition | null) ?? null;
    return {
      key: f.key,
      label: f.label,
      field_type: resolveFieldType(f.field_type, position),
      required: f.required,
      options: f.options ?? [],
      position,
    };
  });
}

export const settingsQuery = queryOptions({
  queryKey: ["settings"],
  staleTime: 60_000,
  queryFn: async () => {
    const { data, error } = await supabase.from("app_settings").select("*").eq("id", 1).maybeSingle();
    if (error) throw new Error(error.message);
    return data ?? { id: 1, business_name: "AY-LEE INTEGRATED VENTURES", max_upload_mb: 10, updated_at: "" };
  },
});

function isStorageNotFoundError(error: {
  message?: string | undefined;
  statusCode?: string | number | undefined;
  status?: number | undefined;
}): boolean {
  const code = String(error.statusCode ?? error.status ?? "");
  const msg = (error.message ?? "").toLowerCase();
  return code === "404" || msg.includes("not found") || msg.includes("nosuchkey") || msg.includes("does not exist");
}

/** Save a generated file to private storage and record it with confirmed rollback checks. */
export async function saveGeneratedDocument(opts: {
  userId: string;
  templateId: string;
  templateName: string;
  title: string;
  format: "docx" | "pdf";
  blob: Blob;
  data: Record<string, string>;
  batchId?: string;
}) {
  const id = crypto.randomUUID();
  const path = `${opts.userId}/${id}.${opts.format}`;
  const up = await supabase.storage.from("generated").upload(path, opts.blob, { contentType: opts.blob.type });
  if (up.error) throw new Error(up.error.message);

  const { error: docError } = await supabase.from("generated_documents").insert({
    id,
    template_id: opts.templateId,
    template_name: opts.templateName,
    title: opts.title,
    format: opts.format,
    storage_path: path,
    batch_id: opts.batchId ?? null,
    generated_by: opts.userId,
  });
  if (docError) {
    const { data: removedFiles, error: cleanupError } = await supabase.storage.from("generated").remove([path]);
    if (cleanupError) {
      console.error("[Document Save] Failed to clean up orphaned file after DB insert error:", path, cleanupError.message);
      throw new Error(
        `Could not save document record (${docError.message}). Also failed to remove uploaded file (${cleanupError.message}); an orphaned storage file may remain.`,
      );
    }
    if (!removedFiles || removedFiles.length === 0) {
      console.error("[Document Save] Storage cleanup returned empty result after DB insert error:", path);
      throw new Error(
        `Could not save document record (${docError.message}). Uploaded file removal was not confirmed; an orphaned storage file may remain.`,
      );
    }
    throw new Error(docError.message);
  }

  const { error: dataError } = await supabase.from("document_data").insert({
    document_id: id,
    data: opts.data,
  });
  if (dataError) {
    // Attempt compensating rollback and verify both deletions actually affected rows/files.
    // Note: non-admin RLS may deny deletes and return empty arrays without an error object.
    const [dbRollback, storageRollback] = await Promise.all([
      supabase.from("generated_documents").delete().eq("id", id).select("id"),
      supabase.storage.from("generated").remove([path]),
    ]);

    const rollbackIssues: string[] = [];

    if (dbRollback.error) {
      console.error("[Document Save] Failed to roll back generated_documents row:", id, dbRollback.error.message);
      rollbackIssues.push(`database record could not be rolled back (${dbRollback.error.message})`);
    } else if (!dbRollback.data || dbRollback.data.length !== 1) {
      console.error(
        "[Document Save] Database rollback did not confirm deleting 1 row:",
        id,
        dbRollback.data?.length ?? 0,
      );
      rollbackIssues.push(
        `database record deletion was not confirmed (deleted ${dbRollback.data?.length ?? 0} rows); an orphaned database record may remain`,
      );
    }

    if (storageRollback.error) {
      console.error("[Document Save] Failed to roll back storage file:", path, storageRollback.error.message);
      rollbackIssues.push(`stored file could not be removed (${storageRollback.error.message})`);
    } else if (!storageRollback.data || storageRollback.data.length === 0) {
      console.error("[Document Save] Storage rollback returned empty result:", path);
      rollbackIssues.push("stored file removal was not confirmed; an orphaned storage file may remain");
    }

    if (rollbackIssues.length > 0) {
      throw new Error(
        `Document field data failed to save (${dataError.message}). Partial record may remain: ${rollbackIssues.join("; ")}.`,
      );
    }
    throw new Error(`Document field data failed to save (${dataError.message}). Save was rolled back.`);
  }

  return id;
}

export interface DeleteDocumentResult {
  storageRemoved: boolean;
  storageAlreadyMissing: boolean;
}

/**
 * Reliably delete a generated document from Supabase Storage and PostgreSQL.
 * Distinguishes confirmed removal, confirmed missing file (404), and unconfirmed empty results.
 * Never reports success unless required deletions are confirmed.
 */
export async function deleteGeneratedDocument(id: string, path: string): Promise<DeleteDocumentResult> {
  const { data: removedFiles, error: storageError } = await supabase.storage.from("generated").remove([path]);
  let storageStatus: "removed" | "missing";

  if (storageError) {
    if (isStorageNotFoundError(storageError)) {
      storageStatus = "missing";
    } else {
      throw new Error(`Could not delete stored file (${storageError.message}). The database record was kept intact.`);
    }
  } else if (removedFiles && removedFiles.length > 0) {
    storageStatus = "removed";
  } else {
    throw new Error(
      "Could not confirm stored file removal (storage returned an empty result). The database record was kept intact for safe retry.",
    );
  }

  const { data: deletedRows, error: dbError } = await supabase
    .from("generated_documents")
    .delete()
    .eq("id", id)
    .select("id");

  if (dbError) {
    const fileState =
      storageStatus === "missing"
        ? "The stored file was confirmed missing."
        : "The stored file was already removed from storage.";
    throw new Error(`Partial failure: failed to delete database record (${dbError.message}). ${fileState}`);
  }

  if (!deletedRows || deletedRows.length !== 1) {
    const fileState =
      storageStatus === "missing"
        ? "The stored file was confirmed missing."
        : "WARNING: The stored file was already removed from storage.";
    throw new Error(
      `Partial failure: database record deletion was not confirmed (deleted ${deletedRows?.length ?? 0} rows). ${fileState}`,
    );
  }

  return {
    storageRemoved: storageStatus === "removed",
    storageAlreadyMissing: storageStatus === "missing",
  };
}

export function fmtDate(s: string) {
  return new Date(s).toLocaleString("en-GB", {
    day: "2-digit",
    month: "short",
    year: "numeric",
    hour: "2-digit",
    minute: "2-digit",
  });
}
