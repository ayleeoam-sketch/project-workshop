import { beforeEach, describe, expect, it, vi } from "vitest";

const { storageUploadMock, storageRemoveMock, storageDownloadMock, fromMock } = vi.hoisted(() => ({
  storageUploadMock: vi.fn(),
  storageRemoveMock: vi.fn(),
  storageDownloadMock: vi.fn(),
  fromMock: vi.fn(),
}));

vi.mock("@/integrations/supabase/client", () => ({
  supabase: {
    storage: {
      from: () => ({
        upload: storageUploadMock,
        remove: storageRemoveMock,
        download: storageDownloadMock,
      }),
    },
    from: fromMock,
  },
}));

import { DOCX_MIME } from "@/lib/generate";
import {
  buildTemplateStoragePath,
  computeAssignmentDiff,
  createTemplateWithVersion,
  deleteTemplateCompletely,
  PDF_MIME,
  sanitizeTemplateFileName,
  saveTemplateAssignments,
  saveTemplateFields,
  setTemplateStatus,
  templateFieldDraftSchema,
  templateMetaSchema,
  validateTemplateFileSync,
  verifyFileSignature,
} from "@/lib/templates";

const TPL_ID = "aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee";
const USER_ID = "11111111-2222-4333-8444-555555555555";

function makePdfBuffer(): ArrayBuffer {
  return new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x37]).buffer;
}

function makeDocxBuffer(): ArrayBuffer {
  return new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x14, 0x00]).buffer;
}

describe("Template Manager validation & path helpers", () => {
  it("builds UUID-prefixed storage paths compatible with hardened storage RLS", () => {
    const path = buildTemplateStoragePath(TPL_ID, 2, "../../Offer Letter (Final).docx", "docx");
    expect(path).toBe(`${TPL_ID}/v2/Offer_Letter_Final.docx`);
    expect(path.startsWith(`${TPL_ID}/`)).toBe(true);
  });

  it("sanitizes unsafe filenames and guarantees the expected extension", () => {
    expect(sanitizeTemplateFileName("folder/sub/..secret?.pdf", "pdf")).toBe("secret.pdf");
    expect(sanitizeTemplateFileName("///", "docx")).toBe("template.docx");
  });

  it("validates allowed template file extensions, MIME types, and dynamic size limits", () => {
    expect(validateTemplateFileSync({ name: "letter.docx", type: DOCX_MIME, size: 1024 }, 10)).toEqual({
      fileType: "docx",
      mimeType: DOCX_MIME,
    });
    expect(validateTemplateFileSync({ name: "form.pdf", type: PDF_MIME, size: 1024 }, 10)).toEqual({
      fileType: "pdf",
      mimeType: PDF_MIME,
    });
    expect(validateTemplateFileSync({ name: "letter.docx", type: "", size: 1024 }, 10).fileType).toBe("docx");

    expect(() => validateTemplateFileSync({ name: "script.exe", type: "application/octet-stream", size: 100 }, 10)).toThrow(
      /Only \.docx and \.pdf/,
    );
    expect(() => validateTemplateFileSync({ name: "fake.pdf", type: "text/plain", size: 100 }, 10)).toThrow(
      /MIME type/,
    );
    expect(() => validateTemplateFileSync({ name: "empty.pdf", type: PDF_MIME, size: 0 }, 10)).toThrow(/empty/);
    expect(() =>
      validateTemplateFileSync({ name: "huge.pdf", type: PDF_MIME, size: 11 * 1024 * 1024 }, 10),
    ).toThrow(/10 MB/);
    expect(() =>
      validateTemplateFileSync({ name: "over50.pdf", type: PDF_MIME, size: 51 * 1024 * 1024 }, 100),
    ).toThrow(/50 MB/);
  });

  it("verifies magic-byte signatures for PDF and DOCX files", () => {
    expect(verifyFileSignature(makePdfBuffer(), "pdf")).toBe(true);
    expect(verifyFileSignature(makeDocxBuffer(), "pdf")).toBe(false);
    expect(verifyFileSignature(makeDocxBuffer(), "docx")).toBe(true);
    expect(verifyFileSignature(makePdfBuffer(), "docx")).toBe(false);
  });

  it("computes deduplicated assignment diffs cleanly", () => {
    expect(computeAssignmentDiff(["u1", "u2"], ["u2", "u3", "u3"])).toEqual({
      toAdd: ["u3"],
      toRemove: ["u1"],
    });
  });

  it("validates metadata and field draft schemas", () => {
    expect(templateMetaSchema.safeParse({ name: "  ", description: "" }).success).toBe(false);
    expect(templateMetaSchema.safeParse({ name: "Offer Letter", description: "Standard letter" }).success).toBe(true);
    expect(
      templateFieldDraftSchema.safeParse({
        key: "1bad-key",
        label: "Bad",
        field_type: "text",
        required: false,
      }).success,
    ).toBe(false);
    expect(
      templateFieldDraftSchema.safeParse({
        key: "full_name",
        label: "Full name",
        field_type: "text",
        required: true,
      }).success,
    ).toBe(true);
  });
});

describe("Template Manager storage & DB lifecycle", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.spyOn(console, "error").mockImplementation(() => {});
  });

  it("rolls back uploaded storage file when templates insert fails", async () => {
    storageUploadMock.mockResolvedValue({ data: { path: "x" }, error: null });
    storageRemoveMock.mockResolvedValue({ data: [{ name: "x" }], error: null });
    fromMock.mockImplementation((table: string) => {
      if (table === "templates") {
        return { insert: vi.fn().mockResolvedValue({ error: { message: "RLS denied" } }) };
      }
      throw new Error(`Unexpected table: ${table}`);
    });

    await expect(
      createTemplateWithVersion({
        name: "Clearance",
        description: "",
        status: "draft",
        fileName: "clearance.pdf",
        fileType: "pdf",
        mimeType: PDF_MIME,
        buffer: makePdfBuffer(),
        extractedText: "",
        uploadedBy: USER_ID,
      }),
    ).rejects.toThrow("Could not create template record: RLS denied");
    expect(storageRemoveMock).toHaveBeenCalledTimes(1);
  });

  it("surfaces orphaned storage warning when cleanup returns empty array", async () => {
    storageUploadMock.mockResolvedValue({ data: { path: "x" }, error: null });
    storageRemoveMock.mockResolvedValue({ data: [], error: null });
    fromMock.mockImplementation(() => ({
      insert: vi.fn().mockResolvedValue({ error: { message: "DB error" } }),
    }));

    await expect(
      createTemplateWithVersion({
        name: "Clearance",
        description: "",
        status: "draft",
        fileName: "clearance.pdf",
        fileType: "pdf",
        mimeType: PDF_MIME,
        buffer: makePdfBuffer(),
        extractedText: "",
        uploadedBy: USER_ID,
      }),
    ).rejects.toThrow(/orphaned storage file may remain/);
  });

  it("rolls back both DB row and storage file if v1 template_versions insert fails", async () => {
    storageUploadMock.mockResolvedValue({ data: { path: "x" }, error: null });
    storageRemoveMock.mockResolvedValue({ data: [{ name: "x" }], error: null });
    const tplDeleteSelect = vi.fn().mockResolvedValue({ data: [{ id: "created" }], error: null });
    const tplDeleteEq = vi.fn().mockReturnValue({ select: tplDeleteSelect });

    fromMock.mockImplementation((table: string) => {
      if (table === "templates") {
        return {
          insert: vi.fn().mockResolvedValue({ error: null }),
          delete: vi.fn().mockReturnValue({ eq: tplDeleteEq }),
        };
      }
      if (table === "template_versions") {
        return { insert: vi.fn().mockResolvedValue({ error: { message: "unique violation" } }) };
      }
      throw new Error(`Unexpected table: ${table}`);
    });

    await expect(
      createTemplateWithVersion({
        name: "Clearance",
        description: "",
        status: "draft",
        fileName: "clearance.pdf",
        fileType: "pdf",
        mimeType: PDF_MIME,
        buffer: makePdfBuffer(),
        extractedText: "",
        uploadedBy: USER_ID,
      }),
    ).rejects.toThrow(/Upload was rolled back/);
    expect(storageRemoveMock).toHaveBeenCalledTimes(1);
    expect(tplDeleteSelect).toHaveBeenCalledTimes(1);
  });

  it("logs exact hardened audit action strings on status changes", async () => {
    const actions: string[] = [];
    fromMock.mockImplementation((table: string) => {
      if (table === "templates") {
        return {
          update: () => ({
            eq: () => ({
              select: vi.fn().mockResolvedValue({ data: [{ id: TPL_ID }], error: null }),
            }),
          }),
        };
      }
      if (table === "activity_logs") {
        return {
          insert: vi.fn().mockImplementation((entry: { action: string; entity_type: string }) => {
            expect(entry.entity_type).toBe("template");
            actions.push(entry.action);
            return Promise.resolve({ error: null });
          }),
        };
      }
      throw new Error(`Unexpected table: ${table}`);
    });

    await setTemplateStatus(TPL_ID, "active", "Offer Letter");
    await setTemplateStatus(TPL_ID, "archived", "Offer Letter");
    await setTemplateStatus(TPL_ID, "draft", "Offer Letter");

    expect(actions).toEqual(["Activated template", "Archived template", "Updated template"]);
  });

  it("reports partial failure when removing assignments fails after inserting new ones", async () => {
    fromMock.mockImplementation((table: string) => {
      if (table === "template_assignments") {
        return {
          insert: vi.fn().mockResolvedValue({ error: null }),
          delete: () => ({
            eq: () => ({
              in: vi.fn().mockResolvedValue({ error: { message: "network drop" } }),
            }),
          }),
        };
      }
      throw new Error(`Unexpected table: ${table}`);
    });

    await expect(
      saveTemplateAssignments(TPL_ID, "Offer Letter", ["u1"], ["u2"]),
    ).rejects.toThrow(/Added 1 assignment\(s\), but failed to remove 1/);
  });

  it("keeps template DB row when storage removal fails or returns empty array", async () => {
    fromMock.mockImplementation((table: string) => {
      if (table === "template_versions") {
        return {
          select: () => ({
            eq: vi.fn().mockResolvedValue({
              data: [{ storage_path: `${TPL_ID}/v1/doc.pdf` }],
              error: null,
            }),
          }),
        };
      }
      throw new Error(`Should not delete DB row on table: ${table}`);
    });

    storageRemoveMock.mockResolvedValueOnce({ data: null, error: { message: "Forbidden", statusCode: "403" } });
    await expect(
      deleteTemplateCompletely({ id: TPL_ID, name: "Doc", storage_path: `${TPL_ID}/v2/doc.pdf` }),
    ).rejects.toThrow(/database record was kept intact/);

    storageRemoveMock.mockResolvedValueOnce({ data: [], error: null });
    await expect(
      deleteTemplateCompletely({ id: TPL_ID, name: "Doc", storage_path: `${TPL_ID}/v2/doc.pdf` }),
    ).rejects.toThrow(/empty result/);
  });

  it("deletes all version files and confirms DB deletion on success (including confirmed 404)", async () => {
    storageRemoveMock.mockResolvedValueOnce({
      data: null,
      error: { message: "Object not found", statusCode: "404" },
    });
    const logInsert = vi.fn().mockResolvedValue({ error: null });

    fromMock.mockImplementation((table: string) => {
      if (table === "template_versions") {
        return {
          select: () => ({
            eq: vi.fn().mockResolvedValue({
              data: [{ storage_path: `${TPL_ID}/v1/doc.pdf` }, { storage_path: `${TPL_ID}/v2/doc.pdf` }],
              error: null,
            }),
          }),
        };
      }
      if (table === "templates") {
        return {
          delete: () => ({
            eq: () => ({
              select: vi.fn().mockResolvedValue({ data: [{ id: TPL_ID }], error: null }),
            }),
          }),
        };
      }
      if (table === "activity_logs") {
        return { insert: logInsert };
      }
      throw new Error(`Unexpected table: ${table}`);
    });

    const result = await deleteTemplateCompletely({
      id: TPL_ID,
      name: "Doc",
      storage_path: `${TPL_ID}/v2/doc.pdf`,
    });
    expect(result).toEqual({
      storageFilesRemoved: 0,
      storageAlreadyMissing: true,
      auditError: null,
    });
    expect(storageRemoveMock).toHaveBeenCalledWith([
      `${TPL_ID}/v2/doc.pdf`,
      `${TPL_ID}/v1/doc.pdf`,
    ]);
    expect(logInsert).toHaveBeenCalledWith(
      expect.objectContaining({ action: "Deleted template", entity_type: "template", entity_id: TPL_ID }),
    );
  });

  it("upserts fields before removing obsolete ones and rejects duplicate keys", async () => {
    await expect(
      saveTemplateFields(TPL_ID, [
        { key: "full_name", label: "Name 1", field_type: "text", required: true, options: [], sort_order: 0, position: null },
        { key: "full_name", label: "Name 2", field_type: "text", required: false, options: [], sort_order: 1, position: null },
      ]),
    ).rejects.toThrow(/Duplicate field key/);

    const upsertMock = vi.fn().mockResolvedValue({ error: null });
    const deleteInMock = vi.fn().mockResolvedValue({ error: null });
    fromMock.mockImplementation((table: string) => {
      if (table === "template_fields") {
        return {
          select: () => ({
            eq: vi.fn().mockResolvedValue({
              data: [
                { id: "old-1", key: "obsolete_key" },
                { id: "keep-1", key: "full_name" },
              ],
              error: null,
            }),
          }),
          upsert: upsertMock,
          delete: () => ({
            eq: () => ({ in: deleteInMock }),
          }),
        };
      }
      if (table === "activity_logs") {
        return { insert: vi.fn().mockResolvedValue({ error: null }) };
      }
      throw new Error(`Unexpected table: ${table}`);
    });

    await saveTemplateFields(TPL_ID, [
      { key: "full_name", label: "Full name", field_type: "text", required: true, options: [], sort_order: 0, position: null },
    ]);
    expect(upsertMock).toHaveBeenCalledTimes(1);
    expect(deleteInMock).toHaveBeenCalledWith("id", ["old-1"]);
  });
});
