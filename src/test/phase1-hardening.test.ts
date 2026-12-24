import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

const { storageRemoveMock, storageUploadMock, fromMock } = vi.hoisted(() => ({
  storageRemoveMock: vi.fn(),
  storageUploadMock: vi.fn(),
  fromMock: vi.fn(),
}));

vi.mock("@/integrations/supabase/client", () => {
  return {
    supabase: {
      storage: {
        from: () => ({
          upload: storageUploadMock,
          remove: storageRemoveMock,
        }),
      },
      from: fromMock,
    },
  };
});

import {
  createStaffSchema,
  passwordSchema,
  resetStaffPasswordSchema,
  setStaffRoleSchema,
  setStaffStatusSchema,
  uuidSchema,
} from "@/lib/staff.functions";
import { deleteGeneratedDocument, logActivity, saveGeneratedDocument } from "@/lib/data";

describe("Phase 1: Staff Zod validation schemas", () => {
  const validUuid = "11111111-2222-4333-8444-555555555555";

  it("accepts and normalizes valid createStaff inputs", () => {
    const parsed = createStaffSchema.parse({
      email: "  Admin@Example.COM ",
      fullName: "  Ada Lovelace ",
      password: "securePassword123",
    });
    expect(parsed.email).toBe("admin@example.com");
    expect(parsed.fullName).toBe("Ada Lovelace");
  });

  it("rejects invalid emails, empty names, and out-of-range passwords", () => {
    expect(createStaffSchema.safeParse({ email: "not-an-email", fullName: "A", password: "password1" }).success).toBe(false);
    expect(createStaffSchema.safeParse({ email: "a@b.com", fullName: "   ", password: "password1" }).success).toBe(false);
    expect(passwordSchema.safeParse("short").success).toBe(false);
    expect(passwordSchema.safeParse("a".repeat(129)).success).toBe(false);
  });

  it("rejects non-UUID userId values across all staff mutation schemas", () => {
    expect(uuidSchema.safeParse("not-a-uuid").success).toBe(false);
    expect(setStaffStatusSchema.safeParse({ userId: "123", status: "suspended" }).success).toBe(false);
    expect(setStaffRoleSchema.safeParse({ userId: "123", role: "admin" }).success).toBe(false);
    expect(resetStaffPasswordSchema.safeParse({ userId: "123", password: "password123" }).success).toBe(false);
  });

  it("accepts only valid status and role enums", () => {
    expect(setStaffStatusSchema.safeParse({ userId: validUuid, status: "active" }).success).toBe(true);
    expect(setStaffStatusSchema.safeParse({ userId: validUuid, status: "suspended" }).success).toBe(true);
    expect(setStaffStatusSchema.safeParse({ userId: validUuid, status: "deleted" }).success).toBe(false);

    expect(setStaffRoleSchema.safeParse({ userId: validUuid, role: "admin" }).success).toBe(true);
    expect(setStaffRoleSchema.safeParse({ userId: validUuid, role: "staff" }).success).toBe(true);
    expect(setStaffRoleSchema.safeParse({ userId: validUuid, role: "owner" }).success).toBe(false);
  });
});

describe("Phase 1: Document integrity & reliable deletion", () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it("logActivity returns error message instead of throwing or hiding failure", async () => {
    fromMock.mockReturnValueOnce({
      insert: async () => ({ error: { message: "RLS denied" } }),
    });
    const res = await logActivity("Spoofed", "staff", "123");
    expect(res).toEqual({ error: "RLS denied" });
  });

  it("saveGeneratedDocument cleans up storage if generated_documents insert fails", async () => {
    storageUploadMock.mockResolvedValueOnce({ error: null });
    storageRemoveMock.mockResolvedValueOnce({ data: [{ name: "u1/doc.pdf" }], error: null });
    fromMock.mockReturnValueOnce({
      insert: async () => ({ error: { message: "DB insert failed" } }),
    });

    await expect(
      saveGeneratedDocument({
        userId: "u1",
        templateId: "t1",
        templateName: "Letter",
        title: "Letter 1",
        format: "pdf",
        blob: new Blob(["pdf"]),
        data: { name: "Ada" },
      }),
    ).rejects.toThrow("DB insert failed");

    expect(storageRemoveMock).toHaveBeenCalledTimes(1);
  });

  it("saveGeneratedDocument warns when storage cleanup returns empty array after DB insert error", async () => {
    storageUploadMock.mockResolvedValueOnce({ error: null });
    storageRemoveMock.mockResolvedValueOnce({ data: [], error: null });
    fromMock.mockReturnValueOnce({
      insert: async () => ({ error: { message: "DB insert failed" } }),
    });

    await expect(
      saveGeneratedDocument({
        userId: "u1",
        templateId: "t1",
        templateName: "Letter",
        title: "Letter 1",
        format: "pdf",
        blob: new Blob(["pdf"]),
        data: { name: "Ada" },
      }),
    ).rejects.toThrow(/orphaned storage file may remain/);
  });

  it("saveGeneratedDocument confirms full rollback only when 1 DB row and storage file are removed", async () => {
    storageUploadMock.mockResolvedValueOnce({ error: null });
    storageRemoveMock.mockResolvedValueOnce({ data: [{ name: "u1/doc.pdf" }], error: null });
    const selectMock = vi.fn().mockResolvedValueOnce({ data: [{ id: "doc-1" }], error: null });

    fromMock
      .mockReturnValueOnce({ insert: async () => ({ error: null }) }) // generated_documents insert
      .mockReturnValueOnce({ insert: async () => ({ error: { message: "JSON constraint failed" } }) }) // document_data insert
      .mockReturnValueOnce({ delete: () => ({ eq: () => ({ select: selectMock }) }) }); // rollback delete

    await expect(
      saveGeneratedDocument({
        userId: "u1",
        templateId: "t1",
        templateName: "Letter",
        title: "Letter 1",
        format: "pdf",
        blob: new Blob(["pdf"]),
        data: { name: "Ada" },
      }),
    ).rejects.toThrow("Save was rolled back");

    expect(selectMock).toHaveBeenCalledTimes(1);
    expect(storageRemoveMock).toHaveBeenCalledTimes(1);
  });

  it("saveGeneratedDocument reports partial failure when DB rollback returns zero deleted rows", async () => {
    storageUploadMock.mockResolvedValueOnce({ error: null });
    storageRemoveMock.mockResolvedValueOnce({ data: [{ name: "u1/doc.pdf" }], error: null });

    fromMock
      .mockReturnValueOnce({ insert: async () => ({ error: null }) })
      .mockReturnValueOnce({ insert: async () => ({ error: { message: "data error" } }) })
      .mockReturnValueOnce({ delete: () => ({ eq: () => ({ select: async () => ({ data: [], error: null }) }) }) });

    await expect(
      saveGeneratedDocument({
        userId: "u1",
        templateId: "t1",
        templateName: "Letter",
        title: "Letter 1",
        format: "pdf",
        blob: new Blob(["pdf"]),
        data: { name: "Ada" },
      }),
    ).rejects.toThrow(/Partial record may remain.*deleted 0 rows.*orphaned database record may remain/);
  });

  it("saveGeneratedDocument reports partial failure when storage rollback returns an empty array", async () => {
    storageUploadMock.mockResolvedValueOnce({ error: null });
    storageRemoveMock.mockResolvedValueOnce({ data: [], error: null });

    fromMock
      .mockReturnValueOnce({ insert: async () => ({ error: null }) })
      .mockReturnValueOnce({ insert: async () => ({ error: { message: "data error" } }) })
      .mockReturnValueOnce({ delete: () => ({ eq: () => ({ select: async () => ({ data: [{ id: "doc-1" }], error: null }) }) }) });

    await expect(
      saveGeneratedDocument({
        userId: "u1",
        templateId: "t1",
        templateName: "Letter",
        title: "Letter 1",
        format: "pdf",
        blob: new Blob(["pdf"]),
        data: { name: "Ada" },
      }),
    ).rejects.toThrow(/Partial record may remain.*orphaned storage file may remain/);
  });

  it("saveGeneratedDocument reports partial failure when document_data insert and both rollbacks fail", async () => {
    storageUploadMock.mockResolvedValueOnce({ error: null });
    storageRemoveMock.mockResolvedValueOnce({ data: null, error: { message: "storage delete denied" } });

    fromMock
      .mockReturnValueOnce({ insert: async () => ({ error: null }) })
      .mockReturnValueOnce({ insert: async () => ({ error: { message: "data error" } }) })
      .mockReturnValueOnce({
        delete: () => ({ eq: () => ({ select: async () => ({ data: null, error: { message: "db delete denied" } }) }) }),
      });

    await expect(
      saveGeneratedDocument({
        userId: "u1",
        templateId: "t1",
        templateName: "Letter",
        title: "Letter 1",
        format: "pdf",
        blob: new Blob(["pdf"]),
        data: { name: "Ada" },
      }),
    ).rejects.toThrow(/Partial record may remain.*db delete denied.*storage delete denied/);
  });

  it("deleteGeneratedDocument aborts DB delete when storage deletion returns an error", async () => {
    storageRemoveMock.mockResolvedValueOnce({ data: null, error: { message: "permission denied", statusCode: "403" } });

    await expect(deleteGeneratedDocument("doc-1", "u1/doc-1.pdf")).rejects.toThrow(
      /database record was kept intact/,
    );
    expect(fromMock).not.toHaveBeenCalled();
  });

  it("deleteGeneratedDocument aborts DB delete when storage removal returns an empty array", async () => {
    storageRemoveMock.mockResolvedValueOnce({ data: [], error: null });

    await expect(deleteGeneratedDocument("doc-1", "u1/doc-1.pdf")).rejects.toThrow(
      /Could not confirm stored file removal.*kept intact for safe retry/,
    );
    expect(fromMock).not.toHaveBeenCalled();
  });

  it("deleteGeneratedDocument succeeds when storage object is confirmed missing (404) and DB deletes 1 row", async () => {
    storageRemoveMock.mockResolvedValueOnce({ data: null, error: { message: "Object not found", statusCode: "404" } });
    fromMock.mockReturnValueOnce({
      delete: () => ({
        eq: () => ({
          select: async () => ({ data: [{ id: "doc-1" }], error: null }),
        }),
      }),
    });

    const result = await deleteGeneratedDocument("doc-1", "u1/doc-1.pdf");
    expect(result).toEqual({ storageRemoved: false, storageAlreadyMissing: true });
  });

  it("deleteGeneratedDocument reports partial failure when storage removed file but DB delete fails", async () => {
    storageRemoveMock.mockResolvedValueOnce({ data: [{ name: "u1/doc-1.pdf" }], error: null });
    fromMock.mockReturnValueOnce({
      delete: () => ({
        eq: () => ({
          select: async () => ({ data: null, error: { message: "db error" } }),
        }),
      }),
    });

    await expect(deleteGeneratedDocument("doc-1", "u1/doc-1.pdf")).rejects.toThrow(
      /Partial failure.*already removed from storage/,
    );
  });

  it("deleteGeneratedDocument reports partial failure when DB returns zero deleted rows", async () => {
    storageRemoveMock.mockResolvedValueOnce({ data: [{ name: "u1/doc-1.pdf" }], error: null });
    fromMock.mockReturnValueOnce({
      delete: () => ({
        eq: () => ({
          select: async () => ({ data: [], error: null }),
        }),
      }),
    });

    await expect(deleteGeneratedDocument("doc-1", "u1/doc-1.pdf")).rejects.toThrow(
      /Partial failure.*deleted 0 rows/,
    );
  });

  it("deleteGeneratedDocument succeeds cleanly when both storage removal and DB delete are confirmed", async () => {
    storageRemoveMock.mockResolvedValueOnce({ data: [{ name: "u1/doc-1.pdf" }], error: null });
    fromMock.mockReturnValueOnce({
      delete: () => ({
        eq: () => ({
          select: async () => ({ data: [{ id: "doc-1" }], error: null }),
        }),
      }),
    });

    const result = await deleteGeneratedDocument("doc-1", "u1/doc-1.pdf");
    expect(result).toEqual({ storageRemoved: true, storageAlreadyMissing: false });
  });
});

describe("Phase 1: Production Supabase environment guards", () => {
  const originalProdFlag = import.meta.env.PROD;

  afterEach(() => {
    import.meta.env.PROD = originalProdFlag;
    vi.unstubAllEnvs();
    vi.resetModules();
  });

  it("throws instead of using mock client when NODE_ENV=production and env vars are missing (client.ts)", async () => {
    vi.resetModules();
    vi.doUnmock("@/integrations/supabase/client");
    vi.stubEnv("NODE_ENV", "production");
    vi.stubEnv("VITE_SUPABASE_URL", "");
    vi.stubEnv("VITE_SUPABASE_PUBLISHABLE_KEY", "");
    vi.stubEnv("SUPABASE_URL", "");
    vi.stubEnv("SUPABASE_PUBLISHABLE_KEY", "");

    const mod = await import("@/integrations/supabase/client");
    expect(() => mod.supabase.auth).toThrow(/Missing required Supabase environment variable/);
  });

  it("refuses to initialize supabaseAdmin in browser environment (client.server.ts)", async () => {
    vi.resetModules();
    const mod = await import("@/integrations/supabase/client.server");
    expect(() => mod.supabaseAdmin.auth).toThrow(/cannot be initialized in a browser environment/);
  });

  it("throws instead of using mock admin client in production without service role key (client.server.ts)", async () => {
    vi.resetModules();
    const originalWindow = globalThis.window;
    // @ts-expect-error simulating server runtime
    delete globalThis.window;
    try {
      vi.stubEnv("NODE_ENV", "production");
      vi.stubEnv("SUPABASE_URL", "");
      vi.stubEnv("SUPABASE_SERVICE_ROLE_KEY", "");

      const mod = await import("@/integrations/supabase/client.server");
      expect(() => mod.supabaseAdmin.auth).toThrow(/Missing required server-side Supabase environment variable/);
    } finally {
      globalThis.window = originalWindow;
    }
  });

  it("throws in client.server.ts when NODE_ENV is missing but import.meta.env.PROD is true", async () => {
    vi.resetModules();
    const originalWindow = globalThis.window;
    const originalNodeEnv = process.env["NODE_ENV"];
    // @ts-expect-error simulating server runtime
    delete globalThis.window;
    delete process.env["NODE_ENV"];
    try {
      import.meta.env.PROD = true;
      vi.stubEnv("SUPABASE_URL", "");
      vi.stubEnv("SUPABASE_SERVICE_ROLE_KEY", "");

      const mod = await import("@/integrations/supabase/client.server");
      expect(() => mod.supabaseAdmin.auth).toThrow(/Missing required server-side Supabase environment variable/);
    } finally {
      globalThis.window = originalWindow;
      if (originalNodeEnv === undefined) {
        delete process.env["NODE_ENV"];
      } else {
        process.env["NODE_ENV"] = originalNodeEnv;
      }
    }
  });
});
