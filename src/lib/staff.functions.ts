import { createServerFn } from "@tanstack/react-start";
import { z } from "zod";
import { requireSupabaseAuth } from "@/integrations/supabase/auth-middleware";

type Ctx = {
  supabase: { rpc: (fn: "is_admin", args: { _user_id: string }) => PromiseLike<{ data: boolean | null }> };
  userId: string;
};

export const uuidSchema = z.string().trim().uuid("Invalid user ID.");

export const passwordSchema = z
  .string()
  .min(8, "Password must be at least 8 characters.")
  .max(128, "Password must be at most 128 characters.");

export const createStaffSchema = z.object({
  email: z.string().trim().toLowerCase().email("Enter a valid email.").max(254, "Email is too long."),
  fullName: z.string().trim().min(1, "Enter the staff member's name.").max(120, "Name must be at most 120 characters."),
  password: passwordSchema,
});

export const setStaffStatusSchema = z.object({
  userId: uuidSchema,
  status: z.enum(["active", "suspended"]),
});

export const setStaffRoleSchema = z.object({
  userId: uuidSchema,
  role: z.enum(["admin", "staff"]),
});

export const resetStaffPasswordSchema = z.object({
  userId: uuidSchema,
  password: passwordSchema,
});

function parseInput<T>(schema: z.ZodType<T>, input: unknown): T {
  const result = schema.safeParse(input);
  if (!result.success) {
    throw new Error(result.error.issues[0]?.message ?? "Invalid input.");
  }
  return result.data;
}

function toSafeStaffError(error: { message?: string } | null | undefined, fallback: string): Error {
  const msg = error?.message ?? "";
  if (
    msg.includes("last active administrator") ||
    msg.includes("already been registered") ||
    msg.includes("already exists") ||
    msg.includes("User not found") ||
    msg.includes("Invalid status")
  ) {
    return new Error(msg);
  }
  return new Error(fallback);
}

async function assertAdmin(ctx: Ctx) {
  const { data } = await ctx.supabase.rpc("is_admin", { _user_id: ctx.userId });
  if (!data) throw new Error("Only an active administrator can do this.");
}

async function writeStaffAuditLog(
  supabaseAdmin: Awaited<typeof import("@/integrations/supabase/client.server")>["supabaseAdmin"],
  entry: { actorId: string; action: string; entityId: string; details?: Record<string, unknown> },
) {
  const { error } = await supabaseAdmin.from("activity_logs").insert({
    actor_id: entry.actorId,
    action: entry.action,
    entity_type: "staff",
    entity_id: entry.entityId,
    details: (entry.details ?? {}) as never,
  });
  if (error) {
    console.error("[Staff Audit] Failed to write activity log:", error.message);
  }
}

export const createStaff = createServerFn({ method: "POST" })
  .middleware([requireSupabaseAuth])
  .inputValidator((d: unknown) => parseInput(createStaffSchema, d))
  .handler(async ({ data, context }) => {
    await assertAdmin(context as unknown as Ctx);
    const { supabaseAdmin } = await import("@/integrations/supabase/client.server");
    const { data: created, error } = await supabaseAdmin.auth.admin.createUser({
      email: data.email,
      password: data.password,
      email_confirm: true,
      user_metadata: { full_name: data.fullName },
      app_metadata: { created_by_admin: true },
    });
    if (error || !created.user) {
      throw toSafeStaffError(error, "Could not create staff account.");
    }
    await writeStaffAuditLog(supabaseAdmin, {
      actorId: context.userId,
      action: "Created staff account",
      entityId: created.user.id,
      details: { email: data.email, name: data.fullName },
    });
    return { id: created.user.id };
  });

export const setStaffStatus = createServerFn({ method: "POST" })
  .middleware([requireSupabaseAuth])
  .inputValidator((d: unknown) => parseInput(setStaffStatusSchema, d))
  .handler(async ({ data, context }) => {
    await assertAdmin(context as unknown as Ctx);
    if (data.userId === context.userId) {
      throw new Error("You can't suspend your own account.");
    }
    const { supabaseAdmin } = await import("@/integrations/supabase/client.server");
    const { data: existing, error: fetchError } = await supabaseAdmin
      .from("profiles")
      .select("status")
      .eq("id", data.userId)
      .maybeSingle();
    if (fetchError || !existing) {
      throw new Error("Staff account not found.");
    }
    const previousStatus = existing.status;

    // Atomically verify last-active-admin invariant and update profile status under shared advisory lock.
    const { error: statusError } = await supabaseAdmin.rpc("set_user_status_atomic", {
      _user_id: data.userId,
      _status: data.status,
    });
    if (statusError) {
      throw toSafeStaffError(statusError, "Could not update staff status.");
    }

    const { error: authError } = await supabaseAdmin.auth.admin.updateUserById(data.userId, {
      ban_duration: data.status === "suspended" ? "876000h" : "none",
    });
    if (authError) {
      // Compensating rollback to keep profile status aligned with Supabase Auth state.
      const { error: rollbackError } = await supabaseAdmin.rpc("set_user_status_atomic", {
        _user_id: data.userId,
        _status: previousStatus,
      });
      if (rollbackError) {
        console.error("[Staff Status] Rollback failed after auth update error:", rollbackError.message);
        throw new Error("Failed to update authentication status and could not restore the previous profile status.");
      }
      throw toSafeStaffError(authError, "Could not update authentication status. Profile status was reverted.");
    }

    await writeStaffAuditLog(supabaseAdmin, {
      actorId: context.userId,
      action: data.status === "suspended" ? "Suspended staff" : "Reactivated staff",
      entityId: data.userId,
    });
    return { ok: true };
  });

export const setStaffRole = createServerFn({ method: "POST" })
  .middleware([requireSupabaseAuth])
  .inputValidator((d: unknown) => parseInput(setStaffRoleSchema, d))
  .handler(async ({ data, context }) => {
    await assertAdmin(context as unknown as Ctx);
    if (data.userId === context.userId) {
      throw new Error("You can't change your own role.");
    }
    const { supabaseAdmin } = await import("@/integrations/supabase/client.server");

    // Atomically verify last-active-admin invariant and replace role inside one DB transaction.
    const { error } = await supabaseAdmin.rpc("set_user_role_atomic", {
      _user_id: data.userId,
      _new_role: data.role,
    });
    if (error) {
      throw toSafeStaffError(error, "Could not update staff role.");
    }

    await writeStaffAuditLog(supabaseAdmin, {
      actorId: context.userId,
      action: `Changed role to ${data.role.toUpperCase()}`,
      entityId: data.userId,
    });
    return { ok: true };
  });

export const resetStaffPassword = createServerFn({ method: "POST" })
  .middleware([requireSupabaseAuth])
  .inputValidator((d: unknown) => parseInput(resetStaffPasswordSchema, d))
  .handler(async ({ data, context }) => {
    await assertAdmin(context as unknown as Ctx);
    const { supabaseAdmin } = await import("@/integrations/supabase/client.server");
    const { error } = await supabaseAdmin.auth.admin.updateUserById(data.userId, {
      password: data.password,
    });
    if (error) {
      throw toSafeStaffError(error, "Could not reset staff password.");
    }
    await writeStaffAuditLog(supabaseAdmin, {
      actorId: context.userId,
      action: "Reset staff password",
      entityId: data.userId,
    });
    return { ok: true };
  });
