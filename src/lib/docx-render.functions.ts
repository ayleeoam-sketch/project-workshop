import { createServerFn } from "@tanstack/react-start";
import { z } from "zod";
import { requireSupabaseAuth } from "@/integrations/supabase/auth-middleware";

const convertDocxSchema = z.object({
  // Max ~50 MB binary ≈ 68 MB base64; enforced tighter by server DOCX_RENDER_MAX_MB.
  docxBase64: z.string().min(1, "Missing DOCX payload.").max(70_000_000),
  templateId: z.string().uuid().optional(),
  bypassCache: z.boolean().optional(),
});

export type ConvertDocxResponse =
  | {
      ok: true;
      engine: "cloudconvert" | "worker" | "libreoffice";
      cached: boolean;
      pdfBase64: string;
      sha256: string;
      durationMs: number;
    }
  | {
      ok: false;
      engine: "unavailable" | "error";
      message: string;
      retryable: boolean;
    };

/**
 * Authenticated server function converting a DOCX template or filled preview
 * into a Print-Layout PDF via CloudConvert (preferred) or optional LibreOffice
 * fallback. Cache entries are isolated per authenticated user.
 */
export const convertDocxToPdf = createServerFn({ method: "POST" })
  .middleware([requireSupabaseAuth])
  .inputValidator((input: unknown) => convertDocxSchema.parse(input))
  .handler(async ({ data, context }): Promise<ConvertDocxResponse> => {
    // When tied to a template, verify the signed-in user has RLS access to it
    // before reading cache or forwarding bytes to the rendering provider.
    if (data.templateId) {
      const { data: tpl, error: tplError } = await context.supabase
        .from("templates")
        .select("id")
        .eq("id", data.templateId)
        .maybeSingle();

      if (tplError || !tpl) {
        return {
          ok: false,
          engine: "error",
          message: "You do not have permission to preview this template.",
          retryable: false,
        };
      }
    }

    const { renderDocxToPdfServer } = await import("./docx-render.server");
    const buffer = Buffer.from(data.docxBase64, "base64");
    const bytes = new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength);

    const result = await renderDocxToPdfServer(bytes, {
      userId: context.userId,
      ...(data.bypassCache !== undefined ? { bypassCache: data.bypassCache } : {}),
    });

    if (!result.ok) {
      return result;
    }

    return {
      ok: true,
      engine: result.engine,
      cached: result.cached,
      pdfBase64: Buffer.from(result.pdfBytes).toString("base64"),
      sha256: result.sha256,
      durationMs: result.durationMs,
    };
  });
