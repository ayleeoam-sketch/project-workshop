import { createServerFn } from "@tanstack/react-start";
import { z } from "zod";
import { requireSupabaseAuth } from "@/integrations/supabase/auth-middleware";

const convertDocxSchema = z.object({
  // Max ~50 MB binary ≈ 68 MB base64; enforced tighter by server DOCX_RENDER_MAX_MB.
  docxBase64: z.string().min(1, "Missing DOCX payload.").max(70_000_000),
  bypassCache: z.boolean().optional(),
});

export type ConvertDocxResponse =
  | {
      ok: true;
      engine: "worker" | "libreoffice";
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
 * into a Print-Layout PDF via LibreOffice. Original DOCX downloads remain untouched.
 */
export const convertDocxToPdf = createServerFn({ method: "POST" })
  .middleware([requireSupabaseAuth])
  .inputValidator((input: unknown) => convertDocxSchema.parse(input))
  .handler(async ({ data }): Promise<ConvertDocxResponse> => {
    const { renderDocxToPdfServer } = await import("./docx-render.server");
    const buffer = Buffer.from(data.docxBase64, "base64");
    const bytes = new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength);

    const result = await renderDocxToPdfServer(bytes, {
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
