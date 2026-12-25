import { createFileRoute, Link } from "@tanstack/react-router";
import { useQuery, useQueryClient } from "@tanstack/react-query";
import { useEffect, useState } from "react";
import { toast } from "sonner";
import { AlertTriangle, Download } from "lucide-react";
import { PageHeader, Panel, SelectBox, EmptyState } from "@/components/app/ui";
import { FieldInput } from "@/components/app/FieldInput";
import { DocPreview } from "@/components/app/DocPreview";
import { Button } from "@/components/ui/button";
import { Label } from "@/components/ui/label";
import { supabase } from "@/integrations/supabase/client";
import { downloadFromStorage, fetchTemplateFields, logActivity, meQuery, saveGeneratedDocument } from "@/lib/data";
import {
  collectTextFitWarnings,
  downloadBlob,
  enrichFieldsWithDocxLayout,
  fillTemplate,
  missingRequired,
  safeFileName,
} from "@/lib/generate";
import { sanitizeDocumentDataForStorage } from "@/lib/image-fields";
import { pageHead } from "@/lib/seo";

export const Route = createFileRoute("/_authenticated/generate")({
  head: () => pageHead("Document Generator", "Fill in template fields and generate DOCX or PDF documents."),
  component: Generate,
});

function Generate() {
  const qc = useQueryClient();
  const { data: me } = useQuery(meQuery);
  const { data: templates, isLoading } = useQuery({
    queryKey: ["templates", "active"],
    queryFn: async () => (await supabase.from("templates").select("id,name,file_type,storage_path").eq("status", "active").order("name")).data ?? [],
  });
  const [templateId, setTemplateId] = useState("");
  const template = templates?.find((t) => t.id === templateId);
  const { data: bundle } = useQuery({
    queryKey: ["template-bundle", templateId, template?.storage_path],
    enabled: !!template,
    staleTime: 0,
    refetchOnMount: "always",
    queryFn: async () => {
      const [rawFields, file] = await Promise.all([
        fetchTemplateFields(template!.id),
        downloadFromStorage("templates", template!.storage_path),
      ]);
      const buffer = await file.arrayBuffer();
      const fields =
        template!.file_type === "docx"
          ? await enrichFieldsWithDocxLayout(buffer, rawFields)
          : rawFields;
      return { fields, buffer };
    },
  });
  const [values, setValues] = useState<Record<string, string>>({});
  const [preview, setPreview] = useState<Blob | null>(null);
  const [previewError, setPreviewError] = useState<string | null>(null);
  const [tried, setTried] = useState(false);
  const [busy, setBusy] = useState(false);

  useEffect(() => { setValues({}); setPreview(null); setPreviewError(null); setTried(false); }, [templateId]);

  useEffect(() => {
    if (!bundle || !template) return;
    let cancelled = false;
    const t = setTimeout(async () => {
      try {
        const nextBlob = await fillTemplate(template.file_type, bundle.buffer, bundle.fields, values);
        if (!cancelled) {
          setPreviewError(null);
          setPreview(nextBlob);
        }
      } catch (e) {
        console.error(e);
        if (!cancelled) {
          setPreview(null);
          setPreviewError(e instanceof Error ? e.message : "Could not build live preview.");
        }
      }
    }, 600);
    return () => {
      cancelled = true;
      clearTimeout(t);
    };
  }, [bundle, values, template]);

  const missing = bundle ? missingRequired(bundle.fields, values) : [];
  const fitWarnings = bundle ? collectTextFitWarnings(bundle.fields, values) : [];
  const blockingWarnings = fitWarnings.filter((w) => w.strict);

  async function generate() {
    if (!bundle || !template || !me) return;
    setTried(true);
    if (missing.length) { toast.error(`Please fill: ${missing.join(", ")}`); return; }
    if (blockingWarnings.length) {
      toast.error(`Shorten text to fit: ${blockingWarnings.map((w) => w.label).join(", ")}`);
      return;
    }
    setBusy(true);
    try {
      const blob = await fillTemplate(template.file_type, bundle.buffer, bundle.fields, values);
      const firstValue = bundle.fields
        .filter((f) => f.field_type !== "image")
        .map((f) => values[f.key])
        .find((v) => v?.trim());
      const title = `${template.name}${firstValue ? ` — ${firstValue}` : ""}`;
      const format = template.file_type as "docx" | "pdf";
      const safeData = sanitizeDocumentDataForStorage(bundle.fields, values);
      const id = await saveGeneratedDocument({ userId: me.user.id, templateId: template.id, templateName: template.name, title, format, blob, data: safeData });
      const audit = await logActivity("Generated document", "document", id, { title, template: template.name });
      downloadBlob(blob, `${safeFileName(title)}.${format}`);
      if (audit.error) {
        toast.warning("Document generated and saved, but activity logging failed.");
      } else {
        toast.success("Document generated and saved");
      }
      qc.invalidateQueries({ queryKey: ["documents"] });
      qc.invalidateQueries({ queryKey: ["dashboard"] });
    } catch (e) {
      toast.error(e instanceof Error ? e.message : "Generation failed");
    } finally { setBusy(false); }
  }

  if (!isLoading && templates?.length === 0) {
    return (
      <>
        <PageHeader title="Document Generator" />
        <EmptyState title="No templates available" text={me?.isAdmin ? "Upload a template and activate it first." : "Ask your administrator to assign you a template."}
          action={me?.isAdmin ? <Button asChild className="mt-2"><Link to="/templates">Go to Template Manager</Link></Button> : undefined} />
      </>
    );
  }

  return (
    <>
      <PageHeader title="Document Generator" description="Choose a template, fill in its fields and download the finished document." />
      <div className="grid gap-6 lg:grid-cols-2">
        <Panel title="1. Template & details">
          <Label htmlFor="tpl">Template</Label>
          <SelectBox id="tpl" value={templateId} onChange={(e) => setTemplateId(e.target.value)} className="mb-6 mt-2">
            <option value="">Select a template…</option>
            {templates?.map((t) => <option key={t.id} value={t.id}>{t.name} ({t.file_type.toUpperCase()})</option>)}
          </SelectBox>
          {template && !bundle && <p className="text-sm text-muted-foreground">Loading template…</p>}
          {bundle && bundle.fields.length === 0 && <p className="text-sm text-muted-foreground">This template has no confirmed fields yet.</p>}
          {bundle && (() => {
            const textFields = bundle.fields.filter((f) => f.field_type !== "image");
            const imageFields = bundle.fields.filter((f) => f.field_type === "image");
            return (
              <div className="space-y-6">
                {textFields.length > 0 && (
                  <div className="space-y-3">
                    {imageFields.length > 0 && (
                      <h3 className="text-xs font-semibold uppercase tracking-wide text-muted-foreground">
                        Document details
                      </h3>
                    )}
                    <div className="grid gap-4 sm:grid-cols-2">
                      {textFields.map((f) => (
                        <FieldInput
                          key={f.key}
                          field={f}
                          value={values[f.key] ?? ""}
                          invalid={tried && missing.includes(f.label)}
                          onChange={(v) => setValues((s) => ({ ...s, [f.key]: v }))}
                        />
                      ))}
                    </div>
                  </div>
                )}

                {imageFields.length > 0 && (
                  <div className="space-y-3 border-t pt-5">
                    <h3 className="text-xs font-semibold uppercase tracking-wide text-muted-foreground">
                      Images &amp; embedded objects
                    </h3>
                    <div className="grid gap-4">
                      {imageFields.map((f) => (
                        <FieldInput
                          key={f.key}
                          field={f}
                          value={values[f.key] ?? ""}
                          invalid={tried && missing.includes(f.label)}
                          onChange={(v) => setValues((s) => ({ ...s, [f.key]: v }))}
                        />
                      ))}
                    </div>
                  </div>
                )}
              </div>
            );
          })()}
          {bundle && fitWarnings.length > 0 && (
            <div
              role="status"
              className="mt-4 space-y-1 rounded-lg border border-warning/40 bg-warning/10 px-3 py-2.5 text-xs text-warning"
            >
              <p className="flex items-center gap-1.5 font-semibold">
                <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                <span>
                  {blockingWarnings.length > 0
                    ? "Text exceeds strict boundary limit"
                    : "Text overflow warning"}
                </span>
              </p>
              <ul className="list-disc space-y-0.5 pl-5">
                {fitWarnings.map((w) => (
                  <li key={w.key}>
                    <strong className="font-medium">{w.label}:</strong> {w.message}
                  </li>
                ))}
              </ul>
            </div>
          )}
          {bundle && (
            <div className="mt-6">
              <Button onClick={generate} disabled={busy || blockingWarnings.length > 0}>
                <Download /> {busy ? "Generating…" : `Generate ${template!.file_type.toUpperCase()}`}
              </Button>
              <p className="mt-2 text-xs text-muted-foreground">Downloaded files keep their original {template!.file_type.toUpperCase()} format.</p>
            </div>
          )}
        </Panel>
        <Panel title="2. Live preview">
          {previewError ? (
            <div
              role="alert"
              className="flex items-start gap-2 rounded-lg border border-destructive/40 bg-destructive/10 px-4 py-3 text-sm text-destructive"
            >
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0" />
              <span>{previewError}</span>
            </div>
          ) : (
            <DocPreview blob={preview} fileType={template?.file_type ?? "docx"} templateId={template?.id} />
          )}
        </Panel>
      </div>
    </>
  );
}
