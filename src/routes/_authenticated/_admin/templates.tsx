import { createFileRoute } from "@tanstack/react-router";
import { useQuery, useQueryClient } from "@tanstack/react-query";
import { useMemo, useState } from "react";
import {
  AlertCircle,
  Archive,
  CheckCircle2,
  Download,
  Eye,
  FileEdit,
  LayoutPanelLeft,
  Loader2,
  MoreHorizontal,
  Pencil,
  RefreshCw,
  Search,
  Trash2,
  Upload,
  Users,
} from "lucide-react";
import { toast } from "sonner";
import { EmptyState, PageHeader, Panel } from "@/components/app/ui";
import { AssignStaffDialog } from "@/components/templates/AssignStaffDialog";
import { EditTemplateDialog } from "@/components/templates/EditTemplateDialog";
import { TemplateDetailsDrawer } from "@/components/templates/TemplateDetailsDrawer";
import { TemplateFieldStudioDialog } from "@/components/templates/TemplateFieldStudioDialog";
import { UploadTemplateDialog } from "@/components/templates/UploadTemplateDialog";
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
} from "@/components/ui/alert-dialog";
import { Button } from "@/components/ui/button";
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuSeparator,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu";
import { Input } from "@/components/ui/input";
import { downloadFromStorage, fmtDate, meQuery, settingsQuery } from "@/lib/data";
import { downloadBlob } from "@/lib/generate";
import { pageHead } from "@/lib/seo";
import {
  adminTemplatesQuery,
  deleteTemplateCompletely,
  setTemplateStatus,
  type AdminTemplateRecord,
  type TemplateStatus,
} from "@/lib/templates";
import { cn } from "@/lib/utils";

export const Route = createFileRoute("/_authenticated/_admin/templates")({
  head: () => pageHead("Template Manager", "Manage document templates, versions, and staff assignments."),
  component: TemplateManagerPage,
});

type StatusFilter = "all" | TemplateStatus;
type TypeFilter = "all" | "docx" | "pdf";
type SortOrder = "updated" | "created" | "name";

const STATUS_META: Record<TemplateStatus, { label: string; className: string }> = {
  active: { label: "Active", className: "text-success" },
  draft: { label: "Draft", className: "text-warning" },
  archived: { label: "Archived", className: "text-muted-foreground" },
};

const STATUS_FILTERS: { value: StatusFilter; label: string }[] = [
  { value: "all", label: "All" },
  { value: "active", label: "Active" },
  { value: "draft", label: "Draft" },
  { value: "archived", label: "Archived" },
];

function TemplateManagerPage() {
  const qc = useQueryClient();
  const { data: me } = useQuery(meQuery);
  const { data: settings } = useQuery(settingsQuery);
  const templatesQuery = useQuery(adminTemplatesQuery);

  const [search, setSearch] = useState("");
  const [statusFilter, setStatusFilter] = useState<StatusFilter>("all");
  const [typeFilter, setTypeFilter] = useState<TypeFilter>("all");
  const [sortOrder, setSortOrder] = useState<SortOrder>("updated");

  const [uploadOpen, setUploadOpen] = useState(false);
  const [editingTemplate, setEditingTemplate] = useState<AdminTemplateRecord | null>(null);
  const [assigningId, setAssigningId] = useState<string | null>(null);
  const [detailsId, setDetailsId] = useState<string | null>(null);
  const [studioId, setStudioId] = useState<string | null>(null);
  const [deletingTemplate, setDeletingTemplate] = useState<AdminTemplateRecord | null>(null);
  const [busyId, setBusyId] = useState<string | null>(null);

  const templates = useMemo(() => templatesQuery.data?.templates ?? [], [templatesQuery.data]);
  const staff = useMemo(() => templatesQuery.data?.staff ?? [], [templatesQuery.data]);

  const detailsTemplate = useMemo(
    () => templates.find((t) => t.id === detailsId) ?? null,
    [templates, detailsId],
  );
  const assigningTemplate = useMemo(
    () => templates.find((t) => t.id === assigningId) ?? null,
    [templates, assigningId],
  );
  const studioTemplate = useMemo(
    () => templates.find((t) => t.id === studioId) ?? null,
    [templates, studioId],
  );

  const stats = useMemo(() => {
    const total = templates.length;
    const active = templates.filter((t) => t.status === "active").length;
    const inactive = total - active;
    const assignments = templates.reduce((sum, t) => sum + t.assigned_user_ids.length, 0);
    return { total, active, inactive, assignments };
  }, [templates]);

  const filteredTemplates = useMemo(() => {
    const q = search.trim().toLowerCase();
    const list = templates.filter((t) => {
      if (statusFilter !== "all" && t.status !== statusFilter) return false;
      if (typeFilter !== "all" && t.file_type !== typeFilter) return false;
      if (q) {
        const hay = `${t.name} ${t.description} ${t.file_name}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    return [...list].sort((a, b) => {
      if (sortOrder === "name") return a.name.localeCompare(b.name);
      if (sortOrder === "created") {
        return new Date(b.created_at).getTime() - new Date(a.created_at).getTime();
      }
      return new Date(b.updated_at).getTime() - new Date(a.updated_at).getTime();
    });
  }, [templates, search, statusFilter, typeFilter, sortOrder]);

  const hasActiveFilters = search.trim() !== "" || statusFilter !== "all" || typeFilter !== "all";
  const maxUploadMb = settings?.max_upload_mb ?? 10;

  async function refreshCaches() {
    await Promise.all([
      qc.invalidateQueries({ queryKey: ["admin-templates"] }),
      qc.invalidateQueries({ queryKey: ["templates"] }),
      qc.invalidateQueries({ queryKey: ["dashboard"] }),
      qc.invalidateQueries({ queryKey: ["template-bundle"] }),
      qc.invalidateQueries({ queryKey: ["fields"] }),
    ]);
  }

  function resetFilters() {
    setSearch("");
    setStatusFilter("all");
    setTypeFilter("all");
  }

  async function handleStatusChange(template: AdminTemplateRecord, status: TemplateStatus) {
    setBusyId(template.id);
    try {
      const result = await setTemplateStatus(template.id, status, template.name);
      const label =
        status === "active"
          ? "activated"
          : status === "archived"
            ? "deactivated"
            : "moved to draft";
      if (result.auditError) {
        toast.warning(`Template ${label}, but activity logging failed.`);
      } else {
        toast.success(`Template "${template.name}" ${label}`);
      }
      await refreshCaches();
    } catch (e) {
      toast.error(e instanceof Error ? e.message : "Could not update template status.");
    } finally {
      setBusyId(null);
    }
  }

  async function handleDownload(template: AdminTemplateRecord) {
    setBusyId(template.id);
    try {
      const blob = await downloadFromStorage("templates", template.storage_path);
      downloadBlob(blob, template.file_name);
    } catch (e) {
      toast.error(e instanceof Error ? e.message : "Could not download template.");
    } finally {
      setBusyId(null);
    }
  }

  async function handleConfirmDelete() {
    if (!deletingTemplate) return;
    const target = deletingTemplate;
    setBusyId(target.id);
    try {
      const result = await deleteTemplateCompletely(target);
      if (result.auditError) {
        toast.warning(`Deleted "${target.name}", but activity logging failed.`);
      } else if (result.storageAlreadyMissing) {
        toast.success(`Deleted "${target.name}" (stored files were already missing).`);
      } else {
        toast.success(`Deleted "${target.name}"`);
      }
      if (detailsId === target.id) setDetailsId(null);
      if (assigningId === target.id) setAssigningId(null);
      setDeletingTemplate(null);
      await refreshCaches();
    } catch (e) {
      toast.error(e instanceof Error ? e.message : "Could not delete template.");
      await refreshCaches();
    } finally {
      setBusyId(null);
    }
  }

  const statItems = [
    { label: "Total templates", value: templatesQuery.isLoading ? undefined : stats.total },
    { label: "Active", value: templatesQuery.isLoading ? undefined : stats.active },
    { label: "Draft & archived", value: templatesQuery.isLoading ? undefined : stats.inactive },
    { label: "Staff assignments", value: templatesQuery.isLoading ? undefined : stats.assignments },
  ];

  return (
    <>
      <PageHeader
        title="Template Manager"
        description="Upload DOCX or PDF templates, manage versions, and control staff access."
        actions={
          <Button
            onClick={() => setUploadOpen(true)}
            disabled={!me?.user.id}
            className="whitespace-nowrap shrink-0"
          >
            <Upload className="h-4 w-4" />
            Upload template
          </Button>
        }
      />

      <div className="mb-6 grid gap-4 sm:grid-cols-2 xl:grid-cols-4">
        {statItems.map((item) => (
          <div
            key={item.label}
            className="rounded-xl border bg-card px-5 py-4 shadow-card"
          >
            <p className="text-sm text-muted-foreground">{item.label}</p>
            <p className="mt-2 font-display text-3xl font-semibold tabular-nums text-foreground">
              {item.value === undefined ? "–" : item.value.toLocaleString()}
            </p>
          </div>
        ))}
      </div>

      <Panel>
        <div className="mb-5 flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
          <div className="relative flex-1 lg:max-w-sm">
            <Search className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-muted-foreground" />
            <Input
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search templates or file names…"
              aria-label="Search templates"
              className="pl-9"
            />
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div
              role="group"
              aria-label="Filter by status"
              className="inline-flex items-center gap-0.5 rounded-lg bg-muted p-1"
            >
              {STATUS_FILTERS.map((f) => (
                <button
                  key={f.value}
                  type="button"
                  onClick={() => setStatusFilter(f.value)}
                  className={cn(
                    "whitespace-nowrap rounded-md px-3 py-1.5 text-xs font-medium transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring",
                    statusFilter === f.value
                      ? "bg-card text-foreground shadow-sm"
                      : "text-muted-foreground hover:text-foreground",
                  )}
                >
                  {f.label}
                </button>
              ))}
            </div>

            <select
              aria-label="Filter by file type"
              value={typeFilter}
              onChange={(e) => setTypeFilter(e.target.value as TypeFilter)}
              className="h-9 rounded-md border border-input bg-card px-2.5 text-xs font-medium text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
            >
              <option value="all">All formats</option>
              <option value="docx">DOCX only</option>
              <option value="pdf">PDF only</option>
            </select>

            <select
              aria-label="Sort templates"
              value={sortOrder}
              onChange={(e) => setSortOrder(e.target.value as SortOrder)}
              className="h-9 rounded-md border border-input bg-card px-2.5 text-xs font-medium text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
            >
              <option value="updated">Recently updated</option>
              <option value="created">Newest uploaded</option>
              <option value="name">Name (A–Z)</option>
            </select>
          </div>
        </div>

        {templatesQuery.error ? (
          <div
            role="alert"
            className="flex flex-col gap-3 rounded-xl border border-destructive/40 bg-destructive/10 px-4 py-4 text-sm text-destructive sm:flex-row sm:items-center sm:justify-between"
          >
            <div className="flex items-start gap-2.5">
              <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
              <span>
                Failed to load templates:{" "}
                {templatesQuery.error instanceof Error
                  ? templatesQuery.error.message
                  : "Unknown error"}
              </span>
            </div>
            <Button
              type="button"
              size="sm"
              variant="outline"
              onClick={() => templatesQuery.refetch()}
              className="shrink-0"
            >
              <RefreshCw className="h-4 w-4" />
              Try again
            </Button>
          </div>
        ) : templatesQuery.isLoading ? (
          <div className="space-y-3 py-2" aria-label="Loading templates">
            {[0, 1, 2, 3].map((row) => (
              <div key={row} className="h-14 animate-pulse rounded-lg bg-muted" />
            ))}
          </div>
        ) : templates.length === 0 ? (
          <EmptyState
            title="No templates uploaded yet"
            text="Upload a Word (.docx) or PDF (.pdf) document template to start assigning it to staff and generating documents."
            action={
              <Button className="mt-2" onClick={() => setUploadOpen(true)} disabled={!me?.user.id}>
                <Upload className="h-4 w-4" />
                Upload first template
              </Button>
            }
          />
        ) : filteredTemplates.length === 0 ? (
          <EmptyState
            title="No matching templates"
            text="No templates match your current search or filter settings."
            action={
              hasActiveFilters ? (
                <Button type="button" variant="outline" className="mt-2" onClick={resetFilters}>
                  Reset filters
                </Button>
              ) : undefined
            }
          />
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full min-w-[760px] text-sm">
              <thead>
                <tr className="border-b text-left text-xs font-medium text-muted-foreground">
                  <th className="pb-3 pr-4">Template</th>
                  <th className="pb-3 pr-4">Format</th>
                  <th className="pb-3 pr-4">Status</th>
                  <th className="pb-3 pr-4">Staff access</th>
                  <th className="pb-3 pr-4">Updated</th>
                  <th className="pb-3 text-right">Actions</th>
                </tr>
              </thead>
              <tbody className="divide-y">
                {filteredTemplates.map((template) => {
                  const statusMeta = STATUS_META[template.status];
                  const isBusy = busyId === template.id;
                  const assignedCount = template.assigned_user_ids.length;
                  return (
                    <tr
                      key={template.id}
                      className="transition-colors hover:bg-muted/40"
                    >
                      <td className="max-w-[300px] py-3.5 pr-4">
                        <button
                          type="button"
                          onClick={() => setDetailsId(template.id)}
                          className="block max-w-full truncate text-left font-medium text-foreground hover:text-primary hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                        >
                          {template.name}
                        </button>
                        <p className="mt-0.5 truncate text-xs text-muted-foreground">
                          {template.description || template.file_name}
                        </p>
                      </td>
                      <td className="whitespace-nowrap py-3.5 pr-4 text-xs text-muted-foreground tabular-nums">
                        <span className="font-medium text-foreground">
                          {template.file_type.toUpperCase()}
                        </span>
                        <span aria-hidden="true"> · </span>
                        <span>v{template.current_version}</span>
                        {template.field_count > 0 && (
                          <>
                            <span aria-hidden="true"> · </span>
                            <span>
                              {template.field_count}{" "}
                              {template.field_count === 1 ? "field" : "fields"}
                            </span>
                          </>
                        )}
                      </td>
                      <td className="whitespace-nowrap py-3.5 pr-4">
                        <span className={cn("text-xs font-semibold", statusMeta.className)}>
                          {statusMeta.label}
                        </span>
                      </td>
                      <td className="whitespace-nowrap py-3.5 pr-4 tabular-nums">
                        <button
                          type="button"
                          onClick={() => setAssigningId(template.id)}
                          className="text-xs font-medium text-foreground hover:text-primary hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                        >
                          {assignedCount === 0
                            ? "Admins only"
                            : `${assignedCount} ${assignedCount === 1 ? "member" : "members"}`}
                        </button>
                      </td>
                      <td className="whitespace-nowrap py-3.5 pr-4 text-xs text-muted-foreground tabular-nums">
                        {fmtDate(template.updated_at)}
                      </td>
                      <td className="whitespace-nowrap py-3.5 text-right">
                        <div className="inline-flex items-center justify-end gap-1">
                          <Button
                            type="button"
                            size="sm"
                            variant="ghost"
                            disabled={isBusy}
                            onClick={() => setDetailsId(template.id)}
                            className="whitespace-nowrap shrink-0"
                          >
                            <Eye className="h-4 w-4" />
                            Details
                          </Button>
                          <Button
                            type="button"
                            size="sm"
                            variant="ghost"
                            disabled={isBusy}
                            onClick={() => setAssigningId(template.id)}
                            className="whitespace-nowrap shrink-0"
                          >
                            <Users className="h-4 w-4" />
                            Assign
                          </Button>
                          <DropdownMenu>
                            <DropdownMenuTrigger asChild>
                              <Button
                                type="button"
                                size="icon"
                                variant="ghost"
                                disabled={isBusy}
                                aria-label={`More actions for ${template.name}`}
                              >
                                {isBusy ? (
                                  <Loader2 className="h-4 w-4 animate-spin" />
                                ) : (
                                  <MoreHorizontal className="h-4 w-4" />
                                )}
                              </Button>
                            </DropdownMenuTrigger>
                            <DropdownMenuContent align="end" className="w-48">
                              <DropdownMenuItem onClick={() => setStudioId(template.id)}>
                                <LayoutPanelLeft className="mr-2 h-4 w-4" />
                                Open Field Studio
                              </DropdownMenuItem>
                              <DropdownMenuItem onClick={() => setEditingTemplate(template)}>
                                <Pencil className="mr-2 h-4 w-4" />
                                Edit details
                              </DropdownMenuItem>
                              <DropdownMenuItem onClick={() => void handleDownload(template)}>
                                <Download className="mr-2 h-4 w-4" />
                                Download file
                              </DropdownMenuItem>
                              <DropdownMenuSeparator />
                              {template.status !== "active" && (
                                <DropdownMenuItem
                                  onClick={() => void handleStatusChange(template, "active")}
                                >
                                  <CheckCircle2 className="mr-2 h-4 w-4 text-success" />
                                  Activate
                                </DropdownMenuItem>
                              )}
                              {template.status === "active" && (
                                <DropdownMenuItem
                                  onClick={() => void handleStatusChange(template, "archived")}
                                >
                                  <Archive className="mr-2 h-4 w-4 text-muted-foreground" />
                                  Deactivate (archive)
                                </DropdownMenuItem>
                              )}
                              {template.status === "archived" && (
                                <DropdownMenuItem
                                  onClick={() => void handleStatusChange(template, "draft")}
                                >
                                  <FileEdit className="mr-2 h-4 w-4 text-warning" />
                                  Move to draft
                                </DropdownMenuItem>
                              )}
                              <DropdownMenuSeparator />
                              <DropdownMenuItem
                                onClick={() => setDeletingTemplate(template)}
                                className="text-destructive focus:text-destructive"
                              >
                                <Trash2 className="mr-2 h-4 w-4" />
                                Delete template
                              </DropdownMenuItem>
                            </DropdownMenuContent>
                          </DropdownMenu>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </Panel>

      {me?.user.id && (
        <UploadTemplateDialog
          open={uploadOpen}
          onOpenChange={setUploadOpen}
          userId={me.user.id}
          maxUploadMb={maxUploadMb}
          onUploaded={async (createdId) => {
            await refreshCaches();
            setDetailsId(createdId);
          }}
        />
      )}

      <EditTemplateDialog
        template={editingTemplate}
        onOpenChange={(open) => {
          if (!open) setEditingTemplate(null);
        }}
        onSaved={() => void refreshCaches()}
      />

      <AssignStaffDialog
        template={assigningTemplate}
        staff={staff}
        onOpenChange={(open) => {
          if (!open) setAssigningId(null);
        }}
        onSaved={() => void refreshCaches()}
      />

      {me?.user.id && (
        <TemplateDetailsDrawer
          template={detailsTemplate}
          staff={staff}
          userId={me.user.id}
          maxUploadMb={maxUploadMb}
          onOpenChange={(open) => {
            if (!open) setDetailsId(null);
          }}
          onOpenAssign={(tpl) => setAssigningId(tpl.id)}
          onOpenFieldStudio={(tpl) => setStudioId(tpl.id)}
          onMutated={() => void refreshCaches()}
        />
      )}

      {me?.user.id && (
        <TemplateFieldStudioDialog
          template={studioTemplate}
          userId={me.user.id}
          onOpenChange={(open) => {
            if (!open) setStudioId(null);
          }}
          onSaved={() => void refreshCaches()}
        />
      )}

      <AlertDialog
        open={!!deletingTemplate}
        onOpenChange={(open) => {
          if (!open && !busyId) setDeletingTemplate(null);
        }}
      >
        <AlertDialogContent>
          <AlertDialogHeader>
            <AlertDialogTitle>Delete template?</AlertDialogTitle>
            <AlertDialogDescription>
              {deletingTemplate && (
                <>
                  <span className="font-medium text-foreground">"{deletingTemplate.name}"</span>{" "}
                  will be permanently removed along with{" "}
                  <span className="tabular-nums">
                    {Math.max(1, deletingTemplate.version_count)} stored version file(s)
                  </span>{" "}
                  and{" "}
                  <span className="tabular-nums">
                    {deletingTemplate.assigned_user_ids.length} staff assignment(s)
                  </span>
                  .
                  {deletingTemplate.generated_count > 0 && (
                    <span className="mt-2 block text-foreground">
                      {deletingTemplate.generated_count} previously generated document(s) will be kept in history without a linked template.
                    </span>
                  )}
                </>
              )}
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel disabled={!!busyId}>Cancel</AlertDialogCancel>
            <AlertDialogAction
              disabled={!!busyId}
              onClick={(e) => {
                e.preventDefault();
                void handleConfirmDelete();
              }}
              className="bg-destructive text-destructive-foreground hover:bg-destructive/90"
            >
              {busyId ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  Deleting…
                </>
              ) : (
                "Delete permanently"
              )}
            </AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </>
  );
}
