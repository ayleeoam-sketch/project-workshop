import { useEffect, useMemo, useState } from "react";
import { AlertCircle, Loader2, Search } from "lucide-react";
import { toast } from "sonner";
import { Button } from "@/components/ui/button";
import { Checkbox } from "@/components/ui/checkbox";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import {
  computeAssignmentDiff,
  saveTemplateAssignments,
  type AdminTemplateRecord,
  type StaffMember,
} from "@/lib/templates";

interface AssignStaffDialogProps {
  template: AdminTemplateRecord | null;
  staff: StaffMember[];
  onOpenChange: (open: boolean) => void;
  onSaved: () => void;
}

export function AssignStaffDialog({
  template,
  staff,
  onOpenChange,
  onSaved,
}: AssignStaffDialogProps) {
  const [selectedIds, setSelectedIds] = useState<string[]>([]);
  const [search, setSearch] = useState("");
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (template) {
      setSelectedIds(template.assigned_user_ids);
      setSearch("");
      setError(null);
    }
  }, [template]);

  const filteredStaff = useMemo(() => {
    const q = search.trim().toLowerCase();
    if (!q) return staff;
    return staff.filter(
      (s) =>
        s.full_name.toLowerCase().includes(q) ||
        s.email.toLowerCase().includes(q) ||
        s.role.toLowerCase().includes(q),
    );
  }, [staff, search]);

  const selectedSet = useMemo(() => new Set(selectedIds), [selectedIds]);
  const diff = useMemo(
    () =>
      template
        ? computeAssignmentDiff(template.assigned_user_ids, selectedIds)
        : { toAdd: [], toRemove: [] },
    [template, selectedIds],
  );

  function toggleUser(userId: string) {
    setSelectedIds((prev) =>
      prev.includes(userId) ? prev.filter((id) => id !== userId) : [...prev, userId],
    );
  }

  function selectActiveStaff() {
    const activeIds = staff
      .filter((s) => s.role === "staff" && s.status === "active")
      .map((s) => s.id);
    setSelectedIds((prev) => [...new Set([...prev, ...activeIds])]);
  }

  async function handleSave() {
    if (!template) return;
    setError(null);
    setSaving(true);
    try {
      const result = await saveTemplateAssignments(
        template.id,
        template.name,
        template.assigned_user_ids,
        selectedIds,
      );
      if (result.added === 0 && result.removed === 0) {
        onOpenChange(false);
        return;
      }
      if (result.auditError) {
        toast.warning("Assignments updated, but activity logging failed.");
      } else {
        toast.success(
          `Saved assignments (${result.added} added, ${result.removed} removed)`,
        );
      }
      onOpenChange(false);
      onSaved();
    } catch (err) {
      setError(err instanceof Error ? err.message : "Could not update assignments.");
    } finally {
      setSaving(false);
    }
  }

  return (
    <Dialog open={!!template} onOpenChange={(next) => !saving && onOpenChange(next)}>
      <DialogContent className="sm:max-w-lg">
        <DialogHeader>
          <DialogTitle>Assign staff</DialogTitle>
          <DialogDescription>
            {template ? (
              <>
                Choose who can access <span className="font-medium text-foreground">{template.name}</span>.
                {template.status !== "active" && (
                  <span className="mt-1 block text-warning">
                    Staff can only use this template once its status is Active.
                  </span>
                )}
              </>
            ) : (
              "Manage staff access for this template."
            )}
          </DialogDescription>
        </DialogHeader>

        <div className="space-y-4">
          {error && (
            <div
              role="alert"
              className="flex items-start gap-2.5 rounded-lg border border-destructive/40 bg-destructive/10 px-3.5 py-2.5 text-sm text-destructive"
            >
              <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
              <span>{error}</span>
            </div>
          )}

          <div className="flex flex-col gap-2 sm:flex-row sm:items-center">
            <div className="relative flex-1">
              <Search className="pointer-events-none absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-muted-foreground" />
              <Input
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search by name or email…"
                className="pl-9"
              />
            </div>
            <div className="flex items-center gap-2 shrink-0">
              <Button type="button" variant="outline" size="sm" onClick={selectActiveStaff}>
                Select active staff
              </Button>
              <Button type="button" variant="ghost" size="sm" onClick={() => setSelectedIds([])}>
                Clear
              </Button>
            </div>
          </div>

          <div className="max-h-72 divide-y overflow-y-auto rounded-lg border">
            {staff.length === 0 ? (
              <p className="px-4 py-8 text-center text-sm text-muted-foreground">
                No staff profiles found yet.
              </p>
            ) : filteredStaff.length === 0 ? (
              <p className="px-4 py-8 text-center text-sm text-muted-foreground">
                No matching staff members.
              </p>
            ) : (
              filteredStaff.map((member) => {
                const displayName = member.full_name.trim() || member.email || "Unnamed user";
                const checked = selectedSet.has(member.id);
                return (
                  <label
                    key={member.id}
                    className="flex cursor-pointer items-center gap-3 px-3.5 py-2.5 text-sm transition-colors hover:bg-muted/50"
                  >
                    <Checkbox
                      checked={checked}
                      onCheckedChange={() => toggleUser(member.id)}
                    />
                    <div className="min-w-0 flex-1">
                      <p className="truncate font-medium text-foreground">{displayName}</p>
                      <p className="truncate text-xs text-muted-foreground">
                        {member.email}
                        <span aria-hidden="true"> · </span>
                        {member.role === "admin" ? "Admin (full access)" : "Staff"}
                        {member.status === "suspended" && (
                          <>
                            <span aria-hidden="true"> · </span>
                            <span className="font-medium text-destructive">Suspended</span>
                          </>
                        )}
                      </p>
                    </div>
                  </label>
                );
              })
            )}
          </div>

          <p className="text-xs text-muted-foreground tabular-nums">
            {selectedIds.length} selected
            {(diff.toAdd.length > 0 || diff.toRemove.length > 0) && (
              <>
                <span aria-hidden="true"> · </span>
                {diff.toAdd.length} to add, {diff.toRemove.length} to remove
              </>
            )}
          </p>
        </div>

        <DialogFooter className="gap-2 sm:gap-0">
          <Button
            type="button"
            variant="outline"
            disabled={saving}
            onClick={() => onOpenChange(false)}
          >
            Cancel
          </Button>
          <Button
            type="button"
            disabled={saving || (diff.toAdd.length === 0 && diff.toRemove.length === 0)}
            onClick={handleSave}
          >
            {saving ? (
              <>
                <Loader2 className="h-4 w-4 animate-spin" />
                Saving…
              </>
            ) : (
              "Save assignments"
            )}
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}
