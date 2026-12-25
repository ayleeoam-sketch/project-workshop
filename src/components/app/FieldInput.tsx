import { AlertTriangle } from "lucide-react";
import { Checkbox } from "@/components/ui/checkbox";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Textarea } from "@/components/ui/textarea";
import { evaluateFieldTextFit, isTruthyCheckbox, type FieldDef } from "@/lib/generate";
import { resolveFieldType } from "@/lib/recognition";
import { formatOverflowWarning, resolveTextFitConfig } from "@/lib/text-fit";
import { ImageFieldInput } from "./ImageFieldInput";
import { SelectBox } from "./ui";

export function FieldInput({
  field,
  value,
  onChange,
  invalid,
}: {
  field: FieldDef;
  value: string;
  onChange: (v: string) => void;
  invalid?: boolean;
}) {
  const id = `f-${field.key}`;
  const cls = invalid ? "mt-1.5 border-destructive" : "mt-1.5";
  const type = resolveFieldType(field.field_type, field.position);

  if (type === "image") {
    return (
      <ImageFieldInput
        field={field}
        value={value}
        onChange={onChange}
        invalid={invalid}
      />
    );
  }

  if (type === "checkbox") {
    const checked = isTruthyCheckbox(value);
    return (
      <div className="flex flex-col justify-center">
        <label
          htmlFor={id}
          className="flex cursor-pointer items-center gap-2.5 rounded-md border border-input bg-card px-3 py-2.5 text-sm"
        >
          <Checkbox
            id={id}
            checked={checked}
            onCheckedChange={(next) => onChange(next === true ? "Yes" : "No")}
          />
          <span className="font-medium text-foreground">
            {field.label}
            {field.required && <span className="text-primary"> *</span>}
          </span>
        </label>
        {invalid && <p className="mt-1 text-xs text-destructive">Required</p>}
      </div>
    );
  }

  const fitConfig = field.position?.text_fit
    ? resolveTextFitConfig(field.position.text_fit, type, field.position.size)
    : null;
  const maxChars = fitConfig?.maxChars ?? null;
  const strictMax = Boolean(fitConfig?.strictMaxChars && maxChars !== null);
  const remaining = maxChars !== null ? maxChars - value.length : null;
  const fitResult = field.position?.text_fit ? evaluateFieldTextFit(field, value) : null;
  const overflowWarning =
    fitResult && fitConfig
      ? formatOverflowWarning(fitResult, fitConfig.minFontSize, fitConfig.mode)
      : null;

  const handleTextChange = (next: string) => {
    // Only prevent exceeding maxChars when strict mode is explicitly enabled
    // and the user is adding characters (never silently truncate pre-existing input).
    if (strictMax && maxChars !== null && next.length > maxChars && next.length > value.length) {
      return;
    }
    onChange(next);
  };

  return (
    <div className={type === "textarea" || type === "address" ? "sm:col-span-2" : ""}>
      <div className="flex items-center justify-between gap-2">
        <Label htmlFor={id}>
          {field.label}
          {field.required && <span className="text-primary"> *</span>}
        </Label>
        {maxChars !== null && (
          <span
            className={
              remaining !== null && remaining < 0
                ? "text-[11px] font-medium text-destructive tabular-nums"
                : remaining !== null && remaining <= Math.max(5, Math.round(maxChars * 0.1))
                  ? "text-[11px] font-medium text-warning tabular-nums"
                  : "text-[11px] text-muted-foreground tabular-nums"
            }
          >
            {remaining !== null && remaining >= 0
              ? `${remaining} left`
              : `${value.length}/${maxChars}`}
          </span>
        )}
      </div>

      {type === "textarea" || type === "address" ? (
        <Textarea
          id={id}
          className={cls}
          rows={3}
          placeholder={type === "address" ? "Street, city, state" : undefined}
          value={value}
          onChange={(e) => handleTextChange(e.target.value)}
        />
      ) : type === "select" ? (
        <SelectBox id={id} className={cls} value={value} onChange={(e) => onChange(e.target.value)}>
          <option value="">Choose…</option>
          {field.options.map((o) => (
            <option key={o} value={o}>
              {o}
            </option>
          ))}
        </SelectBox>
      ) : (
        <Input
          id={id}
          className={cls}
          value={value}
          onChange={(e) => handleTextChange(e.target.value)}
          placeholder={
            type === "signature"
              ? "Type full name as signature"
              : type === "email"
                ? "name@example.com"
                : type === "phone"
                  ? "+234 800 000 0000"
                  : undefined
          }
          type={
            type === "number"
              ? "number"
              : type === "date"
                ? "date"
                : type === "email"
                  ? "email"
                  : type === "phone"
                    ? "tel"
                    : "text"
          }
        />
      )}

      {invalid && <p className="mt-1 text-xs text-destructive">Required</p>}
      {overflowWarning && (
        <p className="mt-1 flex items-start gap-1 text-[11px] text-warning">
          <AlertTriangle className="mt-0.5 h-3 w-3 shrink-0" />
          <span>{overflowWarning}</span>
        </p>
      )}
      {!overflowWarning && fitResult && fitConfig && value.trim() && fitResult.fontSize < fitConfig.defaultFontSize && (
        <p className="mt-1 text-[11px] text-muted-foreground tabular-nums">
          Auto-fitted to {fitResult.fontSize} pt to stay within field boundary.
        </p>
      )}
      {!overflowWarning && fitResult && fitConfig && value.trim() && fitResult.brokenWords && (
        <p className="mt-1 text-[11px] text-muted-foreground">
          Long word will break safely across lines to stay within the field boundary.
        </p>
      )}
    </div>
  );
}
