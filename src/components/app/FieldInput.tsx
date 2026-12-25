import { Checkbox } from "@/components/ui/checkbox";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Textarea } from "@/components/ui/textarea";
import { isTruthyCheckbox, type FieldDef } from "@/lib/generate";
import { resolveFieldType } from "@/lib/recognition";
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

  return (
    <div className={type === "textarea" || type === "address" ? "sm:col-span-2" : ""}>
      <Label htmlFor={id}>
        {field.label}
        {field.required && <span className="text-primary"> *</span>}
      </Label>
      {type === "textarea" || type === "address" ? (
        <Textarea
          id={id}
          className={cls}
          rows={type === "address" ? 3 : 3}
          placeholder={type === "address" ? "Street, city, state" : undefined}
          value={value}
          onChange={(e) => onChange(e.target.value)}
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
          onChange={(e) => onChange(e.target.value)}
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
    </div>
  );
}
