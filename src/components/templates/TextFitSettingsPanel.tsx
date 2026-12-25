import { useState } from "react";
import { AlertTriangle, ChevronDown, Sparkles } from "lucide-react";
import { Checkbox } from "@/components/ui/checkbox";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { defaultDimensionsForType, type PdfPosition } from "@/lib/recognition";
import type { TemplateFieldRecord } from "@/lib/templates";
import {
  buildSmartTextFitConfig,
  fitTextInBox,
  formatOverflowWarning,
  inferSmartFieldProfile,
  resolveTextFitConfig,
  TEXT_FIT_MODE_OPTIONS,
  type TextFitConfig,
  type TextFitMode,
  type TextHorizontalAlign,
  type TextOverflowBehavior,
  type TextVerticalAlign,
} from "@/lib/text-fit";
import { cn } from "@/lib/utils";

interface TextFitSettingsPanelProps {
  field: TemplateFieldRecord;
  isPdf: boolean;
  sampleText?: string | undefined;
  onUpdatePosition: (next: PdfPosition) => void;
}

const PROFILE_LABELS: Record<ReturnType<typeof inferSmartFieldProfile>, string> = {
  full_name: "Name — keeps style, shrinks gently if long",
  institution: "Institution — wraps naturally where space permits",
  address: "Address — supports multiple lines automatically",
  id_number: "ID / Code — stays on one line, shrinks to fit",
  date: "Date — preserves original formatting",
  short_label: "Short value — preserves original size",
  contact: "Contact — stays on one line, shrinks if long",
  general: "Smart fit — wraps and adjusts gently if needed",
};

export function TextFitSettingsPanel({
  field,
  isPdf,
  sampleText,
  onUpdatePosition,
}: TextFitSettingsPanelProps) {
  const defaults = defaultDimensionsForType(field.field_type);
  const pos: PdfPosition = field.position ?? {
    page: 1,
    x: 0,
    y: 0,
    size: 11,
    width: defaults.width,
    height: defaults.height,
  };
  const boxW = Math.max(16, Math.round(pos.width ?? defaults.width));
  const boxH = Math.max(12, Math.round(pos.height ?? defaults.height));
  const cfg = resolveTextFitConfig(pos.text_fit, field.field_type, pos.size);
  const isSmartAuto = pos.text_fit?.smartAuto !== false && (!pos.text_fit || pos.text_fit.smartAuto === true);
  const [showAdvanced, setShowAdvanced] = useState(!isSmartAuto);

  const profile = inferSmartFieldProfile(field.key, field.label, field.field_type);

  const patchFit = (patch: Partial<TextFitConfig>) => {
    const merged = resolveTextFitConfig(
      { ...cfg, ...patch, smartAuto: false },
      field.field_type,
      pos.size,
    );
    onUpdatePosition({
      ...pos,
      size: merged.defaultFontSize,
      width: boxW,
      height: boxH,
      text_fit: merged,
    });
  };

  const toggleSmartAuto = (enabled: boolean) => {
    if (enabled) {
      const autoCfg = buildSmartTextFitConfig(profile, {
        fontSizePt: pos.size || cfg.defaultFontSize,
        availableWidthPt: boxW,
        availableHeightPt: boxH,
        inTableCell: true,
        hasInlineLabel: false,
      });
      onUpdatePosition({
        ...pos,
        size: autoCfg.defaultFontSize,
        width: boxW,
        height: boxH,
        text_fit: autoCfg,
      });
      setShowAdvanced(false);
    } else {
      onUpdatePosition({
        ...pos,
        size: cfg.defaultFontSize,
        width: boxW,
        height: boxH,
        text_fit: { ...cfg, smartAuto: false },
      });
      setShowAdvanced(true);
    }
  };

  const patchBounds = (patch: { x?: number; y?: number; width?: number; height?: number }) => {
    onUpdatePosition({
      ...pos,
      ...patch,
      size: cfg.defaultFontSize,
      text_fit: isSmartAuto ? { ...cfg, smartAuto: true } : { ...cfg, smartAuto: false },
    });
  };

  const previewInput =
    sampleText && sampleText.trim().length > 0
      ? sampleText
      : field.field_type === "address"
        ? "14 Victoria Island Boulevard, Suite 204, Lagos State"
        : `Sample ${field.label || "field text"}`;

  const fitResult = fitTextInBox(previewInput, Math.max(8, boxW - 4), Math.max(6, boxH - 2), cfg);
  const warning = formatOverflowWarning(fitResult, cfg.minFontSize, cfg.mode);
  const activeModeMeta = TEXT_FIT_MODE_OPTIONS.find((opt) => opt.value === cfg.mode);
  const previewScale = Math.min(1, 290 / Math.max(1, boxW));
  const previewWidthPx = Math.round(boxW * previewScale);
  const previewHeightPx = Math.max(24, Math.round(boxH * previewScale));

  return (
    <div className="space-y-3 rounded-lg border bg-muted/30 p-3 text-xs">
      {/* Default Smart Fit header & toggle */}
      <div className="flex items-start justify-between gap-2">
        <div className="space-y-0.5">
          <div className="flex items-center gap-1.5 font-semibold text-foreground">
            <Sparkles className="h-3.5 w-3.5 text-primary" />
            <span>Automatic Smart Fit</span>
          </div>
          <p className="text-[11px] leading-snug text-muted-foreground">
            {isSmartAuto
              ? PROFILE_LABELS[profile]
              : "Using custom manual fitting settings."}
          </p>
        </div>
        <button
          type="button"
          role="switch"
          aria-checked={isSmartAuto}
          onClick={() => toggleSmartAuto(!isSmartAuto)}
          className={cn(
            "shrink-0 rounded-full px-2.5 py-1 text-[11px] font-medium transition-colors",
            isSmartAuto
              ? "bg-primary text-primary-foreground"
              : "border bg-card text-muted-foreground hover:text-foreground",
          )}
        >
          {isSmartAuto ? "ON" : "OFF"}
        </button>
      </div>

      {/* Live visual boundary preview */}
      <div className="space-y-1.5 border-t pt-2.5">
        <div className="flex items-center justify-between text-[11px] text-muted-foreground">
          <span>Fit preview</span>
          <span className="tabular-nums">
            {fitResult.fontSize < cfg.defaultFontSize
              ? `Adjusted to ${fitResult.fontSize} pt`
              : `Original ${fitResult.fontSize} pt`}
            {" · "}
            {fitResult.lines.length} line{fitResult.lines.length === 1 ? "" : "s"}
          </span>
        </div>
        <div className="flex justify-center rounded border border-dashed bg-white p-2">
          <div
            className={cn(
              "flex flex-col border border-primary/50 bg-primary/5 px-1 text-slate-900",
              cfg.verticalAlign === "top"
                ? "justify-start"
                : cfg.verticalAlign === "bottom"
                  ? "justify-end"
                  : "justify-center",
              cfg.textAlign === "center"
                ? "items-center text-center"
                : cfg.textAlign === "right"
                  ? "items-end text-right"
                  : "items-start text-left",
              fitResult.clipped && "overflow-hidden",
            )}
            style={{
              width: `${previewWidthPx}px`,
              minHeight: `${previewHeightPx}px`,
              height: `${previewHeightPx}px`,
              fontSize: `${Math.max(6, fitResult.fontSize * previewScale)}px`,
              lineHeight: cfg.lineSpacing,
            }}
          >
            {fitResult.lines.map((line, idx) => (
              <span key={idx} className="block w-full whitespace-pre">
                {line || "\u00a0"}
              </span>
            ))}
          </div>
        </div>
        {warning && (
          <p className="flex items-start gap-1 text-[11px] text-warning">
            <AlertTriangle className="mt-0.5 h-3 w-3 shrink-0" />
            <span>{warning}</span>
          </p>
        )}
        {!warning && fitResult.brokenWords && (
          <p className="text-[11px] text-muted-foreground">
            Long word will wrap safely across lines to stay inside the space.
          </p>
        )}
      </div>

      {/* Collapsible Advanced Settings */}
      <div className="border-t pt-2">
        <button
          type="button"
          onClick={() => setShowAdvanced((v) => !v)}
          className="flex w-full items-center justify-between text-[11px] font-medium text-muted-foreground transition-colors hover:text-foreground"
        >
          <span>Advanced settings (optional)</span>
          <ChevronDown
            className={cn("h-3.5 w-3.5 transition-transform", showAdvanced && "rotate-180")}
          />
        </button>

        {showAdvanced && (
          <div className="mt-3 space-y-3">
            {/* Dimensions & Position */}
            <div className={cn("grid gap-2 tabular-nums", isPdf ? "grid-cols-2 sm:grid-cols-4" : "grid-cols-2")}>
              {isPdf && (
                <>
                  <div>
                    <Label className="text-[11px] text-muted-foreground">X (pt)</Label>
                    <Input
                      type="number"
                      min={0}
                      className="mt-1 h-7 px-2 text-xs"
                      value={Math.round(pos.x)}
                      onChange={(e) => patchBounds({ x: Math.max(0, Number(e.target.value) || 0) })}
                    />
                  </div>
                  <div>
                    <Label className="text-[11px] text-muted-foreground">Y (pt)</Label>
                    <Input
                      type="number"
                      min={0}
                      className="mt-1 h-7 px-2 text-xs"
                      value={Math.round(pos.y)}
                      onChange={(e) => patchBounds({ y: Math.max(0, Number(e.target.value) || 0) })}
                    />
                  </div>
                </>
              )}
              <div>
                <Label className="text-[11px] text-muted-foreground">Width (pt)</Label>
                <Input
                  type="number"
                  min={20}
                  max={800}
                  className="mt-1 h-7 px-2 text-xs"
                  value={boxW}
                  onChange={(e) =>
                    patchBounds({ width: Math.max(20, Math.min(800, Number(e.target.value) || defaults.width)) })
                  }
                />
              </div>
              <div>
                <Label className="text-[11px] text-muted-foreground">Height (pt)</Label>
                <Input
                  type="number"
                  min={12}
                  max={600}
                  className="mt-1 h-7 px-2 text-xs"
                  value={boxH}
                  onChange={(e) =>
                    patchBounds({ height: Math.max(12, Math.min(600, Number(e.target.value) || defaults.height)) })
                  }
                />
              </div>
            </div>

            {/* Mode */}
            <div className="space-y-1">
              <Label className="text-[11px] text-muted-foreground">Fitting mode</Label>
              <select
                value={cfg.mode}
                onChange={(e) => patchFit({ mode: e.target.value as TextFitMode })}
                className="h-8 w-full rounded-md border border-input bg-card px-2 text-xs text-foreground"
              >
                {TEXT_FIT_MODE_OPTIONS.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    {opt.label}
                  </option>
                ))}
              </select>
              {activeModeMeta && (
                <p className="text-[11px] leading-snug text-muted-foreground">
                  {activeModeMeta.description}
                </p>
              )}
            </div>

            {/* Font size range */}
            <div className="grid grid-cols-3 gap-2 tabular-nums">
              <div>
                <Label className="text-[11px] text-muted-foreground">Min (pt)</Label>
                <Input
                  type="number"
                  min={4}
                  max={48}
                  step={0.5}
                  className="mt-1 h-7 px-2 text-xs"
                  value={cfg.minFontSize}
                  onChange={(e) => patchFit({ minFontSize: Number(e.target.value) || 6 })}
                />
              </div>
              <div>
                <Label className="text-[11px] text-muted-foreground">Default (pt)</Label>
                <Input
                  type="number"
                  min={4}
                  max={72}
                  step={0.5}
                  className="mt-1 h-7 px-2 text-xs"
                  value={cfg.defaultFontSize}
                  onChange={(e) => patchFit({ defaultFontSize: Number(e.target.value) || 11 })}
                />
              </div>
              <div>
                <Label className="text-[11px] text-muted-foreground">Max (pt)</Label>
                <Input
                  type="number"
                  min={6}
                  max={72}
                  step={0.5}
                  className="mt-1 h-7 px-2 text-xs"
                  value={cfg.maxFontSize}
                  onChange={(e) => patchFit({ maxFontSize: Number(e.target.value) || 16 })}
                />
              </div>
            </div>

            {/* Limits & line spacing */}
            <div className="grid grid-cols-3 gap-2 tabular-nums">
              <div>
                <Label className="text-[11px] text-muted-foreground">Max chars</Label>
                <Input
                  type="number"
                  min={0}
                  max={10000}
                  placeholder="None"
                  className="mt-1 h-7 px-2 text-xs"
                  value={cfg.maxChars ?? ""}
                  onChange={(e) => {
                    const raw = e.target.value.trim();
                    patchFit({ maxChars: raw ? Math.max(1, Number(raw) || 1) : null });
                  }}
                />
              </div>
              <div>
                <Label className="text-[11px] text-muted-foreground">Max lines</Label>
                <Input
                  type="number"
                  min={0}
                  max={100}
                  placeholder="Auto"
                  className="mt-1 h-7 px-2 text-xs"
                  value={cfg.maxLines ?? ""}
                  onChange={(e) => {
                    const raw = e.target.value.trim();
                    patchFit({ maxLines: raw ? Math.max(1, Number(raw) || 1) : null });
                  }}
                />
              </div>
              <div>
                <Label className="text-[11px] text-muted-foreground">Line gap</Label>
                <Input
                  type="number"
                  min={0.9}
                  max={3.0}
                  step={0.05}
                  className="mt-1 h-7 px-2 text-xs"
                  value={cfg.lineSpacing}
                  onChange={(e) => patchFit({ lineSpacing: Number(e.target.value) || 1.2 })}
                />
              </div>
            </div>

            {/* Alignment & overflow */}
            <div className="grid grid-cols-3 gap-2">
              <div>
                <Label className="text-[11px] text-muted-foreground">Align</Label>
                <select
                  value={cfg.textAlign}
                  onChange={(e) => patchFit({ textAlign: e.target.value as TextHorizontalAlign })}
                  className="mt-1 h-7 w-full rounded-md border border-input bg-card px-1.5 text-xs text-foreground"
                >
                  <option value="left">Left</option>
                  <option value="center">Center</option>
                  <option value="right">Right</option>
                </select>
              </div>
              <div>
                <Label className="text-[11px] text-muted-foreground">Vertical</Label>
                <select
                  value={cfg.verticalAlign}
                  onChange={(e) => patchFit({ verticalAlign: e.target.value as TextVerticalAlign })}
                  className="mt-1 h-7 w-full rounded-md border border-input bg-card px-1.5 text-xs text-foreground"
                >
                  <option value="top">Top</option>
                  <option value="middle">Middle</option>
                  <option value="bottom">Bottom</option>
                </select>
              </div>
              <div>
                <Label className="text-[11px] text-muted-foreground">Overflow</Label>
                <select
                  value={cfg.overflow}
                  onChange={(e) => patchFit({ overflow: e.target.value as TextOverflowBehavior })}
                  className="mt-1 h-7 w-full rounded-md border border-input bg-card px-1.5 text-xs text-foreground"
                >
                  <option value="warn">Warn</option>
                  <option value="clip">Clip</option>
                  <option value="strict">Block</option>
                </select>
              </div>
            </div>

            {cfg.maxChars !== null && (
              <label className="flex cursor-pointer items-center gap-2 text-[11px] text-foreground">
                <Checkbox
                  checked={cfg.strictMaxChars}
                  onCheckedChange={(v) => patchFit({ strictMaxChars: v === true })}
                />
                Prevent typing past {cfg.maxChars} characters
              </label>
            )}
          </div>
        )}
      </div>
    </div>
  );
}
