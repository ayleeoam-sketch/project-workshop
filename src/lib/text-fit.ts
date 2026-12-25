// Pure intelligent text-fitting engine shared by PDF generation, DOCX generation,
// Field Studio live preview, and document-generation forms.
// Zero character stretching or silent truncation.

export type TextFitMode = "auto-fit" | "wrap" | "wrap-auto-fit" | "fixed" | "clip";
export type TextHorizontalAlign = "left" | "center" | "right";
export type TextVerticalAlign = "top" | "middle" | "bottom";
export type TextOverflowBehavior = "warn" | "clip" | "strict";

export type SmartFieldProfile =
  | "full_name"
  | "institution"
  | "address"
  | "id_number"
  | "date"
  | "short_label"
  | "contact"
  | "general";

export interface TextFitConfig {
  /** When true (default), layout analysis and field context choose optimal fitting rules automatically. */
  smartAuto?: boolean | undefined;
  mode: TextFitMode;
  minFontSize: number; // pt (e.g. 6..36)
  maxFontSize: number; // pt (e.g. 7..72)
  defaultFontSize: number; // pt
  maxChars: number | null;
  strictMaxChars: boolean;
  maxLines: number | null;
  lineSpacing: number; // multiplier (e.g. 1.0..2.5)
  wrap: boolean;
  textAlign: TextHorizontalAlign;
  verticalAlign: TextVerticalAlign;
  overflow: TextOverflowBehavior;
}

export type TextFitOverflowReason =
  | "none"
  | "exceeds-height"
  | "exceeds-width"
  | "exceeds-max-lines"
  | "exceeds-max-chars";

export interface TextFitResult {
  lines: string[];
  fontSize: number;
  lineHeight: number;
  contentHeight: number;
  maxLineWidth: number;
  overflows: boolean;
  clipped: boolean;
  brokenWords: boolean;
  reason: TextFitOverflowReason;
  reasons: TextFitOverflowReason[];
  charCount: number;
  maxChars: number | null;
  charsExceeded: boolean;
}

export type WidthMeasureFn = (text: string, fontSizePt: number) => number;

export type PartialTextFitConfig = {
  [K in keyof TextFitConfig]?: TextFitConfig[K] | undefined;
};

export const TEXT_FIT_MODE_OPTIONS: { value: TextFitMode; label: string; description: string }[] = [
  {
    value: "wrap-auto-fit",
    label: "Wrap + Auto fit (Recommended)",
    description: "Wrap onto multiple lines, then shrink font size down to minimum if needed.",
  },
  {
    value: "auto-fit",
    label: "Auto fit (Single line)",
    description: "Keep text on a single line and shrink font size down to minimum.",
  },
  {
    value: "wrap",
    label: "Wrap text",
    description: "Wrap onto multiple lines at the default font size without shrinking.",
  },
  {
    value: "fixed",
    label: "Fixed size",
    description: "Keep the exact default font size and warn if text exceeds the boundary.",
  },
  {
    value: "clip",
    label: "Clip overflow",
    description: "Explicitly clip any text extending beyond the field boundary.",
  },
];

export function inferSmartFieldProfile(
  key: string,
  label: string,
  fieldType: string,
  context = "",
): SmartFieldProfile {
  if (fieldType === "address" || fieldType === "textarea") return "address";
  if (fieldType === "date") return "date";
  if (fieldType === "email" || fieldType === "phone") return "contact";

  const haystack = `${key} ${label} ${context}`.replace(/[_\-.]+/g, " ").toLowerCase();

  if (
    /\b(?:matric(?:ulation)?|reg(?:istration)?|staff\s*id|employee\s*id|student\s*id|passport\s*no|passport\s*number|nin|bvn|tin|pin|ref(?:erence)?\s*(?:no|number|code|id)?|invoice\s*(?:no|number)?|receipt\s*(?:no|number)?|account\s*(?:no|number)?|serial|certificate\s*(?:no|number)|id\s*(?:no|number|code)?|code)\b/.test(
      haystack,
    )
  ) {
    return "id_number";
  }
  if (/\b(?:date|dob|birth|issued\s+on|effective\s+date|expiry|deadline)\b/.test(haystack)) {
    return "date";
  }
  if (/\b(?:address|residence|residential|street|postal|location|remarks?|comments?|notes?|description|bio|summary)\b/.test(haystack)) {
    return "address";
  }
  if (
    /\b(?:institution|university|school|ministry|department|dept|faculty|company|organi[sz]ation|employer|hospital|bank|agency|college|polytechnic|academy|office|branch|establishment|authority|corp(?:oration)?)\b/.test(
      haystack,
    )
  ) {
    return "institution";
  }
  if (
    /\b(?:gender|sex|level|title|prefix|salutation|initials|status|grade|class|age|marital|currency|blood\s*group|nationality|state|lga|country)\b/.test(
      haystack,
    )
  ) {
    return "short_label";
  }
  if (/\b(?:e-?mail|phone|tel(?:ephone)?|mobile|gsm|website|url|link)\b/.test(haystack)) {
    return "contact";
  }
  if (
    fieldType === "signature" ||
    /\b(?:full\s*name|surname|first\s*name|last\s*name|middle\s*name|applicant|candidate|student|employee|recipient|client|beneficiary|signatory|name)\b/.test(
      haystack,
    )
  ) {
    return "full_name";
  }
  return "general";
}

export interface SmartLayoutHints {
  fontSizePt: number;
  availableWidthPt: number;
  availableHeightPt: number;
  inTableCell: boolean;
  hasInlineLabel: boolean;
  textAlign?: TextHorizontalAlign | undefined;
  verticalAlign?: TextVerticalAlign | undefined;
  lineSpacing?: number | undefined;
  rowHeightRule?: "exact" | "atLeast" | "auto" | null | undefined;
}

export function buildSmartTextFitConfig(
  profile: SmartFieldProfile,
  hints: SmartLayoutHints,
): TextFitConfig {
  const baseSize = roundHalf(clampNum(hints.fontSizePt || 11, 6, 48));
  const align: TextHorizontalAlign = hints.textAlign ?? "left";
  const vAlign: TextVerticalAlign =
    hints.verticalAlign ?? (profile === "address" ? "top" : "middle");
  const lineGap =
    hints.lineSpacing ?? (profile === "address" ? 1.2 : profile === "institution" ? 1.15 : 1.12);
  const canWrap =
    profile === "address" ||
    profile === "institution" ||
    (!hints.hasInlineLabel && (profile === "general" || (profile === "full_name" && hints.inTableCell)));
  const isStrictExact = hints.rowHeightRule === "exact";

  switch (profile) {
    case "id_number":
    case "contact":
      return {
        smartAuto: true,
        mode: "auto-fit",
        minFontSize: Math.min(baseSize, 6.5),
        maxFontSize: baseSize,
        defaultFontSize: baseSize,
        maxChars: null,
        strictMaxChars: false,
        maxLines: 1,
        lineSpacing: lineGap,
        wrap: false,
        textAlign: align,
        verticalAlign: vAlign,
        overflow: isStrictExact ? "clip" : "warn",
      };
    case "date":
      return {
        smartAuto: true,
        mode: "auto-fit",
        minFontSize: Math.min(baseSize, 8),
        maxFontSize: baseSize,
        defaultFontSize: baseSize,
        maxChars: null,
        strictMaxChars: false,
        maxLines: 1,
        lineSpacing: lineGap,
        wrap: false,
        textAlign: align,
        verticalAlign: vAlign,
        overflow: "warn",
      };
    case "short_label":
      return {
        smartAuto: true,
        mode: "fixed",
        minFontSize: Math.min(baseSize, 8.5),
        maxFontSize: baseSize,
        defaultFontSize: baseSize,
        maxChars: null,
        strictMaxChars: false,
        maxLines: 1,
        lineSpacing: lineGap,
        wrap: false,
        textAlign: align,
        verticalAlign: vAlign,
        overflow: "warn",
      };
    case "address":
      return {
        smartAuto: true,
        mode: "wrap-auto-fit",
        minFontSize: Math.min(baseSize, 7),
        maxFontSize: baseSize,
        defaultFontSize: baseSize,
        maxChars: null,
        strictMaxChars: false,
        maxLines: null,
        lineSpacing: lineGap,
        wrap: true,
        textAlign: align,
        verticalAlign: hints.verticalAlign ?? "top",
        overflow: isStrictExact ? "clip" : "warn",
      };
    case "institution":
      return {
        smartAuto: true,
        mode: "wrap-auto-fit",
        minFontSize: Math.min(baseSize, 6.5),
        maxFontSize: baseSize,
        defaultFontSize: baseSize,
        maxChars: null,
        strictMaxChars: false,
        maxLines: hints.hasInlineLabel ? 2 : 3,
        lineSpacing: lineGap,
        wrap: true,
        textAlign: align,
        verticalAlign: vAlign,
        overflow: isStrictExact ? "clip" : "warn",
      };
    case "full_name":
      return {
        smartAuto: true,
        mode: canWrap ? "wrap-auto-fit" : "auto-fit",
        minFontSize: Math.min(baseSize, 7),
        maxFontSize: baseSize,
        defaultFontSize: baseSize,
        maxChars: null,
        strictMaxChars: false,
        maxLines: canWrap ? 2 : 1,
        lineSpacing: lineGap,
        wrap: canWrap,
        textAlign: align,
        verticalAlign: vAlign,
        overflow: isStrictExact ? "clip" : "warn",
      };
    case "general":
    default:
      return {
        smartAuto: true,
        mode: canWrap ? "wrap-auto-fit" : "auto-fit",
        minFontSize: Math.min(baseSize, 6.5),
        maxFontSize: baseSize,
        defaultFontSize: baseSize,
        maxChars: null,
        strictMaxChars: false,
        maxLines: canWrap ? null : 1,
        lineSpacing: lineGap,
        wrap: canWrap,
        textAlign: align,
        verticalAlign: vAlign,
        overflow: isStrictExact ? "clip" : "warn",
      };
  }
}

export function defaultTextFitForField(
  fieldType: string,
  baseFontSize = 11,
): TextFitConfig {
  const safeBase = clampNum(baseFontSize || 11, 6, 48);
  const isMultiline = fieldType === "address" || fieldType === "textarea";
  return {
    smartAuto: true,
    mode: "wrap-auto-fit",
    minFontSize: Math.min(safeBase, isMultiline ? 7 : 6.5),
    maxFontSize: Math.max(safeBase, fieldType === "signature" ? 22 : 16),
    defaultFontSize: safeBase,
    maxChars: null,
    strictMaxChars: false,
    maxLines: null,
    lineSpacing: isMultiline ? 1.25 : 1.15,
    wrap: true,
    textAlign: "left",
    verticalAlign: isMultiline ? "top" : "middle",
    overflow: "warn",
  };
}

export function resolveTextFitConfig(
  raw: PartialTextFitConfig | null | undefined,
  fieldType = "text",
  fallbackSize?: number,
): TextFitConfig {
  const base = defaultTextFitForField(fieldType, fallbackSize ?? raw?.defaultFontSize ?? 11);
  const mode: TextFitMode =
    raw?.mode === "auto-fit" ||
    raw?.mode === "wrap" ||
    raw?.mode === "wrap-auto-fit" ||
    raw?.mode === "fixed" ||
    raw?.mode === "clip"
      ? raw.mode
      : base.mode;

  const minFontSize = roundHalf(clampNum(raw?.minFontSize ?? base.minFontSize, 4, 48));
  const maxFontSize = roundHalf(clampNum(raw?.maxFontSize ?? base.maxFontSize, minFontSize, 72));
  const defaultFontSize = roundHalf(
    clampNum(raw?.defaultFontSize ?? fallbackSize ?? base.defaultFontSize, minFontSize, maxFontSize),
  );

  const rawMaxChars = raw?.maxChars;
  const maxChars =
    rawMaxChars === null || rawMaxChars === undefined || rawMaxChars === 0
      ? null
      : Math.max(1, Math.min(10_000, Math.round(Number(rawMaxChars))));

  const rawMaxLines = raw?.maxLines;
  const maxLines =
    rawMaxLines === null || rawMaxLines === undefined || rawMaxLines === 0
      ? null
      : Math.max(1, Math.min(100, Math.round(Number(rawMaxLines))));

  const lineSpacing = Math.round(clampNum(raw?.lineSpacing ?? base.lineSpacing, 0.9, 3.0) * 100) / 100;

  const textAlign: TextHorizontalAlign =
    raw?.textAlign === "center" || raw?.textAlign === "right" ? raw.textAlign : "left";

  const verticalAlign: TextVerticalAlign =
    raw?.verticalAlign === "top" || raw?.verticalAlign === "bottom" || raw?.verticalAlign === "middle"
      ? raw.verticalAlign
      : base.verticalAlign;

  const overflow: TextOverflowBehavior =
    raw?.overflow === "clip" || raw?.overflow === "strict" || raw?.overflow === "warn"
      ? raw.overflow
      : mode === "clip"
        ? "clip"
        : "warn";

  // Keep wrap consistent with explicit mode selection
  const wrap =
    mode === "wrap" || mode === "wrap-auto-fit"
      ? true
      : mode === "auto-fit"
        ? false
        : typeof raw?.wrap === "boolean"
          ? raw.wrap
          : base.wrap;

  return {
    ...(raw?.smartAuto !== undefined ? { smartAuto: raw.smartAuto } : {}),
    mode,
    minFontSize,
    maxFontSize,
    defaultFontSize,
    maxChars,
    strictMaxChars: Boolean(raw?.strictMaxChars),
    maxLines,
    lineSpacing,
    wrap,
    textAlign,
    verticalAlign,
    overflow,
  };
}

function clampNum(v: number, min: number, max: number): number {
  if (!Number.isFinite(v)) return min;
  return Math.min(max, Math.max(min, v));
}

function roundHalf(n: number): number {
  return Math.round(n * 2) / 2;
}

// Per-character proportional width factors relative to Helvetica/Calibri 1em.
const NARROW_CHARS = new Set([..."iIl1!.,:;'|`()[]{}"]);
const WIDE_CHARS = new Set([..."mwMW@#%&QOGD"]);

/**
 * Deterministic proportional width estimator used when a PDF font handle is not
 * available (e.g., DOCX pre-calculation, live Field Studio preview, unit tests).
 */
export function estimateTextWidthPt(text: string, fontSizePt: number): number {
  let units = 0;
  for (const ch of text) {
    if (ch === " ") units += 0.28;
    else if (NARROW_CHARS.has(ch)) units += 0.27;
    else if (WIDE_CHARS.has(ch)) units += 0.84;
    else if (ch >= "A" && ch <= "Z") units += 0.66;
    else if (ch >= "0" && ch <= "9") units += 0.56;
    else units += 0.52;
  }
  return units * fontSizePt;
}

function breakLongWord(
  word: string,
  maxWidth: number,
  fontSize: number,
  measure: WidthMeasureFn,
): string[] {
  if (maxWidth <= 0 || measure(word, fontSize) <= maxWidth) return [word];
  const chunks: string[] = [];
  let current = "";
  for (const ch of word) {
    const next = current + ch;
    if (current.length > 0 && measure(next, fontSize) > maxWidth) {
      chunks.push(current);
      current = ch;
    } else {
      current = next;
    }
  }
  if (current) chunks.push(current);
  return chunks;
}

function wrapTextWithMeta(
  text: string,
  maxWidth: number,
  fontSize: number,
  measure: WidthMeasureFn,
  wrapEnabled: boolean,
): { lines: string[]; brokenWords: boolean } {
  const normalized = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  if (!normalized) return { lines: [], brokenWords: false };

  if (!wrapEnabled) {
    return { lines: normalized.split("\n"), brokenWords: false };
  }

  const lines: string[] = [];
  let brokenWords = false;
  for (const rawLine of normalized.split("\n")) {
    const trimmed = rawLine.trim();
    if (!trimmed) {
      lines.push("");
      continue;
    }
    const words = trimmed.split(/\s+/);
    let current = "";

    for (const word of words) {
      const candidate = current ? `${current} ${word}` : word;
      if (measure(candidate, fontSize) <= maxWidth) {
        current = candidate;
        continue;
      }
      if (current) {
        lines.push(current);
      }
      // Handle exceptionally long unbroken tokens (emails, URLs, reference IDs)
      if (measure(word, fontSize) > maxWidth) {
        brokenWords = true;
        const pieces = breakLongWord(word, maxWidth, fontSize, measure);
        for (let i = 0; i < pieces.length - 1; i++) {
          lines.push(pieces[i]!);
        }
        current = pieces[pieces.length - 1] ?? "";
      } else {
        current = word;
      }
    }
    if (current) lines.push(current);
  }

  return { lines, brokenWords };
}

export function wrapTextForFit(
  text: string,
  maxWidth: number,
  fontSize: number,
  measure: WidthMeasureFn,
  wrapEnabled: boolean,
): string[] {
  return wrapTextWithMeta(text, maxWidth, fontSize, measure, wrapEnabled).lines;
}

/**
 * Produces text segments separated by explicit line breaks for DOCX `<w:br/>`.
 * Preserves natural spaces so Microsoft Word wraps normal multi-word text natively
 * using real font metrics, while explicitly breaking user newlines (`\n`) and
 * exceptionally long unbroken words that would otherwise overflow a fixed boundary.
 */
export function buildDocxSafeTextSegments(
  rawText: string,
  boxWidthPt: number,
  fontSizePt: number,
  wrapEnabled: boolean,
  measure: WidthMeasureFn = estimateTextWidthPt,
): string[] {
  const normalized = String(rawText ?? "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  if (!normalized) return [""];

  const safeWidth = Math.max(8, boxWidthPt);
  const rawLines = normalized.split("\n");
  if (!wrapEnabled) return rawLines;

  const out: string[] = [];
  for (const rawLine of rawLines) {
    if (!rawLine) {
      out.push("");
      continue;
    }
    // Check whether any single unbroken token exceeds the available width
    const tokens = rawLine.split(/(\s+)/);
    const hasOversizedToken = tokens.some(
      (tok) => tok.trim().length > 0 && measure(tok, fontSizePt) > safeWidth,
    );
    if (!hasOversizedToken) {
      out.push(rawLine);
      continue;
    }

    let current = "";
    for (const tok of tokens) {
      if (!tok) continue;
      if (/^\s+$/.test(tok)) {
        if (current) current += tok;
        continue;
      }
      if (measure(tok, fontSizePt) <= safeWidth) {
        current += tok;
        continue;
      }
      // Break only the oversized unbroken word; flush preceding text cleanly first if non-empty
      if (current.trim().length > 0) {
        out.push(current.trimEnd());
        current = "";
      }
      const chunks = breakLongWord(tok, safeWidth, fontSizePt, measure);
      for (let i = 0; i < chunks.length - 1; i++) {
        out.push(chunks[i]!);
      }
      current = chunks[chunks.length - 1] ?? "";
    }
    if (current || out.length === 0) out.push(current);
  }
  return out;
}

/**
 * Fits text inside a fixed width/height boundary without distorting characters
 * or reducing below `minFontSize`. Never silently truncates text.
 */
export function fitTextInBox(
  rawText: string,
  boxWidthPt: number,
  boxHeightPt: number,
  config: TextFitConfig,
  measure: WidthMeasureFn = estimateTextWidthPt,
): TextFitResult {
  const text = String(rawText ?? "");
  const charCount = text.length;
  const charsExceeded = config.maxChars !== null && charCount > config.maxChars;
  const safeWidth = Math.max(8, boxWidthPt);
  const safeHeight = Math.max(6, boxHeightPt);

  if (!text) {
    return {
      lines: [],
      fontSize: config.defaultFontSize,
      lineHeight: config.defaultFontSize * config.lineSpacing,
      contentHeight: 0,
      maxLineWidth: 0,
      overflows: false,
      clipped: false,
      brokenWords: false,
      reason: "none",
      reasons: [],
      charCount: 0,
      maxChars: config.maxChars,
      charsExceeded: false,
    };
  }

  const shouldShrink = config.mode === "auto-fit" || config.mode === "wrap-auto-fit";
  const allowWrap =
    config.mode === "wrap" ||
    config.mode === "wrap-auto-fit" ||
    (config.mode !== "auto-fit" && config.wrap);

  const evaluateAt = (size: number) => {
    const wrapped = wrapTextWithMeta(text, safeWidth, size, measure, allowWrap);
    const lines = wrapped.lines;
    const lineHeight = size * config.lineSpacing;
    const contentHeight = lines.length === 0 ? 0 : size + Math.max(0, lines.length - 1) * lineHeight;
    let maxLineWidth = 0;
    for (const line of lines) {
      const w = measure(line, size);
      if (w > maxLineWidth) maxLineWidth = w;
    }

    const exceedsWidth = maxLineWidth > safeWidth + 0.5;
    const exceedsMaxLines = config.maxLines !== null && lines.length > config.maxLines;
    const exceedsHeight = contentHeight > safeHeight + 0.5;

    return {
      lines,
      brokenWords: wrapped.brokenWords,
      fontSize: size,
      lineHeight,
      contentHeight,
      maxLineWidth,
      exceedsWidth,
      exceedsMaxLines,
      exceedsHeight,
      fits: !exceedsWidth && !exceedsMaxLines && !exceedsHeight,
    };
  };

  let best = evaluateAt(config.defaultFontSize);

  if (shouldShrink && (!best.fits || (allowWrap && best.brokenWords))) {
    // Pass 1: when wrapping caused a mid-word break, try shrinking down to minFontSize
    // to keep every word intact if possible while staying inside the box.
    let foundUnbrokenFit = false;
    let firstBrokenFit: typeof best | null = best.fits ? best : null;

    for (let size = config.defaultFontSize - 0.5; size >= config.minFontSize - 0.001; size -= 0.5) {
      const candidateSize = Math.max(config.minFontSize, roundHalf(size));
      const candidate = evaluateAt(candidateSize);
      if (candidate.fits && !candidate.brokenWords) {
        best = candidate;
        foundUnbrokenFit = true;
        break;
      }
      if (candidate.fits && !firstBrokenFit) {
        firstBrokenFit = candidate;
      }
      best = candidate;
      if (candidateSize <= config.minFontSize) break;
    }

    // If no size avoids mid-word breaking, choose the largest size that fits cleanly with word breaks.
    if (!foundUnbrokenFit && firstBrokenFit) {
      best = firstBrokenFit;
    }
  }

  const reasons: TextFitOverflowReason[] = [];
  if (charsExceeded) reasons.push("exceeds-max-chars");
  if (best.exceedsMaxLines) reasons.push("exceeds-max-lines");
  if (best.exceedsHeight) reasons.push("exceeds-height");
  if (best.exceedsWidth) reasons.push("exceeds-width");

  const clipped =
    (config.mode === "clip" || config.overflow === "clip") &&
    (best.exceedsHeight || best.exceedsMaxLines || best.exceedsWidth);

  return {
    lines: best.lines,
    fontSize: best.fontSize,
    lineHeight: best.lineHeight,
    contentHeight: best.contentHeight,
    maxLineWidth: best.maxLineWidth,
    overflows: reasons.length > 0,
    clipped,
    brokenWords: best.brokenWords,
    reason: reasons[0] ?? "none",
    reasons,
    charCount,
    maxChars: config.maxChars,
    charsExceeded,
  };
}

export function formatOverflowWarning(
  result: TextFitResult,
  minFontSize: number,
  mode?: TextFitMode,
): string | null {
  if (!result.overflows) return null;
  const isFixedSize = mode === "fixed" || mode === "wrap" || mode === "clip";
  if (result.reasons.includes("exceeds-max-chars") && result.maxChars !== null) {
    return `Exceeds character limit (${result.charCount}/${result.maxChars}).`;
  }
  if (result.reasons.includes("exceeds-max-lines")) {
    return isFixedSize
      ? `This text needs more lines than available at fixed ${result.fontSize} pt. Shorten it slightly to preserve the layout.`
      : `This text is too long for the available lines even after reducing to ${result.fontSize} pt (minimum ${minFontSize} pt). Consider shortening it.`;
  }
  if (result.reasons.includes("exceeds-height")) {
    return isFixedSize
      ? `This text is too tall for the available space at fixed ${result.fontSize} pt. Shorten it slightly to preserve the layout.`
      : `This text is too long to fit cleanly in the available space even after reducing to ${result.fontSize} pt (minimum ${minFontSize} pt).`;
  }
  if (result.reasons.includes("exceeds-width")) {
    return isFixedSize
      ? `This text is wider than the available space at fixed ${result.fontSize} pt. Shorten it slightly or adjust fit settings.`
      : `This text exceeds the available width even after reducing to ${result.fontSize} pt (minimum ${minFontSize} pt). Consider shortening it.`;
  }
  return "This text does not fit cleanly within the available space.";
}
