// Template analysis: extracts text and SUGGESTS fields from DOCX and PDF files.
// Nothing here modifies a template or saves fields automatically — an admin must
// review, edit, and confirm suggestions before saving.

import { analyzeFieldSmartFit } from "./docx-layout-analysis";
import type { ImageFieldConfig } from "./image-fields";
import type { TextFitConfig } from "./text-fit";

/** Optional reference to an existing embedded DOCX image for in-place replacement. */
export interface SourceDocxObjectRef {
  partName: string;
  rId: string;
  mediaPath: string;
  placement: "inline" | "floating";
}

/** UI-level field types supported across forms, detection, and manual placement. */
export type FieldType =
  | "text"
  | "number"
  | "date"
  | "email"
  | "phone"
  | "address"
  | "select"
  | "textarea"
  | "checkbox"
  | "signature"
  | "image";

/** Database-safe column values guaranteed to satisfy 0000_migration.sql CHECK constraint. */
export type DbFieldType = "text" | "number" | "date" | "select" | "textarea";

export type FieldOrigin = "auto" | "manual";

export interface PdfPosition {
  page: number; // 1-based
  x: number; // PDF points, origin bottom-left
  y: number; // PDF points, origin bottom-left
  size: number; // Font size in PDF points
  width?: number | undefined; // Field box width in PDF points
  height?: number | undefined; // Field box height in PDF points
  pageWidth?: number | undefined; // Intrinsic PDF page width in points
  pageHeight?: number | undefined; // Intrinsic PDF page height in points
  source?: FieldOrigin | undefined; // Auto-detected vs manually placed
  input_kind?: FieldType | undefined; // Preserves extended field types on existing DB constraint
  placeholder_text?: string | undefined; // Original text/placeholder matched or replaced in DOCX/PDF
  image_config?: ImageFieldConfig | undefined; // Dimensions, fit, align, max size, and accepted formats for image fields
  text_fit?: TextFitConfig | undefined; // Intelligent text-fitting, font-size range, wrapping, alignment, and character limit rules
  source_object?: SourceDocxObjectRef | undefined; // Links image fields to existing embedded DOCX drawing relationships
}

export interface FieldSuggestion {
  key: string;
  label: string;
  field_type: FieldType;
  source: "placeholder" | "bracket" | "blank" | "label";
  /** Document area where the suggestion was discovered (e.g. body, table, header, footer). */
  area?: "body" | "table" | "header" | "footer" | "pdf" | undefined;
  /** Exact raw token in the document (e.g. `{{Full Name}}`, `[Date]`, `______`). */
  rawMatch?: string | undefined;
  /** Text around the match so the admin can verify why it was suggested. */
  context: string;
  position?: PdfPosition | undefined;
}

export const FIELD_TYPE_OPTIONS: { value: FieldType; label: string }[] = [
  { value: "text", label: "Text" },
  { value: "number", label: "Number" },
  { value: "date", label: "Date" },
  { value: "email", label: "Email" },
  { value: "phone", label: "Phone" },
  { value: "address", label: "Address" },
  { value: "select", label: "Dropdown" },
  { value: "checkbox", label: "Checkbox" },
  { value: "signature", label: "Signature" },
  { value: "image", label: "Image" },
  { value: "textarea", label: "Long text" },
];

export function toDbFieldType(type: FieldType): DbFieldType {
  switch (type) {
    case "number":
      return "number";
    case "date":
      return "date";
    case "select":
    case "checkbox":
      return "select";
    case "address":
    case "textarea":
      return "textarea";
    case "email":
    case "phone":
    case "signature":
    case "image":
    case "text":
    default:
      return "text";
  }
}

export function resolveFieldType(
  dbFieldType: string,
  position?: PdfPosition | null,
): FieldType {
  const kind = position?.input_kind;
  if (
    kind === "text" ||
    kind === "number" ||
    kind === "date" ||
    kind === "email" ||
    kind === "phone" ||
    kind === "address" ||
    kind === "select" ||
    kind === "textarea" ||
    kind === "checkbox" ||
    kind === "signature" ||
    kind === "image"
  ) {
    return kind;
  }
  if (
    dbFieldType === "number" ||
    dbFieldType === "date" ||
    dbFieldType === "select" ||
    dbFieldType === "textarea" ||
    dbFieldType === "email" ||
    dbFieldType === "phone" ||
    dbFieldType === "address" ||
    dbFieldType === "checkbox" ||
    dbFieldType === "signature" ||
    dbFieldType === "image"
  ) {
    return dbFieldType;
  }
  return "text";
}

export function defaultDimensionsForType(type: FieldType): { width: number; height: number } {
  switch (type) {
    case "image":
      return { width: 110, height: 135 };
    case "checkbox":
      return { width: 18, height: 18 };
    case "address":
    case "textarea":
      return { width: 220, height: 48 };
    case "signature":
      return { width: 180, height: 34 };
    case "date":
      return { width: 120, height: 22 };
    case "number":
      return { width: 110, height: 22 };
    default:
      return { width: 170, height: 22 };
  }
}

interface PatternDef {
  key: string;
  label: string;
  type: FieldType;
  re: RegExp;
}

const PATTERNS: PatternDef[] = [
  { key: "matric_number", label: "Matric number", type: "text", re: /\bmatric(?:ulation)?\.?\s*(?:no|number|num)\b/i },
  { key: "registration_number", label: "Registration number", type: "text", re: /\breg(?:istration)?\.?\s*(?:no|number)\b/i },
  { key: "email", label: "Email", type: "email", re: /\be-?mail(?:\s+address)?\b/i },
  { key: "phone_number", label: "Phone number", type: "phone", re: /\b(?:phone|tel(?:ephone)?|mobile|gsm)(?:\s*(?:no|number))?\b/i },
  { key: "signature", label: "Signature", type: "signature", re: /\b(?:signature|sign(?:ed)?\s+by|authorized\s+signatory)\b/i },
  { key: "passport_photo", label: "Passport photograph", type: "image", re: /\b(?:passport\s*(?:photo(?:graph)?|pic(?:ture)?)|headshot|photo(?:graph)?|portrait|company\s+logo|logo)\b/i },
  { key: "address", label: "Address", type: "address", re: /\b(?:home\s+|residential\s+|contact\s+|postal\s+|street\s+)?address\b/i },
  { key: "amount", label: "Amount", type: "number", re: /\b(?:amount|sum\s+of|total(?:\s+amount)?|fee|balance|salary|price|cost)\b|₦/i },
  { key: "date", label: "Date", type: "date", re: /\b(?:date(?:\s+of\s+birth)?|dob|issued\s+on|effective\s+date)\b/i },
  { key: "full_name", label: "Full name", type: "text", re: /\b(?:full\s*name|name\s+of\s+(?:student|applicant|candidate|employee|recipient|client)|surname|first\s*name|last\s*name|name)\b/i },
  { key: "department", label: "Department", type: "text", re: /\bdepartment\b|\bdept\.?\b/i },
  { key: "faculty", label: "Faculty", type: "text", re: /\bfaculty\b/i },
  { key: "level", label: "Level", type: "text", re: /\blevel\b/i },
  { key: "state_of_origin", label: "State of origin", type: "text", re: /\bstate\s+of\s+origin\b/i },
  { key: "lga", label: "Local government area", type: "text", re: /\b(?:l\.?g\.?a\.?|local\s+government(?:\s+area)?)\b/i },
  { key: "gender", label: "Gender", type: "text", re: /\b(?:gender|sex)\b/i },
];

/** Matches `{{full_name}}`, `{{Full Name}}`, `{{student.name}}`, `{{amount}}`. */
const CURLY_PLACEHOLDER_RE = /\{\{\s*([a-zA-Z][a-zA-Z0-9_\-. ]{0,60}?)\s*\}\}/g;

/** Matches `[Full Name]`, `[Date]`, `[Phone Number]`, excluding short citations like `[1]` or `[a]`. */
const BRACKET_PLACEHOLDER_RE = /\[\s*([a-zA-Z][a-zA-Z0-9_\-/& ]{1,48}?)\s*\]/g;

/** Matches an inline label immediately followed by a blank line of 4+ underscores or dots. */
const LABELED_BLANK_RE =
  /([a-zA-Z][a-zA-Z0-9 ()&/'.-]{1,42}?)\s*[:=\-–]?\s*(_{4,}|\.{6,})/g;

/** Standalone blank line (used for adjacent Word table cells: `Label` | `_______`). */
const STANDALONE_BLANK_RE = /^\s*(_{4,}|\.{6,})\s*$/;

/** Ignored bracketed tokens that are almost always editorial notes rather than fields. */
const BRACKET_IGNORE_RE = /^(?:sic|note|optional|required|todo|tbd|eg|e\.g\.|ie|i\.e\.|see|page|fig|table|appendix|draft|confidential|copy|yes\/no|n\/a)$/i;

export function keyToLabel(key: string) {
  const s = key.replace(/[_\-.]+/g, " ").replace(/\s+/g, " ").trim();
  if (!s) return "Field";
  return s.charAt(0).toUpperCase() + s.slice(1);
}

export function slugifyKey(label: string) {
  return (
    label
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, "_")
      .replace(/^_+|_+$/g, "")
      .replace(/^(\d)/, "f_$1")
      .slice(0, 64) || "field"
  );
}

export function inferFieldType(raw: string): FieldType {
  const normalized = raw.replace(/[_\-.]+/g, " ").trim();
  if (!normalized) return "text";
  if (/\b(?:e-?mail)\b/i.test(normalized)) return "email";
  if (/\b(?:phone|tel(?:ephone)?|mobile|gsm)\b/i.test(normalized)) return "phone";
  if (/\b(?:signature|signatory|signed\s+by)\b/i.test(normalized)) return "signature";
  if (/\b(?:passport\s*(?:photo(?:graph)?|pic(?:ture)?)|headshot|photo(?:graph)?|portrait|logo|avatar|picture)\b/i.test(normalized)) {
    return "image";
  }
  if (/\b(?:address|residence|street)\b/i.test(normalized)) return "address";
  if (/\b(?:amount|total|sum|price|cost|fee|salary|balance|qty|quantity|count|age|score|year)\b|₦/i.test(normalized)) {
    return "number";
  }
  if (/\b(?:date|dob|deadline|birthday|issued_on)\b/i.test(normalized)) return "date";
  if (/\b(?:agree|consent|accepted|confirmed|approved|checkbox|terms)\b/i.test(normalized)) {
    return "checkbox";
  }
  if (/\b(?:notes?|comments?|remarks?|description|reason|summary|details|bio)\b/i.test(normalized)) {
    return "textarea";
  }
  return "text";
}

function decodeXmlEntities(value: string): string {
  return value
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

function isReasonableLabel(raw: string): boolean {
  const cleaned = raw.trim();
  if (cleaned.length < 2 || cleaned.length > 42) return false;
  if (!/[a-zA-Z]{2,}/.test(cleaned)) return false;
  // Avoid prose fragments containing too many words.
  const words = cleaned.split(/\s+/).filter(Boolean);
  if (words.length > 6) return false;
  return true;
}

function cleanLabelCandidate(raw: string): string {
  return raw
    .replace(/^\s*(?:\d+[.)]\s*|[•\-*]\s*)/, "")
    .replace(/[:;,\-–_]+$/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

export function findPlaceholders(text: string): string[] {
  const keys = new Set<string>();
  for (const m of text.matchAll(CURLY_PLACEHOLDER_RE)) {
    const raw = m[1]?.trim();
    if (!raw) continue;
    keys.add(slugifyKey(raw));
  }
  return [...keys];
}

export interface TextLineInput {
  text: string;
  area?: "body" | "table" | "header" | "footer" | "pdf";
}

function matchBlankContext(labelCandidate: string): { key: string; label: string; type: FieldType } | null {
  const cleaned = cleanLabelCandidate(labelCandidate);
  if (!isReasonableLabel(cleaned)) return null;

  // Prefer matching against known business field patterns first.
  const matched = PATTERNS.find((p) => p.re.test(cleaned));
  if (matched) {
    // Keep specific label (e.g. "Date of Birth") instead of collapsing to generic "Date"
    const label = cleaned.length > matched.label.length ? cleaned.charAt(0).toUpperCase() + cleaned.slice(1) : matched.label;
    return { key: slugifyKey(cleaned), label, type: matched.type };
  }

  // Otherwise only accept concise, clearly colon-terminated or short noun labels.
  if (cleaned.split(/\s+/).length <= 4 && !/\b(?:the|and|for|with|that|this|from|have|will|are|was|were)\b/i.test(cleaned)) {
    return {
      key: slugifyKey(cleaned),
      label: cleaned.charAt(0).toUpperCase() + cleaned.slice(1),
      type: inferFieldType(cleaned),
    };
  }
  return null;
}

/** Suggest fields from structured lines (avoiding false positives on standalone lines/words). */
export function suggestFromStructuredLines(entries: TextLineInput[]): FieldSuggestion[] {
  const out = new Map<string, FieldSuggestion>();

  // Pass 1: Explicit {{placeholder}} tokens (highest confidence, incl. spaced {{Full Name}})
  for (const entry of entries) {
    for (const m of entry.text.matchAll(CURLY_PLACEHOLDER_RE)) {
      const inner = m[1]?.trim();
      if (!inner) continue;
      const key = slugifyKey(inner);
      if (out.has(key)) continue;
      out.set(key, {
        key,
        label: keyToLabel(inner),
        field_type: inferFieldType(inner),
        source: "placeholder",
        area: entry.area,
        rawMatch: m[0],
        context: entry.text.trim().slice(0, 140),
      });
    }
  }

  // Pass 2: Explicit [Bracket Placeholder] tokens
  for (const entry of entries) {
    for (const m of entry.text.matchAll(BRACKET_PLACEHOLDER_RE)) {
      const inner = m[1]?.trim();
      if (!inner) continue;
      if (BRACKET_IGNORE_RE.test(inner)) continue;
      if (inner.split(/\s+/).length > 5) continue;
      // Ignore all-lowercase plain parenthetical words unless they match a known field pattern
      const isKnown = PATTERNS.some((p) => p.re.test(inner)) || inferFieldType(inner) !== "text";
      const looksLikeToken = /[A-Z_]/.test(inner);
      if (!isKnown && !looksLikeToken) continue;

      const key = slugifyKey(inner);
      if (out.has(key)) continue;
      out.set(key, {
        key,
        label: keyToLabel(inner),
        field_type: inferFieldType(inner),
        source: "bracket",
        area: entry.area,
        rawMatch: m[0],
        context: entry.text.trim().slice(0, 140),
      });
    }
  }

  // Pass 3: Contextual blanks (`Full Name: _______`, `Signature: ________`, etc.)
  for (const entry of entries) {
    if (entry.text.includes("{{")) continue;
    for (const m of entry.text.matchAll(LABELED_BLANK_RE)) {
      const rawPrefix = m[1] ?? "";
      const hasSeparator = /[:=\-–]\s*(?:_{4,}|\.{6,})/.test(m[0]);
      // Take the last short segment after any comma/semicolon/pipe if present
      const segment = rawPrefix.split(/[;,|]/).pop() ?? rawPrefix;
      const candidate = matchBlankContext(segment);
      if (!candidate) continue;
      // Require either a separator (`:`) or a known field pattern before an underscore blank
      const isKnown = PATTERNS.some((p) => p.re.test(candidate.label));
      if (!hasSeparator && !isKnown) continue;
      if (out.has(candidate.key)) continue;
      out.set(candidate.key, {
        key: candidate.key,
        label: candidate.label,
        field_type: candidate.type,
        source: "blank",
        area: entry.area,
        rawMatch: m[2],
        context: entry.text.trim().slice(0, 140),
      });
    }
  }

  return [...out.values()];
}

/** Backwards-compatible wrapper for callers passing plain string lines. */
export function suggestFromLines(lines: string[]): FieldSuggestion[] {
  return suggestFromStructuredLines(lines.map((text) => ({ text, area: "body" })));
}

// ---------- DOCX extraction (paragraphs, tables/cells, headers, footers) ----------

function extractParagraphsText(xmlFragment: string): string[] {
  const lines: string[] = [];
  for (const p of xmlFragment.split(/<\/w:p>/)) {
    // Reconstruct text across ALL split <w:r><w:t> runs within the paragraph
    const text = [...p.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)]
      .map((m) => m[1] ?? "")
      .join("");
    const decoded = decodeXmlEntities(text);
    if (decoded.trim()) lines.push(decoded);
  }
  return lines;
}

function extractTableCellSuggestions(xml: string, area: "table"): {
  entries: TextLineInput[];
  cellBlankSuggestions: FieldSuggestion[];
} {
  const entries: TextLineInput[] = [];
  const cellBlankSuggestions: FieldSuggestion[] = [];

  for (const rowMatch of xml.matchAll(/<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/g)) {
    const rowXml = rowMatch[1] ?? "";
    const cells: string[] = [];
    for (const cellMatch of rowXml.matchAll(/<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/g)) {
      const cellParagraphs = extractParagraphsText(cellMatch[1] ?? "");
      const joined = cellParagraphs.join(" ").trim();
      cells.push(joined);
      for (const line of cellParagraphs) {
        entries.push({ text: line, area });
      }
    }

    // Detect adjacent table cell pairs like: `| Full Name: | __________ |`
    for (let i = 0; i < cells.length - 1; i++) {
      const left = cells[i] ?? "";
      const right = cells[i + 1] ?? "";
      if (!left || !STANDALONE_BLANK_RE.test(right)) continue;
      const candidate = matchBlankContext(left);
      if (!candidate) continue;
      cellBlankSuggestions.push({
        key: candidate.key,
        label: candidate.label,
        field_type: candidate.type,
        source: "blank",
        area: "table",
        rawMatch: right.trim(),
        context: `${left} | ${right.trim()}`.slice(0, 140),
      });
    }
  }

  return { entries, cellBlankSuggestions };
}

export async function analyseDocx(buffer: ArrayBuffer) {
  const PizZip = (await import("pizzip")).default;
  const zip = new PizZip(buffer);
  const parts = Object.keys(zip.files).filter((n) =>
    /^word\/(document|header\d*|footer\d*)\.xml$/.test(n),
  );

  const structuredEntries: TextLineInput[] = [];
  const extraTableSuggestions: FieldSuggestion[] = [];
  const allLines: string[] = [];

  for (const name of parts) {
    const xml = zip.file(name)!.asText();
    const isHeader = name.startsWith("word/header");
    const isFooter = name.startsWith("word/footer");
    const defaultArea: TextLineInput["area"] = isHeader
      ? "header"
      : isFooter
        ? "footer"
        : "body";

    // Extract tables explicitly first so adjacent cell blanks keep context.
    const tableBlocks = [...xml.matchAll(/<w:tbl\b[^>]*>([\s\S]*?)<\/w:tbl>/g)];
    for (const tbl of tableBlocks) {
      const { entries, cellBlankSuggestions } = extractTableCellSuggestions(tbl[0], "table");
      structuredEntries.push(...entries);
      extraTableSuggestions.push(...cellBlankSuggestions);
      for (const e of entries) allLines.push(e.text);
    }

    // Remove table blocks so non-table paragraphs aren't double-counted.
    const xmlWithoutTables = xml.replace(/<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>/g, "");
    const paragraphs = extractParagraphsText(xmlWithoutTables);
    for (const line of paragraphs) {
      structuredEntries.push({ text: line, area: defaultArea });
      allLines.push(line);
    }
  }

  const baseSuggestions = suggestFromStructuredLines(structuredEntries);
  const seenKeys = new Set(baseSuggestions.map((s) => s.key));
  for (const extra of extraTableSuggestions) {
    if (!seenKeys.has(extra.key)) {
      seenKeys.add(extra.key);
      baseSuggestions.push(extra);
    }
  }

  const enrichedSuggestions = baseSuggestions.map((s) => {
    if (s.field_type === "image" || s.field_type === "checkbox") return s;
    const candidateTokens = [
      ...(s.rawMatch ? [s.rawMatch] : []),
      `{{${s.key}}}`,
      `{{${s.label}}}`,
    ];
    const analysis = analyzeFieldSmartFit(zip, {
      key: s.key,
      label: s.label,
      fieldType: s.field_type,
      tokens: candidateTokens,
    });
    return {
      ...s,
      position: s.position ?? {
        page: 1,
        x: 0,
        y: 0,
        size: analysis.layout.fontSizePt,
        width: Math.round(analysis.layout.availableWidthPt),
        height: Math.round(analysis.layout.availableHeightPt),
        source: "auto" as const,
        input_kind: s.field_type,
        placeholder_text: s.rawMatch,
        text_fit: analysis.textFit,
      },
    };
  });

  return {
    text: allLines.join("\n"),
    lines: allLines,
    suggestions: enrichedSuggestions,
  };
}

// ---------- PDF extraction with baseline grouping & accurate page coordinates ----------

export interface PdfTextSpan {
  str: string;
  page: number;
  x: number; // PDF points (bottom-left origin)
  y: number; // PDF points (bottom-left origin)
  w: number;
  h: number;
  pageWidth: number;
  pageHeight: number;
}

interface PdfLineGroup {
  page: number;
  y: number;
  pageWidth: number;
  pageHeight: number;
  text: string;
  spans: PdfTextSpan[];
}

export async function loadPdfjs() {
  const pdfjs = await import("pdfjs-dist");
  const worker = await import("pdfjs-dist/build/pdf.worker.min.mjs?url");
  pdfjs.GlobalWorkerOptions.workerSrc = worker.default;
  return pdfjs;
}

function groupPdfSpansIntoLines(spans: PdfTextSpan[]): PdfLineGroup[] {
  const byPage = new Map<number, PdfTextSpan[]>();
  for (const sp of spans) {
    const list = byPage.get(sp.page) ?? [];
    list.push(sp);
    byPage.set(sp.page, list);
  }

  const lines: PdfLineGroup[] = [];
  for (const [page, pageSpans] of byPage) {
    // Sort top-to-bottom (higher y first in PDF coords), then left-to-right.
    const sorted = [...pageSpans].sort((a, b) => {
      if (Math.abs(a.y - b.y) <= 3) return a.x - b.x;
      return b.y - a.y;
    });

    for (const sp of sorted) {
      const existing = lines.find(
        (l) => l.page === page && Math.abs(l.y - sp.y) <= Math.max(3, sp.h * 0.4),
      );
      if (!existing) {
        lines.push({
          page,
          y: sp.y,
          pageWidth: sp.pageWidth,
          pageHeight: sp.pageHeight,
          text: sp.str,
          spans: [sp],
        });
      } else {
        const last = existing.spans[existing.spans.length - 1]!;
        const gap = sp.x - (last.x + last.w);
        existing.text += gap > Math.max(2, last.h * 0.18) ? ` ${sp.str}` : sp.str;
        existing.spans.push(sp);
      }
    }
  }
  return lines;
}

function locateSubstringInPdfLine(line: PdfLineGroup, target: string | undefined): PdfPosition {
  const first = line.spans[0]!;
  const last = line.spans[line.spans.length - 1]!;
  const avgH = Math.max(9, Math.min(16, Math.round(first.h) || 11));

  if (target) {
    const matchSpan = line.spans.find((s) => s.str.includes(target));
    if (matchSpan) {
      return {
        page: line.page,
        x: Math.round(matchSpan.x * 10) / 10,
        y: Math.round(matchSpan.y * 10) / 10,
        size: avgH,
        width: Math.max(80, Math.round(matchSpan.w * 10) / 10),
        height: Math.max(18, Math.round(avgH * 1.7)),
        pageWidth: line.pageWidth,
        pageHeight: line.pageHeight,
        source: "auto",
        placeholder_text: target,
      };
    }

    // Estimate horizontal offset proportionally inside reconstructed line.
    const idx = line.text.indexOf(target);
    if (idx >= 0) {
      const totalWidth = Math.max(40, last.x + last.w - first.x);
      const fracStart = idx / Math.max(1, line.text.length);
      const fracLen = target.length / Math.max(1, line.text.length);
      return {
        page: line.page,
        x: Math.round((first.x + totalWidth * fracStart) * 10) / 10,
        y: Math.round(line.y * 10) / 10,
        size: avgH,
        width: Math.max(80, Math.round(totalWidth * fracLen * 10) / 10),
        height: Math.max(18, Math.round(avgH * 1.7)),
        pageWidth: line.pageWidth,
        pageHeight: line.pageHeight,
        source: "auto",
        placeholder_text: target,
      };
    }
  }

  // Fallback: place to the right of the line label
  return {
    page: line.page,
    x: Math.min(line.pageWidth - 100, Math.round((last.x + last.w + 6) * 10) / 10),
    y: Math.round(line.y * 10) / 10,
    size: avgH,
    width: 150,
    height: Math.max(18, Math.round(avgH * 1.7)),
    pageWidth: line.pageWidth,
    pageHeight: line.pageHeight,
    source: "auto",
  };
}

export async function analysePdf(buffer: ArrayBuffer) {
  const pdfjs = await loadPdfjs();
  const doc = await pdfjs.getDocument({ data: new Uint8Array(buffer.slice(0)) }).promise;
  const spans: PdfTextSpan[] = [];

  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i);
    const viewport = page.getViewport({ scale: 1 });
    const content = await page.getTextContent();
    for (const it of content.items) {
      if (!("str" in it) || !it.str.trim()) continue;
      const t = it.transform as number[];
      spans.push({
        str: it.str,
        page: i,
        x: t[4]!,
        y: t[5]!,
        w: it.width,
        h: it.height || Math.abs(t[3]!) || 11,
        pageWidth: viewport.width,
        pageHeight: viewport.height,
      });
    }
  }

  const lineGroups = groupPdfSpansIntoLines(spans);
  const lineTexts = lineGroups.map((l) => l.text);
  const suggestions = suggestFromStructuredLines(
    lineGroups.map((l) => ({ text: l.text, area: "pdf" })),
  ).map((s) => {
    const line = lineGroups.find((l) => l.text.trim().slice(0, 140) === s.context);
    if (!line) return s;
    const position = locateSubstringInPdfLine(line, s.rawMatch);
    const dims = defaultDimensionsForType(s.field_type);
    return {
      ...s,
      position: {
        ...position,
        width: s.source === "blank" || s.source === "placeholder" || s.source === "bracket"
          ? Math.max(position.width ?? dims.width, s.field_type === "signature" ? 150 : 90)
          : dims.width,
        height: s.field_type === "address" || s.field_type === "textarea" || s.field_type === "signature"
          ? Math.max(position.height ?? 0, dims.height)
          : position.height,
        input_kind: s.field_type,
      },
    };
  });

  return {
    text: lineTexts.join("\n"),
    lines: lineTexts,
    suggestions,
    numPages: doc.numPages,
    scanned: spans.length === 0,
  };
}
