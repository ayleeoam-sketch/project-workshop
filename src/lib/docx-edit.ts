// Safe XML-level DOCX inspection and placeholder replacement utilities.
// Replaces selected text or detected tokens with `{{key}}` placeholders while
// preserving Word paragraph structure, tables, headers, footers, and run styles.

import { slugifyKey } from "./recognition";

export function escapeXml(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function decodeXml(value: string): string {
  return value
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

interface TextRunSpan {
  xmlStart: number;
  xmlEnd: number;
  openTag: string;
  decoded: string;
  charStart: number;
  charEnd: number;
}

function ensurePreserveSpace(openTag: string, content: string): string {
  if (!/^\s|\s$|\s{2,}/.test(content)) return openTag;
  if (/xml:space=/.test(openTag)) return openTag;
  return openTag.replace(/>$/, ' xml:space="preserve">');
}

function replaceInParagraphXml(
  paragraphXml: string,
  targetText: string,
  replacementText: string,
  replaceAll: boolean,
): { xml: string; count: number } {
  if (!targetText) return { xml: paragraphXml, count: 0 };

  const textTagRe = /(<w:t(?:\s[^>]*)?>)([^<]*)(<\/w:t>)/g;
  const runs: TextRunSpan[] = [];
  let joined = "";

  for (const m of paragraphXml.matchAll(textTagRe)) {
    const full = m[0];
    const openTag = m[1] ?? "<w:t>";
    const inner = m[2] ?? "";
    const xmlStart = m.index ?? 0;
    const xmlEnd = xmlStart + full.length;
    const decoded = decodeXml(inner);
    const charStart = joined.length;
    joined += decoded;
    runs.push({
      xmlStart,
      xmlEnd,
      openTag,
      decoded,
      charStart,
      charEnd: joined.length,
    });
  }

  if (runs.length === 0) return { xml: paragraphXml, count: 0 };

  // Find target occurrences in joined decoded text
  const matchRanges: { start: number; end: number }[] = [];
  let searchFrom = 0;
  while (searchFrom <= joined.length - targetText.length) {
    const idx = joined.indexOf(targetText, searchFrom);
    if (idx === -1) break;
    matchRanges.push({ start: idx, end: idx + targetText.length });
    if (!replaceAll) break;
    searchFrom = idx + targetText.length;
  }

  if (matchRanges.length === 0) return { xml: paragraphXml, count: 0 };

  // Mutate run decoded text backwards so earlier character indices remain valid.
  const updatedTexts = runs.map((r) => r.decoded);
  for (let mIdx = matchRanges.length - 1; mIdx >= 0; mIdx--) {
    const range = matchRanges[mIdx]!;
    let replacedInserted = false;
    for (let rIdx = 0; rIdx < runs.length; rIdx++) {
      const run = runs[rIdx]!;
      if (run.charEnd <= range.start || run.charStart >= range.end) continue;

      const localStart = Math.max(0, range.start - run.charStart);
      const localEnd = Math.min(run.decoded.length, range.end - run.charStart);
      const current = updatedTexts[rIdx]!;
      const before = current.slice(0, localStart);
      const after = current.slice(localEnd);

      if (!replacedInserted) {
        updatedTexts[rIdx] = before + replacementText + after;
        replacedInserted = true;
      } else {
        updatedTexts[rIdx] = before + after;
      }
    }
  }

  // Rebuild paragraph XML backwards from end to preserve xml offsets.
  let result = paragraphXml;
  for (let i = runs.length - 1; i >= 0; i--) {
    const run = runs[i]!;
    const nextText = updatedTexts[i]!;
    if (nextText === run.decoded) continue;
    const nextOpenTag = ensurePreserveSpace(run.openTag, nextText);
    const replacementNode = `${nextOpenTag}${escapeXml(nextText)}</w:t>`;
    result = result.slice(0, run.xmlStart) + replacementNode + result.slice(run.xmlEnd);
  }

  return { xml: result, count: matchRanges.length };
}

/**
 * Replaces `targetText` across `<w:p>` paragraphs in a Word XML part,
 * seamlessly handling text split across multiple `<w:r><w:t>` XML runs.
 */
export function replaceTextInDocxXml(
  xml: string,
  targetText: string,
  replacementText: string,
  replaceAll = true,
): { xml: string; count: number } {
  let totalCount = 0;
  const paragraphRe = /<w:p\b[^>]*>[\s\S]*?<\/w:p>/g;

  const updated = xml.replace(paragraphRe, (paragraph) => {
    if (!replaceAll && totalCount > 0) return paragraph;
    const res = replaceInParagraphXml(paragraph, targetText, replacementText, replaceAll);
    totalCount += res.count;
    return res.xml;
  });

  return { xml: updated, count: totalCount };
}

/**
 * Replaces selected text or detected placeholder in a DOCX ArrayBuffer with
 * `{{key}}` across document body, tables, headers, and footers.
 */
export async function replaceTextInDocxBuffer(
  buffer: ArrayBuffer,
  targetText: string,
  rawKey: string,
  options: { replaceAll?: boolean } = {},
): Promise<{ buffer: ArrayBuffer; replacements: number; modifiedParts: string[]; placeholder: string }> {
  const key = slugifyKey(rawKey);
  const placeholder = `{{${key}}}`;
  const replaceAll = options.replaceAll ?? true;
  const PizZip = (await import("pizzip")).default;
  const zip = new PizZip(buffer.slice(0));

  const parts = Object.keys(zip.files).filter((n) =>
    /^word\/(document|header\d*|footer\d*)\.xml$/.test(n),
  );

  let replacements = 0;
  const modifiedParts: string[] = [];

  for (const name of parts) {
    if (!replaceAll && replacements > 0) break;
    const xml = zip.file(name)!.asText();
    const res = replaceTextInDocxXml(xml, targetText, placeholder, replaceAll);
    if (res.count > 0) {
      zip.file(name, res.xml);
      replacements += res.count;
      modifiedParts.push(name);
    }
  }

  const outBytes = zip.generate({ type: "uint8array" });
  const copy = new Uint8Array(outBytes.byteLength);
  copy.set(outBytes);
  return {
    buffer: copy.buffer,
    replacements,
    modifiedParts,
    placeholder,
  };
}

export type DocxBlock =
  | { kind: "paragraph"; area: "body" | "header" | "footer"; text: string }
  | { kind: "table"; area: "body" | "header" | "footer"; rows: string[][] };

function paragraphText(pXml: string): string {
  const text = [...pXml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)]
    .map((m) => m[1] ?? "")
    .join("");
  return decodeXml(text).trim();
}

/** Extracts ordered readable paragraphs and tables for the visual DOCX field mapper. */
export async function extractDocxStructure(buffer: ArrayBuffer): Promise<DocxBlock[]> {
  const PizZip = (await import("pizzip")).default;
  const zip = new PizZip(buffer.slice(0));
  const parts = Object.keys(zip.files)
    .filter((n) => /^word\/(header\d*|document|footer\d*)\.xml$/.test(n))
    .sort((a, b) => {
      const rank = (name: string) =>
        name.startsWith("word/header") ? 0 : name === "word/document.xml" ? 1 : 2;
      return rank(a) - rank(b) || a.localeCompare(b);
    });

  const blocks: DocxBlock[] = [];
  for (const name of parts) {
    const area: "body" | "header" | "footer" = name.startsWith("word/header")
      ? "header"
      : name.startsWith("word/footer")
        ? "footer"
        : "body";
    const xml = zip.file(name)!.asText();

    // Tokenize top-level tables and paragraphs in document order.
    const tokenRe = /<w:tbl\b[^>]*>[\s\S]*?<\/w:tbl>|<w:p\b[^>]*>[\s\S]*?<\/w:p>/g;
    for (const m of xml.matchAll(tokenRe)) {
      const chunk = m[0];
      if (chunk.startsWith("<w:tbl")) {
        const rows: string[][] = [];
        for (const tr of chunk.matchAll(/<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/g)) {
          const cells: string[] = [];
          for (const tc of (tr[1] ?? "").matchAll(/<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/g)) {
            const pTexts = [...(tc[1] ?? "").matchAll(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)]
              .map((pm) => paragraphText(pm[0]))
              .filter(Boolean);
            cells.push(pTexts.join("\n"));
          }
          if (cells.length > 0) rows.push(cells);
        }
        if (rows.length > 0) blocks.push({ kind: "table", area, rows });
      } else {
        const text = paragraphText(chunk);
        if (text) blocks.push({ kind: "paragraph", area, text });
      }
    }
  }
  return blocks;
}
