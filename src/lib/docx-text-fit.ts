// Targeted OOXML styling for DOCX text-fitted fields and in-place replacement
// of existing embedded DOCX images without modifying unrelated document parts.

import type PizZip from "pizzip";
import type { ImagePlacementRect } from "./image-fields";
import type { TextHorizontalAlign, TextVerticalAlign } from "./text-fit";

const EMU_PER_POINT = 12700;
const TWIPS_PER_POINT = 20;

export interface DocxTextFitPatch {
  /** Exact unique sentinel inserted during template rendering. */
  sentinel: string;
  /** Final replacement text (XML-escaped when written back). */
  text: string;
  /**
   * Optional line segments emitted as `<w:t xml:space="preserve">...</w:t>`
   * separated by `<w:br/>` (used for real `\n` newlines and broken long words).
   */
  segments?: string[] | undefined;
  /** Optional fitted font size in points (written as OOXML half-points `<w:sz>`). */
  fontSizePt: number;
  /** When true, leaves original run `<w:sz>` untouched (e.g. smart fit detected text already fits). */
  preserveFontSize?: boolean | undefined;
  /** Optional alignment override (`left`, `center`, `right`). */
  textAlign?: TextHorizontalAlign | undefined;
  /** Optional vertical alignment override applied to enclosing `<w:tc>` table cell. */
  verticalAlign?: TextVerticalAlign | undefined;
  /** Optional line spacing multiplier (e.g. 1.25 -> 300 twips auto). */
  lineSpacing?: number | undefined;
  /** When true and inside a table row, enforces `w:hRule="exact"` at `heightPt`. */
  clip?: boolean | undefined;
  /** When true (default), locks explicit-grid tables containing the field to `fixed` layout. */
  lockTableLayout?: boolean | undefined;
  /** Optional configured field height in points. */
  heightPt?: number | undefined;
  /** Optional configured field width in points. */
  widthPt?: number | undefined;
}

export interface DocxMediaReplacement {
  /** Existing media path inside the DOCX archive (e.g. `word/media/image1.png`). */
  mediaPath: string;
  /** Replacement binary bytes (PNG or JPEG). */
  bytes: Uint8Array;
  /** Output image format. */
  format: "jpg" | "png";
  /** Calculated aspect-ratio-safe placement / crop values. */
  placement: ImagePlacementRect;
  /** Optional OOXML part + relationship ID to apply crop/extent updates safely. */
  partName?: string | undefined;
  rId?: string | undefined;
  /** Optional field label used in actionable error messages when target image is missing. */
  fieldLabel?: string | undefined;
}

export interface DocxMediaReplaceResult {
  replacedCount: number;
  replacedPaths: string[];
  missingLabels: string[];
}

function escapeXml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

// ECMA-376 rPr child elements that must come AFTER <w:sz> and <w:szCs>.
const RPR_AFTER_SZ_RE =
  /<w:(?:highlight|u|effect|bdr|shd|fitText|vertAlign|rtl|cs|em|lang|eastAsianLayout|specVanish|oMath|rPrChange)\b/;

function insertBeforeFirstMatch(xml: string, re: RegExp, snippet: string): string {
  const m = re.exec(xml);
  if (!m) return xml + snippet;
  return xml.slice(0, m.index) + snippet + xml.slice(m.index);
}

function updateRunFontSize(rPrInner: string, halfPts: number): string {
  let updated = rPrInner;
  const hasSz = /<w:sz\b[^>]*\/>/.test(updated);
  const hasSzCs = /<w:szCs\b[^>]*\/>/.test(updated);

  if (hasSz) {
    updated = updated.replace(/<w:sz\b[^>]*\/>/, `<w:sz w:val="${halfPts}"/>`);
  }
  if (hasSzCs) {
    updated = updated.replace(/<w:szCs\b[^>]*\/>/, `<w:szCs w:val="${halfPts}"/>`);
  }
  if (!hasSz && !hasSzCs) {
    updated = insertBeforeFirstMatch(
      updated,
      RPR_AFTER_SZ_RE,
      `<w:sz w:val="${halfPts}"/><w:szCs w:val="${halfPts}"/>`,
    );
  } else if (!hasSz) {
    updated = insertBeforeFirstMatch(updated, /<w:szCs\b/, `<w:sz w:val="${halfPts}"/>`);
  } else if (!hasSzCs) {
    updated = updated.replace(
      /(<w:sz\b[^>]*\/>)/,
      `$1<w:szCs w:val="${halfPts}"/>`,
    );
  }
  return updated;
}

// ECMA-376 pPr child elements that must come AFTER <w:spacing> and <w:jc>.
const PPR_AFTER_SPACING_RE =
  /<w:(?:ind|contextualSpacing|mirrorIndents|suppressOverlap|jc|textDirection|textAlignment|textboxTightWrap|outlineLvl|divId|cnfStyle|rPr|sectPr|pPrChange)\b/;
const PPR_AFTER_JC_RE =
  /<w:(?:textDirection|textAlignment|textboxTightWrap|outlineLvl|divId|cnfStyle|rPr|sectPr|pPrChange)\b/;

function upsertParagraphProps(
  pInner: string,
  alignVal: "left" | "center" | "right" | null,
  lineTwips: number | null,
): string {
  if (!alignVal && !lineTwips) return pInner;

  const patchInner = (inner: string): string => {
    let next = inner;
    if (lineTwips !== null) {
      if (/<w:spacing\b[^>]*\/>/.test(next)) {
        next = next.replace(/<w:spacing\b([^>]*)\/>/, (tag, attrs: string) => {
          let updatedTag = tag;
          if (/\bw:line=["']\d+["']/.test(attrs)) {
            updatedTag = updatedTag.replace(/\bw:line=["']\d+["']/, `w:line="${lineTwips}"`);
          } else {
            updatedTag = updatedTag.replace(/\/>$/, ` w:line="${lineTwips}"/>`);
          }
          if (/\bw:lineRule=["'][^"']*["']/.test(updatedTag)) {
            updatedTag = updatedTag.replace(/\bw:lineRule=["'][^"']*["']/, `w:lineRule="auto"`);
          } else {
            updatedTag = updatedTag.replace(/\/>$/, ` w:lineRule="auto"/>`);
          }
          return updatedTag;
        });
      } else {
        next = insertBeforeFirstMatch(
          next,
          PPR_AFTER_SPACING_RE,
          `<w:spacing w:line="${lineTwips}" w:lineRule="auto"/>`,
        );
      }
    }
    if (alignVal !== null) {
      if (/<w:jc\b[^>]*\/>/.test(next)) {
        next = next.replace(/<w:jc\b[^>]*\/>/, `<w:jc w:val="${alignVal}"/>`);
      } else {
        next = insertBeforeFirstMatch(next, PPR_AFTER_JC_RE, `<w:jc w:val="${alignVal}"/>`);
      }
    }
    return next;
  };

  if (/<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/.test(pInner)) {
    return pInner.replace(
      /(<w:pPr\b[^>]*>)([\s\S]*?)(<\/w:pPr>)/,
      (_, open: string, inner: string, close: string) => `${open}${patchInner(inner)}${close}`,
    );
  }
  if (/<w:pPr\b[^>]*\/>/.test(pInner)) {
    return pInner.replace(/<w:pPr\b[^>]*\/>/, `<w:pPr>${patchInner("")}</w:pPr>`);
  }
  return `<w:pPr>${patchInner("")}</w:pPr>${pInner}`;
}

function buildTextNodesXml(segments: string[]): string {
  const safeSegments = segments.length > 0 ? segments : [""];
  return safeSegments
    .map((seg) => `<w:t xml:space="preserve">${escapeXml(seg)}</w:t>`)
    .join("<w:br/>");
}

function buildFittedRunXml(
  runOpenTag: string,
  origRPrBlock: string | null,
  halfPts: number,
  segments: string[],
  preserveFontSize = false,
): string {
  const fittedRPr = preserveFontSize
    ? (origRPrBlock ?? "")
    : origRPrBlock
      ? origRPrBlock.replace(
          /(<w:rPr\b[^>]*>)([\s\S]*?)(<\/w:rPr>)/,
          (_, open: string, inner: string, close: string) =>
            `${open}${updateRunFontSize(inner, halfPts)}${close}`,
        )
      : `<w:rPr><w:sz w:val="${halfPts}"/><w:szCs w:val="${halfPts}"/></w:rPr>`;
  return `${runOpenTag}${fittedRPr}${buildTextNodesXml(segments)}</w:r>`;
}

/**
 * Replaces `sentinel` inside a single `<w:r>...</w:r>` while splitting any
 * surrounding static label text into sibling runs that keep the ORIGINAL rPr.
 */
function replaceSentinelInRun(
  runXml: string,
  sentinel: string,
  halfPts: number,
  segments: string[],
  preserveFontSize = false,
): string {
  if (!runXml.includes(sentinel)) return runXml;

  const openMatch = /^(<w:r\b[^>]*>)/.exec(runXml);
  const runOpen = openMatch?.[1] ?? "<w:r>";
  const rPrMatch = /<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/.exec(runXml);
  const origRPrBlock = rPrMatch ? rPrMatch[0] : null;
  const bodyStart = rPrMatch ? rPrMatch.index + rPrMatch[0].length : runOpen.length;
  const bodyEnd = runXml.lastIndexOf("</w:r>");
  if (bodyEnd < bodyStart) return runXml;

  const innerBody = runXml.slice(bodyStart, bodyEnd);
  const tNodeRe = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g;
  const outRuns: string[] = [];
  let cursor = 0;

  for (const m of innerBody.matchAll(tNodeRe)) {
    const start = m.index ?? 0;
    const end = start + m[0].length;
    const textContent = m[1] ?? "";
    if (!textContent.includes(sentinel)) continue;

    // Emit everything before this <w:t> node unchanged in its own original run
    const beforeRaw = innerBody.slice(cursor, start);
    if (beforeRaw) {
      outRuns.push(`${runOpen}${origRPrBlock ?? ""}${beforeRaw}</w:r>`);
    }

    const parts = textContent.split(sentinel);
    for (let i = 0; i < parts.length; i++) {
      const staticPart = parts[i] ?? "";
      if (staticPart.length > 0) {
        outRuns.push(
          `${runOpen}${origRPrBlock ?? ""}<w:t xml:space="preserve">${staticPart}</w:t></w:r>`,
        );
      }
      if (i < parts.length - 1) {
        outRuns.push(
          buildFittedRunXml(runOpen, origRPrBlock, halfPts, segments, preserveFontSize),
        );
      }
    }
    cursor = end;
  }

  // Fallback if sentinel somehow wasn't inside a <w:t> match (should not happen)
  if (outRuns.length === 0) {
    return buildFittedRunXml(runOpen, origRPrBlock, halfPts, segments, preserveFontSize);
  }

  const trailingRaw = innerBody.slice(cursor);
  if (trailingRaw) {
    outRuns.push(`${runOpen}${origRPrBlock ?? ""}${trailingRaw}</w:r>`);
  }

  return outRuns.join("");
}

/**
 * Finds the innermost balanced XML element `<tagName ...>...</tagName>`
 * that encloses `targetIndex`. Handles nested tables/cells cleanly.
 */
function findEnclosingElementBounds(
  xml: string,
  tagName: string,
  targetIndex: number,
): { start: number; end: number } | null {
  const tokenRe = new RegExp(`<(\\/?)${tagName}\\b[^>]*?(\\/?)>`, "g");
  const stack: number[] = [];
  for (const m of xml.matchAll(tokenRe)) {
    const pos = m.index ?? 0;
    const isClose = m[1] === "/";
    const isSelfClosing = m[2] === "/";
    if (isSelfClosing) continue;
    if (!isClose) {
      stack.push(pos);
    } else if (stack.length > 0) {
      const openPos = stack.pop()!;
      const closeEnd = pos + m[0].length;
      if (openPos <= targetIndex && targetIndex < closeEnd) {
        return { start: openPos, end: closeEnd };
      }
    }
  }
  return null;
}

const TCPR_AFTER_VALIGN_RE = /<w:(?:hideMark|headers|cellIns|cellDel|cellMerge|tcPrChange)\b/;

function upsertCellVerticalAlign(tcXml: string, vAlign: TextVerticalAlign): string {
  const ooAlign = vAlign === "middle" ? "center" : vAlign;
  const patchTcPr = (inner: string): string => {
    if (/<w:vAlign\b[^>]*\/>/.test(inner)) {
      return inner.replace(/<w:vAlign\b[^>]*\/>/, `<w:vAlign w:val="${ooAlign}"/>`);
    }
    return insertBeforeFirstMatch(inner, TCPR_AFTER_VALIGN_RE, `<w:vAlign w:val="${ooAlign}"/>`);
  };

  if (/<w:tcPr\b[^>]*>[\s\S]*?<\/w:tcPr>/.test(tcXml)) {
    return tcXml.replace(
      /(<w:tcPr\b[^>]*>)([\s\S]*?)(<\/w:tcPr>)/,
      (_, open: string, inner: string, close: string) => `${open}${patchTcPr(inner)}${close}`,
    );
  }
  if (/<w:tcPr\b[^>]*\/>/.test(tcXml)) {
    return tcXml.replace(/<w:tcPr\b[^>]*\/>/, `<w:tcPr>${patchTcPr("")}</w:tcPr>`);
  }
  return tcXml.replace(/(<w:tc\b[^>]*>)/, `$1<w:tcPr>${patchTcPr("")}</w:tcPr>`);
}

const TBLPR_AFTER_LAYOUT_RE =
  /<w:(?:tblCellMar|tblLook|tblCaption|tblDescription|tblPrChange)\b/;

function ensureFixedTableLayout(tblXml: string): string {
  // Only lock layout when the table defines explicit column widths (<w:tblGrid><w:gridCol>).
  if (!/<w:gridCol\b[^>]*\bw:w=["']\d+["']/.test(tblXml)) return tblXml;
  if (/<w:tblLayout\b[^>]*\/>/.test(tblXml)) {
    return tblXml.replace(/<w:tblLayout\b[^>]*\/>/, `<w:tblLayout w:type="fixed"/>`);
  }
  if (/<w:tblPr\b[^>]*>[\s\S]*?<\/w:tblPr>/.test(tblXml)) {
    return tblXml.replace(
      /(<w:tblPr\b[^>]*>)([\s\S]*?)(<\/w:tblPr>)/,
      (_, open: string, inner: string, close: string) =>
        `${open}${insertBeforeFirstMatch(inner, TBLPR_AFTER_LAYOUT_RE, `<w:tblLayout w:type="fixed"/>`)}${close}`,
    );
  }
  return tblXml;
}

const TRPR_AFTER_HEIGHT_RE = /<w:(?:tblHeader|cantSplit|jc|tblCellSpacing|trPrChange)\b/;

function upsertRowExactHeight(trXml: string, heightTwips: number): string {
  const safeTwips = Math.max(200, Math.min(18000, Math.round(heightTwips)));
  const patchTrPr = (inner: string): string => {
    if (/<w:trHeight\b[^>]*\/>/.test(inner)) {
      return inner.replace(
        /<w:trHeight\b[^>]*\/>/,
        `<w:trHeight w:val="${safeTwips}" w:hRule="exact"/>`,
      );
    }
    return insertBeforeFirstMatch(
      inner,
      TRPR_AFTER_HEIGHT_RE,
      `<w:trHeight w:val="${safeTwips}" w:hRule="exact"/>`,
    );
  };

  if (/<w:trPr\b[^>]*>[\s\S]*?<\/w:trPr>/.test(trXml)) {
    return trXml.replace(
      /(<w:trPr\b[^>]*>)([\s\S]*?)(<\/w:trPr>)/,
      (_, open: string, inner: string, close: string) => `${open}${patchTrPr(inner)}${close}`,
    );
  }
  if (/<w:trPr\b[^>]*\/>/.test(trXml)) {
    return trXml.replace(/<w:trPr\b[^>]*\/>/, `<w:trPr>${patchTrPr("")}</w:trPr>`);
  }
  return trXml.replace(/(<w:tr\b[^>]*>)/, `$1<w:trPr>${patchTrPr("")}</w:trPr>`);
}

/**
 * Replaces text-fit sentinels inside DOCX body/table/header/footer/footnote XML
 * while applying fitted font size, alignment, line spacing, safe line breaks,
 * cell vertical alignment, and fixed table layout protection STRICTLY to the
 * target field — preserving surrounding runs, labels, fonts, colors, borders,
 * headers, footers, images, and unrelated paragraphs.
 */
export function applyTextFitPatchesToDocxZip(
  zip: PizZip,
  patches: DocxTextFitPatch[],
): number {
  if (patches.length === 0) return 0;

  const partNames = Object.keys(zip.files).filter((n) =>
    /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(n),
  );
  let totalPatched = 0;

  for (const partName of partNames) {
    const file = zip.file(partName);
    if (!file) continue;
    let xml = file.asText();
    let modified = false;

    for (const patch of patches) {
      if (!xml.includes(patch.sentinel)) continue;
      const halfPts = Math.max(8, Math.min(144, Math.round(patch.fontSizePt * 2)));
      const segments =
        patch.segments && patch.segments.length > 0
          ? patch.segments
          : patch.text.replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
      const alignVal =
        patch.textAlign === "center"
          ? "center"
          : patch.textAlign === "right"
            ? "right"
            : patch.textAlign === "left"
              ? "left"
              : null;
      const lineTwips = patch.lineSpacing
        ? Math.max(200, Math.min(720, Math.round(patch.lineSpacing * 240)))
        : null;

      // Step 1: Apply table/cell layout protections using the sentinel's exact position
      // BEFORE replacing the sentinel, so nested tables and sibling cells stay intact.
      let sentinelIdx = xml.indexOf(patch.sentinel);
      while (sentinelIdx !== -1) {
        if (patch.verticalAlign) {
          const tcBounds = findEnclosingElementBounds(xml, "w:tc", sentinelIdx);
          if (tcBounds) {
            const origTc = xml.slice(tcBounds.start, tcBounds.end);
            const nextTc = upsertCellVerticalAlign(origTc, patch.verticalAlign);
            if (nextTc !== origTc) {
              xml = xml.slice(0, tcBounds.start) + nextTc + xml.slice(tcBounds.end);
              modified = true;
              sentinelIdx = xml.indexOf(patch.sentinel, tcBounds.start);
            }
          }
        }

        if (patch.lockTableLayout !== false) {
          const tblBounds = findEnclosingElementBounds(xml, "w:tbl", sentinelIdx);
          if (tblBounds) {
            const origTbl = xml.slice(tblBounds.start, tblBounds.end);
            const nextTbl = ensureFixedTableLayout(origTbl);
            if (nextTbl !== origTbl) {
              xml = xml.slice(0, tblBounds.start) + nextTbl + xml.slice(tblBounds.end);
              modified = true;
              sentinelIdx = xml.indexOf(patch.sentinel, tblBounds.start);
            }
          }
        }

        if (patch.clip && patch.heightPt && patch.heightPt > 0) {
          const trBounds = findEnclosingElementBounds(xml, "w:tr", sentinelIdx);
          if (trBounds) {
            const origTr = xml.slice(trBounds.start, trBounds.end);
            const desiredTwips = Math.round(patch.heightPt * TWIPS_PER_POINT);
            const existingExactMatch = /<w:trHeight\b[^>]*\bw:val=["'](\d+)["'][^>]*\bw:hRule=["']exact["']/.exec(
              origTr,
            );
            const existingExactVal = existingExactMatch ? Number(existingExactMatch[1]) : 0;
            const nextTwips = Math.max(desiredTwips, existingExactVal);
            const nextTr = upsertRowExactHeight(origTr, nextTwips);
            if (nextTr !== origTr) {
              xml = xml.slice(0, trBounds.start) + nextTr + xml.slice(trBounds.end);
              modified = true;
              sentinelIdx = xml.indexOf(patch.sentinel, trBounds.start);
            }
          }
        }

        sentinelIdx = xml.indexOf(patch.sentinel, sentinelIdx + patch.sentinel.length);
      }

      // Step 2: Patch ONLY the exact innermost <w:p> containing the sentinel
      // (using balanced tag lookup so nested <w:txbxContent> text boxes work accurately),
      // splitting inline runs so static labels retain their original font size and style.
      let pSearchIdx = xml.indexOf(patch.sentinel);
      while (pSearchIdx !== -1) {
        const pBounds = findEnclosingElementBounds(xml, "w:p", pSearchIdx);
        if (!pBounds) break;
        const pXml = xml.slice(pBounds.start, pBounds.end);
        const openMatch = /^(<w:p\b[^>]*>)/.exec(pXml);
        const pOpen = openMatch?.[1] ?? "<w:p>";
        const pClose = "</w:p>";
        const pInner = pXml.slice(pOpen.length, pXml.length - pClose.length);

        const runRe = /<w:r\b[^>]*>[\s\S]*?<\/w:r>/g;
        let nextInner = pInner.replace(runRe, (runXml) => {
          if (!runXml.includes(patch.sentinel)) return runXml;
          totalPatched += 1;
          return replaceSentinelInRun(
            runXml,
            patch.sentinel,
            halfPts,
            segments,
            patch.preserveFontSize === true,
          );
        });

        nextInner = upsertParagraphProps(nextInner, alignVal, lineTwips);
        const nextPXml = `${pOpen}${nextInner}${pClose}`;
        xml = xml.slice(0, pBounds.start) + nextPXml + xml.slice(pBounds.end);
        modified = true;
        pSearchIdx = xml.indexOf(patch.sentinel, pBounds.start + nextPXml.length);
      }
    }

    if (modified) {
      zip.file(partName, xml);
    }
  }

  return totalPatched;
}

function ensureContentTypeForExt(zip: PizZip, ext: "png" | "jpg"): void {
  const file = zip.file("[Content_Types].xml");
  if (!file) return;
  const xml = file.asText();
  const contentType = ext === "jpg" ? "image/jpeg" : "image/png";
  // Match the exact extension (e.g. "jpeg" does NOT satisfy a ".jpg" media filename).
  const hasExt = new RegExp(`\\bExtension=["']${ext}["']`, "i").test(xml);
  if (hasExt) return;
  zip.file(
    "[Content_Types].xml",
    xml.replace(
      /<\/(?:\w+:)?Types\s*>/,
      `<Default Extension="${ext}" ContentType="${contentType}"/>$&`,
    ),
  );
}

function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function normalizeZipPath(path: string): string {
  return path.trim().replace(/\\/g, "/").replace(/^\/+/, "");
}

function extractXmlAttr(tag: string, attr: string): string {
  const match = new RegExp(`\\b${attr}=["']([^"']*)["']`).exec(tag);
  return match?.[1] ?? "";
}

function relsPathForPart(partName: string): string {
  const clean = normalizeZipPath(partName);
  const slash = clean.lastIndexOf("/");
  if (slash === -1) return `_rels/${clean}.rels`;
  return `${clean.slice(0, slash)}/_rels/${clean.slice(slash + 1)}.rels`;
}

function partNameFromRelsPath(relsPath: string): string {
  return relsPath.replace(/\/_rels\//, "/").replace(/\.rels$/, "");
}

function resolveTargetToZipPath(partName: string, target: string): string {
  const normalizedTarget = target.trim().replace(/\\/g, "/").replace(/^\/+/, "");
  if (normalizedTarget.startsWith("word/")) return normalizedTarget;
  const cleanPart = normalizeZipPath(partName);
  const dir = cleanPart.includes("/") ? cleanPart.slice(0, cleanPart.lastIndexOf("/")) : "";
  const joined = dir ? `${dir}/${normalizedTarget}` : normalizedTarget;
  const segments: string[] = [];
  for (const seg of joined.split("/")) {
    if (!seg || seg === ".") continue;
    if (seg === "..") segments.pop();
    else segments.push(seg);
  }
  return segments.join("/");
}

function buildUpdatedRelTarget(oldTarget: string, newFileName: string): string {
  const trimmed = oldTarget.trim();
  const slash = trimmed.lastIndexOf("/");
  if (slash === -1) return `media/${newFileName}`;
  return `${trimmed.slice(0, slash + 1)}${newFileName}`;
}

function countReferencesToMediaPath(zip: PizZip, targetMediaPath: string): number {
  const wanted = normalizeZipPath(targetMediaPath);
  let count = 0;
  for (const relPath of Object.keys(zip.files)) {
    if (!relPath.endsWith(".rels")) continue;
    const relXml = zip.file(relPath)?.asText();
    if (!relXml) continue;
    const ownerPart = partNameFromRelsPath(relPath);
    for (const match of relXml.matchAll(/<Relationship\b[^>]*>/g)) {
      const target = extractXmlAttr(match[0], "Target");
      if (!target) continue;
      if (resolveTargetToZipPath(ownerPart, target) === wanted) {
        count += 1;
      }
    }
  }
  return count;
}

function resolveMediaPathFromRel(zip: PizZip, partName: string, rId: string): string | null {
  const relXml = zip.file(relsPathForPart(partName))?.asText();
  if (!relXml) return null;
  for (const match of relXml.matchAll(/<Relationship\b[^>]*>/g)) {
    const tag = match[0];
    if (extractXmlAttr(tag, "Id") !== rId) continue;
    const target = extractXmlAttr(tag, "Target");
    if (!target) continue;
    return resolveTargetToZipPath(partName, target);
  }
  return null;
}

function findZipEntryCaseInsensitive(zip: PizZip, wantedPath: string): string | null {
  const normalized = normalizeZipPath(wantedPath);
  const candidates = [normalized];
  try {
    const decoded = decodeURIComponent(normalized);
    if (decoded !== normalized) candidates.push(decoded);
  } catch {
    // Ignore malformed percent-encoding
  }
  const encoded = normalized.replace(/ /g, "%20");
  if (encoded !== normalized) candidates.push(encoded);

  for (const candidate of candidates) {
    if (zip.file(candidate)) return candidate;
  }
  const lowerCandidates = new Set(candidates.map((c) => c.toLowerCase()));
  return Object.keys(zip.files).find((k) => lowerCandidates.has(k.toLowerCase())) ?? null;
}

function updateDrawingExtentAndCrop(
  block: string,
  rep: DocxMediaReplacement,
): string {
  const wEmu = Math.max(12700, Math.round(rep.placement.drawWidth * EMU_PER_POINT));
  const hEmu = Math.max(12700, Math.round(rep.placement.drawHeight * EMU_PER_POINT));
  const l = Math.round(rep.placement.cropLeft * 100000);
  const t = Math.round(rep.placement.cropTop * 100000);
  const r = Math.round(rep.placement.cropRight * 100000);
  const b = Math.round(rep.placement.cropBottom * 100000);
  const hasCrop = l > 0 || t > 0 || r > 0 || b > 0;
  const srcRect = hasCrop
    ? `<a:srcRect l="${l}" t="${t}" r="${r}" b="${b}"/>`
    : `<a:srcRect/>`;

  let updated = block.replace(
    /<wp:extent\b[^>]*\/>/,
    `<wp:extent cx="${wEmu}" cy="${hEmu}"/>`,
  );

  // Only update <a:ext> inside <a:xfrm> so we never touch unrelated <a:extLst> extensions.
  updated = updated.replace(
    /(<a:xfrm\b[^>]*>[\s\S]*?)<a:ext\b[^>]*\/>([\s\S]*?<\/a:xfrm>)/,
    `$1<a:ext cx="${wEmu}" cy="${hEmu}"/>$2`,
  );

  if (/<a:srcRect\b[^>]*\/>/.test(updated)) {
    updated = updated.replace(/<a:srcRect\b[^>]*\/>/, srcRect);
  } else if (/<a:srcRect\b[^>]*>[\s\S]*?<\/a:srcRect>/.test(updated)) {
    updated = updated.replace(/<a:srcRect\b[^>]*>[\s\S]*?<\/a:srcRect>/, srcRect);
  } else if (hasCrop) {
    if (/<a:blip\b[^>]*\/>/.test(updated)) {
      updated = updated.replace(/(<a:blip\b[^>]*\/>)/, `$1${srcRect}`);
    } else if (/<\/a:blip>/.test(updated)) {
      updated = updated.replace("</a:blip>", `</a:blip>${srcRect}`);
    }
  }

  return updated;
}

/**
 * Detailed variant of `replaceEmbeddedDocxImages` that reports which target
 * media paths were updated and which linked images could not be located.
 */
export function replaceEmbeddedDocxImagesDetailed(
  zip: PizZip,
  replacements: DocxMediaReplacement[],
): DocxMediaReplaceResult {
  if (replacements.length === 0) {
    return { replacedCount: 0, replacedPaths: [], missingLabels: [] };
  }

  let replacedCount = 0;
  const replacedPaths: string[] = [];
  const missingLabels: string[] = [];

  for (let idx = 0; idx < replacements.length; idx++) {
    const rep = replacements[idx]!;
    const cleanPartName = rep.partName ? normalizeZipPath(rep.partName) : undefined;
    const cleanRId = rep.rId?.trim() || undefined;

    // Prefer the live OOXML relationship target as the source of truth when partName + rId are present,
    // falling back to stored mediaPath if the relationship lookup cannot resolve it.
    let resolvedMediaPath: string | null = null;
    if (cleanPartName && cleanRId) {
      const fromRel = resolveMediaPathFromRel(zip, cleanPartName, cleanRId);
      if (fromRel) resolvedMediaPath = findZipEntryCaseInsensitive(zip, fromRel);
    }
    if (!resolvedMediaPath && rep.mediaPath) {
      resolvedMediaPath = findZipEntryCaseInsensitive(zip, rep.mediaPath);
    }

    if (!resolvedMediaPath) {
      missingLabels.push(rep.fieldLabel || cleanRId || rep.mediaPath || `image_${idx + 1}`);
      continue;
    }

    const existingExt = (resolvedMediaPath.split(".").pop() ?? "").toLowerCase();
    const targetExt = rep.format;
    const sameFormat =
      (targetExt === "png" && existingExt === "png") ||
      (targetExt === "jpg" && (existingExt === "jpg" || existingExt === "jpeg"));

    // Only overwrite existing file bytes directly when format matches AND no other relationship shares it.
    const refCount = countReferencesToMediaPath(zip, resolvedMediaPath);
    const canOverwriteInPlace = sameFormat && refCount <= 1;
    const payloadBytes = new Uint8Array(rep.bytes);

    let finalMediaPath = resolvedMediaPath;

    if (canOverwriteInPlace) {
      zip.file(resolvedMediaPath, payloadBytes, { binary: true });
      ensureContentTypeForExt(zip, targetExt);
    } else {
      // Write a clean unique sibling media file and repoint ONLY the target relationship(s).
      const base = resolvedMediaPath.replace(/\.[^.]+$/, "");
      const safeRId = (cleanRId ?? "img").replace(/[^a-zA-Z0-9_-]/g, "");
      let candidatePath = `${base}_replaced_${safeRId}_${idx + 1}.${targetExt}`;
      let suffix = 1;
      while (zip.file(candidatePath)) {
        suffix += 1;
        candidatePath = `${base}_replaced_${safeRId}_${idx + 1}_${suffix}.${targetExt}`;
      }
      finalMediaPath = candidatePath;
      const newFileName = finalMediaPath.split("/").pop() ?? finalMediaPath;
      zip.file(finalMediaPath, payloadBytes, { binary: true });
      ensureContentTypeForExt(zip, targetExt);

      const relParts = cleanPartName
        ? [relsPathForPart(cleanPartName)]
        : Object.keys(zip.files).filter((n) => n.endsWith(".rels"));
      const oldFileName = resolvedMediaPath.split("/").pop() ?? resolvedMediaPath;
      let relUpdated = false;

      for (const relPath of relParts) {
        const relFile = zip.file(relPath);
        if (!relFile) continue;
        const ownerPart = partNameFromRelsPath(relPath);
        const relXml = relFile.asText();
        const nextXml = relXml.replace(/<Relationship\b[^>]*>/g, (tag) => {
          const id = extractXmlAttr(tag, "Id");
          const target = extractXmlAttr(tag, "Target");
          if (!target) return tag;

          const matchesById = Boolean(cleanRId && id === cleanRId);
          const matchesByTarget =
            !cleanRId &&
            (resolveTargetToZipPath(ownerPart, target) === resolvedMediaPath ||
              target.endsWith(`/${oldFileName}`) ||
              target === oldFileName);

          if (!matchesById && !matchesByTarget) return tag;
          relUpdated = true;
          const nextTarget = buildUpdatedRelTarget(target, newFileName);
          return tag.replace(/\bTarget=["'][^"']*["']/, `Target="${nextTarget}"`);
        });

        if (nextXml !== relXml) {
          zip.file(relPath, nextXml);
        }
      }

      if (!relUpdated) {
        // Fallback: could not find matching relationship to repoint — don't falsely claim success.
        zip.remove(finalMediaPath);
        missingLabels.push(rep.fieldLabel || cleanRId || resolvedMediaPath);
        continue;
      }
    }

    // Update drawing extent / crop strictly for the matching relationship inside the part XML.
    if (cleanPartName && cleanRId) {
      const partFile = zip.file(cleanPartName);
      if (partFile) {
        const rIdPattern = new RegExp(`\\br:(?:embed|link)=["']${escapeRegExp(cleanRId)}["']`);
        const xml = partFile.asText();
        const nextXml = xml.replace(/<w:drawing\b[^>]*>[\s\S]*?<\/w:drawing>/g, (block) => {
          if (!rIdPattern.test(block)) return block;
          return updateDrawingExtentAndCrop(block, rep);
        });
        if (nextXml !== xml) {
          zip.file(cleanPartName, nextXml);
        }
      }
    }

    replacedPaths.push(finalMediaPath);
    replacedCount += 1;
  }

  return { replacedCount, replacedPaths, missingLabels };
}

/**
 * Replaces an existing embedded DOCX image (logo, passport photo, signature,
 * stamp) by updating its relationship target/media bytes in place, preserving
 * floating/inline positioning, wrapping, and every unrelated document object.
 */
export function replaceEmbeddedDocxImages(
  zip: PizZip,
  replacements: DocxMediaReplacement[],
): number {
  return replaceEmbeddedDocxImagesDetailed(zip, replacements).replacedCount;
}
