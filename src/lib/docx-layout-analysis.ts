// Pure OOXML layout analyzer for DOCX templates.
// Reads real page dimensions, margins, table cell widths/heights, font sizes,
// font families, alignments, line spacing, and nearby labels directly from the
// uploaded DOCX package — without modifying the document.

import type PizZip from "pizzip";
import {
  buildSmartTextFitConfig,
  estimateTextWidthPt,
  inferSmartFieldProfile,
  type SmartFieldProfile,
  type TextFitConfig,
  type TextHorizontalAlign,
  type TextVerticalAlign,
} from "./text-fit";

const TWIPS_PER_POINT = 20;
const DEFAULT_PAGE_WIDTH_PT = 595.3; // A4 width
const DEFAULT_MARGIN_LR_PT = 72; // 1 inch
const DEFAULT_CELL_PAD_LR_PT = 10.8; // Word default 0.08in * 2
const DEFAULT_FONT_SIZE_PT = 11;

export interface DocxFieldLayout {
  /** Placeholder token matched in XML (e.g. `{{full_name}}`). */
  token: string;
  /** Document area containing the placeholder. */
  area: "body" | "table" | "header" | "footer";
  /** True when the placeholder sits inside a `<w:tc>` table cell. */
  inTableCell: boolean;
  /** True when static text shares the same paragraph as the placeholder. */
  hasInlineLabel: boolean;
  /** Nearby label text (inline prefix or adjacent left table cell). */
  labelText: string;
  /** Real available width for the field value in PDF points. */
  availableWidthPt: number;
  /** Full container width (table cell or page content area) in PDF points. */
  containerWidthPt: number;
  /** Available/expected height in PDF points. */
  availableHeightPt: number;
  /** Original font size detected from run/style/docDefaults in points. */
  fontSizePt: number;
  /** Original font family detected from `<w:rFonts>`. */
  fontFamily: string | null;
  /** Original horizontal alignment detected from `<w:jc>`. */
  textAlign: TextHorizontalAlign | null;
  /** Original vertical alignment detected from `<w:vAlign>` (table cells). */
  verticalAlign: TextVerticalAlign | null;
  /** Original line spacing multiplier detected from `<w:spacing w:line="...">`. */
  lineSpacing: number | null;
  /** Explicit row height rule if inside a table row. */
  rowHeightRule: "exact" | "atLeast" | "auto" | null;
}

export interface SmartFieldAnalysis {
  layout: DocxFieldLayout;
  profile: SmartFieldProfile;
  textFit: TextFitConfig;
  summary: string;
}

function decodeXmlEntities(value: string): string {
  return value
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

function extractAttr(tag: string, attr: string): string | null {
  const m = new RegExp(`\\b${attr}=["']([^"']*)["']`).exec(tag);
  return m?.[1] ?? null;
}

function findEnclosingBounds(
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

function extractParagraphPlainText(xmlFragment: string): string {
  return decodeXmlEntities(
    [...xmlFragment.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)]
      .map((m) => m[1] ?? "")
      .join(""),
  ).trim();
}

function readPageContentWidthPt(xml: string): number {
  const pgSzMatch = /<w:pgSz\b[^>]*\/>/.exec(xml);
  const pgMarMatch = /<w:pgMar\b[^>]*\/>/.exec(xml);

  const pageWTwips = pgSzMatch ? Number(extractAttr(pgSzMatch[0], "w:w")) : 0;
  const pageWPt =
    Number.isFinite(pageWTwips) && pageWTwips > 1000
      ? pageWTwips / TWIPS_PER_POINT
      : DEFAULT_PAGE_WIDTH_PT;

  const leftTwips = pgMarMatch ? Number(extractAttr(pgMarMatch[0], "w:left")) : 0;
  const rightTwips = pgMarMatch ? Number(extractAttr(pgMarMatch[0], "w:right")) : 0;
  const leftPt =
    Number.isFinite(leftTwips) && leftTwips > 0 ? leftTwips / TWIPS_PER_POINT : DEFAULT_MARGIN_LR_PT;
  const rightPt =
    Number.isFinite(rightTwips) && rightTwips > 0 ? rightTwips / TWIPS_PER_POINT : DEFAULT_MARGIN_LR_PT;

  return Math.max(120, Math.round((pageWPt - leftPt - rightPt) * 10) / 10);
}

function readDocDefaultFont(zip: PizZip): { fontSizePt: number; fontFamily: string | null } {
  const stylesXml = zip.file("word/styles.xml")?.asText();
  if (!stylesXml) return { fontSizePt: DEFAULT_FONT_SIZE_PT, fontFamily: null };

  const defaultsBlock = /<w:docDefaults\b[\s\S]*?<\/w:docDefaults>/.exec(stylesXml)?.[0] ?? stylesXml;
  const szMatch = /<w:sz\b[^>]*\bw:val=["'](\d+)["']/.exec(defaultsBlock);
  const fontSizePt = szMatch ? Math.max(6, Math.min(72, Number(szMatch[1]) / 2)) : DEFAULT_FONT_SIZE_PT;
  const rFontsMatch = /<w:rFonts\b[^>]*\/>/.exec(defaultsBlock);
  const fontFamily = rFontsMatch
    ? (extractAttr(rFontsMatch[0], "w:ascii") ?? extractAttr(rFontsMatch[0], "w:hAnsi"))
    : null;
  return { fontSizePt, fontFamily };
}

function readTableCellPaddingLRPt(tcXml: string, tblXml: string): number {
  const tcMar = /<w:tcMar\b[\s\S]*?<\/w:tcMar>/.exec(tcXml)?.[0];
  const tblCellMar = /<w:tblCellMar\b[\s\S]*?<\/w:tblCellMar>/.exec(tblXml)?.[0];
  const mar = tcMar ?? tblCellMar;
  if (!mar) return DEFAULT_CELL_PAD_LR_PT;

  const leftTag = /<w:(?:left|start)\b[^>]*\/>/.exec(mar)?.[0];
  const rightTag = /<w:(?:right|end)\b[^>]*\/>/.exec(mar)?.[0];
  const leftVal = leftTag ? Number(extractAttr(leftTag, "w:w")) : NaN;
  const rightVal = rightTag ? Number(extractAttr(rightTag, "w:w")) : NaN;

  const leftPt = Number.isFinite(leftVal) && leftVal >= 0 ? leftVal / TWIPS_PER_POINT : 5.4;
  const rightPt = Number.isFinite(rightVal) && rightVal >= 0 ? rightVal / TWIPS_PER_POINT : 5.4;
  return leftPt + rightPt;
}

function readTableCellColumnWidthPt(tblXml: string, trXml: string, tcStartInTr: number): number | null {
  // Determine direct cell's column index inside this row (accounting for gridSpan)
  const cellsBefore = [...trXml.slice(0, tcStartInTr).matchAll(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/g)];
  let colIndex = 0;
  for (const c of cellsBefore) {
    const spanMatch = /<w:gridSpan\b[^>]*\bw:val=["'](\d+)["']/.exec(c[0]);
    colIndex += spanMatch ? Math.max(1, Number(spanMatch[1])) : 1;
  }

  const currentTc = trXml.slice(tcStartInTr);
  const currentSpanMatch = /<w:gridSpan\b[^>]*\bw:val=["'](\d+)["']/.exec(
    /<w:tcPr\b[^>]*>[\s\S]*?<\/w:tcPr>/.exec(currentTc)?.[0] ?? "",
  );
  const span = currentSpanMatch ? Math.max(1, Number(currentSpanMatch[1])) : 1;

  // Prefer <w:tblGrid><w:gridCol w:w="..."/> because Word always computes real column widths here
  const tblGrid = /<w:tblGrid\b[^>]*>[\s\S]*?<\/w:tblGrid>/.exec(tblXml)?.[0];
  if (tblGrid) {
    const gridCols = [...tblGrid.matchAll(/<w:gridCol\b[^>]*\bw:w=["'](\d+)["'][^>]*\/>/g)].map(
      (m) => Number(m[1]),
    );
    if (gridCols.length > colIndex) {
      let sumTwips = 0;
      for (let i = colIndex; i < Math.min(gridCols.length, colIndex + span); i++) {
        sumTwips += gridCols[i] ?? 0;
      }
      if (sumTwips > 0) return sumTwips / TWIPS_PER_POINT;
    }
  }
  return null;
}

function readAdjacentLeftCellText(trXml: string, tcStartInTr: number): string {
  const before = trXml.slice(0, tcStartInTr);
  const prevCells = [...before.matchAll(/<w:tc\b[^>]*>([\s\S]*?)<\/w:tc>/g)];
  const prev = prevCells[prevCells.length - 1];
  if (!prev) return "";
  return extractParagraphPlainText(prev[1] ?? "").slice(0, 80);
}

function parseJcAlign(xml: string): TextHorizontalAlign | null {
  const jcMatch = /<w:jc\b[^>]*\bw:val=["']([^"']+)["']/.exec(xml);
  const raw = jcMatch?.[1]?.toLowerCase();
  if (raw === "center") return "center";
  if (raw === "right" || raw === "end") return "right";
  if (raw === "left" || raw === "start" || raw === "both") return "left";
  return null;
}

function parseLineSpacing(xml: string): number | null {
  const spMatch = /<w:spacing\b[^>]*\/>/.exec(xml);
  if (!spMatch) return null;
  const line = Number(extractAttr(spMatch[0], "w:line"));
  const rule = (extractAttr(spMatch[0], "w:lineRule") ?? "auto").toLowerCase();
  if (!Number.isFinite(line) || line <= 0) return null;
  if (rule === "auto") {
    return Math.round(Math.max(0.9, Math.min(3.0, line / 240)) * 100) / 100;
  }
  return null;
}

function parseCellVerticalAlign(tcPrXml: string): TextVerticalAlign | null {
  const m = /<w:vAlign\b[^>]*\bw:val=["']([^"']+)["']/.exec(tcPrXml);
  const val = m?.[1]?.toLowerCase();
  if (val === "top") return "top";
  if (val === "bottom") return "bottom";
  if (val === "center") return "middle";
  return null;
}

/**
 * Reconstructs plain paragraph text and locates where a token appears across
 * split `<w:r><w:t>` runs inside a `<w:p>` block.
 */
function inspectParagraphRunStyle(
  pXml: string,
  token: string,
  defaults: { fontSizePt: number; fontFamily: string | null },
): {
  found: boolean;
  prefixText: string;
  suffixText: string;
  fontSizePt: number;
  fontFamily: string | null;
} {
  let fullText = "";
  let firstMatchRunXml: string | null = null;
  const runPositions: { start: number; end: number; xml: string }[] = [];

  for (const m of pXml.matchAll(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g)) {
    const runXml = m[0];
    const runText = decodeXmlEntities(
      [...runXml.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)]
        .map((t) => t[1] ?? "")
        .join(""),
    );
    const start = fullText.length;
    fullText += runText;
    runPositions.push({ start, end: fullText.length, xml: runXml });
  }

  const idx = fullText.indexOf(token);
  if (idx === -1) {
    return {
      found: false,
      prefixText: "",
      suffixText: "",
      fontSizePt: defaults.fontSizePt,
      fontFamily: defaults.fontFamily,
    };
  }

  for (const rp of runPositions) {
    if (rp.end > idx && rp.start < idx + token.length) {
      firstMatchRunXml = rp.xml;
      break;
    }
  }

  const rPr = firstMatchRunXml
    ? (/<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/.exec(firstMatchRunXml)?.[0] ?? "")
    : "";
  const szMatch = /<w:sz\b[^>]*\bw:val=["'](\d+)["']/.exec(rPr);
  const fontSizePt = szMatch
    ? Math.max(6, Math.min(72, Number(szMatch[1]) / 2))
    : defaults.fontSizePt;
  const rFontsMatch = /<w:rFonts\b[^>]*\/>/.exec(rPr);
  const fontFamily = rFontsMatch
    ? (extractAttr(rFontsMatch[0], "w:ascii") ?? extractAttr(rFontsMatch[0], "w:hAnsi"))
    : defaults.fontFamily;

  return {
    found: true,
    prefixText: fullText.slice(0, idx),
    suffixText: fullText.slice(idx + token.length),
    fontSizePt,
    fontFamily,
  };
}

function measureDocxLayoutAtParagraph(
  xml: string,
  pBounds: { start: number; end: number },
  token: string,
  areaDefault: "body" | "header" | "footer",
  pageContentWidthPt: number,
  defaults: { fontSizePt: number; fontFamily: string | null },
): DocxFieldLayout {
  const pXml = xml.slice(pBounds.start, pBounds.end);
  const pPrXml = /<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/.exec(pXml)?.[0] ?? "";
  const runStyle = inspectParagraphRunStyle(pXml, token, defaults);

  const textAlign = parseJcAlign(pPrXml);
  const lineSpacing = parseLineSpacing(pPrXml);
  const tcBounds = findEnclosingBounds(xml, "w:tc", pBounds.start);

  let area: DocxFieldLayout["area"] = areaDefault;
  let inTableCell = false;
  let containerWidthPt = pageContentWidthPt;
  let availableHeightPt = Math.max(20, Math.round(runStyle.fontSizePt * 2.4));
  let verticalAlign: TextVerticalAlign | null = null;
  let rowHeightRule: DocxFieldLayout["rowHeightRule"] = null;
  let nearbyLabel = runStyle.prefixText.replace(/[:=\-–\s]+$/g, "").trim();

  if (tcBounds) {
    inTableCell = true;
    area = "table";
    const tcXml = xml.slice(tcBounds.start, tcBounds.end);
    const tcPrXml = /<w:tcPr\b[^>]*>[\s\S]*?<\/w:tcPr>/.exec(tcXml)?.[0] ?? "";
    verticalAlign = parseCellVerticalAlign(tcPrXml);

    const tblBounds = findEnclosingBounds(xml, "w:tbl", tcBounds.start);
    const trBounds = findEnclosingBounds(xml, "w:tr", tcBounds.start);
    const tblXml = tblBounds ? xml.slice(tblBounds.start, tblBounds.end) : "";
    const trXml = trBounds ? xml.slice(trBounds.start, trBounds.end) : "";

    let cellWidthPt: number | null = null;
    if (tblBounds && trBounds) {
      cellWidthPt = readTableCellColumnWidthPt(tblXml, trXml, tcBounds.start - trBounds.start);
      if (!nearbyLabel) {
        nearbyLabel = readAdjacentLeftCellText(trXml, tcBounds.start - trBounds.start);
      }
    }
    if (cellWidthPt === null) {
      const tcWTag = /<w:tcW\b[^>]*\/>/.exec(tcPrXml)?.[0];
      if (tcWTag) {
        const wType = (extractAttr(tcWTag, "w:type") ?? "dxa").toLowerCase();
        const wVal = Number(extractAttr(tcWTag, "w:w"));
        if (wType === "dxa" && Number.isFinite(wVal) && wVal > 0) {
          cellWidthPt = wVal / TWIPS_PER_POINT;
        } else if (wType === "pct" && Number.isFinite(wVal) && wVal > 0) {
          cellWidthPt = pageContentWidthPt * Math.min(1, wVal / 5000);
        }
      }
    }

    const padLR = readTableCellPaddingLRPt(tcXml, tblXml);
    if (cellWidthPt !== null) {
      containerWidthPt = Math.max(24, Math.round((cellWidthPt - padLR) * 10) / 10);
    }

    if (trXml) {
      const trPr = /<w:trPr\b[^>]*>[\s\S]*?<\/w:trPr>/.exec(trXml)?.[0] ?? "";
      const trH = /<w:trHeight\b[^>]*\/>/.exec(trPr)?.[0];
      if (trH) {
        const hVal = Number(extractAttr(trH, "w:val"));
        const hRule = (extractAttr(trH, "w:hRule") ?? "atLeast").toLowerCase();
        if (Number.isFinite(hVal) && hVal > 0) {
          const hPt = hVal / TWIPS_PER_POINT;
          if (hRule === "exact") {
            rowHeightRule = "exact";
            availableHeightPt = Math.max(14, Math.round(hPt * 10) / 10);
          } else {
            rowHeightRule = hRule === "auto" ? "auto" : "atLeast";
            availableHeightPt = Math.max(
              availableHeightPt,
              Math.round(hPt * 10) / 10,
            );
          }
        }
      }
    }
  }

  const staticTextBefore = runStyle.prefixText.trim();
  const staticTextAfter = runStyle.suffixText.trim();
  const hasInlineLabel = staticTextBefore.length > 0 || staticTextAfter.length > 0;
  const staticReservedWidthPt =
    (runStyle.prefixText ? estimateTextWidthPt(runStyle.prefixText, runStyle.fontSizePt) : 0) +
    (runStyle.suffixText ? estimateTextWidthPt(runStyle.suffixText, runStyle.fontSizePt) : 0);

  // Reserve space for static label text on the same line so inline placeholders don't wrap prematurely or overflow
  const availableWidthPt = hasInlineLabel
    ? Math.max(
        36,
        Math.round((containerWidthPt - Math.min(containerWidthPt * 0.68, staticReservedWidthPt)) * 10) /
          10,
      )
    : containerWidthPt;

  return {
    token,
    area,
    inTableCell,
    hasInlineLabel,
    labelText: nearbyLabel.slice(0, 80),
    availableWidthPt,
    containerWidthPt,
    availableHeightPt,
    fontSizePt: runStyle.fontSizePt,
    fontFamily: runStyle.fontFamily,
    textAlign,
    verticalAlign,
    lineSpacing,
    rowHeightRule,
  };
}

/**
 * Finds the real OOXML layout around one or more candidate tokens (e.g.
 * `{{full_name}}`, `[Date]`, or a post-render sentinel) in a DOCX ZIP archive.
 */
export function locateTokenLayoutInDocxZip(
  zip: PizZip,
  tokens: string[],
): DocxFieldLayout | null {
  const validTokens = tokens.filter((t) => t && t.length > 0);
  if (validTokens.length === 0) return null;

  const docXml = zip.file("word/document.xml")?.asText() ?? "";
  const pageContentWidthPt = readPageContentWidthPt(docXml);
  const defaults = readDocDefaultFont(zip);

  const partNames = Object.keys(zip.files).filter((n) =>
    /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(n),
  );

  for (const partName of partNames) {
    const xml = zip.file(partName)?.asText();
    if (!xml) continue;

    const areaDefault: "body" | "header" | "footer" = partName.startsWith("word/header")
      ? "header"
      : partName.startsWith("word/footer")
        ? "footer"
        : "body";

    for (const token of validTokens) {
      // Fast path when token lives inside a single <w:t> node
      const directIdx = xml.indexOf(token);
      if (directIdx !== -1) {
        const pBounds = findEnclosingBounds(xml, "w:p", directIdx);
        if (pBounds) {
          return measureDocxLayoutAtParagraph(
            xml,
            pBounds,
            token,
            areaDefault,
            pageContentWidthPt,
            defaults,
          );
        }
      }

      // Split-run path: scan paragraphs whose reconstructed text contains the token
      const pRe = /<w:p\b[^>]*>[\s\S]*?<\/w:p>/g;
      for (const m of xml.matchAll(pRe)) {
        const pXml = m[0];
        if (!extractParagraphPlainText(pXml).includes(token)) continue;
        const start = m.index ?? 0;
        const pBounds = findEnclosingBounds(xml, "w:p", start + 1) ?? {
          start,
          end: start + pXml.length,
        };
        return measureDocxLayoutAtParagraph(
          xml,
          pBounds,
          token,
          areaDefault,
          pageContentWidthPt,
          defaults,
        );
      }
    }
  }

  return null;
}

export function describeSmartFieldLayout(
  layout: DocxFieldLayout | null,
  profile: SmartFieldProfile,
): string {
  const profileLabel: Record<SmartFieldProfile, string> = {
    full_name: "Name — keeps style, shrinks gently if long",
    institution: "Institution — wraps naturally where space permits",
    address: "Address — supports multiple lines automatically",
    id_number: "ID / Code — stays on one line, shrinks to fit",
    date: "Date — preserves original formatting",
    short_label: "Short value — preserves original size",
    contact: "Contact — stays on one line, shrinks if long",
    general: "Smart fit — wraps and adjusts gently if needed",
  };

  if (!layout) return profileLabel[profile];
  const where = layout.inTableCell
    ? "Table cell"
    : layout.area === "header"
      ? "Header"
      : layout.area === "footer"
        ? "Footer"
        : layout.hasInlineLabel
          ? "Inline field"
          : "Paragraph";
  return `${where} (${Math.round(layout.availableWidthPt)} pt · ${layout.fontSizePt} pt font) · ${profileLabel[profile]}`;
}

export function analyzeFieldSmartFit(
  zip: PizZip,
  opts: {
    key: string;
    label: string;
    fieldType: string;
    tokens: string[];
  },
): SmartFieldAnalysis {
  const layout = locateTokenLayoutInDocxZip(zip, opts.tokens);
  const profile = inferSmartFieldProfile(
    opts.key,
    opts.label,
    opts.fieldType,
    layout?.labelText ?? "",
  );

  const fallbackLayout: DocxFieldLayout = layout ?? {
    token: opts.tokens[0] ?? "",
    area: "body",
    inTableCell: false,
    hasInlineLabel: false,
    labelText: "",
    availableWidthPt: 220,
    containerWidthPt: 220,
    availableHeightPt: 30,
    fontSizePt: DEFAULT_FONT_SIZE_PT,
    fontFamily: null,
    textAlign: null,
    verticalAlign: null,
    lineSpacing: null,
    rowHeightRule: null,
  };

  const textFit = buildSmartTextFitConfig(profile, {
    fontSizePt: fallbackLayout.fontSizePt,
    availableWidthPt: fallbackLayout.availableWidthPt,
    availableHeightPt: fallbackLayout.availableHeightPt,
    inTableCell: fallbackLayout.inTableCell,
    hasInlineLabel: fallbackLayout.hasInlineLabel,
    textAlign: fallbackLayout.textAlign ?? undefined,
    verticalAlign: fallbackLayout.verticalAlign ?? undefined,
    lineSpacing: fallbackLayout.lineSpacing ?? undefined,
    rowHeightRule: fallbackLayout.rowHeightRule ?? undefined,
  });

  return {
    layout: fallbackLayout,
    profile,
    textFit,
    summary: describeSmartFieldLayout(layout, profile),
  };
}
