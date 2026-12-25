import type { Options } from "docx-preview";

/**
 * High-fidelity client-side DOCX preview options.
 * Preserves page size/orientation, margins, fonts, spacing, tables,
 * embedded images (via base64 data URLs), headers, footers, footnotes,
 * endnotes, tab stops, and Word's saved page breaks.
 */
export const FAITHFUL_DOCX_PREVIEW_OPTIONS: Partial<Options> = {
  className: "docx",
  inWrapper: true,
  hideWrapperOnPrint: false,
  ignoreWidth: false,
  ignoreHeight: false,
  ignoreFonts: false,
  breakPages: true,
  ignoreLastRenderedPageBreak: false,
  renderHeaders: true,
  renderFooters: true,
  renderFootnotes: true,
  renderEndnotes: true,
  useBase64URL: true,
  experimental: true,
  trimXmlDeclaration: true,
  renderChanges: false,
  renderComments: false,
  renderAltChunks: true,
};

const SHADOW_OVERRIDE_CSS = `
:host {
  display: block;
  color-scheme: light;
}
.aylee-docx-style-host,
.aylee-docx-body-host {
  all: initial;
  display: block;
  box-sizing: border-box;
  font-family: "Calibri", "Carlito", "Arial", sans-serif;
  color: #000000;
}
.docx-wrapper {
  background: transparent !important;
  padding: 20px 16px 32px !important;
  display: flex !important;
  flex-direction: column !important;
  align-items: center !important;
  gap: 24px !important;
}
.docx-wrapper > section.docx {
  background: #ffffff !important;
  color: #000000 !important;
  box-shadow: 0 2px 14px rgba(15, 23, 42, 0.14), 0 0 0 1px rgba(15, 23, 42, 0.08) !important;
  margin-bottom: 0 !important;
  box-sizing: border-box !important;
  flex-shrink: 0 !important;
}
.docx-wrapper > section.docx table {
  border-collapse: collapse;
}
.docx-wrapper > section.docx img {
  max-width: none;
}
`;

export interface DocxRenderMetrics {
  pageCount: number;
  maxPageWidthPx: number;
  totalHeightPx: number;
  shadowRoot: ShadowRoot;
}

/** Ensures a stable open ShadowRoot with isolated style & body containers. */
function ensureShadowContainers(host: HTMLElement): {
  shadowRoot: ShadowRoot;
  styleContainer: HTMLDivElement;
  bodyContainer: HTMLDivElement;
  overrideStyle: HTMLStyleElement;
} {
  const shadowRoot = host.shadowRoot ?? host.attachShadow({ mode: "open" });

  let styleContainer = shadowRoot.querySelector<HTMLDivElement>(
    ".aylee-docx-style-host",
  );
  let overrideStyle = shadowRoot.querySelector<HTMLStyleElement>(
    "style[data-aylee-docx-override]",
  );
  let bodyContainer = shadowRoot.querySelector<HTMLDivElement>(
    ".aylee-docx-body-host",
  );

  if (!styleContainer) {
    styleContainer = document.createElement("div");
    styleContainer.className = "aylee-docx-style-host";
    shadowRoot.appendChild(styleContainer);
  }
  if (!overrideStyle) {
    overrideStyle = document.createElement("style");
    overrideStyle.setAttribute("data-aylee-docx-override", "true");
    overrideStyle.textContent = SHADOW_OVERRIDE_CSS;
    shadowRoot.appendChild(overrideStyle);
  }
  if (!bodyContainer) {
    bodyContainer = document.createElement("div");
    bodyContainer.className = "aylee-docx-body-host";
    shadowRoot.appendChild(bodyContainer);
  }

  return { shadowRoot, styleContainer, bodyContainer, overrideStyle };
}

/**
 * Renders a DOCX into an isolated Shadow DOM container so Tailwind Preflight
 * and app theme variables cannot distort Word fonts, margins, tables, or lists.
 * Never mutates the caller's ArrayBuffer.
 */
export async function renderDocxIntoShadowHost(
  host: HTMLElement,
  data: ArrayBuffer | Blob,
  userOptions?: Partial<Options>,
): Promise<DocxRenderMetrics> {
  const { renderAsync } = await import("docx-preview");
  const { shadowRoot, styleContainer, bodyContainer } =
    ensureShadowContainers(host);

  const safeData = data instanceof ArrayBuffer ? data.slice(0) : data;
  await renderAsync(safeData, bodyContainer, styleContainer, {
    ...FAITHFUL_DOCX_PREVIEW_OPTIONS,
    ...userOptions,
  });

  const sections = Array.from(
    bodyContainer.querySelectorAll<HTMLElement>("section.docx"),
  );
  const maxPageWidthPx = sections.reduce(
    (max, el) => Math.max(max, el.offsetWidth || 0),
    0,
  );
  const wrapper = bodyContainer.querySelector<HTMLElement>(".docx-wrapper");
  const totalHeightPx = wrapper?.scrollHeight ?? bodyContainer.scrollHeight;

  return {
    pageCount: Math.max(sections.length, bodyContainer.children.length > 0 ? 1 : 0),
    maxPageWidthPx: maxPageWidthPx || 794,
    totalHeightPx: totalHeightPx || 1123,
    shadowRoot,
  };
}

/**
 * Reads highlighted text from inside a ShadowRoot (where supported by Chromium/Safari)
 * with fallback to window.getSelection().
 */
export function getShadowSelectionText(shadowRoot: ShadowRoot | null): string {
  const sr = shadowRoot as
    | (ShadowRoot & { getSelection?: () => Selection | null })
    | null;
  const fromShadow = sr?.getSelection?.()?.toString().trim();
  if (fromShadow) return fromShadow;
  return window.getSelection()?.toString().trim() ?? "";
}

/** Clears text selection inside a ShadowRoot or document window. */
export function clearShadowSelection(shadowRoot: ShadowRoot | null): void {
  const sr = shadowRoot as
    | (ShadowRoot & { getSelection?: () => Selection | null })
    | null;
  sr?.getSelection?.()?.removeAllRanges();
  window.getSelection()?.removeAllRanges();
}
