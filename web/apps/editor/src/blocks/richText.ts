import { parseInlineLink } from "@open-office/schema/artifact";
import type { InlineStyle, RichText, VerticalAlign } from "@open-office/schema/artifact";

/**
 * Elements the browser uses to start a new line inside a contentEditable.
 * Chrome's default paragraph separator is `div`, so pressing Enter inside a
 * quote produces `a<div>b</div>` rather than `a<br>b`; the parser has to read
 * those as line breaks or the break is silently lost on the way to the model.
 */
const BLOCK_LEVEL_TAGS = new Set([
  "ADDRESS", "ARTICLE", "ASIDE", "BLOCKQUOTE", "DD", "DIV", "DL", "DT",
  "FIGCAPTION", "FIGURE", "FOOTER", "H1", "H2", "H3", "H4", "H5", "H6",
  "HEADER", "HR", "LI", "MAIN", "NAV", "OL", "P", "PRE", "SECTION",
  "TABLE", "TD", "TH", "TR", "UL",
]);

export function isBlockLevelElement(element: HTMLElement): boolean {
  return BLOCK_LEVEL_TAGS.has(element.tagName);
}

export function richTextToDom(content: RichText | null): DocumentFragment {
  const fragment = document.createDocumentFragment();
  if (!content?.text) return fragment;
  const runs = content.runs.length > 0 ? content.runs : [{ start: 0, end: Array.from(content.text).length, style: emptyInlineStyle() }];
  const chars = Array.from(content.text);
  for (const run of runs) {
    const span = document.createElement("span");
    span.dataset.runStart = String(run.start);
    applyRunStyles(span, run.style);
    for (const [lineIndex, line] of chars.slice(run.start, run.end).join("").split("\n").entries()) {
      if (lineIndex > 0) span.append(document.createElement("br"));
      span.append(document.createTextNode(line));
    }
    let wrapped: HTMLElement = span;
    if (run.style.bold) wrapped = wrapDom("strong", wrapped);
    if (run.style.italic) wrapped = wrapDom("em", wrapped);
    if (run.style.underline) wrapped = wrapDom("u", wrapped);
    if (run.style.strikethrough) wrapped = wrapDom("s", wrapped);
    if (run.style.link) {
      const link = document.createElement("a"); link.dataset.inlineLink = JSON.stringify(run.style.link);
      if (run.style.link.type === "external") { link.href = run.style.link.url; link.target = "_blank"; link.rel = "noopener noreferrer"; link.title = `${run.style.link.url}（按住 Ctrl 或 ⌘ 点击打开）`; }
      else { link.href = `#reference-${encodeURIComponent(run.style.link.targetId)}`; link.title = "跳转到文档书签（按住 Ctrl 或 ⌘ 点击）"; }
      link.append(wrapped); wrapped = link;
    }
    fragment.append(wrapped);
  }
  // A trailing break leaves the last visual line empty. Browsers only render
  // that empty line — and give the caret somewhere to sit — when the break is
  // followed by a "padding" <br>, which the parser drops again on the way
  // back. Emitting it keeps the DOM round trip stable for text ending in "\n".
  if (content.text.endsWith("\n")) fragment.append(document.createElement("br"));
  return fragment;
}

export function richTextFromHtml(element: HTMLElement): RichText {
  const textParts: string[] = [];
  const runs: RichText["runs"] = [];
  let offset = 0;
  const append = (text: string, style: InlineStyle) => {
    if (!text) return;
    const length = Array.from(text).length;
    textParts.push(text);
    const previous = runs[runs.length - 1];
    if (previous && JSON.stringify(previous.style) === JSON.stringify(style) && previous.end === offset) {
      previous.end += length;
    } else {
      runs.push({ start: offset, end: offset + length, style });
    }
    offset += length;
  };
  /** Insert the single line break a block boundary stands for. */
  const breakLine = (style: InlineStyle) => {
    if (textParts.length > 0) append("\n", style);
  };
  const visit = (node: Node, style: InlineStyle) => {
    if (node.nodeType === Node.TEXT_NODE) {
      append(node.textContent ?? "", style);
      return;
    }
    if (!(node instanceof HTMLElement)) return;
    if (node.tagName === "BR") {
      // Browsers append a "padding" <br> so an empty line is visible and the
      // caret has somewhere to sit: as the very last node of the editable, or
      // as the only child of an otherwise empty block. It is chrome, not user
      // content — dropping just those keeps real breaks (`ab<br>` → "ab\n").
      const parent = node.parentElement;
      const emptyBlock = parent !== null && isBlockLevelElement(parent) && parent.childNodes.length === 1;
      if (node !== paddingBreak && !emptyBlock) append("\n", style);
      return;
    }
    const next = { ...style };
    if (node.tagName === "STRONG" || node.tagName === "B") next.bold = true;
    if (node.tagName === "EM" || node.tagName === "I") next.italic = true;
    if (node.tagName === "U") next.underline = true;
    if (node.tagName === "S" || node.tagName === "STRIKE") next.strikethrough = true;
    if (node.tagName === "SUP") next.verticalAlign = "superscript";
    if (node.tagName === "SUB") next.verticalAlign = "subscript";
    if (node.tagName === "A") {
      try { next.link = node.dataset.inlineLink ? parseInlineLink(JSON.parse(node.dataset.inlineLink)) : parseInlineLink({ type: "external", url: node.getAttribute("href") }); } catch { next.link = null; }
    }
    readRunStyles(node, next);
    if (isBlockLevelElement(node)) breakLine(next);
    node.childNodes.forEach((child) => visit(child, next));
  };
  const paddingBreak = trailingPaddingBreak(element);
  element.childNodes.forEach((child) => visit(child, emptyInlineStyle()));
  return { text: textParts.join(""), runs };
}

/** The browser's caret placeholder: the last node of the editable, if a `<br>`. */
function trailingPaddingBreak(element: HTMLElement): Node | null {
  let node: Node = element;
  while (node.lastChild) node = node.lastChild;
  return node === element || node.nodeName !== "BR" ? null : node;
}

/** Length in Unicode scalars of the rich text `element` parses to. */
export function richTextScalarLength(element: HTMLElement): number {
  return Array.from(richTextFromHtml(element).text).length;
}

export function richTextEquals(left: RichText, right: RichText | null): boolean {
  if (right === null || left.text !== right.text) return false;
  // The wire format permits implicit default formatting (`runs: []`), while
  // parsing the same DOM creates an explicit default run. Comparing JSON here
  // creates a phantom edit at save/undo and makes one undo appear to do nothing.
  const normalized = (content: RichText) => {
    const source = content.runs.length ? content.runs : content.text
      ? [{ start: 0, end: Array.from(content.text).length, style: emptyInlineStyle() }] : [];
    const runs: { start: number; end: number; style: string }[] = [];
    for (const run of source) {
      const style = JSON.stringify(Object.keys(emptyInlineStyle()).map((key) => {
        const value = run.style[key as keyof InlineStyle] ?? null;
        return (key === "color" || key === "highlight") && typeof value === "string" ? comparableColor(value) : value;
      }));
      const previous = runs.at(-1);
      if (previous && previous.end === run.start && previous.style === style) previous.end = run.end;
      else runs.push({ start: run.start, end: run.end, style });
    }
    return runs;
  };
  return JSON.stringify(normalized(left)) === JSON.stringify(normalized(right));
}

/** CSSOM serializes renderer colors as rgb/rgba even when the snapshot used hex. */
function comparableColor(value: string): string | readonly number[] {
  const color = value.trim().toLowerCase();
  if (/^#[\da-f]{3,4}$/.test(color) || /^#[\da-f]{6}(?:[\da-f]{2})?$/.test(color)) {
    const hex = color.length <= 5 ? [...color.slice(1)].map((part) => part + part).join("") : color.slice(1);
    return [Number.parseInt(hex.slice(0, 2), 16), Number.parseInt(hex.slice(2, 4), 16), Number.parseInt(hex.slice(4, 6), 16), hex.length === 8 ? Number.parseInt(hex.slice(6, 8), 16) : 255];
  }
  const match = color.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)$/);
  return match ? [Number(match[1]), Number(match[2]), Number(match[3]), Math.round(Number(match[4] ?? 1) * 255)] : color;
}

/**
 * Return a block-local rich-text slice using Unicode code-point offsets.
 * Selection offsets are measured with Array.from throughout the editor, so
 * astral characters cannot split a surrogate pair during deletion.
 */
export function sliceRichText(content: RichText, start: number, end: number): RichText {
  const chars = Array.from(content.text);
  const from = Math.max(0, Math.min(chars.length, Math.floor(start)));
  const to = Math.max(from, Math.min(chars.length, Math.floor(end)));
  if (from === to) return { text: "", runs: [] };
  const sourceRuns = content.runs.length > 0
    ? content.runs
    : [{ start: 0, end: chars.length, style: emptyInlineStyle() }];
  const runs = sourceRuns.flatMap((run) => {
    const runStart = Math.max(from, run.start);
    const runEnd = Math.min(to, run.end);
    return runEnd > runStart
      ? [{ start: runStart - from, end: runEnd - from, style: { ...run.style } }]
      : [];
  });
  return { text: chars.slice(from, to).join(""), runs };
}

/** Concatenate rich-text fragments while retaining each fragment's styles. */
export function concatRichText(...fragments: readonly RichText[]): RichText {
  const textParts: string[] = [];
  const runs: RichText["runs"] = [];
  let offset = 0;
  for (const fragment of fragments) {
    const chars = Array.from(fragment.text);
    if (chars.length === 0) continue;
    textParts.push(fragment.text);
    const sourceRuns = fragment.runs.length > 0
      ? fragment.runs
      : [{ start: 0, end: chars.length, style: emptyInlineStyle() }];
    for (const run of sourceRuns) {
      runs.push({ start: run.start + offset, end: run.end + offset, style: { ...run.style } });
    }
    offset += chars.length;
  }
  return { text: textParts.join(""), runs };
}

function emptyInlineStyle(): InlineStyle {
  return {
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
    fontFamily: null,
    fontSize: null,
    color: null,
    highlight: null,
    verticalAlign: null,
    link: null,
  };
}

function applyRunStyles(element: HTMLSpanElement, style: InlineStyle): void {
  if (style.fontFamily) element.style.fontFamily = style.fontFamily;
  if (typeof style.fontSize === "number" && Number.isFinite(style.fontSize)) {
    element.style.fontSize = `${style.fontSize}px`;
  }
  if (style.color) element.style.color = style.color;
  if (style.highlight) element.style.backgroundColor = style.highlight;
  const verticalAlign = cssVerticalAlign(style.verticalAlign);
  if (verticalAlign) element.style.verticalAlign = verticalAlign;
}

function readRunStyles(node: HTMLElement, style: InlineStyle): void {
  if (node.style.fontFamily) style.fontFamily = node.style.fontFamily;
  if (node.style.fontSize) {
    const size = Number.parseFloat(node.style.fontSize);
    if (Number.isFinite(size)) style.fontSize = size;
  }
  if (node.style.color) style.color = node.style.color;
  if (node.style.backgroundColor) style.highlight = node.style.backgroundColor;
  const verticalAlign = schemaVerticalAlign(node.style.verticalAlign);
  if (verticalAlign !== undefined) style.verticalAlign = verticalAlign;
}

/**
 * Superscript/subscript is modelled as `vertical-align` rather than `<sup>`/`<sub>`
 * so it survives the same DOM-first round trip as the other inline presentation
 * attributes.  `null` means "inherit from the surrounding run", which is the
 * absence of an inline declaration — not the explicit `baseline` value.
 */
function cssVerticalAlign(value: VerticalAlign | null | undefined): string | null {
  if (value === "superscript") return "super";
  if (value === "subscript") return "sub";
  if (value === "baseline") return "baseline";
  return null;
}

function schemaVerticalAlign(cssValue: string): VerticalAlign | null | undefined {
  if (cssValue === "super") return "superscript";
  if (cssValue === "sub") return "subscript";
  if (cssValue === "baseline") return "baseline";
  return undefined;
}

function wrapDom(tag: "strong" | "em" | "u" | "s", child: HTMLElement): HTMLElement {
  const wrapper = document.createElement(tag);
  wrapper.append(child);
  return wrapper;
}
