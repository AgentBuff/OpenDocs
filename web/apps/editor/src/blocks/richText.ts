import { scriptParts } from "../typography/scriptFonts.js";
import { clipboardFontPoints, fontPoints } from "./fontPoints.js";
import { capsCss, secondWaveCss, underlineCss } from "./characterStyles.js";
import "../../../../../shared/document-enclosure.css";
import { isCharacterEnclosure, isPhonetic, isStrictColor, isUnderlineStyle, parseInlineLink } from "@open-office/schema/artifact";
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
  const fragment = richTextSliceToDom(content);
  // Only the complete surface needs a padding break after a trailing newline.
  if (content?.text.endsWith("\n")) fragment.append(document.createElement("br"));
  return fragment;
}

export function richTextToClipboardDom(content: RichText | null): DocumentFragment {
  const fragment = richTextToDom(content);
  for (const ruby of fragment.querySelectorAll<HTMLElement>("ruby[data-phonetic]")) {
    const rt = document.createElement("rt");
    rt.textContent = ruby.dataset.phonetic!;
    ruby.append(rt);
    delete ruby.dataset.phonetic;
    delete ruby.dataset.phoneticBase;
  }
  return fragment;
}

export function richTextSliceToDom(content: RichText | null): DocumentFragment {
  const fragment = document.createDocumentFragment();
  if (!content?.text) return fragment;
  const runs = content.runs.length > 0 ? content.runs : [{ start: 0, end: Array.from(content.text).length, style: emptyInlineStyle() }];
  const chars = Array.from(content.text);
  for (const run of runs) {
    const span = document.createElement("span");
    span.dataset.runStart = String(run.start);
    applyRunStyles(span, run.style);
    const western = run.style.westernFontFamily;
    if (western) span.dataset.westernFont = western;
    for (const [lineIndex, line] of chars.slice(run.start, run.end).join("").split("\n").entries()) {
      if (lineIndex > 0) span.append(document.createElement("br"));
      const enclosure = run.style.enclosure;
      if (enclosure || run.style.phonetic) {
        const letters = Array.from(line);
        for (let i=0;i<letters.length;i++) {
          let char=letters[i];
          if (/\s/u.test(char)) { span.append(char); continue; }
          let parent=span;
          if (enclosure) {
            const group = document.createElement("span");
            group.className = "ab-enclosure";
            group.dataset.enclosure=enclosure.shape;
            group.dataset.enclosureSize=enclosure.size;
            parent=document.createElement("span");
            parent.className="ab-enclosure-text";
            if(enclosure.pair && /^\d$/.test(letters[i+1] ?? "")){
              char+=letters[++i]; parent.dataset.pair="true";
            }
            group.dataset.enclosureBase=char;
            group.append(parent);span.append(group);
          }
          for (const glyph of char) {
            if(!run.style.phonetic){parent.append(glyph);continue;}
            // Generated ruby text never contributes to editable DOM offsets.
            const ruby = document.createElement("ruby");
            ruby.dataset.phonetic = run.style.phonetic;
            ruby.dataset.phoneticBase = glyph;
            ruby.textContent = glyph;
            parent.append(ruby);
          }
        }
      } else if (!western) span.append(document.createTextNode(line));
      else for (const part of scriptParts(line)) {
        if (!part.western) { span.append(part.text); continue; }
        const letters = document.createElement("span");
        letters.dataset.fontScript = "western";
        letters.style.fontFamily = western;
        letters.textContent = part.text;
        span.append(letters);
      }
    }
    let wrapped: HTMLElement = span;
    if (run.style.shading) {
      wrapped = wrapDom("span", wrapped);
      wrapped.dataset.shading = "true";
      wrapped.style.backgroundColor = run.style.shading;
      wrapped.style.setProperty("--doc-fill", wrapped.style.backgroundColor);
    }
    if (run.style.bold) wrapped = wrapDom("strong", wrapped);
    if (run.style.italic) wrapped = wrapDom("em", wrapped);
    if (run.style.underline) {
      wrapped = wrapDecoration("u", wrapped, span);
      const line = run.style.underlineStyle;
      const ink = run.style.underlineColor;
      if (ink) wrapped.style.textDecorationColor = ink;
      if (line) {
        wrapped.dataset.underlineStyle = line;
        if (line === "dotDash" || line === "dotDotDash") {
          // Keep the pattern above highlight/shading and inherit the actual run color.
          wrapped.style.textDecorationLine = "none";
          Object.assign(span.style, underlineCss(line, ink));
        } else {
          Object.assign(wrapped.style, underlineCss(line, ink));
          if (line === "doubleWavy") Object.assign(span.style, secondWaveCss(ink));
        }
      }
    }
    if (run.style.strikethrough) {
      wrapped = wrapDecoration("s", wrapped, span);
      if (run.style.doubleStrike) {
        wrapped.dataset.doubleStrike = "true";
        wrapped.style.textDecorationStyle = "double";
      }
    }
    if (run.style.link) {
      const link = document.createElement("a"); link.dataset.inlineLink = JSON.stringify(run.style.link);
      if (run.style.link.type === "external") { link.href = run.style.link.url; link.target = "_blank"; link.rel = "noopener noreferrer"; link.title = `${run.style.link.url}（按住 Ctrl 或 ⌘ 点击打开）`; }
      else { link.href = `#reference-${encodeURIComponent(run.style.link.targetId)}`; link.title = "跳转到文档书签（按住 Ctrl 或 ⌘ 点击）"; }
      link.append(wrapped); wrapped = link;
    }
    if (run.style.charScale === 100) {
      // Keep explicit normal width from imported runs without creating a layout wrapper.
      span.dataset.charScale = "100";
    } else if (run.style.charScale) {
      const container = document.createElement("span");
      container.dataset.charScale = String(run.style.charScale);
      Object.assign(container.style, characterWidthStyle(run.style.charScale));
      container.append(wrapped);
      wrapped = container;
    }
    fragment.append(wrapped);
  }
  return fragment;
}

export function richTextFromHtml(element: HTMLElement, clipboardParent?: HTMLElement | null): RichText {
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
    if (node.tagName === "RT" || node.tagName === "RP") return;
    if (node instanceof HTMLImageElement && node.hasAttribute("data-cell-picture")) {
      append("\ufffc", style);
      return;
    }
    if(node.dataset.enclosure){
      const base=node.dataset.enclosureBase ?? "";
      const length=Array.from(base).length;
      const enclosure={shape:node.dataset.enclosure,size:node.dataset.enclosureSize,...(length===2?{pair:true}:{})};
      const from=offset, firstPart=textParts.length;
      node.childNodes.forEach(child=>visit(child,style));
      if(!isCharacterEnclosure(enclosure) || !/^[^\s][0-9]?$/u.test(base))return;
      // Never extend an enclosure to text typed at either of its edges.
      const source=textParts.slice(firstPart).join("");
      const index=source.indexOf(base);
      if(index<0)return;
      const start=from+Array.from(source.slice(0,index)).length, end=start+length;
      for(let i=runs.length-1;i>=0 && runs[i].end>start;i--){
        const run=runs[i];
        if(run.start>=end)continue;
        runs.splice(i,1,
          ...(run.start<start?[{...run,end:start}]:[]),
          {start:Math.max(start,run.start),end:Math.min(end,run.end),style:{...run.style,enclosure}},
          ...(run.end>end?[{...run,start:end}]:[]));
      }
      return;
    }
    if (node.tagName === "RUBY") {
      const reading = node.dataset.phonetic ?? node.querySelector("rt")?.textContent?.trim();
      const base = node.dataset.phoneticBase;
      const from = offset;
      const firstPart = textParts.length;
      node.childNodes.forEach(child => visit(child, style));
      if (isPhonetic(reading)) {
        // Typing inside a ruby can extend or replace its base. Keep the
        // reading only on the original scalar, even across nested marks.
        const chars = Array.from(textParts.slice(firstPart).join(""));
        const index = base ? chars.indexOf(base) : chars.length === 1 ? 0 : -1;
        if (index >= 0 && offset > from) {
          const pos = from + index;
          let at = runs.length - 1;
          while (at >= 0 && runs[at].start > pos) at--;
          const run = runs[at];
          if (run && run.end > pos) {
            runs.splice(at, 1,
              ...(run.start < pos ? [{ ...run, end: pos }] : []),
              { start: pos, end: pos + 1, style: { ...run.style, phonetic: reading } },
              ...(run.end > pos + 1 ? [{ ...run, start: pos + 1 }] : []));
          }
        }
      }
      return;
    }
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
    // Tab leader backgrounds are layout, never highlight or shading.
    if (node.tagName === "SPAN" && node.hasAttribute("data-doc-tab")) {
      node.childNodes.forEach((child) => visit(child, style));
      return;
    }
    const next = { ...style };
    if (node.tagName === "STRONG" || node.tagName === "B") next.bold = true;
    if (node.tagName === "EM" || node.tagName === "I") next.italic = true;
    readEffects(node, next);
    if (node.dataset.charScale) {
      const scale = Number(node.dataset.charScale);
      if (Number.isInteger(scale) && scale >= 1 && scale <= 600) next.charScale = scale;
    }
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
  const base = emptyInlineStyle();
  if (clipboardParent) {
    base.fontSize = clipboardFontPoints(clipboardParent);
    // The clipboard splits paragraphs and cells before walking inline nodes.
    // Use only explicit pasted styles, never the editor's surrounding layout.
    const ancestors: HTMLElement[] = [];
    for (let el: HTMLElement | null = clipboardParent; el && !el.dataset.agentbuffStyle; el = el.parentElement)
      ancestors.push(el);
    for (const el of ancestors.reverse()) readEffects(el, base);
  }
  element.childNodes.forEach((child) => visit(child, base));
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

export const inlineStyleKeys = [
  ...Object.keys(emptyInlineStyle()), "enclosure", "phonetic", "westernFontFamily", "underlineStyle", "letterSpacing", "charScale", "snapToGrid", "shading", "fontCaps", "underlineColor", "doubleStrike",
] as (keyof InlineStyle)[];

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
      const style = JSON.stringify(inlineStyleKeys.map((key) => {
        const value = run.style[key] ?? null;
        return (key === "color" || key === "underlineColor" || key === "highlight" || key === "shading") && typeof value === "string" ? comparableColor(value) : value;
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

// Zoom reserves the scaled advance even for fixed-width fonts. Compensate on
// the vertical axis around the baseline so adjacent runs keep their own width.
export function characterWidthStyle(scale: number) {
  return { display: "inline-block", maxWidth: "100%", zoom: scale / 100, transform: "scaleY(" + (100 / scale) + ")", transformOrigin: "left 80%" };
}

function applyRunStyles(element: HTMLSpanElement, style: InlineStyle): void {
  Object.assign(element.style, capsCss(style.fontCaps));
  if (style.snapToGrid !== undefined) element.dataset.snapToGrid = String(style.snapToGrid);
  if (style.letterSpacing != null) {
    element.style.setProperty("--doc-original-spacing", style.letterSpacing + "px");
    // CSSOM rounds repeating fractions, e.g. 0.1 pt. Preserve the original value
    // while the visible CSS still matches so typing cannot create a phantom edit.
    element.style.letterSpacing = style.letterSpacing + "px";
    element.dataset.letterSpacing = String(style.letterSpacing);
  }
  if (style.fontFamily) {
    // Word frequently supplies DengXian as the inherited East Asian font.
    // Use the same sans fallback as the page when it is missing on this OS.
    if (style.fontFamily === "等线" || style.fontFamily === "DengXian") {
      element.dataset.docFamily = style.fontFamily;
      element.style.fontFamily = `${style.fontFamily}, -apple-system, system-ui, sans-serif`;
    } else element.style.fontFamily = style.fontFamily;
  }
  if (typeof style.fontSize === "number" && Number.isFinite(style.fontSize)) {
    element.style.fontSize = `${style.fontSize}pt`;
    if (Number.parseFloat(element.style.fontSize) !== style.fontSize)
      element.dataset.pointSize = String(style.fontSize);
  }
  if (style.color) {
    element.style.color = style.color;
    element.style.setProperty("--doc-ink", element.style.color);
  }
  if (style.highlight) {
    element.style.backgroundColor = style.highlight;
    element.style.setProperty("--doc-fill", element.style.backgroundColor);
  }
  const verticalAlign = cssVerticalAlign(style.verticalAlign);
  if (verticalAlign) element.style.verticalAlign = verticalAlign;
}

function readEffects(node: HTMLElement, style: InlineStyle) {
  const css = node.style;
  if ((style.fontCaps === "allCaps" && css.textTransform === "none") ||
      (style.fontCaps === "smallCaps" && css.fontVariantCaps === "normal")) delete style.fontCaps;
  if (css.textTransform === "uppercase") style.fontCaps = "allCaps";
  else if (css.fontVariantCaps === "small-caps") style.fontCaps = "smallCaps";

  const lines = css.textDecorationLine || "";
  // Our second wave is a painted detail inside the semantic underline.
  if (node.tagName === "U" || (lines.includes("underline") && style.underlineStyle !== "doubleWavy")) {
    style.underline = true;
    const line = node.dataset.underlineStyle ?? css.textDecorationStyle;
    if (isUnderlineStyle(line)) style.underlineStyle = line;
    if (css.textDecorationColor && isStrictColor(css.textDecorationColor)) style.underlineColor = css.textDecorationColor;
  }
  if (node.tagName === "S" || node.tagName === "STRIKE" || node.tagName === "DEL" || lines.includes("line-through")) {
    style.strikethrough = true;
    if (css.textDecorationStyle === "double") style.doubleStrike = true;
  }
}

function readRunStyles(node: HTMLElement, style: InlineStyle): void {
  const snap = node.dataset.snapToGrid;
  if (snap === "true" || snap === "false") style.snapToGrid = snap === "true";
  if (node.style.letterSpacing.endsWith("px")) {
    const spacing = Number.parseFloat(node.style.letterSpacing);
    const original = Number(node.dataset.letterSpacing);
    const value = Math.abs(original - spacing) < 0.0001 ? original : spacing;
    if (value >= -128 && value <= 128) style.letterSpacing = value;
  }
  if (node.dataset.westernFont?.trim()) style.westernFontFamily = node.dataset.westernFont;
  if (node.style.fontFamily && !(node.dataset.fontScript === "western" && style.westernFontFamily)) {
    const original = node.dataset.docFamily;
    style.fontFamily = (original === "等线" || original === "DengXian") && node.style.fontFamily.startsWith(original + ",")
      ? original : node.style.fontFamily;
  }
  if (node.style.fontSize) {
    const size = fontPoints(node.style.fontSize, style.fontSize);
    if (size !== null) {
      const original = Number(node.dataset.pointSize);
      style.fontSize = original > 0 && original <= 512 && Math.abs(original - size) <= size * 0.000005
        ? original : size;
    }
  }
  if (node.style.color) style.color = node.style.color;
  if (node.style.backgroundColor) {
    if (node.dataset.shading === "true") style.shading = node.style.backgroundColor;
    else style.highlight = node.style.backgroundColor;
  }
  const verticalAlign = schemaVerticalAlign(node.style.verticalAlign)
    ?? (node.dataset.scriptBaseline === "true" ? "baseline" : undefined);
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

// Decorations are painted using the decorating element's font and ink.
// Keep automatic lines tied to the run, including after size/color changes.
function wrapDecoration(tag: "u" | "s", child: HTMLElement, run: HTMLElement): HTMLElement {
  const wrapper = wrapDom(tag, child);
  if (run.style.color) wrapper.style.color = run.style.color;
  if (run.style.fontSize) wrapper.style.fontSize = run.style.fontSize;
  return wrapper;
}

function wrapDom(tag: "span" | "strong" | "em" | "u" | "s", child: HTMLElement): HTMLElement {
  const wrapper = document.createElement(tag);
  wrapper.append(child);
  return wrapper;
}
