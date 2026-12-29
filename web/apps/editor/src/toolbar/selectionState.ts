import { bodyFontSizePt } from "../typography/documentSizes.js";
import { selectedFontPoints } from "../blocks/fontPoints.js";
import { readMixedTextRange } from "../interaction/mixedDocumentSelection.js";
import { isUnderlineStyle } from "@open-office/schema/artifact";
import type { InlineStyle, TableBlock, VerticalAlign } from "@open-office/schema/artifact";
import { documentSelectionRoot, readBlockTextSelection, type TableCellTextSelection } from "../utils/blockSelection.js";
import { readTypingCaret } from "../utils/typingCaret.js";
import { readNativeTableInlineTarget, tableInlineStyles } from "./inlineCommands.js";
import type { TableSelection } from "../blocks/table/model.js";

export interface ToolbarSelectionMarks {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
}

type CharacterMetrics = Pick<InlineStyle, "westernFontFamily" | "underlineStyle" | "doubleStrike" | "fontCaps" | "underlineColor" | "letterSpacing" | "charScale" | "snapToGrid" | "shading">;

type FontEffect = "bold" | "italic" | "underline" | "singleStrike" | "doubleStrike" | "allCaps" | "smallCaps" | "superscript" | "subscript";

export interface ToolbarSelectionState extends CharacterMetrics {
  /** Effects present on some, but not all, selected characters. */
  partialEffects?: Partial<Record<FontEffect, boolean>>;
  mixedGrid?: boolean;
  mixedWesternFont?: boolean;
  mixedUnderlineColor?: boolean;
  /** A non-empty text range or a stable table scope that accepts canonical inline formatting. */
  hasTextSelection: boolean;
  /** True when at least one selected run can be reset in review mode. */
  canSuggestClear?: boolean;
  /** Undefined outside text paragraphs, null for mixed paragraph alignments. */
  reviewAlignment?: import("@open-office/schema/api").ReviewAlignment | null;
  hasTextCaret: boolean;
  marks: ToolbarSelectionMarks;
  fontFamily: string | null;
  fontSize: number | null;
  color: string | null;
  highlight: string | null;
  /** Tri-state, so it cannot live in `marks`; null also means a mixed selection. */
  verticalAlign: VerticalAlign | null;
}

export const EMPTY_TOOLBAR_SELECTION: ToolbarSelectionState = {
  hasTextSelection: false,
  hasTextCaret: false,
  marks: { bold: false, italic: false, underline: false, strikethrough: false },
  fontFamily: null,
  fontSize: null,
  color: null,
  highlight: null,
  verticalAlign: null,
};

/**
 * Read the browser selection as presentation state for toolbar chrome.
 *
 * The document engine remains the source of truth for writes.  This helper only
 * inspects the DOM ranges that are already owned by the Block renderer, so the
 * toolbar can expose the same active/disabled affordances as an office editor
 * without introducing a second formatting model.  Mixed ranges intentionally
 * return null for scalar values and only report a mark active when every
 * selected fragment carries that mark.
 */
export function readToolbarSelectionState(
  page: HTMLElement | null = documentSelectionRoot(),
  pendingStyle: InlineStyle | null = null,
): ToolbarSelectionState {
  if (!page || typeof window === "undefined") return EMPTY_TOOLBAR_SELECTION;
  const nativeSelection = window.getSelection();
  if (!nativeSelection?.rangeCount) return EMPTY_TOOLBAR_SELECTION;
  if (nativeSelection.isCollapsed) {
    if (!readTypingCaret(page)) return EMPTY_TOOLBAR_SELECTION;
    const node = nativeSelection.getRangeAt(0).startContainer;
    const element = node instanceof HTMLElement ? node : node.parentElement;
    if (!element) return EMPTY_TOOLBAR_SELECTION;
    const style = pendingStyle ?? readDomStyle(element);
    return {
      ...style,
      fontSize: style.fontSize ?? bodyFontSizePt,
      hasTextSelection: false,
      hasTextCaret: true,
      marks: { bold: style.bold, italic: style.italic, underline: style.underline, strikethrough: style.strikethrough },
    };
  }
  const ranges = readBlockTextSelection(page);
  if (ranges.length === 0 && !readNativeTableInlineTarget(page) && !readMixedTextRange()) return EMPTY_TOOLBAR_SELECTION;
  const nativeRange = nativeSelection.getRangeAt(0);
  const styles = collectSelectedStyles(page, nativeRange);
  if (styles.length === 0) return EMPTY_TOOLBAR_SELECTION;

  return selectionStylesState(styles);
}

export function readTableToolbarSelectionState(table: TableBlock, selection: TableSelection, textRange?: TableCellTextSelection): ToolbarSelectionState {
  return selectionStylesState(tableInlineStyles(table, { selection, textRange }));
}

export function selectionStylesState(styles: readonly SelectedStyle[]): ToolbarSelectionState {
  if (styles.length === 0) return EMPTY_TOOLBAR_SELECTION;
  const partial = (has: (s: SelectedStyle) => boolean) => styles.some(has) && !styles.every(has);
  const lineColors = styles.map(style => normaliseColor(style.underlineColor ?? ""));
  return {
    partialEffects: {
      bold: partial(s => s.bold),
      italic: partial(s => s.italic),
      underline: partial(s => s.underline),
      singleStrike: partial(s => s.strikethrough && !s.doubleStrike),
      doubleStrike: partial(s => !!s.doubleStrike),
      allCaps: partial(s => s.fontCaps === "allCaps"),
      smallCaps: partial(s => s.fontCaps === "smallCaps"),
      superscript: partial(s => s.verticalAlign === "superscript"),
      subscript: partial(s => s.verticalAlign === "subscript"),
    },
    mixedWesternFont: styles.some(style => (style.westernFontFamily ?? null) !== (styles[0]?.westernFontFamily ?? null)),
    westernFontFamily: commonValue(styles.map(style => style.westernFontFamily ?? null)),
    mixedUnderlineColor: lineColors.some(color => color !== lineColors[0]),
    hasTextSelection: true,
    hasTextCaret: false,
    marks: {
      bold: styles.every((style) => style.bold),
      italic: styles.every((style) => style.italic),
      underline: styles.every((style) => style.underline),
      strikethrough: styles.every((style) => style.strikethrough),
    },
    fontFamily: commonValue(styles.map((style) => style.fontFamily)),
    doubleStrike: styles.every(style => style.doubleStrike === true),
    fontCaps: commonValue(styles.map(style => style.fontCaps ?? null)),
    underlineColor: commonValue(lineColors),
    underlineStyle: commonValue(styles.map(style => style.underline ? style.underlineStyle ?? "solid" : null)),
    letterSpacing: commonValue(styles.map(style => style.letterSpacing ?? 0)),
    mixedGrid: partial(style => style.snapToGrid === false),
    snapToGrid: styles.every(style => style.snapToGrid !== false),
    charScale: commonValue(styles.map(style => style.charScale ?? 100)),
    fontSize: commonValue(styles.map((style) => style.fontSize ?? bodyFontSizePt)),
    color: commonValue(styles.map((style) => normaliseColor(style.color ?? ""))),
    shading: commonValue(styles.map((style) => normaliseColor(style.shading ?? ""))),
    highlight: commonValue(styles.map((style) => normaliseColor(style.highlight ?? ""))),
    verticalAlign: commonValue(styles.map((style) => style.verticalAlign)),
  };
}

interface SelectedStyle extends CharacterMetrics {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
  fontFamily: string | null;
  fontSize: number | null;
  color: string | null;
  highlight: string | null;
  verticalAlign: VerticalAlign | null;
}

function collectSelectedStyles(page: HTMLElement, range: Range): SelectedStyle[] {
  const styles: SelectedStyle[] = [];
  for (const content of page.querySelectorAll<HTMLElement>(".block-row__content[contenteditable], [data-table-cell-id][contenteditable]") ) {
    if (!intersects(range, content)) continue;
    const walker = document.createTreeWalker(content, NodeFilter.SHOW_TEXT);
    let node: Node | null;
    while ((node = walker.nextNode())) {
      if (!node.textContent || !intersects(range, node)) continue;
      // A restored boundary may sit at the end of the preceding run. Chromium
      // reports that node as intersecting even though it contributes no text.
      if ((node === range.startContainer && range.startOffset === node.textContent.length)
        || (node === range.endContainer && range.endOffset === 0)) continue;
      const element = node.parentElement;
      if (element) styles.push(readDomStyle(element));
    }
  }
  return styles;
}

function readDomStyle(element: HTMLElement): SelectedStyle {
  const parent = element.closest<HTMLElement>("[data-western-font]");
  if (parent) element = parent;
  const computed = window.getComputedStyle(element);
  const decoration = computed.textDecorationLine;
  const underline = element.closest("u");
  const line = underline?.dataset.underlineStyle ?? underline?.style.textDecorationStyle;
  const width = element.closest<HTMLElement>("[data-char-scale]")?.dataset.charScale;
  const weight = Number.parseInt(computed.fontWeight, 10);
  // Selection overlays, page backgrounds and tab leaders are not run marks.
  // Only the inline token distinguishes explicit transparent black from none.
  const background = normaliseColor(element.closest<HTMLElement>("[data-run-start]")?.style.backgroundColor ?? "");
  return {
    doubleStrike: element.closest("s,strike")?.getAttribute("data-double-strike") === "true",
    fontCaps: computed.fontVariantCaps === "small-caps" ? "smallCaps" : computed.textTransform === "uppercase" ? "allCaps" : null,
    underlineColor: normaliseColor(underline?.style.textDecorationColor ?? ""),
    underlineStyle: isUnderlineStyle(line) ? line : null,
    snapToGrid: element.closest<HTMLElement>("[data-snap-to-grid]")?.dataset.snapToGrid !== "false",
    letterSpacing: element.closest("[data-character-grid]")
      ? Number(element.closest<HTMLElement>("[data-letter-spacing]")?.dataset.letterSpacing) || 0
      : Number.parseFloat(computed.letterSpacing) || 0,
    charScale: Number(width) || 100,
    bold: weight >= 600 || element.closest("strong,b") !== null,
    italic: computed.fontStyle === "italic" || element.closest("em,i") !== null,
    underline: decoration.includes("underline") || element.closest("u") !== null,
    strikethrough: decoration.includes("line-through") || element.closest("s,strike") !== null,
    westernFontFamily: parent?.dataset.westernFont ?? null,
    fontFamily: computed.fontFamily || null,
    fontSize: selectedFontPoints(element, computed),
    // The inherited page color is the default, not an explicit run color.
    color: normaliseColor(element.closest<HTMLElement>("[data-run-start]")?.style.color ?? element.style.color),
    shading: normaliseColor(element.closest<HTMLElement>('[data-shading="true"]')?.style.backgroundColor ?? ""),
    highlight: element.dataset.shading === "true" ? null : background,
    verticalAlign: readVerticalAlign(element),
  };
}

/**
 * The renderer writes `vertical-align` as an inline style on the run span, and the
 * property is not inherited, so the span itself is authoritative.  A range the
 * browser normalised may still land on a nested node, and a paste may bring real
 * `<sup>`/`<sub>` tags, so both are handled before falling back to computed style.
 */
function readVerticalAlign(element: HTMLElement): VerticalAlign | null {
  for (let node: HTMLElement | null = element; node && !node.classList.contains("block-row__content"); node = node.parentElement) {
    if (node.style.verticalAlign === "super") return "superscript";
    if (node.style.verticalAlign === "sub") return "subscript";
  }
  if (element.closest("sup") !== null) return "superscript";
  if (element.closest("sub") !== null) return "subscript";
  const computed = window.getComputedStyle(element).verticalAlign;
  if (computed === "super") return "superscript";
  if (computed === "sub") return "subscript";
  return null;
}

function commonValue<T>(values: readonly T[]): T | null {
  const first = values[0];
  return values.every((value) => Object.is(value, first)) ? first ?? null : null;
}

function intersects(range: Range, node: Node): boolean {
  try {
    return range.intersectsNode(node);
  } catch {
    return false;
  }
}

function normaliseColor(value: string): string | null {
  if (!value || value === "transparent") return null;
  if (/^#[\da-f]{3,4}$/i.test(value)) return normaliseColor(`#${[...value.slice(1)].map((part) => part + part).join("")}`);
  if (/^#[\da-f]{6}(?:[\da-f]{2})?$/i.test(value)) return value.length === 9 && value.slice(-2).toLowerCase() === "ff" ? value.slice(0, -2).toLowerCase() : value.toLowerCase();
  const match = value.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)$/);
  if (!match) return value;
  const alpha = Math.round(Number(match[4] ?? 1) * 255);
  return `#${[match[1], match[2], match[3]].map((part) => Number(part).toString(16).padStart(2, "0")).join("")}${alpha === 255 ? "" : alpha.toString(16).padStart(2, "0")}`;
}
