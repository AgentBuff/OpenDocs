import { readMixedTextRange } from "../interaction/mixedDocumentSelection.js";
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

export interface ToolbarSelectionState {
  /** A non-empty text range or a stable table scope that accepts canonical inline formatting. */
  hasTextSelection: boolean;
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

function selectionStylesState(styles: readonly SelectedStyle[]): ToolbarSelectionState {
  if (styles.length === 0) return EMPTY_TOOLBAR_SELECTION;
  return {
    hasTextSelection: true,
    hasTextCaret: false,
    marks: {
      bold: styles.every((style) => style.bold),
      italic: styles.every((style) => style.italic),
      underline: styles.every((style) => style.underline),
      strikethrough: styles.every((style) => style.strikethrough),
    },
    fontFamily: commonValue(styles.map((style) => style.fontFamily)),
    fontSize: commonValue(styles.map((style) => style.fontSize)),
    color: commonValue(styles.map((style) => normaliseColor(style.color ?? ""))),
    highlight: commonValue(styles.map((style) => normaliseColor(style.highlight ?? ""))),
    verticalAlign: commonValue(styles.map((style) => style.verticalAlign)),
  };
}

interface SelectedStyle {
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
      const element = node.parentElement;
      if (element) styles.push(readDomStyle(element));
    }
  }
  return styles;
}

function readDomStyle(element: HTMLElement): SelectedStyle {
  const computed = window.getComputedStyle(element);
  const decoration = computed.textDecorationLine;
  const weight = Number.parseInt(computed.fontWeight, 10);
  const background = normaliseColor(computed.backgroundColor);
  return {
    bold: weight >= 600 || element.closest("strong,b") !== null,
    italic: computed.fontStyle === "italic" || element.closest("em,i") !== null,
    underline: decoration.includes("underline") || element.closest("u") !== null,
    strikethrough: decoration.includes("line-through") || element.closest("s,strike") !== null,
    fontFamily: computed.fontFamily || null,
    fontSize: Number.isFinite(Number.parseFloat(computed.fontSize)) ? Number.parseFloat(computed.fontSize) : null,
    color: normaliseColor(computed.color),
    highlight: background === "transparent" ? null : background,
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
  if (!value || value === "transparent" || value === "rgba(0, 0, 0, 0)") return null;
  if (/^#[\da-f]{3,4}$/i.test(value)) return normaliseColor(`#${[...value.slice(1)].map((part) => part + part).join("")}`);
  if (/^#[\da-f]{6}(?:[\da-f]{2})?$/i.test(value)) return value.length === 9 && value.slice(-2).toLowerCase() === "ff" ? value.slice(0, -2).toLowerCase() : value.toLowerCase();
  const match = value.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)$/);
  if (!match) return value;
  const alpha = Math.round(Number(match[4] ?? 1) * 255);
  return `#${[match[1], match[2], match[3]].map((part) => Number(part).toString(16).padStart(2, "0")).join("")}${alpha === 255 ? "" : alpha.toString(16).padStart(2, "0")}`;
}
