import type { DocumentSearchMatch } from "@open-office/document-engine";

import { scalarBoundaryAtOffset } from "../utils/blockSelection.js";

/**
 * Search-match painting uses the CSS Custom Highlight API instead of wrapping
 * matches in `<mark>` elements.
 *
 * The document editor is DOM-first: every block's contenteditable subtree is
 * re-read into `RichText` on input and rebuilt from the model on transaction
 * commits. Injecting synthetic elements would fight that round trip, and an
 * inline `background-color` on a wrapper would be parsed back as a real
 * `highlight` run style. Native highlights are painted outside the DOM, so
 * they survive typing, never corrupt the model, and keep following the text
 * because `Range` objects are live.
 *
 * Browsers without `CSS.highlights` simply render no highlight; the find bar
 * still navigates and replaces correctly.
 */
export const SEARCH_HIT_HIGHLIGHT = "oo-search-hit";
export const SEARCH_CURRENT_HIGHLIGHT = "oo-search-hit-current";

type HighlightLike = object;

interface HighlightConstructor {
  new (...ranges: Range[]): HighlightLike;
}

interface HighlightStore {
  set(name: string, value: HighlightLike): void;
  delete(name: string): void;
}

function highlightStore(): HighlightStore | null {
  if (typeof CSS === "undefined") return null;
  const store = (CSS as unknown as { highlights?: HighlightStore }).highlights;
  return store ?? null;
}

function highlightConstructor(): HighlightConstructor | null {
  return (globalThis as unknown as { Highlight?: HighlightConstructor }).Highlight ?? null;
}

/**
 * Resolve the editable element a match points at. Blocks and table cells are
 * addressed through different data attributes, so every consumer of a
 * `DocumentSearchMatch` has to speak the same selector language.
 */
export function resolveMatchElement(matched: DocumentSearchMatch): HTMLElement | null {
  const { target } = matched;
  if (target.type === "tableCell") {
    return document.querySelector<HTMLElement>(
      `[data-block-id="${CSS.escape(target.blockId)}"]`
        + ` [data-table-row-id="${CSS.escape(target.rowId)}"][data-table-cell-id="${CSS.escape(target.cellId)}"]`,
    );
  }
  return document.querySelector<HTMLElement>(
    `[data-block-id="${CSS.escape(target.blockId)}"] .block-row__content[contenteditable='true']`,
  );
}

/** Paint every match, with the active one in a separate, stronger highlight. */
export function paintSearchHighlights(matches: readonly DocumentSearchMatch[], currentIndex: number): void {
  const store = highlightStore();
  const HighlightCtor = highlightConstructor();
  if (!store) return;
  clearSearchHighlights();
  if (!HighlightCtor || matches.length === 0) return;

  const ranges = matches.flatMap(toRange);
  if (ranges.length > 0) store.set(SEARCH_HIT_HIGHLIGHT, new HighlightCtor(...ranges));

  const current = matches[currentIndex];
  const currentRanges = current ? toRange(current) : [];
  if (currentRanges.length > 0) store.set(SEARCH_CURRENT_HIGHLIGHT, new HighlightCtor(...currentRanges));
}

export function clearSearchHighlights(): void {
  const store = highlightStore();
  if (!store) return;
  store.delete(SEARCH_HIT_HIGHLIGHT);
  store.delete(SEARCH_CURRENT_HIGHLIGHT);
}

function toRange(matched: DocumentSearchMatch): Range[] {
  const element = resolveMatchElement(matched);
  if (!element) return [];
  const start = scalarBoundaryAtOffset(element, matched.start);
  const end = scalarBoundaryAtOffset(element, matched.end);
  if (!start || !end) return [];
  try {
    const range = document.createRange();
    range.setStart(start.node, start.offset);
    range.setEnd(end.node, end.offset);
    return range.collapsed ? [] : [range];
  } catch {
    return [];
  }
}
