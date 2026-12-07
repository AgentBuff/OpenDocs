import type { DocumentReviewAnchor } from "@open-office/schema/api";
import { scalarBoundaryAtOffset } from "../utils/blockSelection.js";

export const REVIEW_HIGHLIGHT = "oo-review-reference";

export function reviewRangeElement(range: DocumentReviewAnchor["ranges"][number]): HTMLElement | null {
  const row = document.querySelector<HTMLElement>(`[data-block-id="${CSS.escape(range.blockId)}"]`);
  return (range.rowId && range.cellId
    ? row?.querySelector<HTMLElement>(`[data-table-row-id="${CSS.escape(range.rowId)}"][data-table-cell-id="${CSS.escape(range.cellId)}"]`)
    : row?.querySelector<HTMLElement>('.block-row__content[contenteditable="true"]')) ?? null;
}

export function clearReviewHighlight(): void {
  document.querySelectorAll('[data-review-active]').forEach(element => element.removeAttribute('data-review-active'));
  const store = (globalThis.CSS as unknown as { highlights?: Map<string, object> } | undefined)?.highlights;
  store?.delete(REVIEW_HIGHLIGHT);
}

/** Paint outside editable DOM so review decoration cannot become inline style. */
export function paintReviewHighlight(anchor: DocumentReviewAnchor): void {
  clearReviewHighlight();
  const ranges: Range[] = [];
  for (const part of anchor.ranges) {
    const element = reviewRangeElement(part);
    if (!element) continue;
    element.dataset.reviewActive = "true";
    const start = scalarBoundaryAtOffset(element, part.start); const end = scalarBoundaryAtOffset(element, part.end);
    if (!start || !end) continue;
    const range = document.createRange(); range.setStart(start.node, start.offset); range.setEnd(end.node, end.offset);
    if (!range.collapsed) ranges.push(range);
  }
  const store = (globalThis.CSS as unknown as { highlights?: Map<string, object> } | undefined)?.highlights;
  const Highlight = (globalThis as unknown as { Highlight?: new (...ranges: Range[]) => object }).Highlight;
  if (store && Highlight && ranges.length) store.set(REVIEW_HIGHLIGHT, new Highlight(...ranges));
}
