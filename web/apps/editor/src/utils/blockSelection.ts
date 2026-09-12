import { richTextScalarLength } from "../blocks/richText.js";

export interface BlockTextSelection {
  blockId: string;
  start: number;
  end: number;
}

export interface TableCellTextSelection {
  rowId: string;
  cellId: string;
  start: number;
  end: number;
}

/** Read a non-empty native selection contained by one editable table cell. */
export function readTableCellTextSelection(root: HTMLElement): TableCellTextSelection | null {
  const selection = window.getSelection();
  if (!selection || selection.rangeCount === 0 || selection.isCollapsed) return null;
  const range = selection.getRangeAt(0);
  const cellForNode = (node: Node): HTMLElement | null => {
    const element = node.nodeType === Node.ELEMENT_NODE ? node as Element : node.parentElement;
    const cell = element?.closest<HTMLElement>("[data-table-cell-id]") ?? null;
    return cell && root.contains(cell) ? cell : null;
  };
  const startCell = cellForNode(range.startContainer);
  const endCell = cellForNode(range.endContainer);
  if (!startCell || startCell !== endCell) return null;
  const rowId = startCell.dataset.tableRowId;
  const cellId = startCell.dataset.tableCellId;
  if (!rowId || !cellId) return null;
  const start = scalarOffsetWithin(startCell, range.startContainer, range.startOffset);
  const end = scalarOffsetWithin(startCell, range.endContainer, range.endOffset);
  return end > start ? { rowId, cellId, start, end } : null;
}

/** Restore a cell-local native selection after a semantic transaction rerenders the cell. */
export function restoreTableCellTextSelection(root: HTMLElement, selectionRange: TableCellTextSelection): void {
  const cell = root.querySelector<HTMLElement>(
    `[data-table-row-id="${CSS.escape(selectionRange.rowId)}"][data-table-cell-id="${CSS.escape(selectionRange.cellId)}"]`,
  );
  if (!cell) return;
  const start = scalarBoundaryAtOffset(cell, selectionRange.start);
  const end = scalarBoundaryAtOffset(cell, selectionRange.end);
  const selection = window.getSelection();
  if (!start || !end || !selection) return;
  const range = document.createRange();
  range.setStart(start.node, start.offset);
  range.setEnd(end.node, end.offset);
  selection.removeAllRanges();
  selection.addRange(range);
}

/**
 * Reads the browser selection as local ranges for every editable text block it
 * intersects. Native Selection can span sibling contentEditable roots, but
 * the document engine needs block-local offsets for a typed transaction.
 */
export function readBlockTextSelection(page: HTMLElement | null = document.querySelector<HTMLElement>(".block-editor__page")): BlockTextSelection[] {
  const selection = window.getSelection();
  if (!page || !selection || selection.rangeCount === 0 || selection.isCollapsed) return [];
  const range = selection.getRangeAt(0);
  if (!containsBoundary(page, range.startContainer) || !containsBoundary(page, range.endContainer)) return [];

  const ranges: BlockTextSelection[] = [];
  for (const element of page.querySelectorAll<HTMLElement>(".block-row__content[contenteditable]")) {
    const textLength = Array.from(element.textContent ?? "").length;
    if (textLength === 0 || !intersects(range, element)) continue;
    const blockId = element.closest<HTMLElement>("[data-block-id]")?.dataset.blockId;
    if (!blockId) continue;
    const start = containsBoundary(element, range.startContainer)
      ? scalarOffsetWithin(element, range.startContainer, range.startOffset)
      : 0;
    const end = containsBoundary(element, range.endContainer)
      ? scalarOffsetWithin(element, range.endContainer, range.endOffset)
      : textLength;
    if (end > start) ranges.push({ blockId, start, end });
  }
  return ranges;
}

export interface DomTextRange {
  start: number;
  end: number;
}

/**
 * Capture the native selection as offsets relative to one editable root.
 *
 * Renderers rebuild their subtree from the model in a passive effect, which
 * replaces every text node. Without capturing first, a semantic format command
 * (bold, colour, highlight…) would silently drop the selection, so the next
 * command in the same gesture becomes a no-op.
 */
export function captureDomTextRange(root: HTMLElement): DomTextRange | null {
  const selection = typeof window === "undefined" ? null : window.getSelection();
  if (!selection || selection.rangeCount === 0) return null;
  const range = selection.getRangeAt(0);
  if (!containsBoundary(root, range.startContainer) || !containsBoundary(root, range.endContainer)) return null;
  const start = scalarOffsetWithin(root, range.startContainer, range.startOffset);
  const end = scalarOffsetWithin(root, range.endContainer, range.endOffset);
  return end >= start ? { start, end } : null;
}

/** Re-apply a previously captured range after the root's text nodes were rebuilt. */
export function restoreDomTextRange(root: HTMLElement, captured: DomTextRange | null): void {
  if (!captured) return;
  const selection = typeof window === "undefined" ? null : window.getSelection();
  if (!selection) return;
  const start = scalarBoundaryAtOffset(root, captured.start);
  const end = scalarBoundaryAtOffset(root, captured.end);
  if (!start || !end) return;
  const range = document.createRange();
  range.setStart(start.node, start.offset);
  range.setEnd(end.node, end.offset);
  selection.removeAllRanges();
  selection.addRange(range);
}

/**
 * Rebuild an editable root while keeping the caret/selection the user had.
 *
 * Office editors keep the range selected after a toolbar command so the next
 * command in the same gesture still has a target.
 */
export function replaceChildrenPreservingSelection<T>(root: HTMLElement, build: () => T): T {
  const captured = captureDomTextRange(root);
  const result = build();
  restoreDomTextRange(root, captured);
  return result;
}

/** Restore a previously captured multi-block range after React refreshes the DOM. */
export function restoreBlockTextSelection(ranges: readonly BlockTextSelection[], page: HTMLElement | null = document.querySelector<HTMLElement>(".block-editor__page")): void {
  if (!page || ranges.length === 0) return;
  const first = ranges[0];
  const last = ranges[ranges.length - 1];
  const firstRoot = page.querySelector<HTMLElement>(`[data-block-id="${CSS.escape(first.blockId)}"] .block-row__content[contenteditable]`);
  const lastRoot = page.querySelector<HTMLElement>(`[data-block-id="${CSS.escape(last.blockId)}"] .block-row__content[contenteditable]`);
  if (!firstRoot || !lastRoot) return;
  const start = scalarBoundaryAtOffset(firstRoot, first.start);
  const end = scalarBoundaryAtOffset(lastRoot, last.end);
  if (!start || !end) return;
  const selection = window.getSelection();
  if (!selection) return;
  const range = document.createRange();
  range.setStart(start.node, start.offset);
  range.setEnd(end.node, end.offset);
  selection.removeAllRanges();
  selection.addRange(range);
}

function intersects(range: Range, element: HTMLElement): boolean {
  try {
    return range.intersectsNode(element);
  } catch {
    return false;
  }
}

function containsBoundary(root: Node, node: Node): boolean {
  return root === node || root.contains(node);
}

/**
 * Convert a DOM boundary to the editor's Unicode scalar offset.
 *
 * `Range.toString()` concatenates text nodes only, so a `<br>` — and with it
 * every soft line break — would be invisible here. Offsets are model offsets,
 * where a break is one character, so the range is cloned and parsed with the
 * exact same rules the model uses. Without that, applying a format command to
 * a multi-line block shifts the range by one character per line break.
 */
export function scalarOffsetWithin(root: HTMLElement, node: Node, offset: number): number {
  try {
    const range = document.createRange();
    range.selectNodeContents(root);
    range.setEnd(node, offset);
    const probe = document.createElement("div");
    probe.append(range.cloneContents());
    return richTextScalarLength(probe);
  } catch {
    return 0;
  }
}

/** Convert an editor Unicode scalar offset back into a concrete DOM boundary. */
export function scalarBoundaryAtOffset(root: HTMLElement, offset: number): { node: Node; offset: number } | null {
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  let remaining = Math.max(0, offset);
  let node: Node | null;
  while ((node = walker.nextNode())) {
    const length = Array.from(node.textContent ?? "").length;
    if (remaining <= length) return { node, offset: codeUnitOffset(node.textContent ?? "", remaining) };
    remaining -= length;
  }
  return { node: root, offset: root.childNodes.length };
}

function codeUnitOffset(value: string, codePointOffset: number): number {
  let codeUnits = 0;
  let codePoints = 0;
  for (const character of value) {
    if (codePoints >= codePointOffset) break;
    codeUnits += character.length;
    codePoints += 1;
  }
  return codeUnits;
}
