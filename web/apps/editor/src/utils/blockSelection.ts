import { isBlockLevelElement, richTextScalarLength } from "../blocks/richText.js";
import type { BlockTextRange } from "../blocks/behaviors/textInputCommands.js";

/** Sections are views of one document; a native range may cross their pages. */
export function documentSelectionRoot(): HTMLElement | null {
  return document.querySelector<HTMLElement>(".block-editor__stage")
    ?? document.querySelector<HTMLElement>(".block-editor__page");
}

/** Capture normalized endpoints, including a collapsed caret and empty blocks. */
export function readBlockTextRange(root: HTMLElement | null = documentSelectionRoot()): BlockTextRange | null {
  const selection = window.getSelection();
  if (!root || !selection?.rangeCount) return null;
  const range = selection.getRangeAt(0);
  const boundary = (node: Node, offset: number) => {
    const element = node instanceof Element ? node : node.parentElement;
    const content = element?.closest<HTMLElement>(".block-row__content[contenteditable]");
    const blockId = content?.closest<HTMLElement>("[data-block-id]")?.dataset.blockId;
    return content && root.contains(content) && blockId
      ? { blockId, offset: scalarOffsetWithin(content, node, offset) }
      : null;
  };
  const start = boundary(range.startContainer, range.startOffset);
  const end = boundary(range.endContainer, range.endOffset);
  return start && end ? { start, end } : null;
}

export interface BlockTextSelection {
  blockId: string;
  rowId?: string;
  cellId?: string;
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
export function readBlockTextSelection(page: HTMLElement | null = documentSelectionRoot()): BlockTextSelection[] {
  const selection = window.getSelection();
  if (!page || !selection || selection.rangeCount === 0 || selection.isCollapsed) return [];
  const range = selection.getRangeAt(0);
  if (!containsBoundary(page, range.startContainer) || !containsBoundary(page, range.endContainer)) return [];

  const ranges: BlockTextSelection[] = [];
  for (const element of page.querySelectorAll<HTMLElement>(".block-row__content[contenteditable]")) {
    const textLength = richTextScalarLength(element);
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
  const selection = root.ownerDocument.defaultView?.getSelection();
  if (!selection?.anchorNode || !selection.focusNode) return build();
  const { anchorNode, anchorOffset, focusNode, focusOffset } = selection;
  if (!root.contains(anchorNode) && !root.contains(focusNode)) return build();
  // Remote markup can refresh just one end of a backwards, multi-block range.
  const capture = (node: Node, offset: number) => {
    if (!root.contains(node)) return () => ({ node, offset });
    const scalar = scalarOffsetWithin(root, node, offset);
    return () => scalarBoundaryAtOffset(root, scalar);
  };
  const anchor = capture(anchorNode, anchorOffset);
  const focus = capture(focusNode, focusOffset);
  const result = build();
  const a = anchor(), f = focus();
  if (a && f) selection.setBaseAndExtent(a.node, a.offset, f.node, f.offset);
  return result;
}

/** Restore a previously captured multi-block range after React refreshes the DOM. */
export function restoreBlockTextSelection(ranges: readonly BlockTextSelection[], page: HTMLElement | null = documentSelectionRoot()): void {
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
 * where a break is one character, so the full subtree is indexed with the
 * same structural break rules the model uses. Without that, applying a format command to
 * a multi-line block shifts the range by one character per line break.
 */
export function scalarOffsetWithin(root: HTMLElement, node: Node, offset: number): number {
  const index = indexDomText(root);
  if (node.nodeType === Node.TEXT_NODE) {
    const segment = index.segments.find((item) => item.kind === "text" && item.node === node);
    return segment ? segment.start + Array.from((node.textContent ?? "").slice(0, offset)).length : 0;
  }
  return index.boundaries.get(node)?.[offset] ?? 0;
}

/** Convert an editor Unicode scalar offset back into a concrete DOM boundary. */
export function scalarBoundaryAtOffset(root: HTMLElement, offset: number): { node: Node; offset: number } | null {
  const index = indexDomText(root);
  const target = Math.max(0, offset);
  for (const segment of index.segments) {
    if (target < segment.start || target > segment.end) continue;
    if (segment.kind === "text") return {
      node: segment.node,
      offset: codeUnitOffset(segment.node.textContent ?? "", target - segment.start),
    };
    return target === segment.start ? segment.before : segment.after;
  }
  return { node: root, offset: root.childNodes.length };
}

/** Text corresponding exactly to the scalar coordinates used by DOM selections. */
export function selectionText(root: HTMLElement): string {
  return indexDomText(root).segments.map(segment =>
    segment.kind === "text" ? segment.node.textContent ?? "" : "\n"
  ).join("");
}

type DomPoint = { node: Node; offset: number };
type DomTextSegment = { kind: "text"; node: Node; start: number; end: number }
  | { kind: "break"; before: DomPoint; after: DomPoint; start: number; end: number };

/** Mirror the RichText parser's structural breaks without losing boundary context.
 * Cloning a prefix misidentifies its final real BR as browser padding; indexing
 * the original subtree keeps both directions in the same scalar coordinate space.
 */
function indexDomText(root: HTMLElement): { segments: DomTextSegment[]; boundaries: Map<Node, number[]> } {
  const segments: DomTextSegment[] = [];
  const boundaries = new Map<Node, number[]>();
  let scalar = 0;
  let trailing: Node = root;
  while (trailing.lastChild) trailing = trailing.lastChild;
  const paddingBreak = trailing.nodeName === "BR" ? trailing : null;
  const beforeNode = (node: Node): DomPoint => ({
    node: node.parentNode ?? root,
    offset: node.parentNode ? Array.prototype.indexOf.call(node.parentNode.childNodes, node) : 0,
  });
  const breakAt = (before: DomPoint, after: DomPoint) => {
    segments.push({ kind: "break", start: scalar, end: scalar + 1, before, after });
    scalar += 1;
  };
  const visit = (node: Node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const length = Array.from(node.textContent ?? "").length;
      segments.push({ kind: "text", node, start: scalar, end: scalar + length });
      scalar += length;
      return;
    }
    if (!(node instanceof HTMLElement)) return;
    if (node instanceof HTMLImageElement && node.hasAttribute("data-cell-picture")) {
      boundaries.set(node, [scalar]);
      const before = beforeNode(node);
      breakAt(before, { node: before.node, offset: before.offset + 1 });
      return;
    }
    if (node.tagName === "BR") {
      boundaries.set(node, [scalar]);
      const parent = node.parentElement;
      const emptyBlock = parent && isBlockLevelElement(parent) && parent.childNodes.length === 1;
      if (node !== paddingBreak && !emptyBlock) {
        const before = beforeNode(node);
        breakAt(before, { node: before.node, offset: before.offset + 1 });
      }
      return;
    }
    if (node !== root && isBlockLevelElement(node) && scalar > 0) breakAt(beforeNode(node), { node, offset: 0 });
    const offsets = [scalar];
    for (const child of node.childNodes) { visit(child); offsets.push(scalar); }
    boundaries.set(node, offsets);
  };
  visit(root);
  return { segments, boundaries };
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
