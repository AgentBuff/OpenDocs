import { rangeImages } from "../blocks/table/cellImages.js";
import type { DocumentBlock, DocumentCommand, DocumentModel, RichText, TableCell, TableCellImage } from "@open-office/schema/artifact";
import type { BlockTextBoundary, BlockTextRange } from "../blocks/behaviors/textInputCommands.js";
import { concatRichText, sliceRichText } from "../blocks/richText.js";
import { mergedCellProjection } from "../blocks/table/model.js";
import { documentSelectionRoot, scalarOffsetWithin, scalarBoundaryAtOffset } from "../utils/blockSelection.js";
import { documentClipboardPayload, type DocumentClipboardPayload } from "./documentSelection.js";

export const targetKey = (target: { blockId: string; rowId?: string | null; cellId?: string | null }) => JSON.stringify([target.blockId, target.rowId, target.cellId]);
export const isMixedRange = (range: BlockTextRange): boolean => Boolean(range.start.cellId || range.end.cellId);

/** DOM endpoints become stable model addresses; no text is read back as domain state. */
export function readSurfaceTextRange(): BlockTextRange | null {
  const root = documentSelectionRoot();
  const selection = window.getSelection();
  if (!root || !selection?.rangeCount || selection.isCollapsed) return null;
  const range = selection.getRangeAt(0);
  const endpoint = (node: Node, offset: number): BlockTextBoundary | null => {
    const element = node instanceof Element ? node : node.parentElement;
    const content = element?.closest<HTMLElement>("[data-table-cell-id][contenteditable], .block-row__content[contenteditable]");
    const blockId = content?.closest<HTMLElement>("[data-block-id]")?.dataset.blockId;
    if (!content || !blockId || !root.contains(content)) return null;
    const { tableRowId: rowId, tableCellId: cellId } = content.dataset;
    return { blockId, ...(cellId && rowId ? { rowId, cellId } : {}), offset: scalarOffsetWithin(content, node, offset) };
  };
  const start = endpoint(range.startContainer, range.startOffset);
  const end = endpoint(range.endContainer, range.endOffset);
  return start && end ? { start, end } : null;
}
export function readMixedTextRange(): BlockTextRange | null {
  const range = readSurfaceTextRange();
  return range && isMixedRange(range) && targetKey(range.start) !== targetKey(range.end) ? range : null;
}
export function restoreMixedTextRange(range: BlockTextRange): void {
  const root = documentSelectionRoot();
  if (!root) return;
  const boundary = (target: BlockTextBoundary) => {
    const block = root.querySelector<HTMLElement>(`[data-block-id="${CSS.escape(target.blockId)}"]`);
    const element = target.cellId && target.rowId ? block?.querySelector<HTMLElement>(`[data-table-row-id="${CSS.escape(target.rowId)}"][data-table-cell-id="${CSS.escape(target.cellId)}"]`)
      : block?.querySelector<HTMLElement>(".block-row__content[contenteditable]");
    return element ? { element, boundary: scalarBoundaryAtOffset(element, target.offset) } : null;
  };
  const start = boundary(range.start); const end = boundary(range.end);
  if (!start?.boundary || !end?.boundary) return;
  start.element.focus({ preventScroll: true });
  const dom = document.createRange();
  dom.setStart(start.boundary.node, start.boundary.offset); dom.setEnd(end.boundary.node, end.boundary.offset);
  window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(dom);
}
interface Unit { cell?: TableCell; target: Omit<BlockTextBoundary, "offset">; block: DocumentBlock; content: RichText | null }
export function units(model: DocumentModel): Unit[] {
  const byId = new Map(model.blocks.map(block => [block.id, block]));
  const result: Unit[] = [];
  const visit = (id: string) => {
    const block = byId.get(id); if (!block) return;
    if (block.data.type === "table") {
      const table = block.data.data;
      for (const row of table.rows) for (const [column, cell] of row.cells.entries()) {
        if (mergedCellProjection(table, row.id, table.columns[column].id) === null) continue;
        result.push({ target: { blockId: id, rowId: row.id, cellId: cell.id }, cell, block, content: cell.content });
      }
    } else if (block.content || !block.children.length) result.push({ target: { blockId: id }, block, content: block.content });
    block.children.forEach(visit);
  };
  model.root.forEach(visit); return result;
}
export function selectedUnits(model: DocumentModel, range: BlockTextRange, allowSingleCell = false) {
  const all = units(model);
  const first = all.findIndex(unit => targetKey(unit.target) === targetKey(range.start));
  const last = all.findIndex(unit => targetKey(unit.target) === targetKey(range.end));
  if (first < 0 || last < first) return null;
  if (last === first && (!allowSingleCell || !range.start.cellId || range.start.offset > range.end.offset)) return null;
  if (![range.start, range.end].every((target, index) => {
    const content = all[index ? last : first].content;
    return content && Number.isSafeInteger(target.offset) && target.offset >= 0 && target.offset <= Array.from(content.text).length;
  })) return null;
  return all.slice(first, last + 1);
}
/** Cross-domain edits retain endpoint grids; intermediate blocks use ordinary semantic deletion. */
export function mixedReplacement(model: DocumentModel, range: BlockTextRange, paragraphs: readonly RichText[], pastedImages?: readonly TableCellImage[]): { commands: DocumentCommand[]; focus: BlockTextBoundary } | null {
  const selected = selectedUnits(model, range, !!pastedImages);
  if (!selected || !paragraphs.length || (pastedImages && (selected.length !== 1 || !selected[0].cell))) return null;
  const replacement = paragraphs.reduce((result, text, index) => concatRichText(result, ...(index ? [{ text: "\n", runs: [] }] : []), text), { text: "", runs: [] } as RichText);
  const commands: DocumentCommand[] = [];
  const endpointIds = new Set([range.start.blockId, range.end.blockId]);
  const byId = new Map(model.blocks.map(block => [block.id, block]));
  const containsEndpoint = (id: string): boolean => endpointIds.has(id) || (byId.get(id)?.children.some(containsEndpoint) ?? false);
  const deleted = new Set(selected.filter(unit => !containsEndpoint(unit.block.id)).map(unit => unit.block.id));
  // Avoid deleting a descendant again after its selected ancestor.
  const parent = new Map(model.blocks.flatMap(block => block.children.map(id => [id, block.id] as const)));
  const deletedAncestor = (id: string): boolean => { const owner = parent.get(id); return Boolean(owner && (deleted.has(owner) || deletedAncestor(owner))); };
  for (const id of deleted) if (!deletedAncestor(id)) commands.push({ type: "deleteBlock", blockId: id });
  for (const [index, unit] of selected.entries()) {
    if (deleted.has(unit.block.id) || !unit.content) continue;
    const start = index === 0 ? range.start.offset : 0;
    const end = index === selected.length - 1 ? range.end.offset : Array.from(unit.content.text).length;
    const inserted = index === 0 ? replacement : { text: "", runs: [] };
    const content = concatRichText(sliceRichText(unit.content, 0, start), inserted, sliceRichText(unit.content, end, Array.from(unit.content.text).length));
    if (unit.cell && unit.target.cellId && unit.target.rowId) {
      const images = pastedImages ? [
        ...rangeImages(unit.cell, 0, start, true) ?? [],
        ...pastedImages,
        ...rangeImages(unit.cell, end, Infinity, true) ?? [],
      ] : rangeImages(unit.cell, start, end, false);
      commands.push({ type: "replaceTableCellText", blockId: unit.target.blockId, rowId: unit.target.rowId, cellId: unit.target.cellId, content, images });
    } else commands.push({ type: "replaceBlockText", blockId: unit.target.blockId, content });
    for (const [noteKind, notes] of [["footnote", model.pageSemantics.footnotes], ["endnote", model.pageSemantics.endnotes]] as const) {
      for (const note of notes) if (targetKey(note.anchor) === targetKey(unit.target)) {
        if (note.anchor.end <= start) continue;
        if (note.anchor.start >= end) commands.push({ type: "upsertNote", noteKind, note: { ...note, anchor: { ...note.anchor, start: note.anchor.start + Array.from(inserted.text).length - (end - start), end: note.anchor.end + Array.from(inserted.text).length - (end - start) } } });
        else commands.push({ type: "deleteNote", noteKind, noteId: note.id });
      }
    }
  }
  for (const section of model.pageSemantics.sections) if (deleted.has(section.startBlockId)) commands.push({ type: "deleteSection", sectionId: section.id });
  for (const [noteKind, notes] of [["footnote", model.pageSemantics.footnotes], ["endnote", model.pageSemantics.endnotes]] as const) for (const note of notes) if (deleted.has(note.anchor.blockId) || deletedAncestor(note.anchor.blockId)) commands.push({ type: "deleteNote", noteKind, noteId: note.id });
  return { commands, focus: { ...range.start, offset: range.start.offset + Array.from(replacement.text).length } };
}
export function mixedClipboard(model: DocumentModel, range: BlockTextRange, assetUrl: (id: string) => string): DocumentClipboardPayload | null {
  const selected = selectedUnits(model, range); if (!selected) return null;
  const blocks: DocumentBlock[] = [];
  const emitted = new Set<string>();
  const included = new Map(selected.map((unit, index) => [targetKey(unit.target), {
    start: index === 0 ? range.start.offset : 0,
    end: index === selected.length - 1 ? range.end.offset : Array.from(unit.content?.text ?? "").length,
  }]));
  const fullTables = new Set(selected.filter(unit => unit.block.data.type === "table" && unit.block.id !== range.start.blockId && unit.block.id !== range.end.blockId).map(unit => unit.block.id));
  for (const unit of selected) {
    if (emitted.has(unit.block.id)) continue;
    emitted.add(unit.block.id);
    if (unit.block.data.type === "table") {
      const source = unit.block.data.data;
      const data = fullTables.has(unit.block.id) ? source : { ...source, rows: source.rows.map(row => ({ ...row, cells: row.cells.map(cell => {
        const selectedRange = included.get(targetKey({ blockId: unit.block.id, rowId: row.id, cellId: cell.id }));
        const images = selectedRange ? rangeImages(cell, selectedRange.start, selectedRange.end, true) : undefined;
        return { ...cell, images, content: selectedRange ? sliceRichText(cell.content, selectedRange.start, selectedRange.end) : { text: "", runs: [] } };
      }) })) };
      blocks.push({ ...unit.block, children: [], data: { type: "table", data } });
    } else {
      const bounds = included.get(targetKey(unit.target))!;
      blocks.push({ ...unit.block, children: [], content: unit.content && sliceRichText(unit.content, bounds.start, bounds.end) });
    }
  }
  const includedNote = (note: DocumentModel["pageSemantics"]["footnotes"][number]) => {
    if (fullTables.has(note.anchor.blockId)) return true;
    const bounds = included.get(targetKey(note.anchor));
    return Boolean(bounds && note.anchor.start < bounds.end && note.anchor.end > bounds.start);
  };
  return documentClipboardPayload({ ...model, blocks, root: blocks.map(block => block.id), pageSemantics: { sections: [], footnotes: model.pageSemantics.footnotes.filter(includedNote), endnotes: model.pageSemantics.endnotes.filter(includedNote) } }, assetUrl, model);
}
