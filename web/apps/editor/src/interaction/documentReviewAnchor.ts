import type { DocumentModel } from "@open-office/schema/artifact";
import type { DocumentReviewAnchor, DocumentReviewRange } from "@open-office/schema/api";
import type { BlockTextRange } from "../blocks/behaviors/textInputCommands.js";
import { units } from "./mixedDocumentSelection.js";
import { mergedCellProjection } from "../blocks/table/model.js";

type Target = Pick<DocumentReviewRange, "blockId" | "rowId" | "cellId">;
const address = (target: { blockId: string; rowId?: string | null; cellId?: string | null }) => JSON.stringify([target.blockId, target.rowId, target.cellId]);
function validOffsets(range: DocumentReviewRange, length: number) {
  return Number.isSafeInteger(range.start) && Number.isSafeInteger(range.end) && range.start >= 0 && range.start <= range.end && range.end <= length;
}

export function reviewAnchorForRange(model: DocumentModel, selection: BlockTextRange | "document", revision: number): DocumentReviewAnchor | null {
  if (selection !== "document" && address(selection.start) === address(selection.end)) {
    const { blockId, rowId, cellId } = selection.start;
    const range = { blockId, ...(rowId && cellId ? { rowId, cellId } : {}), start: selection.start.offset, end: selection.end.offset };
    const text = reviewRangeText(model, range);
    return text !== null && validOffsets(range, Array.from(text).length) ? { version: 2, revision, ranges: [range] } : null;
  }
  const ordered = units(model);
  const first = selection === "document" ? 0 : ordered.findIndex(unit => address(unit.target) === address(selection.start));
  const last = selection === "document" ? ordered.length - 1 : ordered.findIndex(unit => address(unit.target) === address(selection.end));
  if (first < 0 || last < first || last - first >= 10_000) return null;
  const ranges: DocumentReviewRange[] = [];
  for (let index = first; index <= last; index++) {
    const { target, content } = ordered[index];
    if (!content) return null;
    const length = Array.from(content.text).length;
    const range = { blockId: target.blockId, ...(target.rowId && target.cellId ? { rowId: target.rowId, cellId: target.cellId } : {}),
      start: selection !== "document" && index === first ? selection.start.offset : 0,
      end: selection !== "document" && index === last ? selection.end.offset : length };
    if (!validOffsets(range, length)) return null;
    ranges.push(range);
  }
  return { version: 2, revision, ranges };
}

export function reviewRangeText(model: DocumentModel, range: Target): string | null {
  const block = model.blocks.find(block => block.id === range.blockId);
  if (!block) return null;
  if (!range.rowId && !range.cellId) return block.content?.text ?? null;
  if (block.data.type !== "table" || !range.rowId || !range.cellId) return null;
  const table = block.data.data;
  const row = table.rows.find(row => row.id === range.rowId);
  const index = row?.cells.findIndex(cell => cell.id === range.cellId) ?? -1;
  if (!row || index < 0 || mergedCellProjection(table, row.id, table.columns[index].id) === null) return null;
  return row.cells[index].content.text;
}

export function reviewAnchorContext(model: DocumentModel, anchor: DocumentReviewAnchor): string[] | null {
  const { ranges } = anchor;
  if (!ranges.length || ranges.length > 10_000) return null;
  if (ranges.length === 1) {
    const text = reviewRangeText(model, ranges[0]);
    return text !== null && validOffsets(ranges[0], Array.from(text).length) ? [text] : null;
  }
  const ordered = units(model);
  const positions = new Map(ordered.map((unit, index) => [address(unit.target), index]));
  const texts: string[] = [];
  let previous = -1, contiguous = true, completeCells = true;
  for (const [index, range] of ranges.entries()) {
    const position = positions.get(address(range));
    if (position === undefined || position <= previous) return null;
    const text = ordered[position].content?.text;
    if (text === undefined) return null;
    const length = Array.from(text).length;
    if (!validOffsets(range, length) || (index > 0 && range.start !== 0) || (index < ranges.length - 1 && range.end !== length)) return null;
    contiguous &&= index === 0 || position === previous + 1;
    completeCells &&= Boolean(range.cellId && range.blockId === ranges[0].blockId && range.start === 0 && range.end === length);
    texts.push(text);
    previous = position;
  }
  return contiguous || completeCells ? texts : null;
}

/** Offer a join only for adjacent body paragraphs with no dependent targets.
 * The engine checks the full selection again at creation and acceptance. */
export function canJoinParagraphs(model: DocumentModel | null, anchor: DocumentReviewAnchor): boolean {
  if (!model || anchor.ranges.length < 2) return false;
  const pos = model.root.indexOf(anchor.ranges[0].blockId);
  if (pos < 0) return false;
  const blocks = new Map(model.blocks.map(b => [b.id, b]));
  if (!anchor.ranges.every((r, i) => {
    const b = blocks.get(r.blockId);
    return !r.cellId && !r.rowId && model.root[pos + i] === r.blockId && b?.kind.type === "paragraph"
      && b.data.type === "none" && !!b.content && !b.children.length && !b.presentation.list
      && !b.presentation.outlineLevel && (!i || !b.presentation.pageBreakBefore);
  })) return false;
  const removed = new Set(anchor.ranges.slice(1).map(r => r.blockId));
  const refs = model.references;
  return !model.pageSemantics.sections.some(s => removed.has(s.startBlockId))
    && !refs.bookmarks.some(r => removed.has(r.blockId))
    && !refs.captions.some(r => removed.has(r.blockId) || removed.has(r.targetBlockId))
    && !refs.crossReferences.some(r => removed.has(r.blockId));
}

export function reviewQuotedText(anchor: DocumentReviewAnchor, context: readonly string[]): string {
  return anchor.ranges.map((range, index) => Array.from(context[index] ?? "").slice(range.start, range.end).join("")).join("\n");
}
