import { parseInlineStyle, type DocumentBlock, type DocumentCommand, type DocumentModel, type InlineStyle, type InlineStylePatch, type RichText } from "@open-office/schema/artifact";
import type { BlockTextRange } from "../blocks/behaviors/textInputCommands.js";
import { selectedUnits, units, restoreMixedTextRange } from "../interaction/mixedDocumentSelection.js";
import { restoreBlockTextSelection, type BlockTextSelection } from "../utils/blockSelection.js";

export function mixedInlineRanges(model: DocumentModel, range: BlockTextRange): BlockTextSelection[] {
  const selected = selectedUnits(model, range);
  return selected?.flatMap((unit, index) => unit.content && unit.block.kind.type !== "code" ? [{ ...unit.target, start: index === 0 ? range.start.offset : 0, end: index === selected.length - 1 ? range.end.offset : Array.from(unit.content.text).length }] : []) ?? [];
}
export function wholeDocumentInlineRanges(model: DocumentModel): BlockTextSelection[] {
  return units(model).flatMap(unit => unit.content && unit.block.kind.type !== "code" && (unit.content.text || unit.target.cellId) ? [{ ...unit.target, start: 0, end: Array.from(unit.content.text).length }] : []);
}
export function inlineRangeContent(block: DocumentBlock | null | undefined, range: BlockTextSelection): RichText | null {
  if (!block) return null;
  if (!range.cellId) return block.content;
  return block.data.type === "table" ? block.data.data.rows.find(row => row.id === range.rowId)?.cells.find(cell => cell.id === range.cellId)?.content ?? null : null;
}
export function inlineRangeStyles(block: DocumentBlock | null | undefined, range: BlockTextSelection): InlineStyle[] {
  const content = inlineRangeContent(block, range); if (!content) return [];
  if (!content.text && range.cellId && block?.data.type === "table") return [block.data.data.rows.find(row => row.id === range.rowId)?.cells.find(cell => cell.id === range.cellId)?.style?.defaultTextStyle ?? parseInlineStyle(undefined)];
  const runs = content.runs.length ? content.runs : [{ start: 0, end: Array.from(content.text).length, style: parseInlineStyle(undefined) }];
  return runs.filter(run => run.start < range.end && run.end > range.start).map(run => run.style);
}
export function inlineRangeCommand(range: BlockTextSelection, patch: InlineStylePatch): DocumentCommand {
  return range.rowId && range.cellId ? { type: "patchTableCellInlineRange", blockId: range.blockId, rowId: range.rowId, cellId: range.cellId, range: { start: range.start, end: range.end }, patch }
    : { type: "patchInlineRange", blockId: range.blockId, range: { start: range.start, end: range.end }, patch };
}
export function restoreInlineRanges(ranges: readonly BlockTextSelection[]): void {
  if (!ranges.some(range => range.cellId)) { restoreBlockTextSelection(ranges); return; }
  const first = ranges[0], last = ranges.at(-1); if (!first || !last) return;
  const boundary = (range: BlockTextSelection, offset: number) => ({ blockId: range.blockId, ...(range.cellId && range.rowId ? { rowId: range.rowId, cellId: range.cellId } : {}), offset });
  restoreMixedTextRange({ start: boundary(first, first.start), end: boundary(last, last.end) });
}
