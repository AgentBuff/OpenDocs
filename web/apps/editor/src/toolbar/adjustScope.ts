import type { DocumentModel } from "@open-office/schema/artifact";
import type { BlockTextRange } from "../blocks/behaviors/textInputCommands.js";
import { selectionIncludesCell, selectionStillExists } from "../blocks/table/model.js";
import { targetKey } from "../interaction/mixedDocumentSelection.js";
import type { EditorSelection } from "../interaction/types.js";
import type { BlockTextSelection } from "../utils/blockSelection.js";
import { mixedInlineRanges, wholeDocumentInlineRanges } from "./mixedInlineFormatting.js";

// An absent scope means "whole document". An empty scope must never fall back to it.
export type AdjustmentScope = ReadonlyMap<string, BlockTextSelection>;

export function adjustmentScope(
  model: DocumentModel,
  selection: EditorSelection,
  range: BlockTextRange | null,
): AdjustmentScope | undefined {
  const ranges = new Map<string, BlockTextSelection>();
  const put = (value: BlockTextSelection) => ranges.set(targetKey(value), value);
  if (selection.kind === "document") {
    wholeDocumentInlineRanges(model).forEach(put);
    for (const block of model.blocks) if (block.content?.text === "") put({ blockId: block.id, start: 0, end: 0 });
  } else if (range) {
    const { start, end } = range;
    if (targetKey(start) === targetKey(end)) {
      if (end.offset > start.offset)
        put({ blockId: start.blockId, rowId: start.rowId, cellId: start.cellId, start: start.offset, end: end.offset });
    } else {
      for (const part of mixedInlineRanges(model, range)) {
        if (targetKey(part) === targetKey(end) && !end.offset) continue;
        if (targetKey(part) === targetKey(start) && part.start && part.start === part.end) continue;
        put(part);
      }
    }
  } else if (selection.kind === "table" && selection.selection.kind !== "cell") {
    const data = model.blocks.find((block) => block.id === selection.blockId)?.data;
    if (data?.type !== "table" || !selectionStillExists(data.data, selection.selection)) return ranges;
    const table = data.data;
    for (const row of table.rows) {
      for (const [index, cell] of row.cells.entries()) {
        const col = table.columns[index];
        if (col && selectionIncludesCell(table, selection.selection, row.id, col.id, cell.id))
          put({
            blockId: selection.blockId,
            rowId: row.id,
            cellId: cell.id,
            start: 0,
            end: Array.from(cell.content.text).length,
          });
      }
    }
  } else if (selection.kind === "blocks") {
    const ids = new Set(selection.blockIds);
    for (const part of wholeDocumentInlineRanges(model)) if (ids.has(part.blockId)) put(part);
    for (const block of model.blocks)
      if (ids.has(block.id) && block.content?.text === "") put({ blockId: block.id, start: 0, end: 0 });
  } else return undefined;
  return ranges;
}
