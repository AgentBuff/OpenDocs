import { parseInlineStyle, type DocumentCommand, type InlineStyle, type InlineStylePatch, type TableBlock } from "@open-office/schema/artifact";
import { tableCommandSelection } from "../blocks/table/commands.js";
import { normalizeTableSelection, selectionIncludesCell, type TableSelection } from "../blocks/table/model.js";
import { documentSelectionRoot, readTableCellTextSelection, type BlockTextSelection, type TableCellTextSelection } from "../utils/blockSelection.js";

export interface TableInlineSelection { blockId: string; selection: TableSelection; textRange?: TableCellTextSelection }
export type ToolbarInlineSelection = readonly BlockTextSelection[] | TableInlineSelection;
export type TableInlineTarget = TableInlineSelection;

export function isTableInlineSelection(value: ToolbarInlineSelection | undefined): value is TableInlineSelection {
  return value !== undefined && !Array.isArray(value);
}

/** Native text is scoped to its stable table/row/cell IDs, independent of mounted body blocks. */
export function readNativeTableInlineTarget(root: HTMLElement | null = documentSelectionRoot()): TableInlineTarget | null {
  if (!root) return null;
  const textRange = readTableCellTextSelection(root);
  const node = window.getSelection()?.anchorNode;
  const element = node instanceof Element ? node : node?.parentElement;
  const blockId = element?.closest<HTMLElement>("[data-block-id]")?.dataset.blockId;
  return textRange && blockId ? { blockId, selection: { kind: "cell", rowId: textRange.rowId, cellId: textRange.cellId }, textRange } : null;
}

/** Reduce only the persisted runs inside the requested cell scope. */
export function tableInlineStyles(table: TableBlock, target: Omit<TableInlineTarget, "blockId">): InlineStyle[] {
  const selection = normalizeTableSelection(table, target.selection);
  const cells = table.rows.flatMap((row) => row.cells.filter((cell, index) => {
    const column = table.columns[index];
    return column && selectionIncludesCell(table, selection, row.id, column.id, cell.id);
  }));
  const styles = cells.flatMap((cell) => {
    if (!cell.content.text) return cell.style?.defaultTextStyle ? [cell.style.defaultTextStyle] : [];
    const runs = cell.content.runs.length ? cell.content.runs
      : [{ start: 0, end: Array.from(cell.content.text).length, style: parseInlineStyle(undefined) }];
    return runs.filter((run) => !target.textRange || (run.end > target.textRange.start && run.start < target.textRange.end)).map((run) => run.style);
  });
  return styles.length > 0 || cells.length === 0 ? styles : [parseInlineStyle(undefined)];
}

export function tableInlineCommand(target: TableInlineTarget, patch: InlineStylePatch): DocumentCommand {
  return target.textRange ? {
    type: "patchTableCellInlineRange", blockId: target.blockId, rowId: target.textRange.rowId,
    cellId: target.textRange.cellId, range: { start: target.textRange.start, end: target.textRange.end }, patch,
  } : { type: "formatTableCells", blockId: target.blockId, selection: tableCommandSelection(target.selection), patch: { textAttrs: { ...patch } } };
}
