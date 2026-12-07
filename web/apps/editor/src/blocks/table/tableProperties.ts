import type { DocumentCommand, TableBlock, TableBorder, TableBorderPreset } from "@open-office/schema/artifact";
import { tableCommandSelection } from "./commands.js";
import { selectionIncludesCell, type TableSelection } from "./model.js";

export interface TablePropertiesPatch {
  rowHeight?: number;
  columnWidth?: number;
  fillColor?: string | null;
  horizontalAlign?: "left" | "center" | "right";
  verticalAlign?: "top" | "middle" | "bottom";
  borderPreset?: TableBorderPreset;
  border?: TableBorder;
}
/** Converts selected stable IDs and edited fields into one canonical, undoable batch. */
export function tablePropertyCommands(blockId: string, table: TableBlock, selection: TableSelection, patch: TablePropertiesPatch): DocumentCommand[] {
  const rows = new Set<string>(), columns = new Set<string>();
  for (const row of table.rows) for (const [index, cell] of row.cells.entries()) {
    const column = table.columns[index];
    if (column && selectionIncludesCell(table, selection, row.id, column.id, cell.id)) { rows.add(row.id); columns.add(column.id); }
  }
  if (!rows.size || !columns.size) throw new Error("表格选区已失效，请重新选择。");
  const commands: DocumentCommand[] = [];
  if (patch.rowHeight !== undefined) {
    if (!Number.isFinite(patch.rowHeight) || patch.rowHeight <= 0) throw new Error("行高必须大于零。");
    rows.forEach(rowId => commands.push({ type: "setTableRowHeight", blockId, rowId, height: patch.rowHeight! }));
  }
  if (patch.columnWidth !== undefined) {
    if (!Number.isFinite(patch.columnWidth) || patch.columnWidth <= 0) throw new Error("列宽必须大于零。");
    columns.forEach(columnId => commands.push({ type: "setTableColumnWidth", blockId, columnId, width: patch.columnWidth! }));
  }
  const cellPatch = { ...(patch.fillColor !== undefined ? { fillColor: patch.fillColor } : {}), ...(patch.horizontalAlign ? { horizontalAlign: patch.horizontalAlign } : {}), ...(patch.verticalAlign ? { verticalAlign: patch.verticalAlign } : {}) };
  const target = tableCommandSelection(selection);
  if (Object.keys(cellPatch).length) commands.push({ type: "formatTableCells", blockId, selection: target, patch: cellPatch });
  if (patch.borderPreset) commands.push({ type: "applyTableBorderPreset", blockId, selection: target, preset: patch.borderPreset, ...(patch.border ? { border: patch.border } : {}) });
  return commands;
}
