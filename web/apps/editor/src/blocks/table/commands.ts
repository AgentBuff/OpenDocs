import type { DocumentCommand, TableBlock } from "@open-office/schema/artifact";

import type { TableSelection } from "./model.js";
import { mergedCellProjection, normalizeTableSelection, selectionIncludesCell, tableRangeForSelection } from "./model.js";

/** Parse text/plain spreadsheet clipboard data without coercing strings or formulas. */
export function parseTableClipboard(text: string): string[][] {
  const rows = [[""]];
  let quoted = false;
  const source = text.replace(/\r\n?/g, "\n");
  for (let index = 0; index < source.length; index += 1) {
    const char = source[index];
    const row = rows[rows.length - 1];
    if (quoted) {
      if (char === '"' && source[index + 1] === '"') { row[row.length - 1] += '"'; index += 1; }
      else if (char === '"') quoted = false;
      else row[row.length - 1] += char;
    } else if (char === '"' && row[row.length - 1] === "") quoted = true;
    else if (char === "\t") row.push("");
    else if (char === "\n") rows.push([""]);
    else row[row.length - 1] += char;
  }
  // A final record separator is optional in external TSV. Only discard the
  // record created by that separator, never an explicitly quoted empty cell.
  if (!quoted && source.endsWith("\n")) rows.pop();
  return rows;
}

/** Build one canonical batch for grid replacement, including any required expansion. */
export function pasteTableCellCommands(
  blockId: string, table: TableBlock, selection: TableSelection, text: string,
  newId: () => string = () => crypto.randomUUID(),
): DocumentCommand[] {
  const normalized = normalizeTableSelection(table, selection);
  if (!normalized) return [];
  const range = tableRangeForSelection(table, normalized);
  const startRow = normalized.kind === "cell"
    ? table.rows.findIndex((row) => row.id === normalized.rowId)
    : table.rows.findIndex((row) => row.id === range?.startRowId);
  const startColumn = normalized.kind === "cell"
    ? table.rows[startRow]?.cells.findIndex((cell) => cell.id === normalized.cellId) ?? -1
    : table.columns.findIndex((column) => column.id === range?.startColumnId);
  if (startRow < 0 || startColumn < 0) return [];
  const matrix = parseTableClipboard(text);
  const width = Math.max(...matrix.map((row) => row.length));
  const rowCount = Math.max(table.rows.length, startRow + matrix.length);
  const columnCount = Math.max(table.columns.length, startColumn + width);
  if (rowCount > 100 || columnCount > 20) throw new Error("粘贴内容超出表格上限（100 行、20 列），原内容已保留");
  // Even a single-field paste must not write a hidden backing cell. Editing
  // one visible merged anchor is safe; rectangular writes require a split.
  const rectangular = matrix.length > 1 || width > 1;
  for (let r = startRow; r < Math.min(rowCount, startRow + matrix.length); r += 1) {
    for (let c = startColumn; c < Math.min(columnCount, startColumn + width); c += 1) {
      const row = table.rows[r]; const column = table.columns[c];
      if (!row || !column) continue;
      const merge = mergedCellProjection(table, row.id, column.id);
      if (merge === null || (rectangular && merge && (merge.rowSpan > 1 || merge.colSpan > 1))) {
        throw new Error("请先拆分粘贴区域中的合并单元格，原内容已保留");
      }
    }
  }
  const commands: DocumentCommand[] = normalized.kind === "cell" ? [] : clearTableCellCommands(blockId, table, normalized);
  // These local arrays only resolve IDs for the batch; the engine owns all writes.
  const columns = [...table.columns];
  const rows = table.rows.map((row) => ({ ...row, cells: [...row.cells] }));
  const emptyCell = () => ({ id: `cell-${newId()}`, content: { text: "", runs: [] } });
  while (columns.length < columnCount) {
    const column = { id: `column-${newId()}`, width: null };
    const cells = rows.map(() => emptyCell());
    commands.push({ type: "insertTableColumn", blockId, index: columns.length, column, cells });
    columns.push(column);
    rows.forEach((row, index) => row.cells.push(cells[index]));
  }
  while (rows.length < rowCount) {
    const row = { id: `row-${newId()}`, height: null, cells: columns.map(() => emptyCell()) };
    commands.push({ type: "insertTableRow", blockId, index: rows.length, row });
    rows.push(row);
  }
  matrix.forEach((values, r) => {
    const row = rows[startRow + r];
    for (let c = 0; c < width; c += 1) {
      commands.push({ type: "replaceTableCellText", blockId, rowId: row.id, cellId: row.cells[startColumn + c].id, content: { text: values[c] ?? "", runs: [] } });
    }
  });
  return commands;
}

/** Clear content while retaining every grid entity and its formatting. */
export function clearTableCellCommands(blockId: string, table: TableBlock, selection: TableSelection): DocumentCommand[] {
  const normalized = normalizeTableSelection(table, selection);
  if (!normalized) return [];
  // A row/column/range may contain only a covered part of a merge. Refuse the
  // complete operation before clearing unrelated cells from that selection.
  for (const row of table.rows) {
    for (const [index, cell] of row.cells.entries()) {
      const column = table.columns[index];
      if (!column || !selectionIncludesCell(table, normalized, row.id, column.id, cell.id)) continue;
      const merge = mergedCellProjection(table, row.id, column.id);
      if (merge === null || (normalized.kind !== "cell" && merge && (merge.rowSpan > 1 || merge.colSpan > 1))) {
        throw new Error("请先拆分选区中的合并单元格，原内容已保留");
      }
    }
  }
  return table.rows.flatMap((row) => row.cells.flatMap((cell, index): DocumentCommand[] => {
    const column = table.columns[index];
    return column && selectionIncludesCell(table, normalized, row.id, column.id, cell.id)
      && (cell.content.text.length > 0 || cell.content.runs.length > 0)
      ? [{ type: "replaceTableCellText", blockId, rowId: row.id, cellId: cell.id, content: { text: "", runs: [] } }]
      : [];
  }));
}

/** Projects a stable-id view selection to the canonical table command shape. */
export function tableCommandSelection(
  selection: TableSelection,
): Extract<DocumentCommand, { type: "formatTableCells" }>["selection"] {
  if (selection.kind === "cell") return { kind: "cell", rowId: selection.rowId, cellId: selection.cellId };
  if (selection.kind === "row") return { kind: "row", rowId: selection.id };
  if (selection.kind === "column") return { kind: "column", columnId: selection.id };
  if (selection.kind === "range") return {
    kind: "range",
    startRowId: selection.startRowId,
    endRowId: selection.endRowId,
    startColumnId: selection.startColumnId,
    endColumnId: selection.endColumnId,
  };
  return { kind: "all" };
}

/** Reject unsupported toolbar attributes before they cross into the engine. */
export function tableTextAttrsToInlinePatch(
  attrs: Record<string, unknown>,
): Extract<DocumentCommand, { type: "patchTableCellInlineRange" }>["patch"] | null {
  const patch: Extract<DocumentCommand, { type: "patchTableCellInlineRange" }>["patch"] = {};
  for (const [key, value] of Object.entries(attrs)) {
    switch (key) {
      case "bold":
      case "italic":
      case "underline":
      case "strikethrough":
        if (value !== null && typeof value !== "boolean") return null;
        patch[key] = value;
        break;
      case "fontFamily":
      case "color":
      case "highlight":
        if (value !== null && typeof value !== "string") return null;
        patch[key] = value;
        break;
      case "fontSize":
        if (value !== null && (typeof value !== "number" || !Number.isFinite(value))) return null;
        patch.fontSize = value;
        break;
      case "verticalAlign":
        if (value !== null && value !== "baseline" && value !== "superscript" && value !== "subscript") return null;
        patch.verticalAlign = value;
        break;
      default:
        return null;
    }
  }
  return Object.keys(patch).length > 0 ? patch : null;
}
