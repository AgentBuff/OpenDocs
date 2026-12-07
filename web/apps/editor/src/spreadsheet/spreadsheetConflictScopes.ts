import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import type { SemanticCommandInput } from "@open-office/sdk";

interface ScopeRange { startRow: number; endRow: number; startColumn: number; endColumn: number }
function rangeOf(value: unknown): ScopeRange | null {
  if (!value || typeof value !== "object") return null;
  const range = value as ScopeRange;
  return [range.startRow, range.endRow, range.startColumn, range.endColumn].every(number => Number.isSafeInteger(number) && number >= 0)
    && range.endRow >= range.startRow && range.endColumn >= range.startColumn ? range : null;
}

/** Cell/range writes witness their actual targets; fill also witnesses its live source. */
export function spreadsheetCommandScopes(snapshot: SnapshotEnvelope, commands: readonly SemanticCommandInput[]): Record<string, unknown> {
  if (snapshot.artifact.payload.kind !== "spreadsheet") throw new Error("表格冲突检查要求Spreadsheet快照");
  const model = snapshot.artifact.payload.data;
  const scopes: Record<string, unknown> = {};
  const witnessRange = (sheetId: unknown, range: ScopeRange | null): boolean => {
    const sheet = model.sheets.find(item => item.id === sheetId);
    if (!sheet || !range) return false;
    scopes[`表格:${sheet.id}:区域:${JSON.stringify(range)}`] = {
      metadata: sheet.metadata,
      cells: sheet.cells.filter(cell => cell.row >= range.startRow && cell.row <= range.endRow && cell.column >= range.startColumn && cell.column <= range.endColumn)
        .sort((a, b) => a.row - b.row || a.column - b.column),
    };
    return true;
  };
  for (const command of commands) {
    const payload = command.payload;
    const type = String(payload.type ?? "");
    const sheet = model.sheets.find(item => item.id === payload.sheetId);
    if (["setCell", "setCellFormula", "clearCell"].includes(type)) {
      const cell = (payload.cell ?? payload) as { row?: number; column?: number };
      const row = Number(cell.row), column = Number(cell.column);
      scopes[`表格:${String(payload.sheetId)}:单元格:${row}:${column}`] = sheet ? {
        metadata: sheet.metadata,
        cell: sheet.cells.find(item => item.row === row && item.column === column) ?? null,
      } : null;
    } else if (["formatRange", "clearRange"].includes(type)) {
      if (!witnessRange(payload.sheetId, rangeOf(payload.range))) scopes["工作簿"] = model;
    } else if (type === "pasteRange") {
      const { startRow, startColumn, rowCount, columnCount } = payload;
      const range = [startRow, startColumn, rowCount, columnCount].every(number => typeof number === "number" && Number.isSafeInteger(number))
        && Number(rowCount) > 0 && Number(columnCount) > 0
        ? rangeOf({ startRow, startColumn, endRow: Number(startRow) + Number(rowCount) - 1, endColumn: Number(startColumn) + Number(columnCount) - 1 }) : null;
      // Clipboard cells are already captured in the command; sourceOrigin only
      // controls formula translation and does not read the current source cells.
      if (!witnessRange(payload.sheetId, range)) scopes["工作簿"] = model;
    } else if (type === "fillRange") {
      const source = witnessRange(payload.sourceSheetId, rangeOf(payload.sourceRange));
      const destination = witnessRange(payload.destinationSheetId, rangeOf(payload.destinationRange));
      if (!source || !destination) scopes["工作簿"] = model;
    } else if (["setFreezePane", "setRowLayout", "renameSheet"].includes(type) && sheet) {
      scopes[`表格:${sheet.id}:设置`] = { name: sheet.name, metadata: sheet.metadata };
    } else scopes["工作簿"] = model;
  }
  return scopes;
}
