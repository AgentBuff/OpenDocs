import type { SpreadsheetPolicy } from "../api.js";
import { cellAccess } from "./SpreadsheetProtection.js";
import type { SpreadsheetInputDraft } from "./useSpreadsheetInputDraft.js";

// Memory-only handoff between two consecutive, independently authorized grid sessions.
export type RosterDraft = {
  id: string;
  policy: SpreadsheetPolicy;
  draft: SpreadsheetInputDraft;
};

export function movedRosterDraft(saved: RosterDraft | null, id: string, next?: SpreadsheetPolicy) {
  if (!saved || saved.id !== id || !next || next.version !== saved.policy.version + 1) return;
  const { draft } = saved;
  if (draft.value === draft.baseline || draft.value.trimStart().startsWith("=")) return;
  const { sheetId, cell } = draft;
  const before = saved.policy.privateColumns?.find(c => c.sheetId === sheetId && c.assignedRows);
  const after = next.privateColumns?.find(c => c.sheetId === sheetId && c.assignedRows);
  if (!before?.assignedRows || !after?.assignedRows || before.assignedRows.length !== after.assignedRows.length ||
      !after.columnMoves || !after.axisRevision || after.axisRevision <= (before.axisRevision ?? 0)) return;
  // The server rejects deletes of assigned rows and any concurrent roster
  // change increments the policy version separately. Thus ordinal is stable.
  const ordinal = before.assignedRows.indexOf(cell.row);
  if (ordinal === -1 || cellAccess(saved.policy, sheetId, cell.row, cell.column) !== "edit") return;
  const row = after.assignedRows[ordinal];
  let column = cell.column;
  for (const move of after.columnMoves) {
    if (column < move.at) continue;
    if (!move.insert && column < move.at + move.count) return;
    column += move.insert ? move.count : -move.count;
  }
  if (column < 0 || column >= 16384 || cellAccess(next, sheetId, row, column) !== "edit") return;
  return { ...draft, cell: {row, column} };
}
