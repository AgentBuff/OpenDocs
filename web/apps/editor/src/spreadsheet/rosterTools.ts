import type { CellModel, GridRange } from "@open-office/schema/artifact";
import { lettersToColumn } from "@open-office/spreadsheet-ui";
import type { RowAssignment } from "../api.js";

type Cell = Pick<CellModel, "row" | "column" | "formula" | "value">;

export function accountRange(text: string, width: number, height: number, header: boolean) {
  const match = /^([A-Z]{1,3})(?:([1-9]\d{0,6})(?:\s*[:：]\s*([A-Z]{1,3})([1-9]\d{0,6}))?)?$/.exec(text.trim().toUpperCase());
  if (!match || (match[3] && match[3] !== match[1])) return;
  const column = lettersToColumn(match[1]);
  const start = match[2] ? Number(match[2]) - 1 : 0;
  const end = match[4] ? Number(match[4]) - 1 : match[2] ? start : height - 1;
  if (column >= width || start > end || end >= height || (header && end === 0)) return;
  return { column, start: Math.max(header ? 1 : 0, start), end };
}

function populated(cell: Cell) {
  return cell.formula != null || (cell.value != null &&
    (typeof cell.value !== "string" || cell.value.trim() !== ""));
}

export type AccountMatch = {
  row: number;
  userId?: string;
  reason?: "已分配" | "名单中已有此行" | "公式" | "非文本" | "未匹配";
};

// Only explicit, exact text IDs can be appended to the draft. Never infer an
// identity from the displayed number format, a formula result or a name.
export function matchAccounts(cells: readonly Cell[], range: NonNullable<ReturnType<typeof accountRange>>,
  editors: readonly string[], saved: readonly RowAssignment[], draft: readonly RowAssignment[]) {
  const members = new Set(editors);
  const reserved = new Set(saved.map(a => a.row));
  const used = new Set(draft.map(a => a.row));
  const matches: AccountMatch[] = [];
  let available = 0;
  for (const cell of cells) {
    const { row, column, value } = cell;
    if (column !== range.column || row < range.start || row > range.end || !populated(cell)) continue;
    if (reserved.has(row)) matches.push({ row, reason: "已分配" });
    else if (used.has(row)) matches.push({ row, reason: "名单中已有此行" });
    else if (cell.formula != null) matches.push({ row, reason: "公式" });
    else if (typeof value !== "string") matches.push({ row, reason: "非文本" });
    else if (!members.has(value) || value !== value.trim() || /^[,，]|[\r\n]/.test(value)) matches.push({ row, reason: "未匹配" });
    else {
      matches.push({ row, userId: value });
      available++;
    }
  }
  matches.sort((a, b) => a.row - b.row);
  return { matches, available };
}

export function rosterChanges(saved: readonly RowAssignment[], draft: readonly RowAssignment[]) {
  const before = new Map(saved.map(a => [a.row, a.userId]));
  let added = 0, reassigned = 0;
  for (const { row, userId } of draft) {
    if (!before.has(row)) added++;
    else if (before.get(row) !== userId) reassigned++;
    before.delete(row);
  }
  return { added, reassigned, removed: before.size };
}

// Count non-empty inputs on the sparse snapshot, without expanding the sheet
// into rows × columns. Formulas count even if the displayed result is empty.
export function rosterProgress(cells: readonly Cell[], assignments: readonly RowAssignment[], columns: readonly number[]) {
  const inputs = new Set(columns);
  const occupied = new Map<number, Set<number>>();
  for (const { row } of assignments) occupied.set(row, new Set());
  for (const cell of cells) {
    if (inputs.has(cell.column) && populated(cell)) occupied.get(cell.row)?.add(cell.column);
  }
  const totals = { empty: 0, partial: 0, full: 0 };
  const rows = assignments.map(({row, userId}) => {
    const filled = occupied.get(row)!;
    const state = !filled.size ? "empty" : filled.size === inputs.size ? "full" : "partial";
    totals[state]++;
    return { row, userId, state, count: filled.size,
      next: state === "full" ? undefined : columns.find(c => !filled.has(c)) };
  });
  return { rows, totals };
}

type Point = { row: number; column: number };

// Both axes in the viewer policy are sorted. Scan from the active cell and
// wrap once. Check permission before reading the cell, even for a blank.
export function nextRosterBlank({ rows, columns, focus, visible, editable, read, restrictions }: {
  rows: readonly number[]; columns: readonly number[]; focus: Point;
  visible(row: number): boolean; editable(row: number, column: number): boolean;
  read(row: number, column: number): Cell | undefined | null;
  restrictions: readonly (GridRange | null)[];
}) {
  if (!rows.length || !columns.length || restrictions.includes(null)) return;
  const start = rows.findIndex(row => row >= focus.row);
  const first = start < 0 ? 0 : start;
  const split = rows[first] === focus.row;
  for (let step = 0; step < rows.length + Number(split); step++) {
    const row = rows[(first + step) % rows.length];
    if (!visible(row)) continue;
    for (let index = 0; index < columns.length; index++) {
      const column = columns[index];
      if (step === 0 && split && column <= focus.column) continue;
      if (step === rows.length && column > focus.column) break;
      if (!editable(row, column)) {
        // Skip a protected span in one jump on wide sheets.
        const block = restrictions.find(r => r && row >= r.startRow && row <= r.endRow &&
          column >= r.startColumn && column <= r.endColumn);
        if (block) {
          let lo = index + 1, hi = columns.length;
          while (lo < hi) {
            const mid = (lo + hi) >>> 1;
            if (columns[mid] <= block.endColumn) lo = mid + 1; else hi = mid;
          }
          index = lo - 1;
        }
        continue;
      }
      const cell = read(row, column);
      if (!cell || !populated(cell)) return { row, column };
    }
  }
}
