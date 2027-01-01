import type { GridRange } from "@open-office/schema/artifact";
import { columnToLetters, lettersToColumn, type CellCoordinate } from "@open-office/spreadsheet-ui";
import type { ReferenceToken } from "./formulaReferences.js";

export type Grip = "top" | "bottom" | "left" | "right" | "nw" | "ne" | "sw" | "se";
export type Extent = { rows: number; columns: number };

export function tokenAt(occurrences: ReferenceToken[], start: number, end: number) {
  return occurrences.find(t => start === end ? start >= t.index && start <= t.index + t.text.length
    : start < t.index + t.text.length && end > t.index) ?? occurrences[0];
}

function endpoint(text: string) {
  const col = /^(\$?)([A-Z]+)/i.exec(text);
  const row = /(\$?)(\d+)$/.exec(text);
  return {
    column: col ? lettersToColumn(col[2].toUpperCase()) : 0,
    row: row ? Number(row[2]) - 1 : 0,
    print: (r: number, c: number) =>
      (col ? col[1] + columnToLetters(c) : "") + (row ? row[1] + (r + 1) : ""),
  };
}

export function referenceAxis(text: string) {
  return !/\d/.test(text) ? "column" : !/[a-z]/i.test(text) ? "row" : "cell";
}

// Compute each frame from the original range, not the previous frame. This
// prevents drift after clamping at a sheet edge or crossing a frozen pane.
export function rangeEditor(text: string, original: GridRange, grip: Grip, down: CellCoordinate, bounds: Extent) {
  const [a, b] = text.split(":");
  const first = endpoint(a), last = b ? endpoint(b) : first;
  const axis = referenceAxis(text);
  const move = grip.length > 2;
  function span(low: number, high: number, origin: number, position: number, limit: number, near: boolean) {
    if (!move) {
      const fixed = near ? high : low;
      return [Math.min(fixed, position), Math.max(fixed, position)];
    }
    const from = Math.min(high, Math.max(low, origin));
    const delta = Math.max(-low, Math.min(position - from, Math.max(0, limit - 1 - high)));
    return [low + delta, high + delta];
  }
  return (cell: CellCoordinate) => {
    const [startRow, endRow] = axis === "column" ? [original.startRow, original.endRow] :
      span(original.startRow, original.endRow, down.row, cell.row, bounds.rows, grip.startsWith("n"));
    const [startColumn, endColumn] = axis === "row" ? [original.startColumn, original.endColumn] :
      span(original.startColumn, original.endColumn, down.column, cell.column, bounds.columns, grip.endsWith("w"));
    const range = { startRow, endRow, startColumn, endColumn };
    const reverseRows = first.row > last.row, reverseCols = first.column > last.column;
    const left = first.print(reverseRows ? endRow : startRow, reverseCols ? endColumn : startColumn);
    const right = last.print(reverseRows ? startRow : endRow, reverseCols ? startColumn : endColumn);
    // Keep an explicit range (even A1:A1) when the original had two endpoints.
    return { range, text: b || left !== right ? left + ":" + right : left };
  };
}
