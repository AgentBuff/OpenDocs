import { describe, expect, it } from "vitest";
import { cellAccess, rangeEditable } from "../src/spreadsheet/SpreadsheetProtection.js";
import type { SpreadsheetPolicy } from "../src/api.js";

const full = { startRow: 0, endRow: 1_048_575, startColumn: 0, endColumn: 16_383 };
const at = (row: number, column: number) => ({ startRow: row, endRow: row, startColumn: column, endColumn: column });

describe("spreadsheet rectangular access", () => {
  it("applies every overlapping rule to the target, regardless of selection order", () => {
    const policy: SpreadsheetPolicy = { version: 1, rules: [
      { sheetId: "s", range: null, defaultAccess: "edit", members: {} },
      { sheetId: "s", range: at(2, 3), defaultAccess: "view", members: {} },
      { sheetId: "s", range: at(3, 4), defaultAccess: "hidden", members: {} },
      { sheetId: "t", range: null, defaultAccess: "view", members: {} },
    ] };
    expect(rangeEditable(policy, "s", full)).toBe(false);
    expect(rangeEditable(policy, "s", { ...full, endRow: 1 })).toBe(true);
    expect(rangeEditable(policy, "s", { ...full, endRow: 2, endColumn: 3 })).toBe(false);
    expect(rangeEditable(policy, "s", { ...full, startRow: 3, startColumn: 4 })).toBe(false);
    expect(rangeEditable(policy, "t", at(0, 0))).toBe(false);
    expect(rangeEditable(policy, "u", full)).toBe(true);
  });

  it("checks hidden rows at either edge of a private range and skips gaps", () => {
    const policy: SpreadsheetPolicy = { version: 2, rules: [], privateColumns: [
      { sheetId: "s", column: 1, hiddenRows: [0, 8, 10, 1_048_575] },
    ] };
    for (const row of [0, 1, 7, 8, 9, 10, 11, 1_048_575]) {
      expect(rangeEditable(policy, "s", at(row, 1))).toBe(cellAccess(policy, "s", row, 1) === "edit");
    }
    expect(rangeEditable(policy, "s", { ...full, startRow: 1, endRow: 7 })).toBe(true);
    expect(rangeEditable(policy, "s", { ...full, startRow: 1, endRow: 8 })).toBe(false);
    expect(rangeEditable(policy, "s", { ...full, startRow: 10, endRow: 12 })).toBe(false);
    expect(rangeEditable(policy, "s", { ...full, startColumn: 2 })).toBe(true);
  });

  it("also protects empty cells inside a pivot output", () => {
    const pivots = [{ id: "p", output: at(4, 7), source: { sheetId: "t", range: full },
      fields: { rowField: 0, valueField: 1, columnField: null, aggregation: "sum" as const, filterField: null,
        filterValue: null, rowSort: null, columnSort: null, rowLabel: null, columnLabel: null, valueLabel: null } }];
    expect(rangeEditable(undefined, "s", full, pivots)).toBe(false);
    expect(rangeEditable(undefined, "s", at(4, 8), pivots)).toBe(true);
  });
});
