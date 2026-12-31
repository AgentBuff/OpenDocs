import { describe, expect, it } from "vitest";
import { parseSpreadsheetGridProjection } from "@open-office/schema/api";
import { importRangeSize } from "../src/spreadsheet/ImportRangeDialog.js";

describe("cross-file range selection", () => {
  it("keeps one-based input within Excel limits and the request budget", () => {
    expect(importRangeSize("1:3")).toEqual({ rows: 3, columns: null });
    expect(importRangeSize("$1048575:$1048576")).toEqual({ rows: 2, columns: null });
    expect(importRangeSize("$AA:$AC")).toEqual({ rows: null, columns: 3 });
    expect(importRangeSize("B:A")).toBeNull();
    expect(importRangeSize("XFE:XFE")).toBeNull();
    expect(importRangeSize("$XFD$1048576")).toEqual({ rows: 1, columns: 1 });
    expect(importRangeSize("a1:b5000")).toEqual({ rows: 5000, columns: 2 });
    for (const s of ["$B$2:$A$3", "XFE1", "C1048577", "a1:c5000", "Sheet!A1", "B0", "0:1", "2:1", "1:10001", "1048577:1048577", "A1:"]) {
      expect(importRangeSize(s)).toBeNull();
    }
  });
  it("bounds the transient spill extent independently of the viewport", () => {
    const grid = {
      sheetId: "main",
      startRow: 0,
      endRow: 3,
      startColumn: 0,
      endColumn: 2,
      sparse: true,
      values: {},
      cells: [],
      cellCount: 0,
    };
    const parse = (rows: number, columns: number) =>
      parseSpreadsheetGridProjection({ ...grid, spillExtent: { rows, columns } });
    expect(parse(1500, 1).spillExtent).toEqual({ rows: 1500, columns: 1 });
    expect(parseSpreadsheetGridProjection(grid).spillExtent).toBeUndefined();
    for (const [rows, columns] of [
      [0, 3],
      [2, 0.5],
      [1048577, 3],
      [30, 16385],
    ] as const) {
      expect(() => parse(rows, columns)).toThrow();
    }
  });
});
