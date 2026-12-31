import { describe, expect, it } from "vitest";
import { directionalFill, fillExtension, quickFillPreview } from "../src/spreadsheet/spreadsheetFill.js";

const bounds = { rows: 10, columns: 8 };
const seed = { startRow: 2, startColumn: 2, endRow: 4, endColumn: 4 };
describe("range fill", () => {
  it("never writes the original block when dragging in either direction", () => {
    expect(fillExtension(seed, seed)).toBeUndefined();
    expect(fillExtension(seed, { ...seed, startRow: 0 })).toEqual({ ...seed, startRow: 0, endRow: 1 });
    expect(fillExtension(seed, { ...seed, startColumn: 1 })).toEqual({ ...seed, startColumn: 1, endColumn: 1 });
    expect(fillExtension(seed, { ...seed, endRow: 7 })).toEqual({ ...seed, startRow: 5, endRow: 7 });
    expect(fillExtension(seed, { ...seed, endColumn: 6 })).toEqual({ ...seed, startColumn: 5, endColumn: 6 });
  });
  it("copies the edge of a selection, or an in-bounds neighbour", () => {
    expect(directionalFill(seed, "down", bounds)).toEqual({
      source: { ...seed, endRow: 2 }, destination: { ...seed, startRow: 3 },
    });
    expect(directionalFill(seed, "left", bounds)).toEqual({
      source: { ...seed, startColumn: 4 }, destination: { ...seed, endColumn: 3 },
    });
    const row = { ...seed, endRow: 2 };
    expect(directionalFill(row, "up", bounds)).toEqual({
      source: { ...seed, startRow: 3, endRow: 3 }, destination: row,
    });
    expect(directionalFill({ ...seed, startColumn: 0, endColumn: 0 }, "right", bounds)).toBeUndefined();
    expect(directionalFill({ ...seed, startRow: 9, endRow: 9 }, "up", bounds)).toBeUndefined();
  });
  it("finds either neighbouring run and stops before occupied cells or the finite edge", () => {
    const lookup = (row: number, column: number) => ({ row, column, attrs: {},
      value: column === 5 ? 0 : null, formula: column === 4 && row === 8 ? '=""' : null });
    expect(quickFillPreview(seed, bounds, lookup)).toEqual({ ...seed, endRow: 7 });
    expect(quickFillPreview(seed, bounds, (r, c) => c === 1 ? { row:r, column:c, value:false, attrs:{} } : null))
      .toEqual({ ...seed, endRow: 9 });
    expect(quickFillPreview(seed, bounds, () => null)).toBeUndefined();
  });
});
