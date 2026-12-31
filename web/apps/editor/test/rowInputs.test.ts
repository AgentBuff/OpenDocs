import { describe, expect, it } from "vitest";
import { cellAccess, rangeEditable, rangeVisible } from "../src/spreadsheet/SpreadsheetProtection.js";
import { parseInputColumns, inputLetters, inputSummary } from "../src/spreadsheet/rowInputs.js";
import type { SpreadsheetPolicy } from "../src/api.js";

describe("private row inputs", () => {
  it("normalizes Chinese punctuation and rejects ambiguous, overlapping and unavailable columns", () => {
    expect(parseInputColumns("f、 b ： C， Z:aa", 27)).toEqual([1, 2, 5, 25, 26]);
    expect(inputLetters([1, 2, 5, 25, 26])).toBe("B:C, F, Z:AA");
    for (const text of ["", " ", "A:", "Z:A", "Z:AA", "A,B:A", "B,C:D,D", "B,B", "B2", "C,"]) {
      expect(parseInputColumns(text, 26)).toBeUndefined();
    }
    expect(parseInputColumns("XFD", 16384)).toEqual([16383]);
    expect(parseInputColumns("XFE", 16385)).toBeUndefined();
  });
  it("limits only edits on owned rows, checking every column of range operations", () => {
    const inputPolicy = { allColumns: false, columns: [1, 2, 4], paused: false };
    const policy: SpreadsheetPolicy = { version: 1, rules: [], privateColumns: [{
      sheetId: "s", column: 0, wholeRow: true, publicHeader: true, assignedRows: [1,2], hiddenRows: [], inputPolicy,
    }] };
    const r = { startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 };
    expect(inputSummary(inputPolicy)).toBe("可填列 B:C, E");
    expect(cellAccess(policy, "s", 1, 0)).toBe("view");
    expect(cellAccess(policy, "s", 1, 1)).toBe("edit");
    expect(cellAccess(policy, "s", 0, 1)).toBe("view");
    expect(cellAccess(policy, "s", 3, 1)).toBe("hidden");
    expect(rangeEditable(policy, "s", r)).toBe(true);
    expect(rangeEditable(policy, "s", { ...r, endColumn: 4 })).toBe(false);
    expect(rangeVisible(policy, "s", { ...r, endColumn: 4 })).toBe(true);
    inputPolicy.paused = true;
    expect(rangeEditable(policy, "s", r)).toBe(false);
    expect(rangeVisible(policy, "s", r)).toBe(true);
    expect(cellAccess(policy, "s", 1, 1)).toBe("view");
    expect(cellAccess(policy, "s", 3, 1)).toBe("hidden");
    expect(cellAccess(policy, "other", 1, 1)).toBe("edit");
    inputPolicy.paused = false;
    policy.rules.push({ sheetId:"s", range:r, defaultAccess:"hidden", members:{} });
    expect(cellAccess(policy, "s", 1, 1)).toBe("hidden");
    expect(rangeEditable(policy, "s", r)).toBe(false);
  });
});
