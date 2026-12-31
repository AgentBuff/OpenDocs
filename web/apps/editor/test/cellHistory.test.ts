import { describe, expect, it } from "vitest";
import { parseCellHistory, restoreInputCommand, sameInput } from "../src/spreadsheet/cellHistory.js";

const address = { sheetId: "sheet-7", row: 2, column: 1 };
const current = { ...address, formula: "=2+2", value: 4, attrs: { note: "current" } };
const change = {
  authorId: "owner", version: 6, action: "edit", createdAt: "2026-01-02T12:00:00Z",
  before: { type: "blank" }, after: { type: "formula", value: "=2+2" },
};
const page = { revision: 7, nextThrough: 2, changes: [change] };

describe("cell input history", () => {
  it("checks the pinned revision, descending window and typed inputs", () => {
    expect(parseCellHistory(page, 7, 6)).toEqual(page);
    for (const invalid of [
      { revision: 6 }, { nextThrough: 6 }, { changes: [change, change] },
      ...[{version: 2}, {version: 7}, {action: "constructor"}, {before: {type: "literal", value: null}},
        {after: {type: "formula", value: "123"}}, {after: {type: "literal", value: []}}]
        .map(fields => ({ changes: [{ ...change, ...fields }] })),
    ]) expect(() => parseCellHistory({...page, ...invalid}, 7, 6)).toThrow();
  });

  it("does not reparse literal text or confuse a formula with its cached output", () => {
    for (const value of ["00073", "=2+2", "", false, 4, 0]) {
      const literal = { type: "literal" as const, value };
      expect(sameInput(current, literal)).toBe(false);
      expect(restoreInputCommand(address, current, literal)).toEqual({
        typeId: "spreadsheet.setCell",
        payload: { type: "setCell", ...address, formula: null, value, attrs: current.attrs },
      });
    }
    expect(sameInput(current, {type: "formula", value: "=2+2"})).toBe(true);
    expect(sameInput(undefined, {type: "blank"})).toBe(true);
    expect(restoreInputCommand(address, current, {type: "blank"}).payload)
      .toMatchObject({value: null, formula: null, attrs: current.attrs});
  });
});
