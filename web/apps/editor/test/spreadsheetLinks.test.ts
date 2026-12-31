import { describe, expect, it } from "vitest";
import { captureLinkTarget, commonLink, linkAreaEditable, linkCommands } from "../src/spreadsheet/spreadsheetLinks.js";

const range = { startRow: 0, endRow: 0, startColumn: 0, endColumn: 3 };
const href = "https://example.org/guide";

describe("spreadsheet link selection", () => {
  it("writes one semantic command per visible anchor, never labels a number, boolean or formula", () => {
    const target = captureLinkTarget("a", range, [], [
      { row: 0, column: 0, attrs: {}, value: false },
      { row: 0, column: 1, attrs: {}, value: 0 },
      { row: 0, column: 2, attrs: {}, formula: "=B1+1" },
    ], 1, true);
    expect(target.location).toBe("A1:D1");
    expect(linkCommands(target, { href }, "在线文档").map(c => c.payload.text))
      .toEqual([undefined, undefined, undefined, "在线文档"]);
    expect(linkCommands(target, { href }, "在线文档", true).map(c => c.payload.column)).toEqual([0, 1, 2]);
    expect(linkCommands(target, null)).toEqual([]);
  });
  it("deduplicates merged cells but still checks every protected coordinate", () => {
    const target = captureLinkTarget("a", range, [{ ...range, endColumn: 2 }], [
      { row: 0, column: 0, value: "目录", attrs: { hyperlink: href } },
    ], 1, false);
    expect(linkAreaEditable(range, (_r, column) => column !== 1)).toBe(false);
    expect(target.sources.map(c => c.column)).toEqual([0, 3]);
    expect(commonLink(target.sources)).toBeUndefined();
    expect(linkCommands(target, null).map(c => c.payload.column)).toEqual([0]);
    expect(linkCommands(target, { href }).map(c => c.payload.column)).toEqual([3]);
    const next = linkCommands(target, { internal: { sheetId: "b", range } }, "工作表");
    expect(next.map(c => c.typeId)).toEqual(["spreadsheet.setCellInternalLink", "spreadsheet.setCellInternalLink"]);
    expect(next.map(c => c.payload.text)).toEqual([undefined, "工作表"]);
  });
  it("edits only changed tips and preserves distinct tips when the field is untouched", () => {
    const target = captureLinkTarget("a", { ...range, endColumn: 1 }, [], ["甲", "乙"].map((linkTooltip, column) => ({
      row: 0, column, value: 21, attrs: { hyperlink: href, linkTooltip },
    })), 1, false);
    expect(linkCommands(target, { href })).toEqual([]);
    expect(linkCommands(target, { href, tooltip: "甲" }).map(c => c.payload.column)).toEqual([1]);
    expect(linkCommands(target, { href, tooltip: "" }).map(c => c.payload.tooltip)).toEqual([undefined, undefined]);
    expect(linkCommands(target, { internal: { sheetId: "b", range } }).map(c => c.payload.tooltip)).toEqual(["甲", "乙"]);
  });
  it("does not enumerate oversized selections", () => {
    const huge = { ...range, endRow: 1048575 };
    expect(linkAreaEditable(huge, () => { throw new Error("must not enumerate"); })).toBe(false);
    expect(() => captureLinkTarget("a", huge, [], [], 1, false)).toThrow("10,000");
  });
});

it("captures disjoint rectangles, respects merged anchors and checks the combined limit", () => {
  const second = { ...range, startRow: 3, endRow: 3 };
  const target = captureLinkTarget("a", [range, second], [range], [
    { row: 0, column: 0, value: 0, attrs: {} },
    { row: 2, column: 0, value: 9, attrs: {} },
    { row: 3, column: 1, formula: "=A1", attrs: {} },
  ], 2, false);
  expect(target.location).toBe("A1:D1、A4:D4");
  expect(target.sources).toHaveLength(5);
  expect(linkCommands(target, { href }, undefined, true).map(c => [c.payload.row, c.payload.column]))
    .toEqual([[0, 0], [3, 1]]);
  const column = { ...range, endColumn: 0, endRow: 5000 };
  expect(() => captureLinkTarget("a", [column, { ...column, startColumn: 1, endColumn: 1 }], [], [], 1, true)).toThrow("10,000");
  expect(() => captureLinkTarget("a", [range, range], [], [], 1, true)).toThrow("重叠");
  expect(() => captureLinkTarget("a", [range, { ...second, startColumn: 1 }], [second], [], 1, true)).toThrow("完整");
});
