import { expect, it } from "vitest";
import type { ConditionalFormatRule, GridRange } from "@open-office/schema/artifact";
import { clearConditionalAreas, subtractRange } from "../src/spreadsheet/spreadsheetConditionalRules.js";
import { gridCellStyles } from "../src/spreadsheet/spreadsheetCellDisplay.js";

const range = { startRow: 0, endRow: 4, startColumn: 0, endColumn: 4 };
const primary: ConditionalFormatRule = {
  range, id: "alpha", predicate: { type: "formula", value: "=A1>0" }, stopIfTrue: true,
  style: { font: null, alignment: null, borders: null, numberFormat: null, fill: { background: "#a11212", foreground: null } },
};
const secondary: ConditionalFormatRule = {
  ...primary, id: "beta", stopIfTrue: false,
  style: { ...primary.style, fill: { background: "#b12342", foreground: null },
    font: { color: "#2345aa", bold: true, italic: false, family: null, size: null, strikethrough: false, underline: false } },
};
const includes = (r: GridRange, row: number, col: number) =>
  row >= r.startRow && row <= r.endRow && col >= r.startColumn && col <= r.endColumn;

it("subtracts inside, outside and edge selections without gaps or double coverage", () => {
  for (const startRow of [0, 1, 3, 6]) for (const startColumn of [0, 1, 3, 6]) {
    const clear = { startRow, endRow: startRow + 2, startColumn, endColumn: startColumn + 2 };
    const rest = subtractRange(range, clear);
    for (let row = 0; row < 6; row++) for (let col = 0; col < 6; col++) {
      expect(rest.filter(part => includes(part, row, col))).toHaveLength(
        Number(includes(range, row, col) && !includes(clear, row, col)));
    }
  }
  expect(subtractRange({ ...range, endRow: 1048575, endColumn: 16383 }, range)).toHaveLength(2);
});

it("deletes only covered rules and preserves priority and stop metadata on split fragments", () => {
  const cut = { ...range, startRow: 1, endRow: 1 };
  const commands = clearConditionalAreas("s", [primary, { ...secondary, range: cut }], [cut], (_, dr) => "=A" + (1+dr) + ">0");
  expect(commands.map(c => c.payload)).toMatchObject([
    { type: "deleteConditionalFormat", ruleId: "beta" },
    { position: 0, rule: { id: "alpha", stopIfTrue: true, predicate: { value: "=A1>0" } } },
    { position: 1, rule: { stopIfTrue: true, predicate: { value: "=A3>0" } } },
  ]);
});

it("applies the first color and retains non-conflicting properties from lower priority matches", () => {
  const gradient: ConditionalFormatRule = { ...primary, id: "grad", predicate: { type: "colorScale", value: { min: "#000000", max: "#ffffff" } } };
  const display = gridCellStyles([{ ...primary, stopIfTrue: false }, secondary, gradient], new Map(), new Map(),
    new Map([["0:0", ["alpha", "beta"]], ["0:1", ["grad", "beta"]]]), 1, new Map([
      ["0:0",{fillColor:"#a11212",fontColor:"#2345aa"}],
      ["0:1",{fillColor:"#808080",fontColor:"#2345aa"}],
    ]));
  expect(display(0, 0)).toMatchObject({ backgroundColor: "#a11212", fontWeight: "bold", color: "#2345aa" });
  expect(display(0, 1)).toMatchObject({ backgroundColor: "#808080", color: "#2345aa" });
});
