import { expect, it } from "vitest";
import type { SheetModel } from "@open-office/schema/artifact";
import { field, records, smartPaste } from "../src/spreadsheet/smartTable.js";

const fields = [
  field("标题"), field("状态", "select", ["新建","完成"]), field("交付日", "date"),
  field("工时", "number"), field("验收", "checkbox"), field("图片", "image"),
];
const sheet = { id: "s1", metadata: { smartTable: { fields } } } as SheetModel;
const rows = [{ row: 9, values: ["甲", "完成"] }, { row: 4, values: ["乙", "新建"] }];

it("resolves visual rows, preserves leading zeros, and never treats a title as a formula", () => {
  const { commands, created } = smartPaste(sheet, rows, undefined, 0, "00042\t新建\r\n=1+1\t新建\r\n");
  expect(created).toBe(0);
  expect(commands.map(c => c.payload)).toMatchObject([
    { row: 9, column: 0, value: "00042", formula: null },
    { row: 9, column: 1, value: "新建" },
    { row: 4, column: 0, value: "=1+1", formula: null },
  ]);
  expect(rows[0].values).toEqual(["甲", "完成"]);
});

it("parses quoted tabs, newlines, literal quotes and commas without turning text into numbers", () => {
  const { matrix } = smartPaste(sheet, [], 1, 0, '"a\tb""c\nd"\n记得带 12" 屏幕,样机');
  expect(matrix).toEqual([['a\tb"c\nd'], ['记得带 12" 屏幕,样机']]);
  expect(() => smartPaste(sheet, [], 1, 0, '"unfinished')).toThrow("引号");
});

it("can append after sparse rows with typed booleans and dates and witness the full new row", () => {
  const { commands, created } = smartPaste(sheet, rows.slice(0, 1), 10, 2, "2028-02-29\t0\t否\n2028-03-01\t-0.5\t是");
  expect(created).toBe(1);
  expect(commands.slice(0, 3).map(c => c.payload.value)).toEqual(["2028-02-29", 0, false]);
  expect(commands[3].payload).toMatchObject({ type: "pasteRange", startRow: 10, startColumn: 0, columnCount: fields.length });
});

it("rejects invalid entries in later rows and refuses to cross invisible rows or the sheet boundary", () => {
  for (const [col, first, bad] of [[1,"完成","未知"],[2,"2028-02-29","2027-02-29"],[3,"2","NaN"],[4,"是","x"],[5,"","image"]] as const) {
    expect(() => smartPaste(sheet, rows, undefined, col, first+"\n"+bad)).toThrow("第 2 行");
  }
  expect(() => smartPaste(sheet, rows, undefined, 0, "a\nb\nc")).toThrow("超出当前显示");
  expect(() => smartPaste(sheet, [], 1048575, 0, "a\nb")).toThrow("行数上限");
  expect(() => smartPaste(sheet, rows, undefined, 5, "a\tb")).toThrow("超出已有列");
  expect(() => smartPaste(sheet, rows, undefined, 0, "a\t新建\nc")).toThrow("列数不一致");
});

it("clears only explicit empty values and prevents accidental deletion of an entire record", () => {
  const { commands } = smartPaste(sheet, rows, undefined, 0, "甲\t");
  expect(commands).toMatchObject([{ typeId:"spreadsheet.setCell", payload:{row:9, column:1, value:null} }]);
  expect(() => smartPaste(sheet, rows, undefined, 0, "\t")).toThrow("至少填写一列");
});

it("preserves link metadata, ignores style-only rows and avoids rewriting untouched empty strings", () => {
  const attrs = { hyperlink: "https://example.com" };
  const source = { ...sheet, cells: [
    { row: 1, column: 0, value: "详情", attrs },
    { row: 1, column: 1, value: "新建", attrs: {} },
    { row: 2, column: 0, value: null, attrs },
    { row: 3, column: 0, value: "", attrs: {} },
  ] };
  const data = records(source);
  expect(data.map(r => r.row)).toEqual([1,3]);
  expect(smartPaste(source, data, undefined, 0, "进度").commands[0].payload.attrs).toEqual(attrs);
  expect(smartPaste(source, data.slice(1), undefined, 1, "完成").commands).toHaveLength(1);
});
