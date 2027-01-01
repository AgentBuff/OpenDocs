import { describe, expect, it } from "vitest";
import { studioCells } from "../src/spreadsheet/studioCells.js";

describe("表格交接到 Studio", () => {
  const area = { startRow: 1, startColumn: 1, endRow: 3, endColumn: 2 };
  it("显式标记空格与行号，保留类型和转义，隐藏单元格不读取", () => {
    const values = [100, null, false, "0012\nC4", "=B2"];
    const result = studioCells(area, (r,c) => {
      if (r === 2 && c === 2) throw Error("隐藏格不可读取");
      return { value: values.shift() };
    }, (r,c) => r === 2 && c === 2);
    expect(result.reviewCells).toEqual(["B2","C2","B3","B4","C4"]);
    expect(result.partialSelection).toBe(true);
    expect(result.selectionText).toBe('B2 100\nC2 null\nB3 false\nB4 "0012\\nC4"\nC4 "=B2"');
  });
  it("不会将超长或未展示的单元格列为可修改", () => {
    const long = "中".repeat(1201);
    const result = studioCells(area, (_,c) => ({value:c === 1 ? "正常" : long}), () => false);
    expect(result.reviewCells).toEqual(["B2"]);
    expect(result.selectionText).toBe('B2 "正常"');
    const single = studioCells({...area,endRow:1,endColumn:1}, () => ({formula:long}), () => false);
    expect(single.reviewCells).toEqual([]);
    expect(single.selectionText).toHaveLength(1200);
    expect(studioCells(area, () => null, () => true).reviewCells).toEqual([]);
  });
});
