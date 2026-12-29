import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { groupLines, numericValue, sheetGrid, type Fragment } from "../src/pdf/officeLayout.js";
import { writeExcel } from "../src/pdf/officeExcel.js";
import { xml } from "../src/runtime/exportXml.js";
const cell = (text: string, x: number, y = 11, width = 20): Fragment => ({ text, x, y, width, size: 12 });
describe("PDF 转 Office", () => {
  it("按基线和字距合并同样式的片段，保留原始内容及不同颜色", () => {
    const first = cell("采购", 10);
    const second = cell("清单", 30, 10);
    const last = { ...cell("明细", 50), color: "556677" };
    expect(groupLines([last, first, second, cell("  ", 90)])).toEqual([
      [{ ...first, text: "采购清单", width: 40 }, last],
    ]);
    expect(first.text).toBe("采购");
  });
  it("右对齐数字和稀疏行沿用同一列", () => {
    expect(
      sheetGrid([
        [cell("001", 0), cell("99", 169, 10, 11)],
        [cell("编号", 1), cell("品名", 80), cell("数量", 160)],
      ]),
    ).toEqual([
      ["001", undefined, "99"],
      ["编号", "品名", "数量"],
    ]);
  });
  it("编号、超出精度的数字和公式样式字符串不转为数值", () => {
    expect(["0", "-9", "12.5"].map(numericValue)).toEqual([0, -9, 12.5]);
    for (const s of ["0017", "+86", "0.0000000000000001", "1234567890123456", "=2+3", "-1+2", "1e3"])
      expect(numericValue(s)).toBeNull();
  });
  it("导出合法 Unicode，工作表不写入公式，空白页不丢失", async () => {
    expect(xml("A\u0000<&>📈")).toBe("A&lt;&amp;&gt;📈");
    const pages = { width: 400, height: 600 };
    const blob = writeExcel([
      { ...pages, number: 3, lines: [[cell("=2+3", 0), cell("_x0041_", 100), cell("12.5", 180)]] },
      { ...pages, number: 1, lines: [] },
    ]);
    const zip = unzipSync(new Uint8Array(await blob.arrayBuffer()));
    const sheet = strFromU8(zip["xl/worksheets/sheet1.xml"]!);
    expect(sheet).toContain("=2+3");
    expect(sheet).not.toContain("<f>");
    expect(sheet).toContain("_x005f_x0041_");
    expect(sheet).toContain('t="n"><v>12.5</v>');
    expect(strFromU8(zip["xl/worksheets/sheet2.xml"]!)).toContain("<sheetData></sheetData>");
  });
});
