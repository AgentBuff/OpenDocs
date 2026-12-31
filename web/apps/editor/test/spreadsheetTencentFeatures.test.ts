import { initialSplit, splitRecords } from "../src/spreadsheet/spreadsheetSplit.js";
import { describe, expect, it } from "vitest";
import type { CellModel } from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import {
  FORMULA_CATALOG,
  FORMULA_CATEGORIES,
  functionsByCategory,
  matchFormulaAutocomplete,
} from "../src/spreadsheet/formulaCatalog.js";
import {
  SPREADSHEET_TEMPLATES,
  buildCleanRangeCommands,
  buildMergeIdenticalCommands,
  buildRemoveDuplicatesCommands,
  buildSpreadsheetTemplateCommands,
  buildToggleCheckboxCommands,
  buildTransposeCommands,
  computeSelectionStats,
} from "../src/spreadsheet/spreadsheetDataTools.js";
import { pivotAddress, pivotAt } from "../src/spreadsheet/pivotEngine.js";
import { upsertPivotCommand } from "@open-office/spreadsheet-ui";
import { extractChartDataset } from "../src/spreadsheet/chartEngine.js";

function cellMap(entries: Array<[number, number, unknown, string?, Record<string, unknown>?]>): Map<string, CellModel> {
  const map = new Map<string, CellModel>();
  for (const [row, column, value, formula, attrs] of entries) {
    map.set(`${row}:${column}`, {
      row,
      column,
      ...(value !== undefined ? { value } : {}),
      ...(formula ? { formula } : {}),
      attrs: attrs ?? {},
    });
  }
  return map;
}

describe("Spreadsheet Tencent Docs free-tier feature helpers", () => {
  it("formulaCatalog covers 9 categories and supports live autocomplete", () => {
    expect(FORMULA_CATALOG.length).toBeGreaterThanOrEqual(85);
    for (const cat of FORMULA_CATEGORIES) {
      expect(functionsByCategory(cat.id).length).toBeGreaterThan(0);
    }

    const sumMatches = matchFormulaAutocomplete("=SUM");
    expect(sumMatches?.entries.map((e) => e.name)).toContain("SUMIFS");
    expect(sumMatches?.entries.map((e) => e.name)).toContain("SUMPRODUCT");

    const nested = matchFormulaAutocomplete("=IF(A1>0, COU");
    expect(nested?.prefix).toBe("COU");
    expect(nested?.entries.map((e) => e.name)).toContain("COUNTIFS");

    expect(matchFormulaAutocomplete("plain text")).toBeNull();
    expect(matchFormulaAutocomplete("=SUM(A1:A2)")).toBeNull();
  });

  it("computeSelectionStats computes count, sum, average, min, max including formulas", () => {
    const cells = cellMap([
      [0, 0, "标题"],
      [1, 0, 10],
      [2, 0, 20],
      [3, 0, undefined, "=SUM(A2:A3)"],
    ]);
    const values = new Map<string, SpreadsheetCalculatedValue>([
      ["3:0", { type: "number", value: 30 }],
    ]);
    const stats = computeSelectionStats(cells, values, { startRow: 0, endRow: 3, startColumn: 0, endColumn: 0 });
    expect(stats.count).toBe(4);
    expect(stats.numericCount).toBe(3);
    expect(stats.sum).toBe(60);
    expect(stats.average).toBe(20);
    expect(stats.min).toBe(10);
    expect(stats.max).toBe(30);
  });

  it("supports split column, remove duplicates, merge identical, transpose, clean, checkboxes, and templates", () => {
    const split = splitRecords(["华东,云办公,120","华北,数据分析,80"].map((text,row)=>({text,row,formula:false})),initialSplit);
    expect(split.width).toBe(3);
    expect(split.records.flatMap(row=>row.parts)).toEqual(["华东","云办公","120","华北","数据分析","80"]);

    // Remove duplicates
    const dupCells = cellMap([
      [0, 0, "姓名"], [0, 1, "金额"],
      [1, 0, "林晓"], [1, 1, 100],
      [2, 0, "林晓"], [2, 1, 100],
      [3, 0, "陈默"], [3, 1, 200],
    ]);
    const dedupe = buildRemoveDuplicatesCommands(
      "s1",
      dupCells,
      new Map(),
      { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 },
      [0, 1],
      true,
    );
    expect(dedupe.removedCount).toBe(1);
    expect(dedupe.commands.length).toBeGreaterThan(0);

    // Merge identical
    const mergeCells = cellMap([
      [0, 0, "华东"],
      [1, 0, "华东"],
      [2, 0, "华北"],
    ]);
    const merges = buildMergeIdenticalCommands(
      "s1",
      mergeCells,
      new Map(),
      { startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 },
      [],
    );
    expect(merges.length).toBe(1);
    expect(merges[0]?.typeId).toBe("spreadsheet.mergeCells");

    // Transpose
    const transposed = buildTransposeCommands(
      "s1",
      cellMap([[0, 0, "A"], [0, 1, "B"], [1, 0, 1], [1, 1, 2]]),
      new Map(),
      { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 },
      5,
      0,
    );
    expect(transposed.length).toBe(4);

    // Clean range
    const cleaned = buildCleanRangeCommands(
      "s1",
      cellMap([[0, 0, "  hello   world  "]]),
      { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
      "trim",
    );
    expect(cleaned.length).toBe(1);
    expect(cleaned[0]?.payload.value).toBe("hello world");

    // Checkbox toggle
    const cb = buildToggleCheckboxCommands("s1", new Map(), { startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 });
    expect(cb.length).toBe(2);
    expect((cb[0]?.payload.attrs as Record<string, unknown>).widget).toBe("checkbox");

    // All 4 templates generate canonical commands
    for (const tpl of SPREADSHEET_TEMPLATES) {
      const cmds = buildSpreadsheetTemplateCommands("s1", tpl.id);
      expect(cmds.length).toBeGreaterThan(10);
    }
  });

  it("addresses pivots by coordinates and submits fields without copying browser totals", () => {
    const range = pivotAddress("$A$1:$C$4")!;
    expect(range).toEqual({ startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 });
    for (const invalid of ["A0", "Z", "XFE2", "A1:B2:C3", "A1048577"]) expect(pivotAddress(invalid)).toBeNull();
    expect(pivotAddress("A1:B2", true)).toBeNull();
    const pivot = { id: "p", source: { sheetId: "sales", range }, fields: {
      rowField: 0, columnField: 1, valueField: 2, aggregation: "sum" as const, filterField: null, filterValue: null,
      rowSort: null, columnSort: null, rowLabel: null, columnLabel: null, valueLabel: null,
    }, output: range };
    expect(pivotAt([pivot], 3, 2)).toBe(pivot);
    expect(pivotAt([pivot], 4, 2)).toBeUndefined();
    const cmd = upsertPivotCommand("view", pivot.id, pivot.source, pivot.fields, 0, 0);
    expect(cmd.typeId).toBe("spreadsheet.upsertPivot");
    expect(cmd.payload).toMatchObject({ fields: { aggregation: "sum" }, source: pivot.source, sheetId: "view" });
    expect(cmd.payload).not.toHaveProperty("rows");
  });

  it("chartEngine extracts datasets from ranges and formula results", () => {
    const cells = cellMap([
      [0, 0, "月份"], [0, 1, "收入"], [0, 2, "支出"],
      [1, 0, "1月"], [1, 1, 1200], [1, 2, 800],
      [2, 0, "2月"], [2, 1, undefined, "=B2+300"], [2, 2, 900],
    ]);
    const vals = new Map<string, SpreadsheetCalculatedValue>([
      ["2:1", { type: "number", value: 1500 }],
    ]);
    const ds = extractChartDataset(cells, vals, { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 }, false);
    expect(ds.categories).toEqual(["1月", "2月"]);
    expect(ds.series.map((s) => s.name)).toEqual(["收入", "支出"]);
    expect(ds.series[0]?.values).toEqual([1200, 1500]);
    expect(ds.series[1]?.values).toEqual([800, 900]);
  });
});

describe("判重行移动",()=>{
  it("多列键不受内容中的分隔字符影响，保留空行和原始行号",()=>{
    const cells=cellMap([
      [0,0,"甲\u001f乙"],[0,1,"丙"],
      [1,0,"甲"],[1,1,"乙\u001f丙"],
      [2,2,"无编号"],
      [3,2,"无编号"],
      [4,0,"甲"],[4,1,"乙\u001f丙"],
    ]);
    const plan=buildRemoveDuplicatesCommands("s",cells,new Map(),{startRow:0,endRow:4,startColumn:0,endColumn:2},[0,1],false);
    expect(plan.duplicates).toEqual([{kept:1,removed:4}]);
    expect(plan.commands.map(c=>c.payload)).toMatchObject([{type:"clearRange",range:{startRow:4,endRow:4}}]);
  });
  it("按实际计算结果判重，分组移动并保留公式来源，拒绝不可用的公式结果",()=>{
    const cells=cellMap([[0,0,"编号"],[1,0,"a"],[2,0,"旧缓存",'="A"'],[3,0,"b"],[4,0,"b"],[5,0,"c"]]);
    const values=new Map<string,SpreadsheetCalculatedValue>([["2:0",{type:"text",value:"A"}]]);
    const range={startRow:0,endRow:5,startColumn:0,endColumn:0};
    const result=buildRemoveDuplicatesCommands("s",cells,values,range,[0],true,{keepLast:true,ignoreCase:true,trim:true});
    expect(result.duplicates).toEqual([{kept:2,removed:1},{kept:4,removed:3}]);
    expect(result.commands.map(c=>c.payload)).toMatchObject([
      {type:"pasteRange",startRow:1,rowCount:1,sourceOrigin:{row:2},cells:[{formula:'="A"'}]},
      {type:"pasteRange",startRow:2,rowCount:2,sourceOrigin:{row:4}},
      {type:"clearRange",range:{startRow:4,endRow:5}},
    ]);
    expect(()=>buildRemoveDuplicatesCommands("s",cells,new Map(),range,[0],true)).toThrow(/公式结果/);
  });
});

it("counts overlapping ranges once including projected numeric spills and skips hidden coordinates", () => {
  const cells = cellMap([[1, 0, 99, "=2+2"], [2, 1, 100], [0, 0, "甲"], [1, 1, 0]]);
  const values = new Map<string, SpreadsheetCalculatedValue>([
    ["1:0", { type: "number", value: 4 }], ["2:0", { type: "number", value: 8 }],
  ]);
  for (const endRow of [2, 1048575]) {
    const areas = [
      { startRow: 0, startColumn: 0, endRow, endColumn: 0 },
      { startRow: 1, startColumn: 0, endRow: 2, endColumn: 1 },
    ];
    expect(computeSelectionStats(cells, values, areas, (r, c) => r !== 2 || c !== 1))
      .toEqual({ count: 4, numericCount: 3, sum: 12, average: 4, min: 0, max: 8 });
  }
});

it("merges equal runs in a sparse whole worksheet without bridging blank or missing rows", () => {
  const cells = cellMap([[8, 5, "乙"], [4, 5, "乙"], [3, 5, "乙"], [5, 5, ""], [6, 5, "乙"], [9, 5, "乙"]]);
  const range = { startRow: 0, endRow: 1048575, startColumn: 0, endColumn: 16383 };
  expect(buildMergeIdenticalCommands("a", cells, new Map(), range, []).map(c => c.payload))
    .toMatchObject([{ range: { startRow: 3, endRow: 4 } }, { range: { startRow: 8, endRow: 9 } }]);
});
