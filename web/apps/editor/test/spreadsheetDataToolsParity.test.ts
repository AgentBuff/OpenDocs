import { describe, expect, it } from "vitest";
import type {
  CellModel,
  ConditionalFormatRule,
  DataValidationRule,
  GridRange,
  SheetModel,
} from "@open-office/schema/artifact";
import { FORMULA_CATALOG, functionsByCategory, matchFormulaAutocomplete } from "../src/spreadsheet/formulaCatalog.js";
import {
  buildHighlightDuplicatesRule,
  buildRejectDuplicatesRule,
  findDuplicateHighlightRuleIds,
  findRejectDuplicatesRuleIds,
  resolveDuplicatesScope,
} from "../src/spreadsheet/spreadsheetDataTools.js";
import {
  buildRemoveSubtotalsCommands,
  buildSubtotalCommands,
  findExistingSubtotalRows,
} from "../src/spreadsheet/SubtotalDialog.js";
import {
  buildImportDataCommands,
  decodeImportBytes,
  detectImportDelimiter,
  parseDelimitedText,
  parseImportCellValue,
} from "../src/spreadsheet/ImportDataDialog.js";

function makeSheet(
  id: string,
  name: string,
  cells: Array<[number, number, unknown, string?]>,
  extraMeta: Partial<SheetModel["metadata"]> = {},
): SheetModel {
  return {
    id,
    name,
    cells: cells.map(([row, column, value, formula]) => ({
      row,
      column,
      ...(value !== undefined ? { value } : {}),
      ...(formula ? { formula } : {}),
      attrs: {},
    })),
    metadata: {
      visibility: "visible",
      rowCount: 200,
      columnCount: 26,
      freeze: { rows: 0, columns: 0 },
      autoFilter: null,
      sort: null,
      conditionalFormats: [],
      dataValidations: [],
      mergedRanges: [],
      media: [],
      ...extraMeta,
    },
  };
}

describe("SUBTOTAL 函数目录与自动补全", () => {
  it("在数学与三角分类中包含 SUBTOTAL 且支持前缀补全", () => {
    const entry = FORMULA_CATALOG.find((item) => item.name === "SUBTOTAL");
    expect(entry).toBeDefined();
    expect(entry?.category).toBe("math");
    expect(entry?.snippet).toBe("=SUBTOTAL(");
    expect(functionsByCategory("math").some((item) => item.name === "SUBTOTAL")).toBe(true);
    const matched = matchFormulaAutocomplete("=SUBT");
    expect(matched?.entries.map((e) => e.name)).toContain("SUBTOTAL");
  });
});

describe("重复项 3 合 1 纯逻辑辅助函数", () => {
  const tableCells: CellModel[] = [
    { row: 0, column: 0, value: "姓名", attrs: {} },
    { row: 0, column: 1, value: "部门", attrs: {} },
    { row: 1, column: 0, value: "林晓", attrs: {} },
    { row: 1, column: 1, value: "华东", attrs: {} },
    { row: 2, column: 0, value: "林晓", attrs: {} },
    { row: 2, column: 1, value: "华北", attrs: {} },
    // Separate table across a blank column gap
    { row: 0, column: 4, value: "备注", attrs: {} },
    { row: 1, column: 4, value: "其他", attrs: {} },
  ];

  it("resolveDuplicatesScope 在单格时自动扩展至连续数据区，多格选区原样保留", () => {
    const expanded = resolveDuplicatesScope(
      { startRow: 1, endRow: 1, startColumn: 0, endColumn: 0 },
      tableCells,
    );
    expect(expanded).toEqual({ startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 });

    // Multi-cell selection is never altered
    const explicit: GridRange = { startRow: 1, endRow: 2, startColumn: 0, endColumn: 0 };
    expect(resolveDuplicatesScope(explicit, tableCells)).toEqual(explicit);

    // Blank single cell stays single cell
    const blank: GridRange = { startRow: 10, endRow: 10, startColumn: 0, endColumn: 0 };
    expect(resolveDuplicatesScope(blank, tableCells)).toEqual(blank);

    // Single cell inside autoFilter uses autoFilter.range
    const af: GridRange = { startRow: 0, endRow: 5, startColumn: 0, endColumn: 2 };
    expect(resolveDuplicatesScope({ startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 }, tableCells, af)).toEqual(af);
  });

  it("buildHighlightDuplicatesRule 与 findDuplicateHighlightRuleIds 正确创建和查找重复高亮规则", () => {
    const range: GridRange = { startRow: 1, endRow: 5, startColumn: 0, endColumn: 0 };
    const rule = buildHighlightDuplicatesRule("s1", range, [], 1700000000);
    expect(rule.id).toBe("cf-dup-1700000000");
    expect(rule.predicate).toEqual({ type: "formula", value: "=COUNTIF($A$2:$A$6,A2)>1" });
    expect(rule.style.fill?.background).toBe("#fff1f0");
    const fromConditionalMenu = buildHighlightDuplicatesRule("s1", range, [rule], 1700000001, "conditional");
    expect(fromConditionalMenu.id).toBe(rule.id);
    expect(fromConditionalMenu.style.fill?.background).toBe("#fff7e8");
    expect(fromConditionalMenu.style.font?.color).toBe("#d25f00");

    // Reuses same id for exact same range
    const updated = buildHighlightDuplicatesRule("s1", range, [rule], 1700009999);
    expect(updated.id).toBe("cf-dup-1700000000");

    const otherRule: ConditionalFormatRule = {
      id: "cf-other",
      range: { startRow: 0, endRow: 3, startColumn: 3, endColumn: 3 },
      predicate: { type: "formula", value: "=COUNTIF($D$1:$D$4,D1)>1" },
      style: rule.style,
    };
    const nonDupRule: ConditionalFormatRule = {
      id: "cf-blank-1",
      range,
      predicate: { type: "formula", value: "=ISBLANK(A2)" },
      style: rule.style,
    };
    // Selection intersects only first rule
    expect(findDuplicateHighlightRuleIds([rule, otherRule, nonDupRule], { startRow: 2, endRow: 2, startColumn: 0, endColumn: 0 })).toEqual([
      "cf-dup-1700000000",
    ]);
    // Selection intersects none -> falls back to all duplicate-highlight rules on sheet
    expect(findDuplicateHighlightRuleIds([rule, otherRule, nonDupRule], { startRow: 9, endRow: 9, startColumn: 9, endColumn: 9 })).toEqual([
      "cf-dup-1700000000",
      "cf-other",
    ]);
  });

  it("buildRejectDuplicatesRule 生成无 value 字段的 unique 单元变体并支持按选区/整表查找", () => {
    const range: GridRange = { startRow: 1, endRow: 10, startColumn: 1, endColumn: 1 };
    const rule = buildRejectDuplicatesRule(range, [], 1700001234);
    expect(rule).toEqual({
      id: "dv-unique-1700001234",
      range,
      kind: { type: "unique" },
      allowBlank: true,
      warningOnly: false,
      errorMessage: "该区域不允许录入重复项",
    });
    expect("value" in rule.kind).toBe(false);

    const listRule: DataValidationRule = {
      id: "dv-list-1",
      range,
      kind: { type: "list", value: ["A", "B"] },
      allowBlank: true,
      errorMessage: null,
    };
    expect(findRejectDuplicatesRuleIds([rule, listRule], { startRow: 3, endRow: 3, startColumn: 1, endColumn: 1 })).toEqual([
      "dv-unique-1700001234",
    ]);
    expect(findRejectDuplicatesRuleIds([rule, listRule], { startRow: 50, endRow: 50, startColumn: 5, endColumn: 5 })).toEqual([
      "dv-unique-1700001234",
    ]);
  });
});

describe("分类汇总 (SubtotalDialog) 原子事务规划", () => {
  const sheet = makeSheet("s1", "销售", [
    [0, 0, "区域"], [0, 1, "品类"], [0, 2, "金额"],
    [1, 0, "华东"], [1, 1, "办公"], [1, 2, 100],
    [2, 0, "华东"], [2, 1, "协作"], [2, 2, 200],
    [3, 0, "华北"], [3, 1, "办公"], [3, 2, 150],
    [4, 0, "华北"], [4, 1, "分析"], [4, 2, 250],
  ]);
  const range: GridRange = { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 };

  it("在数据下方生成分组 SUBTOTAL 公式、总计行、加粗样式与嵌套行大纲分组", () => {
    const plan = buildSubtotalCommands(sheet, range, {
      groupColumn: 0,
      fn: "sum",
      summaryColumns: [2],
      replaceExisting: true,
      summaryBelow: true,
    });
    expect(plan.groupCount).toBe(2);
    expect(plan.insertedRows).toBe(3);
    expect(plan.grandTotalRow).toBe(7);

    const formulas = plan.commands
      .filter((c) => c.typeId === "spreadsheet.setCell" && c.payload.formula)
      .map((c) => ({ row: c.payload.row, col: c.payload.column, formula: c.payload.formula }));
    expect(formulas).toEqual([
      { row: 3, col: 2, formula: "=SUBTOTAL(9,C2:C3)" },
      { row: 6, col: 2, formula: "=SUBTOTAL(9,C5:C6)" },
      { row: 7, col: 2, formula: "=SUBTOTAL(9,C2:C7)" },
    ]);

    const groups = plan.commands
      .filter((c) => c.typeId === "spreadsheet.groupAxis")
      .map((c) => ({ start: c.payload.start, end: c.payload.end }));
    expect(groups).toEqual([
      { start: 1, end: 6 },
      { start: 1, end: 2 },
      { start: 4, end: 5 },
    ]);
  });

  it("支持忽略隐藏行 (101–111) 与汇总行在数据上方", () => {
    const plan = buildSubtotalCommands(sheet, range, {
      groupColumn: 0,
      fn: "average",
      summaryColumns: [2],
      replaceExisting: false,
      summaryBelow: false,
      ignoreHidden: true,
    });
    expect(plan.grandTotalRow).toBe(1);
    const formulas = plan.commands
      .filter((c) => c.typeId === "spreadsheet.setCell" && c.payload.formula)
      .map((c) => ({ row: c.payload.row, formula: c.payload.formula }));
    expect(formulas).toEqual([
      { row: 1, formula: "=SUBTOTAL(101,C3:C8)" },
      { row: 2, formula: "=SUBTOTAL(101,C4:C5)" },
      { row: 5, formula: "=SUBTOTAL(101,C7:C8)" },
    ]);
  });

  it("替换已有分类汇总和全部删除按降序删除行并取消行分组", () => {
    const existing = makeSheet(
      "s1",
      "销售",
      [
        [0, 0, "区域"], [0, 1, "金额"],
        [1, 0, "华东"], [1, 1, 100],
        [2, 0, "华东 汇总"], [2, 1, undefined, "=SUBTOTAL(9,B2:B2)"],
        [3, 0, "华北"], [3, 1, 200],
        [4, 0, "华北 汇总"], [4, 1, undefined, "=SUBTOTAL(9,B4:B4)"],
        [5, 0, "总计"], [5, 1, undefined, "=SUBTOTAL(9,B2:B5)"],
      ],
      {
        rowGroups: [
          { start: 1, end: 4, collapsed: false },
          { start: 1, end: 1, collapsed: false },
          { start: 3, end: 3, collapsed: false },
        ],
      },
    );
    const fullRange: GridRange = { startRow: 0, endRow: 5, startColumn: 0, endColumn: 1 };
    expect(findExistingSubtotalRows(existing, fullRange)).toEqual([2, 4, 5]);

    const removal = buildRemoveSubtotalsCommands(existing, fullRange);
    expect(removal.removedRows).toBe(3);
    expect(removal.removedGroups).toBe(3);
    const deletedAt = removal.commands
      .filter((c) => c.typeId === "spreadsheet.deleteRows")
      .map((c) => c.payload.at);
    expect(deletedAt).toEqual([5, 4, 2]);
  });
});

describe("导入数据 (CSV/TSV) 解码、解析与命令构建", () => {
  it("自动识别 UTF-8、UTF-8 BOM 与 GBK/GB18030 字节流", () => {
    const utf8Bom = new Uint8Array([0xef, 0xbb, 0xbf, ...new TextEncoder().encode("姓名,金额\n林晓,100")]);
    const r1 = decodeImportBytes(utf8Bom, "auto");
    expect(r1.detectedEncoding).toBe("utf-8");
    expect(r1.text).toBe("姓名,金额\n林晓,100");

    // GBK bytes for "中文" = 0xD6 0xD0 0xCE 0xC4 (invalid UTF-8 -> auto falls back to gb18030)
    const gbkBytes = new Uint8Array([0xd6, 0xd0, 0xce, 0xc4, 0x2c, 0x34, 0x32]);
    const r2 = decodeImportBytes(gbkBytes, "auto");
    expect(r2.detectedEncoding).toBe("gb18030");
    expect(r2.text).toBe("中文,42");
  });

  it("RFC 4180 解析支持引号包裹分隔符、双引号转义与引号内换行", () => {
    const csv = '姓名,备注,金额\r\n"林,晓","含""引号""与\n换行",12800\r\n陈默,正常,00123\r\n';
    expect(detectImportDelimiter(csv)).toBe("comma");
    const parsed = parseDelimitedText(csv, "auto");
    expect(parsed.delimiter).toBe("comma");
    expect(parsed.maxColumns).toBe(3);
    expect(parsed.rows).toEqual([
      ["姓名", "备注", "金额"],
      ["林,晓", '含"引号"与\n换行', "12800"],
      ["陈默", "正常", "00123"],
    ]);

    expect(detectImportDelimiter("a\tb\tc\n1\t2\t3")).toBe("tab");
    expect(detectImportDelimiter("a;b;c\n1;2;3")).toBe("semicolon");
    expect(detectImportDelimiter("a|b|c\n1|2|3")).toBe("pipe");
  });

  it("parseImportCellValue 保留前导零与长编号，避免公式注入", () => {
    expect(parseImportCellValue("", true)).toBeNull();
    expect(parseImportCellValue("128.5", true)).toBe(128.5);
    expect(parseImportCellValue("00123", true)).toBe("00123");
    expect(parseImportCellValue("123456789012345678", true)).toBe("123456789012345678");
    expect(parseImportCellValue("TRUE", true)).toBe(true);
    expect(parseImportCellValue("=SUM(A1:A2)", true)).toBe("=SUM(A1:A2)");
    expect(parseImportCellValue("128", false)).toBe("128");
  });

  it("buildImportDataCommands 支持从当前单元格写入（自动扩容）与导入新工作表", () => {
    const smallSheet = makeSheet("s1", "Sheet1", [], { rowCount: 2, columnCount: 2 });
    const rows = [
      ["姓名", "部门", "金额"],
      ["林晓", "华东", "100"],
      ["陈默", "华北", "200"],
    ];
    const currentPlan = buildImportDataCommands({
      targetMode: "currentCell",
      sheet: smallSheet,
      allSheetNames: ["Sheet1"],
      startRow: 1,
      startColumn: 1,
      rows,
    });
    expect(currentPlan.commands.map((c) => c.typeId)).toEqual([
      "spreadsheet.setRowDimensions",
      "spreadsheet.setColumnDimensions",
      "spreadsheet.pasteRange",
    ]);
    expect(currentPlan.commands[0]?.payload).toMatchObject({ rows: 4 });
    expect(currentPlan.commands[1]?.payload).toMatchObject({ columns: 4 });
    expect(currentPlan.commands[2]?.payload).toMatchObject({ startRow: 1, startColumn: 1, rowCount: 3, columnCount: 3, mode: "values" });

    const newSheetPlan = buildImportDataCommands({
      targetMode: "newSheet",
      sheet: smallSheet,
      allSheetNames: ["Sheet1", "导入数据"],
      startRow: 5,
      startColumn: 5,
      newSheetName: "导入数据.csv",
      newSheetId: "sheet-imp-1",
      rows,
    });
    expect(newSheetPlan.targetSheetName).toBe("导入数据 2");
    expect(newSheetPlan.commands[0]).toMatchObject({
      typeId: "spreadsheet.createSheet",
      payload: { id: "sheet-imp-1", name: "导入数据 2" },
    });
    expect(newSheetPlan.commands[1]).toMatchObject({
      typeId: "spreadsheet.pasteRange",
      payload: { sheetId: "sheet-imp-1", startRow: 0, startColumn: 0 },
    });
  });
});
