import { describe, expect, it } from "vitest";
import type { DataValidationRule, SheetModel } from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import { EMPTY_CELL_STYLE, parseSpreadsheetClipboard } from "@open-office/spreadsheet-ui";
import {
  datePaste,
  temporalEditText, temporalInput,
  dateSerial,
  dayText,
  describeValidationRule,
  fieldsFor,
  getOptionTagStyle,
  OPTION_TAG_PALETTE,
  parseValidationAreas,
  resolveCellDropdownPills,
  resolveListRangeOptions,
  validationKind,
} from "../src/spreadsheet/spreadsheetValidation.js";
import { pickerFor } from "../src/spreadsheet/SpreadsheetValidationPicker.js";

const area={startRow:7,endRow:9,startColumn:1,endColumn:1};
const rule:DataValidationRule={id:"r",range:area,kind:{type:"date",value:{min_serial:1,max_serial:2958465}},
  allowBlank:false,errorMessage:null};

describe("日期和数据验证",()=>{
  it("日期在 Excel 1900 日期系统的两个区段都可逆，拒绝不存在的日期",()=>{
    for (const n of [1,28,59,61,365,1462,25569,45351,47000,2958465]) expect(dateSerial(dayText(n))).toBe(n);
    expect(dateSerial("1970年1月1日")).toBe(25569);
    expect(dateSerial("1970/01/1")).toBe(25569);
    expect(dateSerial("1970.1.1")).toBe(25569);
    expect(dateSerial("2024-02-29")).toBe(45351);
    for(const text of ["1899-12-31","1900-02-29","2100-02-29","2023/02-28","2025-2-29","2025-11-31","2025-13-1","2025-02-00","2025-01-01T00:00Z"])
      expect(dateSerial(text)).toBeUndefined();
  });
  it("五类验证规则编辑后保持原边界和开关",()=>{
    for(const kind of [rule.kind,{type:"date",value:{min_serial:60,max_serial:45672.5}},
      {type:"list",value:["甲","乙","002"]},{type:"decimal",value:{min:-1.5,max:12.7}},
      {type:"wholeNumber",value:{min:1,max:999}},{type:"customFormula",value:"=A1>0"}] as const) {
      const current=fieldsFor({...rule,kind:structuredClone(kind) as DataValidationRule["kind"]});
      expect(current.allowBlank).toBe(false);
      expect(validationKind(current)).toEqual(kind);
    }
    expect(()=>validationKind({...fieldsFor(rule),first:"2026-02-29"})).toThrow(/日期/);
    expect(()=>validationKind({...fieldsFor(rule),second:"0"})).toThrow(/日期/);
  });
  it("粘贴日期只转换目标区域，不改源数据、其他列或公式",()=>{
    const source=parseSpreadsheetClipboard("2028/2/29\t2028/2/29\n=NOW()\t普通值")!;
    const normalized=datePaste(source,area,[rule],()=>undefined);
    expect(normalized.cells[0]).toMatchObject({value:dateSerial("2028-02-29"),style:{numberFormat:"yyyy-mm-dd"}});
    expect(source.cells[0].value).toBe("2028/2/29");
    expect(normalized.cells.slice(1)).toEqual(source.cells.slice(1));
  });
  it("时钟、跨日工时和日期时间按目标格式解析，编辑不能吞掉秒或天数",()=>{
    const cell = (numberFormat:string) => ({ row:7,column:1,attrs:{},style:{...EMPTY_CELL_STYLE,numberFormat} });
    const parse = (text:string,format:string) => temporalInput(text,[],7,1,cell(format));
    expect(parse("12:00 AM","hh:mm")).toBe(0);
    expect(parse("6:00 pm","hh:mm:ss")).toBe(0.75);
    expect(parse("36:00","[h]:mm:ss")).toBe(1.5);
    expect(parse("36:00","hh:mm")).toBeUndefined();
    expect(parse("23:60","h:mm")).toBeUndefined();
    expect(parse("12:00","@")).toBeUndefined();
    expect(parse("2024.2.29 12:00","yyyy-mm-dd hh:mm:ss")).toBe(45351.5);
    expect(temporalInput("1904-01-01T12:00",[],7,1,cell("m/d/yy h:mm"),"excel1904")).toBe(0.5);
    expect(temporalEditText(0.5,"m/d/yy h:mm","excel1904")).toBe("1904-01-01 12:00:00");
    expect(temporalEditText(1.5,"hh:mm")).toBeUndefined();
    expect(temporalEditText(1.5,"[h]:mm:ss")).toBe("36:00:00");
    expect(temporalEditText(30/86400,"hh:mm")).toBe("00:00:30");
    expect(temporalEditText(0.123456789,"hh:mm")).toBeUndefined();
    const source=parseSpreadsheetClipboard("2024-01-01\t36:00\t2024-02-29 12:00\t09:00")!;
    const formats = ["yyyy/mm/dd","[h]:mm:ss","m/d/yy h:mm","@"];
    const result=datePaste(source,area,[],(_,col)=>cell(formats[col-1]));
    expect(result.cells.map(c=>c.value)).toEqual([45292,1.5,45351.5,"09:00"]);
    expect(result.cells.slice(0,3).map(c=>c.style?.numberFormat)).toEqual(formats.slice(0,3));
  });
  it("重叠规则只给出共同的下拉项和可用整日",()=>{
    const list=(value:string[]):DataValidationRule=>({...rule,kind:{type:"list",value}});
    expect(pickerFor([list(["乙","甲","乙"]),list(["乙","丙"])],false)).toMatchObject({type:"list",items:["乙"],allowBlank:false});
    const multi={...list(["001","002"]),multiple:true};
    expect(pickerFor([multi,{...list(["乙"]),warningOnly:true}],false)).toMatchObject({multiple:true,items:["001","002"]});
    expect(pickerFor([multi,list(["001"])],false)).toMatchObject({multiple:false,items:["001"]});
    expect(validationKind(fieldsFor(multi))).toEqual(multi.kind);
    expect(()=>validationKind({...fieldsFor(multi),first:"甲、乙"})).toThrow("顿号");
    expect(pickerFor([rule,{...rule,kind:{type:"date",value:{min_serial:-3,max_serial:60.7}}}],false))
      .toMatchObject({min:1,max:60});
  });

  it("下拉选项色板、单元格颜色标签与多选标签解析一致", () => {
    expect(OPTION_TAG_PALETTE).toHaveLength(8);
    const blueByKey = getOptionTagStyle("blue");
    const blueBySwatch = getOptionTagStyle("#165dff");
    const blueByBg = getOptionTagStyle("#E8F3FF");
    expect(blueByKey).toEqual(blueBySwatch);
    expect(blueByKey).toEqual(blueByBg);
    expect(getOptionTagStyle("#3576df")).toMatchObject({ swatch: "#3576df" });
    expect(getOptionTagStyle("")).toBeNull();
    expect(getOptionTagStyle("not-a-color")).toBeNull();

    const coloredRule: DataValidationRule = {
      id: "dv-status",
      range: area,
      kind: { type: "list", value: ["未开始", "进行中", "已完成"] },
      allowBlank: true,
      multiple: true,
      errorMessage: null,
      optionColors: { 进行中: "blue", 已完成: "#00b42a" },
    };
    const pills = resolveCellDropdownPills(coloredRule, "进行中, 已完成, 未开始");
    expect(pills).toHaveLength(3);
    expect(pills?.[0]).toMatchObject({ label: "进行中", bg: "#e8f3ff", fg: "#165dff" });
    expect(pills?.[1]).toMatchObject({ label: "已完成", bg: "#e8ffea", fg: "#009a29" });
    expect(pills?.[2]).toMatchObject({ label: "未开始", bg: "#f2f3f5" });
    expect(resolveCellDropdownPills(coloredRule, "未开始")).toBeNull();
    expect(resolveCellDropdownPills(coloredRule, "")).toBeNull();
  });

  it("listRange 解析同表、跨表、带引号工作表、整列引用及公式计算结果", () => {
    const baseMeta: SheetModel["metadata"] = {
      visibility: "visible",
      rowCount: 100,
      columnCount: 26,
      freeze: { rows: 0, columns: 0 },
      autoFilter: null,
      sort: null,
      conditionalFormats: [],
      dataValidations: [],
      mergedRanges: [],
      media: [],
    };
    const sheets: SheetModel[] = [
      {
        id: "s1",
        name: "主表",
        cells: [
          { row: 0, column: 3, value: "进行中", attrs: {} },
          { row: 1, column: 3, value: "已完成", attrs: {} },
          { row: 2, column: 3, value: "进行中", attrs: {} },
          { row: 3, column: 3, value: "", attrs: {} },
          { row: 4, column: 3, formula: '="已延期"', attrs: {} },
        ],
        metadata: baseMeta,
      },
      {
        id: "s2",
        name: "表 2",
        cells: [
          { row: 0, column: 0, value: "高", attrs: {} },
          { row: 1, column: 0, value: "中", attrs: {} },
          { row: 2, column: 0, value: "低", attrs: {} },
        ],
        metadata: baseMeta,
      },
    ];
    const computed = new Map<string, SpreadsheetCalculatedValue>([
      ["4:3", { type: "text", value: "已延期" }],
    ]);

    expect(resolveListRangeOptions("=D1:D5", sheets, "s1", computed)).toEqual({
      options: ["进行中", "已完成", "已延期"],
      sheetName: "主表",
    });
    expect(resolveListRangeOptions("'表 2'!$A$1:$A$3", sheets, "s1")).toEqual({
      options: ["高", "中", "低"],
      sheetName: "表 2",
    });
    expect(resolveListRangeOptions("='表 2'!A:A", sheets, "s1")).toEqual({
      options: ["高", "中", "低"],
      sheetName: "表 2",
    });
    expect(resolveListRangeOptions("不存在!A1:A3", sheets, "s1").error).toContain("未找到工作表");
  });

  it("parseValidationAreas 与 describeValidationRule 覆盖单区、多区与全部规则摘要", () => {
    expect(parseValidationAreas("$B$2:$B$10, D1")).toEqual([
      { startRow: 1, endRow: 9, startColumn: 1, endColumn: 1 },
      { startRow: 0, endRow: 0, startColumn: 3, endColumn: 3 },
    ]);
    expect(() => parseValidationAreas("invalid")).toThrow(/应用范围格式无效/);

    const uniqueInfo = describeValidationRule({
      id: "dv-u",
      range: area,
      kind: { type: "unique" },
      allowBlank: true,
      warningOnly: false,
      errorMessage: null,
    });
    expect(uniqueInfo).toMatchObject({ title: "拒绝重复项", modeLabel: "拒绝输入", rangeText: "B8:B10" });

    const rangeInfo = describeValidationRule({
      id: "dv-r",
      range: area,
      kind: { type: "listRange", value: "=Sheet2!A2:A10" },
      allowBlank: false,
      warningOnly: true,
      errorMessage: null,
    });
    expect(rangeInfo.title).toContain("引用区域");
    expect(rangeInfo.modeLabel).toBe("仅警告");
    expect(rangeInfo.summary).toContain("Sheet2!A2:A10");
    expect(rangeInfo.summary).toContain("必填");
  });
});
