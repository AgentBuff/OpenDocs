import { describe, expect, it } from "vitest";

import { parseSpreadsheetGridProjection, parseSpreadsheetStructureProjection } from "../src/api.js";

const cell = {
  address: { sheetId: "s1", row: 0, column: 0 },
  value: "hello",
  formula: null,
  style: null,
};

function validProjection(overrides: Record<string, unknown> = {}) {
  return {
    sheetId: "s1",
    startRow: 0,
    endRow: 10,
    startColumn: 0,
    endColumn: 5,
    cells: [cell],
    cellCount: 1,
    sparse: true,
    values: { "0:1": { type: "number", value: 5 } },
    ...overrides,
  };
}

describe("spreadsheet grid projection parser", () => {
  it("accepts a rectangular spill starting outside the viewport, excluding self and reversed anchors", () => {
    const parse = (row: number, column: number) => parseSpreadsheetGridProjection(validProjection({
      startRow: 3, startColumn: 2,
      cells: [{ address: {sheetId:"s1", row:3, column:2}, spillAnchor:{row,column} }],
    }));
    for (const [row,column] of [[0,0],[3,0],[0,2]]) {
      expect(parse(row,column).cells[0].spillAnchor).toEqual({row,column});
    }
    for (const [row,column] of [[3,2],[4,0],[1,3],[-1,2]]) expect(()=>parse(row,column)).toThrow();
  });

  it("parses structure separately and rejects leaked sparse cells", () => {
    const structure = {
      metadata: { activeSheetId: "s1", calculationMode: "automatic", dateSystem: "excel1900" },
      sheets: [{
        id: "s1",
        name: "Sheet 1",
        cells: [],
        metadata: { visibility: "visible", rowCount: 100_000, columnCount: 100, freeze: { rows: 0, columns: 0 }, autoFilter: null, sort: null, conditionalFormats: [], dataValidations: [], mergedRanges: [], media: [] },
      }],
    };
    expect(parseSpreadsheetStructureProjection(structure).sheets[0].cells).toEqual([]);
    const withFlags = (flags:Record<string,unknown>) => {
      const sheet = structure.sheets[0];
      const rule = {id:"r",range:{startRow:0,endRow:9,startColumn:1,endColumn:1},kind:{type:"list",value:["01","02"]},...flags};
      return parseSpreadsheetStructureProjection({...structure,sheets:[{...sheet,metadata:{...sheet.metadata,dataValidations:[rule]}}]}).sheets[0].metadata.dataValidations[0];
    };
    expect(withFlags({multiple:true,warningOnly:true})).toMatchObject({multiple:true,warningOnly:true});
    for (const flags of [{multiple:1},{warningOnly:"true"},{multiple:true,kind:{type:"wholeNumber",value:{min:1,max:2}}},
      ...[[],["甲","甲"],[" 乙"],["一、二"],[""]].map(value=>({multiple:true,kind:{type:"list",value}}))]) {
      expect(()=>withFlags(flags)).toThrow();
    }
    expect(()=>parseSpreadsheetGridProjection(validProjection({validationWarnings:{"1:0":3}}))).toThrow();
    const withDate = (value: Record<string, number>) => {
      const sheet = structure.sheets[0];
      const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 };
      const rule = { id: "dates", range, kind: { type: "date", value } };
      return parseSpreadsheetStructureProjection({
        ...structure, sheets: [{ ...sheet, metadata: { ...sheet.metadata, dataValidations: [rule] } }],
      }).sheets[0].metadata.dataValidations[0];
    };
    const bounds = { min_serial: 46000, max_serial: 47000 };
    expect(withDate(bounds).kind).toEqual({ type: "date", value: bounds });
    expect(() => withDate({ minSerial: 46000, maxSerial: 47000 })).toThrow("min_serial");
    structure.sheets[0].cells = [{ row: 99_999, column: 99, value: "far", attrs: {} }] as never;
    expect(() => parseSpreadsheetStructureProjection(structure)).toThrow("不得包含 cell payload");
  });

  it("parses a valid spreadsheet grid window", () => {
    const projection = parseSpreadsheetGridProjection(validProjection());
    expect(projection.sheetId).toBe("s1");
    expect(projection.cells).toHaveLength(1);
    expect(projection.cells[0].address).toEqual({ sheetId: "s1", row: 0, column: 0 });
    expect(projection.cells[0].value).toBe("hello");
    expect(projection.values["0:1"]).toEqual({ type: "number", value: 5 });
    expect(projection.sparse).toBe(true);
  });

  it("rejects an inverted or empty window", () => {
    expect(() => parseSpreadsheetGridProjection(validProjection({ startRow: 10, endRow: 5 }))).toThrow();
    expect(() => parseSpreadsheetGridProjection(validProjection({ startColumn: 5, endColumn: 5 }))).toThrow();
  });

  it("rejects a cell whose sheetId does not match the projection", () => {
    const projection = validProjection();
    projection.cells = [{ ...cell, address: { sheetId: "other", row: 0, column: 0 } }];
    expect(() => parseSpreadsheetGridProjection(projection)).toThrow();
  });

  it("rejects a mismatched cellCount", () => {
    expect(() => parseSpreadsheetGridProjection(validProjection({ cellCount: 3 }))).toThrow();
  });

  it("parses all derived value shapes", () => {
    const projection = parseSpreadsheetGridProjection(validProjection({
      values: {
        "0:0": { type: "blank" },
        "0:1": { type: "number", value: 5 },
        "0:2": { type: "text", value: "x" },
        "0:3": { type: "bool", value: true },
        "0:4": { type: "error", value: { code: "divisionByZero", message: "boom" } },
      },
    }));
    expect(projection.values["0:0"]).toEqual({ type: "blank" });
    expect(projection.values["0:4"]).toEqual({ type: "error", value: { code: "divisionByZero", message: "boom" } });
  });
});

it("rejects malformed data bars, icon sets, scale colors and derived visual indices", async () => {
  const { parseVisualPredicate, conditionalIcons } = await import("../src/artifact.js");
  const low = { type: "min" }, high = { type: "max" };
  const bar = { color:"#248b87", low, high, minLength:10, maxLength:90, showValue:true };
  expect(parseVisualPredicate({type:"dataBar",value:bar}).value).toEqual(bar);
  for (const invalid of [{color:"red"},{low:high},{high:low},{minLength:91},{maxLength:101},{showValue:1},
    {low:{type:"percent",value:-1}},{high:{type:"percentile",value:101}},{high:{type:"num",value:NaN}}]) {
    expect(()=>parseVisualPredicate({type:"dataBar",value:{...bar,...invalid}})).toThrow();
  }
  for (const icons of conditionalIcons) {
    const thresholds = Array.from({length:Number(icons[0])}, (_,i)=>({threshold:{type:"percent",value:i*20},exclusive:false}));
    const icon = {type:"iconSet",value:{icons,thresholds,reverse:true,showValue:false}};
    expect(parseVisualPredicate(icon)).toEqual(icon);
    thresholds.pop();
    expect(()=>parseVisualPredicate(icon)).toThrow();
  }
  const scale = {type:"colorScale",value:{min:bar.color,max:"#fffdf0",middle:{color:"#000000",threshold:{type:"num",value:0}}}};
  expect(parseVisualPredicate(scale)).toEqual(scale);
  scale.value.middle.color = "transparent";
  expect(()=>parseVisualPredicate(scale)).toThrow();
  for (const invalid of [{conditionalIcons:{"0:0":-1}},{conditionalIcons:{"0:0":1.5}},{conditionalIcons:{"0:0":5}},
    {conditionalBars:{"0:0":1.01}},{conditionalScaleRatios:{"0:0":-0.1}}]) {
    expect(()=>parseSpreadsheetGridProjection(validProjection(invalid))).toThrow();
  }
});

it("校验有效颜色的通道类型和投影坐标",()=>{
  const paint={fillColor:"#123456",fontColor:null};
  const read=(key:string,v:unknown)=>parseSpreadsheetGridProjection(validProjection({conditionalColors:{[key]:v}}));
  expect(read("0:0",paint).conditionalColors).toEqual({"0:0":paint});
  for (const key of ["00:0","0:0:0","10:0","-1:0","0:5"]) expect(()=>read(key,paint)).toThrow();
  expect(()=>read("0:0",{...paint,fontColor:12})).toThrow();
});

it("validates the final displayed icon against its own set",()=>{
  const parse=(icons:string,index:number)=>parseSpreadsheetGridProjection(validProjection({
    conditionalColors:{"1:2":{fillColor:null,fontColor:"#111111",icon:{icons,index}}}
  })).conditionalColors?.["1:2"].icon;
  expect(parse("5Rating",4)).toEqual({icons:"5Rating",index:4});
  for (const n of [-1,0.5,3]) expect(()=>parse("3Flags",n)).toThrow();
  expect(()=>parse("5Unknown",1)).toThrow();
});
