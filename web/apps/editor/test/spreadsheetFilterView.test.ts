import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import type { SpreadsheetGridProjection } from "@open-office/schema/api";
import type { CellModel, FilterPredicate, SheetModel } from "@open-office/schema/artifact";
import { initSync } from "../../../packages/artifact-engine/wasm/oo_artifact_wasm.js";
import { FilteredRows, spreadsheetRowMetrics } from "../src/spreadsheet/row-metrics.js";
import {
  changedFilter,
  collectFilterStyles,
  describeFilterPredicate,
  describeFilterSpec,
  filterItems,
  filterCells,
  inferredFilter,
  normalizeFilterColor,
  projectedRows,
  splitProjection,
} from "../src/spreadsheet/spreadsheetFilterView.js";
import { visibleGridCells } from "@open-office/spreadsheet-ui";

initSync({
  module: readFileSync(
    resolve(dirname(fileURLToPath(import.meta.url)), "../../../packages/artifact-engine/wasm/oo_artifact_wasm_bg.wasm"),
  ),
});

const range = { startRow: 0, endRow: 999999, startColumn: 0, endColumn: 1 };
describe("个人筛选", () => {
  it("数组从筛选区左上方跨第 1000 行和第 200 列展开，筛选只取指定列且不重复", async () => {
    const formula = "=SEQUENCE(2,2)";
    const source: CellModel[] = [{row:999,column:199,formula,attrs:{},value:null}];
    const visited = new Set<string>();
    const entries = await filterCells("s",source,{startRow:999,endRow:999999,startColumn:200,endColumn:200},
      new Set([200]), async ({startRow,startColumn})=>{
        const row = startRow || 999, column = startColumn || 199;
        const key = row+":"+column;
        expect(visited.has(key)).toBe(false);
        visited.add(key);
        return {revision:3,data:{
          cells:[{address:{row,column,sheetId:"s"},attrs:{},...(startRow||startColumn
            ? {spillAnchor:{row:999,column:199}} : {formula})}],
          spillExtent:{rows:1001,columns:201},
          values:{[key]:{type:"number",value:1+(row-999)*2+column-199}},
        } as unknown as SpreadsheetGridProjection};
      },()=>false);
    expect(visited.size).toBe(4);
    expect(entries).toEqual([[999,200,2],[1000,200,4]]);
  });
  it("保留类型，不将数字、布尔值、空白与同名文本合并", () => {
    const items = filterItems([[0,0,"标题"], [1,0,1],[2,0,"1"],[3,0,true],[4,0,"true"],[5,0,1],[6,0,"（空白）"]],range);
    expect(items).toHaveLength(6);
    expect(new Set(items.map(i=>i.label)).size).toBe(6);
    expect(items.find(i=>i.raw===1)?.count).toBe(2);
    expect(items.at(-1)).toMatchObject({raw:null,count:999993});
  });
  it("修改和清除个人条件不会覆盖共享条件或其他列", () => {
    const shared = { range, columns:[{ column:1, predicate:{type:"contains" as const,value:"东"} }] };
    const next = changedFilter(shared,0,{type:"values",value:[null,1]});
    expect(next.columns.map(c=>c.column)).toEqual([0,1]);
    expect(shared.columns).toHaveLength(1);
    expect(changedFilter(next,0,null)).toEqual(shared);
    expect(inferredFilter([],range)).toEqual({range,columns:[]});
    expect(inferredFilter([],null)).toBeUndefined();
  });
  it("跳过长区间，包含冻结表头，避开已隐藏的手动行高", () => {
    const rows = new FilteredRows([[1,999998]]);
    const layout = [{row:1,height:240,hidden:false},{row:999998,height:null,hidden:true},{row:999999,height:60,hidden:false}];
    const metrics = spreadsheetRowMetrics(1000000,[],layout,rows);
    expect(metrics.top(999999)).toBe(28);
    expect(metrics.rowAt(28)).toBe(999999);
    expect(metrics.height(999999)).toBe(80);
    expect(metrics.top(1000000)).toBe(108);
    expect(rows.skip(999997,-1)).toBe(0);
    expect(rows.skip(1)).toBe(999998);
    expect(visibleGridCells(range,[],r=>rows.skip(r)).map(c=>c.row)).toEqual([0,0,999998,999998,999999,999999]);
    const parts = splitProjection({...range,sheetId:"x",endColumn:201,endRow:1000000},rows);
    expect(parts.map(p=>[p.startRow,p.endRow,p.startColumn,p.endColumn])).toEqual([
      [0,1000,0,200],[0,1000,200,201],[999998,1000000,0,200],[999998,1000000,200,201],
    ]);
  });
  it("保留编辑行不更改筛选结果，编辑结束恢复", () => {
    const rows = new FilteredRows([[1,99],[100,110]]);
    const kept = rows.keeping(50);
    expect(kept.skip(2)).toBe(50);
    expect(kept.skip(88,-1)).toBe(50);
    expect(kept.before(109)).toBe(106);
    expect(kept.size).toBe(rows.size-1);
    expect(rows.has(50)).toBe(true);
    expect(rows.keeping(99)).toBe(rows);
  });

  it("中文摘要覆盖全部 16 种筛选谓词与组合视图", () => {
    const cases: [FilterPredicate, string][] = [
      [{ type: "values", value: ["研发"] }, "按值：研发"],
      [{ type: "values", value: ["研发", "运营"] }, "按值：研发、运营"],
      [{ type: "values", value: ["a", "b", "c"] }, "已选 3 项"],
      [{ type: "contains", value: "foo" }, '包含 "foo"'],
      [{ type: "notContains", value: "foo" }, '不包含 "foo"'],
      [{ type: "equals", value: 10 }, "等于 10"],
      [{ type: "notEquals", value: "已取消" }, '不等于 "已取消"'],
      [{ type: "startsWith", value: "华" }, '开头是 "华"'],
      [{ type: "endsWith", value: "区" }, '结尾是 "区"'],
      [{ type: "greaterThan", value: 5 }, "大于 5"],
      [{ type: "greaterThanOrEqual", value: 10 }, "大于等于 10"],
      [{ type: "lessThan", value: 20 }, "小于 20"],
      [{ type: "lessThanOrEqual", value: 15 }, "小于等于 15"],
      [{ type: "between", value: { min: 1, max: 10 } }, "介于 1 ~ 10"],
      [{ type: "isBlank" }, "为空"],
      [{ type: "isNotBlank" }, "非空"],
      [{ type: "fillColor", value: "#F30" }, "按填充色 #ff3300"],
      [{ type: "fillColor", value: null }, "按填充色（无填充）"],
      [{ type: "fontColor", value: "#244CEF" }, "按字体色 #244cef"],
      [{ type: "fontColor", value: null }, "按字体色（自动字体色）"],
    ];
    for (const [predicate, expected] of cases) {
      expect(describeFilterPredicate(predicate)).toBe(expected);
    }
    const spec = {
      range: { startRow: 0, endRow: 10, startColumn: 0, endColumn: 2 },
      columns: [
        { column: 0, predicate: { type: "contains" as const, value: "东" } },
        { column: 1, predicate: { type: "between" as const, value: { min: 1, max: 10 } } },
      ],
      sort: { column: 1, direction: "descending" as const },
    };
    expect(describeFilterSpec(spec, { includeRange: true })).toBe(
      'A1:C11 · A 列包含 "东"、B 列介于 1 ~ 10 · B 列降序',
    );
    expect(describeFilterSpec(spec, { compact: true })).toBe(
      'A 列包含 "东" 等 2 列条件 · B 列降序',
    );
  });

  it("normalizeFilterColor 与 collectFilterStyles 正确规范颜色并跳过表头", () => {
    expect(normalizeFilterColor(" #AbC ")).toBe("#aabbcc");
    expect(normalizeFilterColor("")).toBeNull();
    expect(normalizeFilterColor(null)).toBeNull();

    const styled = (row: number, column: number, bg: string | null, fg: string | null): CellModel => ({
      row,
      column,
      value: "x",
      attrs: {},
      style: {
        fill: bg ? { background: bg, foreground: null } : null,
        font: fg
          ? { color: fg, family: null, size: null, bold: false, italic: false, underline: false, strikethrough: false }
          : null,
        numberFormat: null,
        alignment: null,
        borders: null,
      },
    });
    const cells = [styled(0, 0, "#ff00ff", null), styled(1, 0, "#136b37", null), styled(2, 0, null, "#244cef")];
    expect(collectFilterStyles(cells, { startRow: 0, endRow: 3, startColumn: 0, endColumn: 0 }, new Set([0]))).toEqual([
      [1, 0, "#136b37", null],
      [2, 0, null, "#244cef"],
    ]);
    // 1-row range includes row 0 as data row
    expect(collectFilterStyles(cells, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, new Set([0]))).toEqual([
      [0, 0, "#ff00ff", null],
    ]);
  });

  it("projectedRows 传递单元格样式到 WASM 并支持颜色/条件筛选且保留表头", async () => {
    const styled = (row: number, value: unknown, bg?: string, fg?: string): CellModel => ({
      row,
      column: 0,
      value,
      attrs: {},
      ...(bg || fg
        ? {
            style: {
              fill: bg ? { background: bg, foreground: null } : null,
              font: fg
                ? { color: fg, family: null, size: null, bold: false, italic: false, underline: false, strikethrough: false }
                : null,
              numberFormat: null,
              alignment: null,
              borders: null,
            },
          }
        : {}),
    });
    const sheet = {
      id: "s1",
      name: "Sheet1",
      cells: [
        styled(0, "金额", "#ff00ff", "#111111"),
        styled(1, 5, "#f30"),
        styled(2, 15, "#FF3300", "#244cef"),
        styled(3, 25),
        styled(4, null, "#f30"),
      ],
      metadata: { media: [], mergedRanges: [] },
    } as unknown as SheetModel;
    const scope = { startRow: 0, endRow: 4, startColumn: 0, endColumn: 0 };
    const noopProject = async () => {
      throw new Error("should not project without formulas");
    };

    // fillColor hex match (coalesces #f30 & #FF3300, preserves header row 0, includes blank row 4 with fill)
    const fillHit = await projectedRows(
      sheet,
      { range: scope, columns: [{ column: 0, predicate: { type: "fillColor", value: "#ff3300" } }] },
      noopProject,
      () => false,
      false,
    );
    expect([0, 1, 2, 3, 4].filter(r => !fillHit.rows.has(r))).toEqual([0, 1, 2, 4]);

    // fillColor: null (无填充)
    const noFill = await projectedRows(
      sheet,
      { range: scope, columns: [{ column: 0, predicate: { type: "fillColor", value: null } }] },
      noopProject,
      () => false,
      false,
    );
    expect([0, 1, 2, 3, 4].filter(r => !noFill.rows.has(r))).toEqual([0, 3]);

    // fontColor match
    const fontHit = await projectedRows(
      sheet,
      { range: scope, columns: [{ column: 0, predicate: { type: "fontColor", value: "#244cef" } }] },
      noopProject,
      () => false,
      false,
    );
    expect([0, 1, 2, 3, 4].filter(r => !fontHit.rows.has(r))).toEqual([0, 2]);

    // between & isBlank & isNotBlank all preserve header row 0
    const betweenHit = await projectedRows(
      sheet,
      { range: scope, columns: [{ column: 0, predicate: { type: "between", value: { min: 10, max: 30 } } }] },
      noopProject,
      () => false,
      false,
    );
    expect([0, 1, 2, 3, 4].filter(r => !betweenHit.rows.has(r))).toEqual([0, 2, 3]);

    const blankHit = await projectedRows(
      sheet,
      { range: scope, columns: [{ column: 0, predicate: { type: "isBlank" } }] },
      noopProject,
      () => false,
      false,
    );
    expect([0, 1, 2, 3, 4].filter(r => !blankHit.rows.has(r))).toEqual([0, 4]);

    const nonBlankHit = await projectedRows(
      sheet,
      { range: scope, columns: [{ column: 0, predicate: { type: "isNotBlank" } }] },
      noopProject,
      () => false,
      false,
    );
    expect([0, 1, 2, 3, 4].filter(r => !nonBlankHit.rows.has(r))).toEqual([0, 1, 2, 3]);

    // greaterThanOrEqual / lessThanOrEqual preserve header row 0
    const gteHit = await projectedRows(
      sheet,
      { range: scope, columns: [{ column: 0, predicate: { type: "greaterThanOrEqual", value: 15 } }] },
      noopProject,
      () => false,
      false,
    );
    expect([0, 1, 2, 3, 4].filter(r => !gteHit.rows.has(r))).toEqual([0, 2, 3]);

    const lteHit = await projectedRows(
      sheet,
      { range: scope, columns: [{ column: 0, predicate: { type: "lessThanOrEqual", value: 15 } }] },
      noopProject,
      () => false,
      false,
    );
    expect([0, 1, 2, 3, 4].filter(r => !lteHit.rows.has(r))).toEqual([0, 1, 2]);
  });
});

it("色阶按需分窗，跳过不相关列与数据条，检测跨版本并响应取消", async()=>{
  const {readColors,colorEntries}=await import("../src/spreadsheet/effectiveColors.js");
  const {parseSpreadsheetGridProjection}=await import("@open-office/schema/api");
  const requests:number[][]=[];
  const style={fill:null,font:null,numberFormat:null,borders:null,alignment:null};
  const scale={id:"test",style,range:{...range,startRow:998,endRow:1001,endColumn:0},
    predicate:{type:"colorScale" as const,value:{min:"#fff",max:"#eee"}}};
  const formats=[scale,{...scale,id:"overlap",range:{...scale.range,startRow:999,endRow:1005}},
    {...scale,id:"other",range:{...range,startColumn:1}},
    {...scale,id:"bars",range,predicate:{type:"dataBar" as const,value:{color:"#0000ff",minLength:10,maxLength:90,
      low:{type:"min" as const},high:{type:"max" as const},showValue:true}}}];
  let stale=false;
  const source={sheetId:"s",formats,project:async(request:import("@open-office/schema/api").SpreadsheetProjectionRequest)=>{
    const {startRow,endRow}=request;
    requests.push([startRow,endRow]);
    return { revision:stale?requests.length:1,data:parseSpreadsheetGridProjection({
      ...request,cells:[],values:{},cellCount:0,sparse:true,
      conditionalColors:{[startRow+":0"]:{fillColor:"#ffaa22",fontColor:null}}
    })};
  }};
  const columns=new Set([0]);
  const overrides=await readColors(source,range,columns,()=>false);
  expect(requests).toEqual([[998,1000],[1000,1006]]);
  const manual:CellModel={row:998,column:0,attrs:{},value:"x",style:{...style,
    font:{color:"#dd0000",family:null,size:null,bold:false,italic:false,underline:false,strikethrough:false}}};
  expect(colorEntries([manual],range,columns,overrides)).toEqual([[998,0,"#ffaa22","#dd0000"],[1000,0,"#ffaa22",null]]);
  stale=true;
  await expect(readColors(source,range,columns,()=>false)).rejects.toThrow("工作簿已更新");
  requests.length=0;
  await readColors(source,range,columns,()=>requests.length===1);
  expect(requests).toEqual([[998,1000]]);
});
