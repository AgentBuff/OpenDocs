import { describe,expect,it } from "vitest";
import type { FilterPredicate } from "@open-office/schema/artifact";
import { parseFilterViews } from "../src/api.js";
import { describeSavedFilterView } from "../src/spreadsheet/SavedFilterViews.js";

const range={startColumn:1,endColumn:2,startRow:0,endRow:8};
const column={column:1,predicate:{type:"values",value:["01",0,true,null]}};
const view={name:"测试",version:"abc",spec:{range,columns:[column]}};
const parse=(item:unknown)=>parseFilterViews({revision:6,views:[item]});

describe("个人筛选视图网络边界",()=>{
  it("保留类型和失效状态",()=>{
    expect(parse(view).views).toEqual([view]);
    expect(parse({...view,spec:null}).views[0].spec).toBeNull();
  });
  it("拒绝越界、重复、非标量及无版本的响应",()=>{
    for (const columns of [[],[column,column],[{...column,column:3}],
      [{...column,predicate:{type:"values",value:[{}]}}]]) {
      expect(()=>parse({...view,spec:{range,columns}})).toThrow();
    }
    expect(()=>parse({...view,version:""})).toThrow();
    expect(()=>parseFilterViews({revision:4,views:[view,view]})).toThrow();
    expect(()=>parseFilterViews({revision:0,views:[view]})).toThrow();
  });
});

it("可以只保存排序，也可以组合筛选，排序列必须属于视图",()=>{
  const sort={column:2,direction:"ascending"};
  for (const columns of [[],[column]]) {
    const item={...view,spec:{range,columns,sort}};
    expect(parse(item).views).toEqual([item]);
  }
  for (const invalid of [{...sort,column:0},{...sort,column:3},{...sort,column:1.5},{...sort,direction:"other"}]) {
    expect(()=>parse({...view,spec:{...view.spec,sort:invalid}})).toThrow();
  }
});

it("个人多级排序逐列核对类型、优先级、范围和排序依据",()=>{
  const key={column:2,direction:"descending"};
  const thenBy=[{column:1,direction:"ascending"}];
  const criteria=[{type:"custom",values:["高","低"]},{type:"fontColor",color:"#f00"}];
  const sort={...key,thenBy,criteria};
  const item={...view,spec:{...view.spec,sort}};
  expect(parse(item).views).toEqual([item]);
  const repeated={...view,spec:{...view.spec,sort:{...sort,thenBy:[key]}}};
  expect(parse(repeated).views).toEqual([repeated]);
  for (const bad of [{thenBy:[key],criteria:[{type:"values"},{type:"pinyin"}]},
    {thenBy:[key],criteria:[{type:"fontColor",color:"#FF0000"},criteria[1]]},
    {thenBy:[{...key,column:0}]},{thenBy:thenBy.concat(thenBy)},
    {thenBy:"A"},{criteria:criteria.slice(1)},{criteria:[{type:"pinyin"},{type:"custom",values:["中"," 中 "]}]},
    {criteria:[{type:"new"},{type:"values"}]},{criteria:[{type:"fillColor",color:1},{type:"values"}]}]) {
    expect(()=>parse({...view,spec:{...view.spec,sort:{...sort,...bad}}})).toThrow();
  }
});

it("所有 16 种筛选谓词均可通过网络边界校验并生成可读中文摘要",()=>{
  const predicates: FilterPredicate[] = [
    { type: "values", value: ["甲", 1, null] },
    { type: "contains", value: "研发" },
    { type: "notContains", value: "外包" },
    { type: "equals", value: 100 },
    { type: "notEquals", value: "待定" },
    { type: "startsWith", value: "华东" },
    { type: "endsWith", value: "部" },
    { type: "greaterThan", value: 10 },
    { type: "greaterThanOrEqual", value: 20 },
    { type: "lessThan", value: 50 },
    { type: "lessThanOrEqual", value: 40 },
    { type: "between", value: { min: 10, max: 50 } },
    { type: "isBlank" },
    { type: "isNotBlank" },
    { type: "fillColor", value: "#136b37" },
    { type: "fillColor", value: null },
    { type: "fontColor", value: "#244cef" },
    { type: "fontColor", value: null },
  ];
  for (const predicate of predicates) {
    const spec = { range, columns: [{ column: 1, predicate }] };
    const parsed = parse({ ...view, spec }).views[0].spec!;
    expect(parsed).toEqual(spec);
    const summary = describeSavedFilterView(parsed);
    expect(summary).toContain("B1:C9");
    expect(summary).toContain("B 列");
    expect(summary).not.toContain("undefined");
  }
});

it("图标条件按图标集和编号区分，保留无图标并拒绝重复优先级",()=>{
  const key={column:1,direction:"descending"};
  const up={icons:"3Arrows",index:2};
  const item=(target:unknown,second:unknown)=>{
    const sort={...key,thenBy:[key],criteria:[{type:"icon",icon:up},{type:"icon",icon:second}]};
    return {...view,spec:{range,columns:[{column:2,predicate:{type:"icon",value:target}}],sort}};
  };
  for (const v of [item(up,null),item(null,{icons:"3Flags",index:2})]) expect(parse(v).views).toEqual([v]);
  for (const v of [item(up,up),item({...up,index:3},null),item(null,{...up,icons:"other"}),item(undefined,null)]) {
    expect(()=>parse(v)).toThrow();
  }
});
