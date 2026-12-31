import { expect, it } from "vitest";
import type { SheetModel } from "@open-office/schema/artifact";
import { privacyIssues,privateRowValue } from "../src/spreadsheet/privacyReadiness.js";

const merged={startRow:2,startColumn:1,endRow:3,endColumn:2};
const output={startRow:50,startColumn:3,endRow:65,endColumn:8};
const sheet={
  cells:[{row:8100,column:10,formula:"=1"},{row:0,column:12,formula:"=7"},
    {row:0,column:10,formula:"=4"},{row:0,column:3,formula:null,value:"=1"}],
  metadata:{mergedRanges:[merged],pivots:[{output}]},
} as unknown as SheetModel;

it("整行隐私核对全部内容，包括公开表头与视窗外公式，按行列顺序找首处",()=>{
  expect(privacyIssues(sheet,0,true)).toEqual([
    {kind:"公式",count:3,first:{startRow:0,endRow:0,startColumn:10,endColumn:10}},
    {kind:"合并单元格",count:1,first:merged},
    {kind:"透视表结果",count:1,first:output},
  ]);
});
it("单列隐私只处理该列相交的范围，不把公式样式文本识别成公式",()=>{
  expect(privacyIssues(sheet,0,false)).toEqual([]);
  expect(privacyIssues(sheet,2,false)).toEqual([{kind:"合并单元格",count:1,first:merged}]);
  for(const col of [3,5,8]) expect(privacyIssues(sheet,col,false)).toEqual([{kind:"透视表结果",count:1,first:output}]);
  expect(privacyIssues(sheet,10,false)[0].count).toBe(2);
  expect(privacyIssues(sheet,9,false)).toEqual([]);
});

it("整行允许通过计算引擎检查的公式，单列隐私仍阻止全部公式",()=>{
  const allowed=(r:number,col:number)=>r===0 && col===10;
  expect(privacyIssues(sheet,0,true,allowed)[0]).toMatchObject({kind:"公式",count:2,first:{startRow:0,startColumn:12}});
  expect(privacyIssues(sheet,10,false,allowed)[0].count).toBe(2);
});
it("整行普通数字参与统计，含前导零、长号码和文本格式按原文保留",()=>{
  for(const s of ["0","10","-20.05","+8","0.12"]) expect(privateRowValue(s)).toBe(Number(s));
  for(const s of ["0012","012.5","13812345678","123456789123456789","1200000000.123456","1E4","TRUE"]) expect(privateRowValue(s)).toBe(s);
  expect(privateRowValue("520","@")).toBe("520");
});
