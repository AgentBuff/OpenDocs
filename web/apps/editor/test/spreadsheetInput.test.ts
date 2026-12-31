import { expect, it } from "vitest";
import type { CellModel, DataValidationRule } from "@open-office/schema/artifact";
import { EMPTY_CELL_STYLE, parseSpreadsheetClipboard } from "@open-office/spreadsheet-ui";
import { externalPaste, inputLiteral } from "../src/spreadsheet/spreadsheetInput.js";

const raw = (text: string) => parseSpreadsheetClipboard(text, { asText: true })!;
const area = {startRow:1, endRow:1, startColumn:2, endColumn:4};
const row = {wholeRow:true};
const number: DataValidationRule = {id:"n",range:area,allowBlank:false,errorMessage:null,
  kind:{type:"wholeNumber",value:{min:0,max:10000}}};
const list: DataValidationRule = {...number,kind:{type:"list",value:["003","=1","FALSE"]}};
const textStyle = {...EMPTY_CELL_STYLE,numberFormat:"@"};
const formatted = (r:number,c:number):CellModel => ({row:r,column:c,attrs:{},style:textStyle});

it("编号、手机号、金额、文本、数字验证与下拉列表各按目标规则写入", () => {
  for (const label of ["003","=1","FALSE"]) expect(inputLiteral(label,null,row,[list])).toBe(label);
  for (const value of ["003","=1","13800001111","123456789012345678","TRUE","1E7"]) {
    expect(inputLiteral(value,"@",undefined,[])).toBe(value);
  }
  expect(inputLiteral("003",null,row,[number])).toBe(3);
  expect(inputLiteral("123456789012345678",null,row,[number])).toBe("123456789012345678");
  expect(inputLiteral("56.5",null,row,[])).toBe(56.5);
  expect(inputLiteral("56.5",null,{},[])).toBe("56.5");
  expect(inputLiteral("13800001111",null,row,[])).toBe("13800001111");
  expect(inputLiteral("=SUM(A1:B1)",null,row,[])).toBeUndefined();
});
it("对同一来源分别按普通、文本、数字验证列处理，样式空格不丢失，保留原输入", () => {
  const source = raw("001\t\t=1+2");
  const cells = (rules: DataValidationRule[]) => externalPaste(source,area,"all",rules,formatted,
    ()=>row,()=>true).cells;
  expect(cells([]).map(c=>c.value)).toEqual(["001",undefined,"=1+2"]);
  expect(cells([]).every(c=>c.style?.numberFormat==="@")).toBe(true);
  expect(cells([number])[0].value).toEqual(1);
  expect(cells([number])[2].formula).toBe("=1+2");
  expect(source.cells.map(c=>c.value)).toEqual(["001","=1+2"]);
});
it("外部仅粘贴数值时保留等号原文，仅格式时拒绝清除目标格式", () => {
  const source = raw("=1+2");
  expect(externalPaste(source,area,"values",[],()=>null,()=>row,undefined).cells[0].value).toBe("=1+2");
  expect(()=>externalPaste(source,area,"formats",[],()=>null,()=>row,undefined)).toThrow(/只有文本/);
});
it("整行隐私逐格检查绝对目标地址，指定隐私列拒绝公式，拒绝不改变原始输入", () => {
  const source = raw("42\t=C2\t=D3");
  expect(()=>externalPaste(source,area,"all",[],()=>null,()=>row,
    (r,c,fx)=>r===1 && c===3 && fx==="=C2")).toThrow(/E2.*本行公式/);
  expect(()=>externalPaste(source,area,"all",[],()=>null,c=>c===3?{}:undefined,undefined)).toThrow(/D2.*隐私列/);
  expect(source.cells.map(c=>c.value)).toEqual(["42","=C2","=D3"]);
});
