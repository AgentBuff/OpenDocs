import {describe,it,expect} from "vitest";
import type {DataValidationRule, ValidationOperator} from "@open-office/schema/artifact";
import {parseFilterViews} from "../src/api.js";
import {inputLiteral} from "../src/spreadsheet/spreadsheetInput.js";
import {condition, conditionFields} from "../src/spreadsheet/filterConditions.js";
import {allowedDay, dateChoices, seekDay} from "../src/spreadsheet/validationDays.js";
import {fieldsFor, operators, validationKind, validationHint} from "../src/spreadsheet/spreadsheetValidation.js";

function rule(kind: DataValidationRule["kind"]):DataValidationRule {
  return {id:"v",kind,range:{startRow:1,endRow:3,startColumn:0,endColumn:0},allowBlank:true,errorMessage:null};
}

describe("数据验证扩展",()=>{
  it("唯一值、引用区域和长度的单边上下限可编辑，表内编号按原文输入",()=>{
    for (const kind of [
      {type:"unique"}, {type:"listRange",value:"='表 A'!$D$2:$D$12"},
      {type:"textLength",value:{min:2}}, {type:"textLength",value:{max:12}},
      {type:"textLength",value:{operator:"equal",min:0}},
    ] satisfies DataValidationRule["kind"][]) {
      const item=rule(kind);
      expect(validationKind(fieldsFor(item))).toEqual(kind);
      expect(validationHint(item)).not.toContain("undefined");
    }
    const length=rule({type:"textLength",value:{min:3,max:4}});
    expect(inputLiteral("001",null,undefined,[length])).toBe("001");
    expect(inputLiteral("=1",null,undefined,[length])).toBeUndefined();
    expect(inputLiteral("11",null,undefined,[length,rule({type:"wholeNumber",value:{min:0,max:250}})])).toBe(11);
    for (const first of ["1.5","-4","5","9999999999999"]) expect(()=>validationKind({...fieldsFor(length),first})).toThrow();
  });
  it("所有比较条件均可重开并保存，日期沿用 1904 工作簿的纪元",()=>{
    for (const key of Object.keys(operators) as ValidationOperator[]) {
      const op=key==="between" ? {} : {operator:key};
      const max=key==="between" || key==="notBetween" ? 8 : 4;
      for (const kind of [
        {type:"date",value:{min_serial:4,max_serial:max,...op}},
        {type:"wholeNumber",value:{min:4,max,...op}},
        {type:"decimal",value:{min:4,max,...op}},
      ] satisfies DataValidationRule["kind"][]) {
        const input=fieldsFor(rule(kind),"excel1904");
        expect(validationKind(input,"excel1904")).toEqual(kind);
      }
    }
  });
  it("日历只允许交集中的真实日期，方向键越过排除区间",()=>{
    const {allowed}=dateChoices([
      {min_serial:0,max_serial:9},{min_serial:2,max_serial:5,operator:"notBetween"},
      {min_serial:8,max_serial:8,operator:"notEqual"},
    ],1462);
    expect(allowed).toEqual([[1462,1463],[1468,1469],[1471,1471]]);
    expect(allowedDay(allowed,1465)).toBe(false);
    expect(seekDay(allowed,1464,1)).toBe(1468);
    expect(seekDay(allowed,1467,-1)).toBe(1463);
    expect(dateChoices([{min_serial:60,max_serial:60,operator:"equal"}],0).allowed).toEqual([]);
    expect(dateChoices([{min_serial:1.5,max_serial:1.5,operator:"lessThan"}],0).allowed).toEqual([[1,1]]);
  });
});
describe("个人筛选和共享筛选条件",()=>{
  it("类型、空值、颜色、区间与文本匹配保持一致",()=>{
    const range={startRow:1,endRow:7,startColumn:1,endColumn:3};
    for (const p of [condition("isBlank",""),condition("isNotBlank",""),condition("notContains","华东"),
      condition("between","1","6.5"),condition("equals","'12"),condition("equals","001"),
      condition("notEquals","true"),condition("fontColor",""),condition("fillColor","#00ff00")]) {
      const draft=conditionFields(p);
      if (draft.type==="values") throw Error("条件丢失");
      expect(condition(draft.type,draft.first,draft.second)).toEqual(p);
      const spec={range,columns:[{column:1,predicate:p}]};
      expect(parseFilterViews({revision:1,views:[{name:"我",version:"a",spec}]}).views[0].spec).toEqual(spec);
    }
    expect(condition("between","4","3")).toBeUndefined();
    expect(condition("greaterThan","NaN")).toBeUndefined();
    expect(condition("equals","001")).toEqual({type:"equals",value:"001"});
  });
});
