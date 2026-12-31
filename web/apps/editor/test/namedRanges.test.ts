import { describe, expect, it } from "vitest";
import { editNamedRangeCommand } from "@open-office/spreadsheet-ui";
import { matchingName, namedAddress, nameIssue, visibleNames } from "../src/spreadsheet/namedRanges.js";

const global = {name:"Sales",sheetId:"s",scopeSheetId:null,range:namedAddress("B1:B4")!};
const local = {...global,name:"sales",scopeSheetId:"t",range:namedAddress("A1")!};

describe("工作表名称框",()=>{
  it("区分局部名称及工作簿名称，并保留前一份完整定义",()=>{
    const names=[global,local];
    expect(matchingName(visibleNames(names,"s"),"SALES")).toBe(global);
    expect(matchingName(visibleNames(names,"t"),"Sales")).toBe(local);
    expect(nameIssue("SALES",null,names)).toContain("同名");
    expect(nameIssue("SALES",null,names,global)).toBe("");
    expect(editNamedRangeCommand(local,null)).toEqual({typeId:"spreadsheet.editNamedRange",payload:{type:"editNamedRange",before:local,after:null}});
  });
  it("限定地址边界，拒绝含保留字或地址歧义的名称",()=>{
    expect(namedAddress("$B$4 : A1")).toEqual({startRow:0,startColumn:0,endRow:3,endColumn:1});
    for (const input of ["XFE1","A0","A1:C2:A3","A1048577","=Sheet!B2"]) expect(namedAddress(input)).toBeUndefined();
    for (const name of ["销售额","市场_2","Stock.Q4","_金额"]) expect(nameIssue(name,null,[])).toBe("");
    for (const name of ["R","C","true","A2","R3C2","3号","名称 一","_xlnm.Test","字".repeat(256)]) expect(nameIssue(name,null,[])).toBeTruthy();
  });
});
