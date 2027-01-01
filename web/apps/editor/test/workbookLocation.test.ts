import { describe,expect,it } from "vitest";
import { parseSpreadsheetModel } from "@open-office/schema/artifact";
import { workbookLocation } from "../src/spreadsheet/workbookLocation.js";
import { parseSelection } from "../src/spreadsheet/specialSelection.js";

const book=parseSpreadsheetModel({metadata:{},sheets:[
  {id:"s",name:"Sheet 1",cells:[],metadata:{}},
  {id:"t",name:"O'Brien, 华东!区",cells:[],metadata:{}},
  {id:"u",name:"隐藏",cells:[],metadata:{visibility:"hidden"}},
]});
const range={startRow:2,endRow:3,startColumn:1,endColumn:2};
book.metadata.namedRanges=[
  {name:"销售_2",scopeSheetId:null,sheetId:"t",range},
  {name:"Sales",scopeSheetId:null,sheetId:"s",range},
  {name:"Sales",scopeSheetId:"t",sheetId:"t",range:{...range,startRow:0}},
  {name:"停用",scopeSheetId:null,sheetId:"u",range},
];
const find=(ref:string,allowNames=true)=>workbookLocation(book,"s",ref,allowNames);
const resolve=(ref:string,allowNames=true)=>parseSelection(find(ref,allowNames).address,{rows:1000,columns:26});

describe("工作簿地址定位",()=>{
  it("带引号的表名可含标点，后续区域沿用首个目标，也能重复指定",()=>{
    const result=find(" 'O''Brien, 华东!区'!$B$3 : C4，D5、'o''brien, 华东!区'!B:B");
    expect(result.sheet.id).toBe("t");
    expect(result.address).toBe("$B$3 : C4,D5,B:B");
    expect(resolve("sheet 1!C4:B3")).toEqual([range]);
    expect(find("Sheet 1!A1,Sheet 1!D4").sheet.id).toBe("s");
  });
  it("使用指定工作表的局部名称，受限视图不解析名称",()=>{
    expect(find("销售_2").sheet.id).toBe("t");
    expect(find("销售_2,sales").address).toBe("B3:C4,B1:C4");
    expect(find("Sales").address).toBe("B3:C4");
    expect(find("'O''Brien, 华东!区'!SALES").address).toBe("B1:C4");
    expect(()=>resolve("销售_2",false)).toThrow();
    expect(resolve("'O''Brien, 华东!区'!B3:C4",false)).toEqual([range]);
  });
  it("拒绝混合工作表、隐藏目标、残缺引用及超量输入",()=>{
    for (const bad of ["A1,销售_2","隐藏!A1","停用","无此表!A1","''!A1","'Sheet 1!D5","A1,","A1,,B2","!C2","'Sheet 1'!","Sheet 1!!C2"])
      expect(()=>resolve(bad),bad).toThrow();
    expect(resolve(Array(32).fill("B2").join(","))).toHaveLength(32);
    expect(()=>resolve(Array(33).fill("B2").join(","))).toThrow(/32/);
  });
});
