import { describe, expect, it } from "vitest";
import { sortRangeCommand } from "@open-office/spreadsheet-ui";
import type { SheetModel } from "@open-office/schema/artifact";
import { personalSortScope, sortBody, sortScope, sortList, sortPalette } from "../src/spreadsheet/spreadsheetSort.js";

const area = (startRow:number,startColumn:number,endRow=startRow,endColumn=startColumn) =>
  ({startRow,startColumn,endRow,endColumn});
const cell = (row:number,column:number,value:unknown) => ({row,column,value,attrs:{}});
const key = { column:1, direction:"ascending" as const };
const sheet = {cells:[cell(0,0,"组"),cell(0,1,"金额"),cell(1,0,"研发"),cell(1,1,12),cell(2,0,"市场"),cell(2,1,0)],
  metadata:{media:[]}} as unknown as SheetModel;
describe("sort scope",()=>{
  it("isolates the active block even if another table bridges blank rows",()=>{
    const data = {...sheet,cells:[...sheet.cells,cell(3,3,1),cell(4,1,30),cell(0,3,6)]};
    const result = sortScope(data,area(2,1),"cells",key)!;
    expect(result.area).toEqual(area(0,0,2,1));
    expect(sortBody(result.area,result.header)).toEqual(area(1,0,2,1));
    expect(result.labels.get(1)).toBe("金额");
    expect(sortScope(data,area(3,1),"cells",key)).toBeUndefined();
  });
  it("offers adjacent columns without extending the explicit row selection",()=>{
    const result = sortScope(sheet,area(1,1,2,1),"cells",key)!;
    expect(result.area).toEqual(area(1,0,2,1));
    expect(result.original).toEqual(area(1,1,2,1));
    expect(result.confirm).toBe(true);
    expect(result.header).toBe(false);
    expect(sortScope(sheet,area(0,1,999,1),"column",key)?.area).toEqual(area(0,0,2,1));
  });
  it("respects the filter even if focus moved outside it",()=>{
    const filter = area(0,0,2,1);
    const data = {...sheet,metadata:{...sheet.metadata,autoFilter:{range:filter,columns:[]}}};
    expect(sortScope(data,area(12,9),"cells",key,true)).toMatchObject({area:filter,header:true,fixedHeader:true});
  });
  it("asks before sorting all-text columns whose first row may be a title",()=>{
    const data = {...sheet,cells:sheet.cells.map(c=>({...c,value:String(c.value)}))};
    expect(sortScope(data,area(1,1),"cells",key)).toMatchObject({header:false,confirm:true});
  });
});


describe("per-level sort criteria",()=>{
  it("keeps legacy payloads and pairs advanced rules with their keys",()=>{
    const range=area(0,0,4,1);
    const payload={type:"sortRange",sheetId:"sheet",range,keys:[key]};
    expect(sortRangeCommand("sheet",range,[key],[{type:"values"}]).payload).toEqual(payload);
    const criteria=[{type:"custom" as const,values:["三","一","二"]}];
    expect(sortRangeCommand("sheet",range,[key],criteria).payload).toEqual({...payload,criteria});
  });
  it("scopes manual colors to body and column, coalescing equivalent hex styles",()=>{
    const colored=(row:number,column:number,background:string)=>({...cell(row,column,"x"),style:{
      fill:{background,foreground:null},font:{color:"#0aF",family:null,size:null,bold:false,italic:false,underline:false,strikethrough:false},
      numberFormat:null,alignment:null,borders:null,
    }});
    const colors=sortPalette([colored(0,0,"#fff"),colored(1,0,"#abc"),colored(2,0,"#AABBCC"),colored(1,1,"#000"),colored(3,0,"#ccc")],area(1,0,2,0));
    expect(colors.size).toBe(1);
    expect(colors.get(0)).toEqual({fontColor:new Set(["#00aaff"]),fillColor:new Set(["#aabbcc"])});
  });
  it("ignores blank lines and reports duplicates or entries over the limit",()=>{
    expect(sortList(" 重要 \r\n\n 一般\n")).toEqual({values:["重要","一般"],error:""});
    for (const input of [" "," 1\n1 ","好".repeat(129),Array.from({length:257},(_,i)=>String(i)).join("\n")]) {
      expect(sortList(input).error).toBeTruthy();
    }
  });

  it("personalSortScope 锁定表头提取列标签并将越界焦点列收敛到筛选范围内",()=>{
    const spec = { range: area(0, 0, 2, 1), columns: [] };
    const scopeIn = personalSortScope(sheet, spec, 1);
    expect(scopeIn).toMatchObject({
      area: spec.range,
      header: true,
      fixedHeader: true,
      confirm: false,
      key: { column: 1, direction: "ascending" },
    });
    expect(scopeIn.labels.get(0)).toBe("组");
    expect(scopeIn.labels.get(1)).toBe("金额");

    const scopeOut = personalSortScope(sheet, spec, 9);
    expect(scopeOut.key).toEqual({ column: 0, direction: "ascending" });

    const withSort = personalSortScope(sheet, { ...spec, sort: { column: 1, direction: "descending" } }, 0);
    expect(withSort.key).toEqual({ column: 1, direction: "descending" });
  });
});
