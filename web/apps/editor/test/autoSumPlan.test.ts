import { describe, expect, it } from "vitest";
import type { CellModel, GridRange } from "@open-office/schema/artifact";
import type { SpreadsheetGridProjection } from "@open-office/schema/api";
import { autoSumPlan } from "../src/spreadsheet/autoSumPlan.js";
import { autoFunctions, sumFormula, type AutoFunction } from "@open-office/spreadsheet-ui";

const area=(startRow:number,startColumn:number,endRow=startRow,endColumn=startColumn)=>({startRow,startColumn,endRow,endColumn});
const value=(row:number,column:number,v:unknown)=>({row,column,value:v,attrs:{}} as CellModel);
const base={
  sheetId:"s",revision:3,fn:"SUM" as const,kind:"cells" as const,direction:"auto" as const,
  cells:[value(0,0,3),value(0,1,2),value(1,0,4),value(1,1,0)],media:[],bounds:{rows:1000,columns:26},
  project:async()=>{throw new Error("literal values need no calculation");}
};
const plan=(a:GridRange,extra:Partial<Parameters<typeof autoSumPlan>[0]>={})=>
  autoSumPlan({...base,areas:[a],...extra});
const formulas=async (a:GridRange,extra?:Partial<Parameters<typeof autoSumPlan>[0]>)=>
  (await plan(a,extra)).map(t=>[t.row,t.column,t.formula]);

describe("自动汇总计划",()=>{
  it("横向和纵向数据优先使用选中的尾部空格，零不是空值",async()=>{
    expect(await formulas(area(1,0,1,2))).toEqual([[1,2,"=SUM(A2:B2)"]]);
    expect(await formulas(area(0,1,2,1))).toEqual([[2,1,"=SUM(B1:B2)"]]);
    expect(await formulas(area(0,0,1,1))).toEqual([[2,0,"=SUM(A1:A2)"],[2,1,"=SUM(B1:B2)"]]);
    expect(await formulas(area(0,2,1,2))).toEqual([[0,2,"=SUM(A1:B1)"],[1,2,"=SUM(A2:B2)"]]);
    expect(await formulas(area(2,0,2,1))).toEqual([[2,0,"=SUM(A1:A2)"],[2,1,"=SUM(B1:B2)"]]);
  });
  it("单格优先向上，按行模式改用左侧；遇文本停止",async()=>{
    const cells=[value(0,2,7),value(1,2,"5"),value(2,2,1),value(3,1,4)];
    expect(await formulas(area(3,2),{cells})).toEqual([[3,2,"=SUM(C3:C3)"]]);
    expect(await formulas(area(3,2),{cells,direction:"rows"})).toEqual([[3,2,"=SUM(B4:B4)"]]);
    expect(await formulas(area(3,1),{cells})).toEqual([[4,1,"=SUM(B4:B4)"]]);
    expect(await formulas(area(9,8))).toEqual([]);
  });
  it("选区有文本标签时只对数字列写汇总，整列按最后记录定位",async()=>{
    const cells=[value(0,0,"部门"),value(1,0,"一组"),value(0,1,"人数"),value(1,1,12)];
    expect(await formulas(area(0,0,1,1),{cells})).toEqual([[2,1,"=SUM(B1:B2)"]]);
    expect(await formulas(area(0,1,999,1),{kind:"column",cells})).toEqual([[2,1,"=SUM(B1:B2)"]]);
    expect(await formulas(area(1,0,1,25),{kind:"row",cells})).toEqual([[1,2,"=SUM(A2:B2)"]]);
  });
  it("只有筛选数据区按可见行计算，表头及空白尾行不写入",async()=>{
    const filter=area(0,0,2,1);
    expect(await formulas(filter,{filter,fn:"COUNT"})).toEqual([[3,0,"=SUBTOTAL(102,A2:A3)"],[3,1,"=SUBTOTAL(102,B2:B3)"]]);
    expect(await formulas(area(0,1,999,1),{filter,kind:"column"})).toEqual([[3,1,"=SUBTOTAL(109,B2:B3)"]]);
    expect(await formulas(area(0,0,2,1),{filter:area(0,3,2,4)})).toEqual([[2,0,"=SUM(A1:A2)"],[2,1,"=SUM(B1:B2)"]]);
    for (const fn of Object.keys(autoFunctions) as AutoFunction[]) {
      const code={SUM:109,AVERAGE:101,COUNT:102,MAX:104,MIN:105}[fn];
      expect(sumFormula(area(4,28,1,28),fn,true)).toBe("=SUBTOTAL("+code+",AC2:AC5)");
    }
  });
  it("矩形平均数和计数按原始数据计算，避免重复计算小计",async()=>{
    for (const fn of ["AVERAGE","COUNT"] as const) {
      const plans=await plan(area(0,0,2,2),{fn});
      expect(plans).toHaveLength(5);
      expect(plans.at(-1)?.formula).toBe("="+fn+"(A1:B2)");
    }
  });
  it("空字符串、已有链接、溢出边界、两块选区相互写入时放弃整批",async()=>{
    const a=area(0,0,1,0);
    for (const cell of [value(2,0,""),{...value(2,0,null),attrs:{hyperlink:"https://example.org"}}]) {
      await expect(plan(a,{cells:[...base.cells,cell]})).rejects.toThrow("已有内容");
    }
    await expect(plan(a,{bounds:{rows:2,columns:26}})).rejects.toThrow("添加行或列");
    await expect(plan(a,{areas:[a,area(2,0)]})).rejects.toThrow("重叠");
    await expect(plan(a,{areas:[a,a]})).rejects.toThrow("重叠");
  });
  it("屏幕外的公式通过投影判定数字，投影版本不一致时不写入",async()=>{
    const cells=[{...value(999,0,null),formula:"=1+1"},{...value(1000,0,null),formula:"=2+3"}];
    const seen:number[]=[];
    const options={cells,bounds:{rows:2000,columns:26},project:async({startRow}:GridRange)=>{
      seen.push(startRow);
      return {revision:3,data:{cells:[],values:{[startRow+":0"]:{type:"number",value:2}}} as unknown as SpreadsheetGridProjection};
    }};
    expect(await formulas(area(1001,0),options)).toEqual([[1001,0,"=SUM(A1000:A1001)"]]);
    expect(seen).toEqual([999,1000]);
    await expect(plan(area(1001,0),{...options,revision:4})).rejects.toThrow("已更新");
  });
});
