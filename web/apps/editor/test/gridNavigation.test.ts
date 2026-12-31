import { describe, expect, it } from "vitest";
import type { GridRange, SheetModel } from "@open-office/schema/artifact";
import { activeCell, selectionRange } from "@open-office/spreadsheet-ui";
import { gridNavigation, extendSelection, selectionTip } from "../src/spreadsheet/gridNavigation.js";
import { PersonalOrder } from "../src/spreadsheet/personalOrder.js";
import { FilteredRows } from "../src/spreadsheet/row-metrics.js";

const point = (row:number,column=0) => ({row,column});
const bounds = {rows:1_048_576,columns:16_384};
const full = {startRow:0,startColumn:0,endRow:bounds.rows-1,endColumn:bounds.columns-1};
const readable = () => true;
const sheet = (points:ReturnType<typeof point>[],merges:GridRange[]=[]) => ({
  id:"main",name:"表格",cells:points.map(p=>({...p,attrs:{},value:0})),
  metadata:{mergedRanges:merges,rowLayout:[],media:[]},
} as unknown as SheetModel);

describe("键盘导航",()=>{
  it("百万行按稀疏数据跳转，普通移动不建立数据索引",()=>{
    let checked=0;
    const {travel}=gridNavigation({sheet:sheet([point(0),point(999999),point(1000000)]),bounds,
      readable:()=>{checked++;return true;}});
    expect(travel(point(0),"down")).toEqual(point(1));
    expect(checked).toBe(0);
    expect(travel(point(0),"down",true)).toEqual(point(999999));
    expect(travel(point(999999),"down",true)).toEqual(point(1000000));
    expect(travel(point(1000000),"down",true)).toEqual(point(1048575));
    expect(travel(point(1048575),"up",true)).toEqual(point(1000000));
    expect(checked).toBe(3);
  });

  it("按可见位置处理手动隐藏、筛选和折叠，起止跳转不落在折叠列",()=>{
    const s=sheet([point(0,3),point(1000000,3),point(1000001,3)]);
    s.metadata.rowLayout=[{row:1,hidden:true,height:null}];
    s.metadata.rowGroups=[{start:2,end:4,collapsed:true}];
    s.metadata.columnGroups=[{start:0,end:2,collapsed:true},{start:10,end:16383,collapsed:true}];
    const {travel}=gridNavigation({bounds,sheet:s,readable,filtered:new FilteredRows([[5,1000000]])});
    expect(travel(point(0,3),"down")).toEqual(point(1000000,3));
    expect(travel(point(1000001,3),"up",true)).toEqual(point(0,3));
    expect(travel(point(7,4),"home",true)).toEqual(point(0,3));
    expect(travel(point(0,5),"end")).toEqual(point(0,9));
    expect(travel(point(0,5),"pageDown")).toEqual(point(1000019,5));
  });

  it("顺序使用显示行，读写坐标都返回原行号",()=>{
    const order = new PersonalOrder([1,2,3],[3,1,2]);
    const {travel,cycle}=gridNavigation({bounds,order,sheet:sheet([point(0),point(3),point(1)]),readable});
    expect(travel(point(0),"down")).toEqual(point(3));
    expect(travel(point(0),"down",true)).toEqual(point(1));
    expect(travel(point(1),"up")).toEqual(point(3));
    expect(cycle(point(3),full,false,false)).toEqual(point(1));
    expect(cycle(point(3),full,false,true)).toEqual(point(0));
  });

  it("受限、仅格式、可读空公式及虚拟单元格分开处理",()=>{
    const s=sheet([point(0),point(1),point(2),point(7,4),point(22,16)]);
    s.cells[1]={...s.cells[1],value:null,formula:'=IF(1,"",0)'};
    s.cells[3]={...s.cells[3],value:null,style:{numberFormat:"0"} as NonNullable<typeof s.cells[3]["style"]>};
    const {travel,region}=gridNavigation({bounds,sheet:s,readable:r=>r<22,derived:[point(3)]});
    expect(travel(point(0),"down",true)).toEqual(point(3));
    expect(travel(point(0),"end",true)).toEqual(point(7,4));
    expect(travel(point(0,4),"down",true)).toEqual(point(1048575,4));
    expect(region(point(22,16))).toBeUndefined();
  });

  it("反复扩选可跨过起点，整列逆选与单元格活动位置相互独立",()=>{
    const a=point(2,3);
    const first=extendSelection(null,a,point(2,1),"left");
    const next=extendSelection(first,a,point(2,4),"right");
    expect(activeCell(next)).toEqual(a);
    expect(selectionTip(next,a)).toEqual(point(2,4));
    const columns=extendSelection({kind:"column",column:3},a,point(2,1),"left");
    expect(selectionRange(columns,bounds)).toEqual({...full,startColumn:1,endColumn:3});
    expect(selectionTip(columns,a)).toEqual(point(2,1));
  });

  it("多种合并形状下按行列顺序正反向循环，每块合并仅停一次",()=>{
    const area={startRow:0,endRow:4,startColumn:0,endColumn:4};
    for (let startRow=0;startRow<5;startRow++) for(let startColumn=0;startColumn<5;startColumn++)
      for (let endRow=startRow;endRow<5;endRow++) for(let endColumn=startColumn;endColumn<5;endColumn++) {
        const merge={startRow,startColumn,endRow,endColumn};
        const {cycle}=gridNavigation({bounds,sheet:sheet([], [merge]),readable});
        const cells=Array.from({length:25},(_,i)=>point(Math.floor(i/5),i%5)).filter(({row:r,column:c})=>
          r<startRow || r>endRow || c<startColumn || c>endColumn || (r===startRow && c===startColumn));
        for (const byRow of [true,false]) {
          if (!byRow) cells.sort((a,b)=>a.column-b.column||a.row-b.row);
          for (let i=0;i<cells.length;i++) for (const reverse of [true,false]) {
            const actual=cycle(cells[i],area,byRow,reverse);
            const expected=cells.length>1?cells[(i+cells.length+(reverse?-1:1))%cells.length]:undefined;
            if (actual?.row!==expected?.row || actual?.column!==expected?.column)
              throw new Error(JSON.stringify({merge,byRow,reverse,from:cells[i],actual,expected}));
          }
        }
      }
  });
});
