import {expect,it} from "vitest";
import {EMPTY_CELL_STYLE,parseSpreadsheetClipboard,planSpreadsheetPaste,transposeSpreadsheetClipboard} from "@open-office/spreadsheet-ui";
import {formulaContents,linkClipboard,pastedWidths,pasteTranslation,repeatClipboard} from "../src/spreadsheet/spreadsheetClipboard.js";
const focus={row:1,column:1};
const area={startRow:1,startColumn:1,endRow:1,endColumn:3};
const bounds={rows:1000,columns:26};

it("只贴公式时保留空格目标样式和翻译原点，不携带链接属性",()=>{
  const style={...EMPTY_CELL_STYLE,numberFormat:"@"};
  const source={...parseSpreadsheetClipboard("7\t\t=A1*2")!,sourceOrigin:{row:0,column:0}};
  const paste=formulaContents(source,area,(_,c)=>c===2?{style}:null);
  expect(paste.sourceOrigin).toEqual(source.sourceOrigin);
  expect(paste.cells).toMatchObject([{value:7},{columnOffset:1,style},{columnOffset:2,formula:"=A1*2",attrs:{}}]);
});

it("默认宽度可重置自定义宽度，隐藏标记不变，缺失宽度和同列冲突整批拒绝",()=>{
  const s=parseSpreadsheetClipboard("1\t2")!;
  const plans=planSpreadsheetPaste([s],[area],focus,bounds);
  expect(pastedWidths(plans,[s],[[null,122]],[{column:1,width:87,hidden:true}])).toEqual([
    {column:1,width:null,hidden:true},{column:2,width:122,hidden:false}]);
  expect(()=>pastedWidths(plans,[s],[[null]])).toThrow(/缺少完整列宽/);
  const second={...s};
  const pair=planSpreadsheetPaste([s,second],[area,{...area,startRow:4,endRow:4}],focus,bounds);
  expect(()=>pastedWidths(pair,[s,second],[[101,103],[100,103]])).toThrow(/冲突/);
});

it("重复区域按行排列稀疏偏移，保留每个周期的公式源坐标及列宽",()=>{
  const source={...parseSpreadsheetClipboard("4\t=A1\n\t9")!,sourceOrigin:{row:3,column:2}};
  const dest={...area,endRow:4,endColumn:4};
  const plans=planSpreadsheetPaste([source],[dest],{row:4,column:4},bounds,true);
  expect(plans[0].area).toEqual(dest);
  const {expanded,sourcePeriod}=repeatClipboard(source,dest);
  expect(sourcePeriod).toEqual({rows:2,columns:2});
  expect(expanded.cells.map(c=>10*c.rowOffset+c.columnOffset)).toEqual([0,1,2,3,11,13,20,21,22,23,31,33]);
  expect(expanded.sourceOrigin).toBe(source.sourceOrigin);
  expect(pastedWidths(plans,[source],[[112,129]]).map(c=>c.width)).toEqual([112,129,112,129]);
  expect(source.cells).toHaveLength(3);
});

it("重复前检查所有区域的总量，拒绝不完整和超限的矩形",()=>{
  const source=parseSpreadsheetClipboard("1\t2")!;
  expect(()=>planSpreadsheetPaste([source],[area],focus,bounds,true)).toThrow(/整数倍/);
  const first={startRow:1,startColumn:0,endRow:3000,endColumn:19};
  const last={...first,startRow:3001,endRow:6000};
  expect(()=>planSpreadsheetPaste([source],[last,first],focus,{rows:8001,columns:26},true)).toThrow(/100,000/);
});

it("非方形转置的重复引用按转置前坐标验证，逆转后还原剪贴板",()=>{
  const source={...parseSpreadsheetClipboard("1\t=A1\t3\n4\t5\t6")!,sourceOrigin:{row:1,column:2}};
  const transposed=transposeSpreadsheetClipboard(source);
  expect(transposed.rowCount).toBe(3);
  expect(transposed.columnCount).toBe(2);
  expect(transposeSpreadsheetClipboard(transposed)).toEqual(source);
  const target={startRow:2,startColumn:4,endRow:7,endColumn:7};
  // D2 moves to E4, then repeats at G7.
  expect(pasteTranslation(transposed,target,3,4,true)).toEqual({rows:2,columns:1});
  expect(pasteTranslation(transposed,target,6,6,true)).toEqual({rows:5,columns:3});
});

it("转置链接覆盖空地址，跳过空白保留零值和公式，工作表引号只转义一次",()=>{
  const source={...parseSpreadsheetClipboard("0\t\t=A1")!,sourceOrigin:{row:0,column:25}};
  const transposed=transposeSpreadsheetClipboard(source);
  const links=linkClipboard(transposed,"O'Brien",true,true);
  expect(links.cells.map(c=>[c.rowOffset,c.formula])).toEqual([[0,"='O''Brien'!$Z$1"],[2,"='O''Brien'!$AB$1"]]);
  expect(linkClipboard(transposed,undefined,true,false).cells.map(c=>c.formula))
    .toEqual(["=$Z$1","=$AA$1","=$AB$1"]);
  expect(()=>linkClipboard(parseSpreadsheetClipboard("0")!,undefined,false,false)).toThrow(/重新复制/);
});
