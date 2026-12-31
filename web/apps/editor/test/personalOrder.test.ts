import {expect,it} from "vitest";
import type {SheetModel} from "@open-office/schema/artifact";
import {PersonalOrder, buildPersonalSort, occupiedRows, personalSortColumn, sortRestriction} from "../src/spreadsheet/personalOrder.js";
import {FilteredRows, spreadsheetRowMetrics} from "../src/spreadsheet/row-metrics.js";
import {splitProjection} from "../src/spreadsheet/spreadsheetFilterView.js";

const range={startRow:0,endRow:9000,startColumn:0,endColumn:1};
const sheet={
  cells:[0,1,2,3,4,5,6000].map(row=>({row,column:0,value:row,attrs:{}})),
  metadata:{media:[{relationship:"attachment",anchor:{startRow:6001,startColumn:1}}],
    rowLayout:[{row:3,hidden:true,height:null},{row:6000,hidden:false,height:42}], mergedRanges:[]},
} as unknown as SheetModel;
const filtered=new FilteredRows([[2,3]]);
const order=new PersonalOrder([1,4,5,6000,6001],[6000,5,4,1,6001]);

it("表头、筛掉的行、手动隐藏和空行不移动，附件和自定义行高跟随记录",()=>{
  expect(occupiedRows(sheet,range,filtered)).toEqual([1,4,5,6000,6001]);
  const metrics=spreadsheetRowMetrics(9001,sheet.cells,sheet.metadata.rowLayout,filtered,order);
  expect([0,1,2,3,4,5,6000].map(r=>metrics.height(r))).toEqual([28,56,0,0,28,28,28]);
  for (const row of [0,1,4,5,6000,6001]) {
    expect(order.source(metrics.rowAt(metrics.top(order.slot(row))+1))).toBe(row);
  }
  expect(sortRestriction(sheet,range)).toBe("");
  expect(sortRestriction({...sheet,metadata:{...sheet.metadata,mergedRanges:[range]}},range)).toContain("合并");
  expect(sortRestriction({...sheet,metadata:{...sheet.metadata,freeze:{rows:2,columns:0}}},range)).toContain("冻结");
});
it("只投影当前显示位置对应的源行，远端记录与窗口内区块分开请求",()=>{
  const requests=splitProjection({...range,sheetId:"s",endRow:6},filtered,order);
  expect(requests.map(r=>[r.startRow,r.endRow])).toEqual([[0,6],[6000,6001]]);
  const spans=order.spans({...range,startRow:1,endRow:4},[0,1,4,5,6000,6001]);
  expect(spans.map(s=>[s.startRow,s.endRow])).toEqual([[5,6000]]);
  expect(order.spans({...range,startRow:6000,endRow:6000},[1])).toEqual([{...range,startRow:1,endRow:1}]);
});

it("个人排序辅助函数正确收敛列索引、构造多级排序并跳过折叠分组行",()=>{
  const spec = { range: { startRow: 0, endRow: 10, startColumn: 1, endColumn: 3 }, columns: [] };
  expect(personalSortColumn(spec, 2)).toBe(2);
  expect(personalSortColumn(spec, 0)).toBe(1);
  expect(personalSortColumn(spec, 8)).toBe(1);

  expect(
    buildPersonalSort(
      [{ column: 1, direction: "ascending" }],
      [{ type: "values" }],
    ),
  ).toEqual({ column: 1, direction: "ascending" });

  expect(
    buildPersonalSort(
      [
        { column: 2, direction: "descending" },
        { column: 1, direction: "ascending" },
      ],
      [{ type: "pinyin" }, { type: "fillColor", color: "#ff3300" }],
    ),
  ).toEqual({
    column: 2,
    direction: "descending",
    thenBy: [{ column: 1, direction: "ascending" }],
    criteria: [{ type: "pinyin" }, { type: "fillColor", color: "#ff3300" }],
  });

  const groupedSheet = {
    ...sheet,
    metadata: {
      ...sheet.metadata,
      rowGroups: [
        { start: 1, end: 5, collapsed: false },
        { start: 4, end: 5, collapsed: true },
      ],
    },
  } as unknown as SheetModel;
  expect(occupiedRows(groupedSheet, range, filtered)).toEqual([1, 6000, 6001]);
});
