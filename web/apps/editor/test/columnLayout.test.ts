import {expect,it} from "vitest";
import {columnSpans,hiddenRuns,layoutChanges} from "../src/spreadsheet/columnLayout.js";

it("normalizes reversed and overlapping column selections and keeps unrelated columns independent",()=>{
  const selection={kind:"column",column:4,endColumn:2};
  const extra=[{startColumn:3,endColumn:5},{startColumn:9,endColumn:10}];
  expect(columnSpans(9,selection,extra)).toEqual([{start:2,end:5},{start:9,end:10}]);
  expect(columnSpans(6,selection,extra)).toEqual([{start:6,end:6}]);
  expect(columnSpans(0,{kind:"cells"},extra)).toEqual([{start:0,end:0}]);
});

it("changes only specified columns, retaining hidden widths and returning no work on repeated hide",()=>{
  const a={column:0,width:145,hidden:true};
  const b={column:1,width:78,hidden:false};
  const span=[{start:0,end:1}];
  const changes=layoutChanges([a,b],span,()=>({hidden:true}));
  expect(changes).toEqual([{...b,hidden:true}]);
  expect(layoutChanges([a,...changes],span,()=>({hidden:true}))).toEqual([]);
  expect(layoutChanges([a,b],span,()=>({width:null}))).toEqual([{...a,width:null},{...b,width:null}]);
  expect(layoutChanges([],span,()=>({hidden:false}))).toEqual([]);
});

it("keeps leading and trailing restore markers independent on a full sheet",()=>{
  const data=[16383,2,0,1,7].map(column=>({column,width:null,hidden:column!==7}));
  expect(hiddenRuns(data)).toEqual([{start:0,end:2},{start:16383,end:16383}]);
  expect(data[0].column).toBe(16383);
});
