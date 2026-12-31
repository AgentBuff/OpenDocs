import { describe,it,expect } from "vitest";
import { parseSpreadsheetModel,type GridRange } from "@open-office/schema/artifact";
import { rangeRef,spreadsheetAreasOverlap } from "@open-office/spreadsheet-ui";
import { areaSize,covers,point,selectBands } from "../src/spreadsheet/selectionGeometry.js";
import { parseSelection,specialSelection,type SpecialContext,type SpecialKind,type SpecialOptions } from "../src/spreadsheet/specialSelection.js";

const area=(r:number,c:number,b:number,d:number)=>({startRow:r,startColumn:c,endRow:b,endColumn:d});
const bounds={rows:1000,columns:26};
const make=(metadata={},cells:unknown[]=[]):SpecialContext=>({
  bounds,focus:{row:0,column:0},selection:[area(0,0,4,3)],revision:2,
  project:async()=>{throw Error("unexpected calculation");},
  sheet:parseSpreadsheetModel({metadata:{},sheets:[{id:"s",name:"部门",metadata,cells}]}).sheets[0],
});
const run=(ctx:SpecialContext,kind:SpecialKind,opts:Partial<SpecialOptions>={})=>
  specialSelection(ctx,{kind,scope:"selection",types:["number","bool","text","error"],same:false,
    editable:false,address:"",...opts},new AbortController().signal);

describe("定位条件区间",()=>{
  it("使用实际行列边界，重叠、多块、反选和绝对地址不重复",()=>{
    expect(parseSelection("$D:$B, 4:2, C2:A1",bounds)).toEqual([area(0,1,999,3),area(1,0,3,25),area(0,0,1,2)]);
    for(const bad of ["A1001","AA:AB","A0","1:1001","B2,,D4"]) expect(()=>parseSelection(bad,bounds)).toThrow();
    expect(selectBands([area(0,0,2,2),area(2,1,3,2)],undefined,[point(0,0)]).map(rangeRef)).toEqual(["B1:C1","A2:C3","B4:C4"]);
  });
  it("完整工作表仅按少量事件分带，超过分散区上限时不截断",()=>{
    const world=area(0,0,1048575,16383);
    const sparse=selectBands([world],undefined,[point(100,12),point(2500,18)]);
    expect(sparse).toHaveLength(7);
    expect(sparse.reduce((n,a)=>n+areaSize(a),0)).toBe(17179869182);
    expect(()=>selectBands([world],Array.from({length:513},(_,i)=>point(2*i,0)),[])).toThrow(/512/);
  });
  it("交并差结果逐格对照朴素算法，连续带合并后无重叠",()=>{
    let seed=91;
    const pick=()=>((seed=(seed*16807)%2147483647)%10);
    const random=()=>{const a=pick(),b=pick(),c=pick(),d=pick();return area(Math.min(a,b),Math.min(c,d),Math.max(a,b),Math.max(c,d));};
    for(let i=0;i<160;i++) {
      const scope=[random(),random()],hits=[random(),random(),random()],holes=[random(),random()];
      const result=selectBands(scope,hits,holes);
      expect(spreadsheetAreasOverlap(result)).toBe(false);
      for(let r=0;r<10;r++) for(let c=0;c<10;c++) {
        const inside=(a:GridRange)=>covers(a,point(r,c));
        expect(result.some(inside)).toBe(scope.some(inside) && hits.some(inside) && !holes.some(inside));
      }
    }
  });
  it("整块合并只由锚点判定，局部不可见时不自动扩大",()=>{
    const block=area(1,1,2,3),scope=[area(0,0,3,4)];
    expect(selectBands(scope,[point(1,1)],[],[block])).toEqual([block]);
    expect(selectBands(scope,[point(1,2)],[],[block])).toEqual([]);
    expect(selectBands(scope,[point(1,1)],[point(2,3)],[block])).toEqual([]);
    expect(selectBands([point(2,2)],undefined,[],[block],true)).toEqual([block]);
    expect(selectBands(scope,undefined,[point(1,1)],[block]).reduce((n,a)=>n+areaSize(a),0)).toBe(14);
  });
});

const cell=(row:number,column:number,value:unknown)=>({row,column,value,attrs:{}});
describe("定位条件语义",()=>{
  it("公开表头可读，名单外的行隐藏，限填列、暂停和撤权即时生效",async()=>{
    const ctx=make();
    const privacy={sheetId:"s",column:0,wholeRow:true,hiddenRows:[],publicHeader:true,assignedRows:[1,3],
      inputPolicy:{paused:false,allColumns:false,columns:[1,3]}};
    ctx.policy={version:2,rules:[],privateColumns:[privacy]};
    expect((await run(ctx,"visible")).count).toBe(12);
    expect((await run(ctx,"blanks",{editable:true})).preview).toEqual(["B2","D2","B4","D4"]);
    privacy.inputPolicy.paused=true;
    expect((await run(ctx,"visible",{editable:true})).areas).toEqual([]);
    privacy.inputPolicy.paused=false;
    privacy.assignedRows=[];
    expect((await run(ctx,"visible")).preview).toEqual(["A1:D1"]);
    expect((await run(ctx,"address",{address:"D4"})).count).toBe(0);
  });
  it("忽略折叠组、手动隐藏、不可读格，编辑筛选再排除只读格",async()=>{
    const ctx=make({rowGroups:[{start:2,end:3,collapsed:true}],
      rowLayout:[{row:1,height:null,hidden:true}],columnLayout:[{column:1,width:null,hidden:true}]});
    ctx.policy={version:3,rules:[
      {sheetId:"s",range:point(0,3),defaultAccess:"hidden",members:{}},
      {sheetId:"s",range:point(4,0),defaultAccess:"view",members:{}},
    ]};
    expect((await run(ctx,"visible")).count).toBe(5);
    expect((await run(ctx,"visible",{editable:true})).preview).toEqual(["A1","C1","C5:D5"]);
    ctx.resultSheet=true;
    expect((await run(ctx,"visible",{editable:true})).count).toBe(0);
  });
  it("区分文本、数字、逻辑常量和投影结果，缓存值不参与判断",async()=>{
    const ctx=make({},[cell(0,0,0),cell(0,1,false),cell(0,2," "),{...cell(1,1,45),formula:'=""'},
      {...cell(1,2,42),formula:"=1/0"}]);
    ctx.project=async req=>({revision:2,data:{...req,cellCount:2,sparse:true,filteredOutRows:[],conditionalStyles:{},
      cells:[1,2].map(column=>({address:{sheetId:"s",row:1,column},attrs:{}})),
      values:{"1:1":{type:"text",value:""},"1:2":{type:"error",value:{code:"#DIV/0!",message:""}}}}});
    expect((await run(ctx,"constants",{types:["bool","number"]})).preview).toEqual(["A1:B1"]);
    expect((await run(ctx,"formulas",{types:["text"]})).preview).toEqual(["B2"]);
    expect((await run(ctx,"errors")).preview).toEqual(["C2"]);
    expect((await run(ctx,"blanks")).count).toBe(15);
    ctx.revision++;
    await expect(run(ctx,"errors")).rejects.toThrow(/已更新/);
  });
  it("比较使用活动行列，按类型区分空格、数值及文本",async()=>{
    const ctx=make({},[cell(0,0,1),cell(0,1,"1"),cell(1,0,1),cell(1,1,1),cell(2,2," ")]);
    ctx.selection=[area(0,0,2,2)];
    ctx.focus={row:1,column:1};
    expect((await run(ctx,"rowDifferences")).preview).toEqual(["A1","C1:C3"]);
    expect((await run(ctx,"columnDifferences")).preview).toEqual(["B1","A3:C3"]);
    expect((await run(ctx,"last")).preview).toEqual(["C3"]);
    await expect(run(ctx,"rowDifferences",{scope:"custom",address:"C:C"})).rejects.toThrow(/活动格/);
  });
  it("规则覆盖空白区时可以找出整段或只取活动格规则",async()=>{
    const ctx=make({dataValidations:[0,2].map(column=>({id:"dv"+column,range:area(0,column,9,column),
      kind:{type:"list",value:["A","B"]},allowBlank:true,errorMessage:null})),
      conditionalFormats:[{id:"cf1",range:area(1,1,7,1),predicate:{type:"cellIs",value:{operator:"greaterThan",value:100}},
        style:{fill:{background:"#fff1f0"}}}]});
    expect((await run(ctx,"validation",{same:true})).preview).toEqual(["A1:A5"]);
    expect((await run(ctx,"validation",{scope:"used"})).preview).toEqual(["A1:A10","C1:C10"]);
    expect((await run(ctx,"conditional",{same:true})).count).toBe(0);
    expect((await run(ctx,"conditional")).preview).toEqual(["B2:B5"]);
  });
});

describe("当前位置和本表引用",()=>{
  it("空白活动格连接连续区域，右下角定位计入样式并排除隐藏数据",async()=>{
    const ctx=make({},[cell(0,1,1),cell(1,0,2),cell(1,1,3),cell(3,3,4),
      {...cell(5,4,null),style:{numberFormat:"0%"}},cell(7,7,100)]);
    ctx.policy={version:1,rules:[{sheetId:"s",range:point(7,7),defaultAccess:"hidden",members:{}}]};
    expect((await run(ctx,"region")).preview).toEqual(["A1:B2"]);
    expect((await run(ctx,"last")).preview).toEqual(["E6"]);
    expect((await run(ctx,"blanks",{scope:"custom",address:"E6,H8"})).preview).toEqual(["E6"]);
  });
  it("整列引用在表尾停止，同名表引用可追踪，忽略字符串和其他工作表",async()=>{
    const ctx=make({},[
      {...cell(0,0,null),formula:`=SUM(B:B,'部门'!D1,'其他'!E1)+IF("F1"="",0,1)`},
      {...cell(0,6,null),formula:"=A1+1"},{...cell(0,7,null),formula:"=G1+1"},
    ]);
    expect((await run(ctx,"precedents")).preview).toEqual(["B1:B1000","D1"]);
    expect((await run(ctx,"dependents")).preview).toEqual(["G1"]);
    ctx.focus={row:999,column:1};
    expect((await run(ctx,"dependents")).preview).toEqual(["A1"]);
  });
});
