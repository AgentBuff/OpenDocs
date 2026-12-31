import { describe, expect, it } from "vitest";
import { parseSpreadsheetModel } from "@open-office/schema/artifact";
import type { SpreadsheetGridProjection } from "@open-office/schema/api";
import { replacementPlan, searchAreas, searchCells, searchPattern, type SearchInput, type SearchMatch } from "../src/spreadsheet/spreadsheetSearch.js";

const match = (value: string | number | boolean):SearchMatch=>({
  row:1, column:0, sheetName:"员工", sheetId:"s", text:String(value),
  original:{row:1,column:0,value,attrs:{hyperlink:"https://example.org/"}},
});
describe("跨表查找",()=>{
  it("指定多个地址时规范绝对引用、反选、整行列，并拒绝空白、残缺及越界地址",()=>{
    expect(searchAreas("$B$2:A1，D:C, 3:1")).toEqual([
      {startRow:0,startColumn:0,endRow:1,endColumn:1},
      {startRow:0,startColumn:2,endRow:1048575,endColumn:3},
      {startRow:0,startColumn:0,endRow:2,endColumn:16383},
    ]);
    for(const bad of ["A1:", "A0", "A1:B2:C3","A1,,C2","A1048577","XFE1","0:1","Z:0", ""]) expect(()=>searchAreas(bad)).toThrow();
  });
  it("正则元字符和替换指令按普通文字处理，完全匹配包含末尾换行",()=>{
    const pattern=searchPattern("A.+",false,false);
    expect(pattern.test("AB")).toBe(false);
    const plan=replacementPlan([match("a.+ A.+")],pattern,"$&$1");
    expect(plan.commands[0].payload).toMatchObject({value:"$&$1 $&$1",attrs:{hyperlink:"https://example.org/"}});
    expect(searchPattern("abc",false,true).test("abc\n")).toBe(false);
    expect(searchPattern("abc",false,true).test("ABC")).toBe(true);
  });
  it("保留数值类型和前导零，普通文本不可被替换成可执行公式，受限项阻止整批写入",()=>{
    const p=searchPattern("10",false,false);
    expect(replacementPlan([match(10),match("0010")],p,"11").commands.map(c=>c.payload.value)).toEqual([11,"0011"]);
    expect(replacementPlan([match("10")],p,"=A1").commands[0].payload).toMatchObject({formula:null,value:"=A1"});
    expect(()=>replacementPlan([match("10"),{...match(10),locked:"只读"}],p,"11")).toThrow(/只读/);
    expect(()=>replacementPlan([match(10)],p,"10")).toThrow(/相同/);
  });
  it("公式搜索不会采用旧缓存，跨投影窗口的派生值仅可查找，隐藏和未授权行不计数",async()=>{
    const model=parseSpreadsheetModel({metadata:{},sheets:[
      {id:"s",name:"公开",metadata:{rowLayout:[{row:3,hidden:true,height:null}]},cells:[
        {row:999,column:0,formula:"=IMPORTRANGE(A1,B1)",value:"cache",attrs:{}},
        {row:2,column:1,value:"secret",attrs:{}}, {row:3,column:0,value:"hidden",attrs:{}},
        {row:1,column:0,value:0.5,attrs:{},style:{numberFormat:"0%"}},
      ]},
      {id:"t",name:"隐藏",metadata:{visibility:"hidden"},cells:[{row:0,column:0,value:"other",attrs:{}}]},
    ]});
    const requests:number[]=[];
    const input:SearchInput={
      model,revision:3,mode:"display",personal:new Map(),zero:true,
      policy:{version:1,rules:[{sheetId:"s",range:{startRow:2,endRow:2,startColumn:1,endColumn:1},defaultAccess:"hidden",members:{}}]},
      project:async req=>{
        requests.push(req.startRow);
        const row=req.startRow===0?999:1000;
        const data:SpreadsheetGridProjection={...req,cellCount:1,sparse:true,filteredOutRows:[],conditionalStyles:{},
          cells:[{address:{sheetId:"s",row,column:0},attrs:{}}],values:{[row+":0"]:{type:"text",value:"result"+row}},
          spillExtent:{rows:1001,columns:1}};
        return {revision:3,data};
      },
    };
    const results=await searchCells(input,new AbortController().signal);
    expect(requests).toEqual([0,1000]);
    expect(results.map(m=>m.text)).toEqual(["50%","result999","result1000"]);
    expect(results.every(m=>!!m.locked)).toBeTruthy();
    expect((await searchCells({...input,mode:"value"},new AbortController().signal)).map(c=>c.text)).toEqual(["0.5"]);
    expect((await searchCells({...input,mode:"formula"},new AbortController().signal))[0].text).toContain("IMPORTRANGE");
    await expect(searchCells({...input,revision:4},new AbortController().signal)).rejects.toThrow(/已更新/);
  });
});

describe("查找选项",()=>{
  const glob=(query:string,exact=false,matchCase=false)=>searchPattern(query,matchCase,exact,true);
  it("星号允许零长度、跨行和重叠结尾，问号按 Unicode 码点匹配",()=>{
    expect(glob("a*b",true).test("ab")).toBe(true);
    expect(glob("a*b",true).test("ab\n")).toBe(false);
    expect(glob("a*b",true).test("0ab")).toBe(false);
    expect(glob("a**a*b",true).test("A\naB")).toBe(true);
    expect(glob("a**a*b",true,true).test("A\naB")).toBe(false);
    expect(glob("a*aa").replace("xaaaa!","$1")).toBe("x$1!");
    expect(glob("a*aa").test("aa")).toBe(false);
    expect(glob("a?").replace("a🌍A\na中","!")).toBe("!!!");
    expect(glob("🌍*?🌱").replace("前🌍🌎🌱后","OK")).toBe("前OK后");
    expect(glob("**").replace("abc","x")).toBe("x");
    expect(glob("*").test("")).toBe(false);
    expect(glob("*码*").replace("工号编码A","OK")).toBe("OK");
    expect(glob("~?~*~~~a~",true).test("?*~~a~")).toBe(true);
    expect(glob("a*".repeat(120)+"z").test("a".repeat(25000))).toBe(false);
    expect(glob("**a**a**",true).test("abc")).toBe(false);
    expect(glob("**a**a**",true).test("abca")).toBe(true);
  });
  it("数字替换保留长编号和前导零，普通数值仍为数字",()=>{
    const plan=(value:string)=>replacementPlan([match(10)],glob("1?"),value).commands[0].payload.value;
    expect(plan("0010")).toBe("0010");
    expect(plan("12345678901234567")).toBe("12345678901234567");
    expect(plan("5.25")).toBe(5.25);
  });
  it("查找格式包含已设置样式的空白，跳过折叠组。只读格阻止整批格式更新",async()=>{
    const model=parseSpreadsheetModel({metadata:{},sheets:[{id:"s",name:"表",metadata:{
      rowGroups:[{start:2,end:3,collapsed:true}],
    },cells:[
      {row:0,column:2,value:1,attrs:{}},{row:1,column:1,value:2,attrs:{}},
      {row:2,column:1,value:"hidden",attrs:{}},{row:4,column:0,value:null,attrs:{},style:{numberFormat:"0%"}},
    ]}]});
    const list=await searchCells({model,revision:1,mode:"value",personal:new Map(),zero:true,
      byColumn:true,includeStyledBlanks:true,
      policy:{version:1,rules:[{sheetId:"s",range:{startRow:0,endRow:0,startColumn:2,endColumn:2},defaultAccess:"view",members:{}}]},
      project:async()=>{throw Error();}},new AbortController().signal);
    expect(list.map(m=>m.text)).toEqual(["","2","1"]);
    const format={part:"number",style:list[0].original!.style!} as const;
    expect(()=>replacementPlan(list,glob(""),"",format)).toThrow(/只读/);
    const result=replacementPlan(list.slice(0,2),glob(""),"",format);
    expect(result.count).toBe(1);
    expect(result.commands[0].payload).toMatchObject({fields:["numberFormat"],range:{startRow:1,startColumn:1}});
  });
});

it("按连续段合并格式命令，遇到跳行、跨表时拆开且确认数量按格计算",()=>{
  const one=(row:number,sheetId="s")=>({...match(1),row,sheetId,canFormat:true});
  const plan=replacementPlan([one(1),one(2),one(4),one(5,"other")],searchPattern("",false,false),"",
    {part:"number",style:{numberFormat:"0.000",fill:null,font:null,borders:null,alignment:null}});
  expect(plan.count).toBe(4);
  expect(plan.commands).toHaveLength(3);
  expect(plan.commands[0].payload.range).toEqual({startRow:1,endRow:2,startColumn:0,endColumn:0});
  expect(plan.commands[1].payload.range).toEqual({startRow:4,endRow:4,startColumn:0,endColumn:0});
  expect(plan.commands[2].payload.sheetId).toBe("other");
});

it("长查找串分段匹配，跨段失败后可从下一个码点继续，整格末尾严格匹配",()=>{
  const long="a".repeat(32767);
  expect(searchPattern(long,false,true).test(long)).toBe(true);
  expect(searchPattern("?".repeat(long.length),false,true,true).replace(long,"x")).toBe("x");
  const prefix="🌿".repeat(129);
  const p=searchPattern(prefix+"b",false,false);
  expect(p.replace("🌿"+prefix+"B","x")).toBe("🌿x");
  expect(searchPattern("*"+prefix,true,true,true).test("a"+prefix+"b")).toBe(false);
  expect(searchPattern("*"+prefix,true,true,true).test("a"+prefix)).toBe(true);
});
