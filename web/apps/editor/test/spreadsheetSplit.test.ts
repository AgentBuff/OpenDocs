import { describe, expect, it } from "vitest";
import type { SheetModel } from "@open-office/schema/artifact";
import { initialSplit, splitCommands, splitRecords, sourceRows, splitValue, planSplit, type SplitOptions } from "../src/spreadsheet/spreadsheetSplit.js";

const records = (input: string[], options: Partial<SplitOptions>={}) =>
  splitRecords(input.map((text,row)=>({text,row,formula:false})),{...initialSplit,...options});

function input(): Parameters<typeof planSplit>[0] {
  const sheet: SheetModel = {id:"s",name:"Sheet 1",metadata:{
    visibility:"visible",rowCount:10,columnCount:3,freeze:{rows:0,columns:0},autoFilter:null,sort:null,
    conditionalFormats:[],dataValidations:[],mergedRanges:[],media:[],
  }, cells:[
    {row:0,column:0,value:"001,02,3",attrs:{}},
    {row:0,column:1,formula:"=3",attrs:{}},
    {row:0,column:2,value:"旧值",attrs:{hyperlink:"https://example.org"}},
    {row:1,column:0,value:"保留",attrs:{}},
    {row:2,column:0,value:"甲,乙",attrs:{}},
    {row:2,column:2,value:"不要清空",attrs:{}},
  ]};
  const range={startRow:0,endRow:2,startColumn:0,endColumn:0};
  return {sheet,range,records:splitRecords(sourceRows(sheet,range,new Map()),initialSplit).records,
    access:{editable:()=>true,privateAt:()=>false,bounds:{rows:10,columns:3},canExpand:true},computed:new Map(),formats:[],destination:"A1"};
}

describe("智能分列",()=>{
  it("识别混用的中英文标点，保留引号内的逗号、双引号、换行和空字段",()=>{
    const result=records(['甲，"深圳,南山"，"A""B"', '乙,"华东\n区域",', '丙,,1']);
    expect(result.detected).toBe("comma");
    expect(result.records.map(r=>r.parts)).toEqual([["甲","深圳,南山",'A"B'],["乙","华东\n区域",""],["丙","","1"]]);
    expect(()=>records(['甲,乙','"丙,丁'])).toThrow(/第 2 行/);
    expect(records(['"甲,乙"'],{mode:"manual",quotes:false}).records[0].parts).toEqual(['"甲','乙"']);
  });
  it("按一致的列数选择分隔符，手动模式支持复合分隔符、连续空格和多字符文本",()=>{
    expect(records(["a b\tc","d\te"]).detected).toBe("tab");
    expect(records(["001  张三  甲组"],{combine:true}).records[0].parts).toEqual(["001","张三","甲组"]);
    expect(records(["a.**b||c； d "],{mode:"manual",custom:".**",selected:["pipe","semicolon"],combine:true,trim:false})
      .records[0].parts).toEqual(["a","b","c"," d "]);
    expect(()=>records(["没有可分的内容"])).toThrow(/未识别/);
    expect(()=>records(["x"],{mode:"manual",selected:[]})).toThrow(/请选择/);
  });
  it("按 Unicode 字符定宽拆分，拒绝无效断点",()=>{
    expect(records(["华🌲001东"],{mode:"fixed",breaks:"2，5"}).records[0].parts).toEqual(["华🌲","001","东"]);
    for (const breaks of ["","0","-1","3,3","3,2","4.1"]) expect(()=>records(["abcd"],{mode:"fixed",breaks})).toThrow(/升序/);
  });
  it("常规模式避免损坏编号、电话和长数字，文本不变为公式",()=>{
    for (const v of ["001","0.00.0","123456789012345678","+8612345678","=A1","1e7"]) expect(splitValue(v,"auto")).toBe(v);
    expect(splitValue("32.7","auto")).toBe(32.7);
    expect(splitValue("32.7","text")).toBe("32.7");
    expect(splitValue("FALSE","auto")).toBe(false);
  });
  it("逐行检查冲突，只修改真实输出格，不改间隔行和短行右侧",()=>{
    const data=input(), plan=planSplit(data);
    expect(plan.overwrites).toBe(2);
    expect(plan.examples).toEqual(["B1","C1"]);
    expect(plan.rows[0].fields[2].attrs.hyperlink).toBe("https://example.org");
    const commands=splitCommands(data.sheet,plan);
    expect(commands.map(c=>c.payload)).toMatchObject([
      {rowCount:1,columnCount:3,mode:"values",startRow:0,cells:[{value:"001"},{value:"02"},{value:3}]},
      {rowCount:1,columnCount:2,mode:"values",startRow:2,cells:[{value:"甲"},{value:"乙"}]},
    ]);
    const moved=planSplit({...data,destination:"$C$10",formats:["skip","auto","text"]});
    expect(moved.extent).toEqual({startRow:9,endRow:11,startColumn:2,endColumn:3});
    expect(moved.rows[0].fields.map(f=>f.value)).toEqual(["02","3"]);
    expect(splitCommands(data.sheet,moved).map(c=>c.typeId)).toEqual([
      "spreadsheet.setRowDimensions","spreadsheet.setColumnDimensions","spreadsheet.pasteRange","spreadsheet.pasteRange"]);
  });
  it("整批校验边界、隐私、隐藏行、合并范围、控件和只读目标",()=>{
    for (const destination of ["A0","A1:B2","XFD1","A1048576","别的表!C2"]) expect(()=>planSplit({...input(),destination})).toThrow();
    const data=input();
    expect(()=>planSplit({...data,formats:["skip","skip","skip"]})).toThrow(/至少/);
    expect(()=>planSplit({...data,access:{...data.access,privateAt:c=>c===0}})).toThrow(/隐私/);
    expect(()=>planSplit({...data,access:{...data.access,privateAt:()=>true},destination:"A2"})).toThrow(/隐私/);
    expect(()=>planSplit({...data,access:{...data.access,editable:r=>r.startRow!==2}})).toThrow(/只读/);
    expect(()=>planSplit({...data,access:{...data.access,canExpand:false},destination:"D1"})).toThrow(/无法扩展/);
    data.sheet.metadata.rowLayout=[{row:2,height:null,hidden:true}];
    expect(()=>planSplit(data)).toThrow(/不可见/);
    data.sheet.metadata.rowLayout=[];
    data.sheet.metadata.mergedRanges=[{startColumn:2,endColumn:4,startRow:0,endRow:0}];
    expect(()=>planSplit(data)).toThrow(/合并/);
    data.sheet.metadata.mergedRanges=[];
    data.sheet.cells[2].attrs={widget:"checkbox"};
    expect(()=>planSplit(data)).toThrow(/控件/);
  });
  it("不使用旧公式缓存，识别公式来源与展开目标",()=>{
    const data=input();
    data.sheet.cells[0].formula='="X,Y"';
    const computed=new Map([["0:0",{type:"text" as const,value:"X,Y"}]]);
    expect(sourceRows(data.sheet,data.range,computed)[0].text).toBe("X,Y");
    expect(sourceRows(data.sheet,data.range,new Map()).map(s=>s.row)).toEqual([1,2]);
    expect(planSplit({...data,computed}).examples).toContain("A1");
    computed.set("2:1",{type:"text",value:"虚拟"});
    expect(()=>planSplit({...data,computed})).toThrow(/展开/);
  });
});
