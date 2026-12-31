import { describe, it, expect } from "vitest";
import { defaultPrintSettings as defaults, paginate, paperSize, type PrintArea } from "../src/spreadsheet/spreadsheetPrintLayout.js";

function area(height:number,width:number): PrintArea {
  return { rows:Array.from({length:height},(_,index)=>({index,size:28})),
    columns:Array.from({length:width},(_,index)=>({index,size:100})), freeze:{rows:1,columns:1}, joined:[] };
}
describe("工作表打印分页",()=>{
  it("横纵两个方向分页都带冻结标题，每个正文单元格仅出现一次",()=>{
    const sheet=area(90,16);
    const pages=paginate(sheet,{...defaults,fit:"actual",header:"frozen"});
    const addresses: string[]=[];
    expect(pages).toHaveLength(9);
    for(const {rows,columns,scale} of pages) {
      expect(scale).toBe(1);
      expect(rows[0].index).toBe(0);
      expect(columns[0].index).toBe(0);
      for (const row of rows.slice(1)) for(const column of columns.slice(1))
        addresses.push(row.index+":"+column.index);
    }
    expect(addresses).toHaveLength(89*15);
    expect(new Set(addresses).size).toBe(addresses.length);
  });
  it("交错合并和浮动对象共用分页边界，跳过被筛掉的行",()=>{
    const sheet=area(50,3);
    sheet.rows.splice(36,1);
    sheet.joined=[
      {startRow:32,endRow:36,startColumn:0,endColumn:0},
      {startRow:35,endRow:42,startColumn:1,endColumn:1},
    ];
    const [p,q]=paginate(sheet,defaults);
    expect(p.rows.at(-1)?.index).toBe(31);
    expect(q.rows[0].index).toBe(32);
    expect(q.rows.find(r=>r.index===36)).toBeUndefined();
  });
  it("整页缩小包含全部数据，横向纸张和边距决定可用空间",()=>{
    const settings={...defaults, landscape:true, fit:"page" as const, margin:20};
    const paper=paperSize(settings);
    const pages=paginate(area(125,33),settings);
    expect(paper.width).toBeGreaterThan(paper.height);
    expect(pages).toHaveLength(1);
    expect(pages[0].scale).toBeCloseTo(paper.innerHeight/(125*28));
    expect(pages[0].columns).toHaveLength(33);
    expect(pages[0].rows).toHaveLength(125);
  });
  it("超出打印限制时拒绝截断，缩到一页后可重试",()=>{
    const sheet=area(20000,1);
    expect(()=>paginate(sheet,defaults)).toThrow(/500 页/);
    expect(paginate(sheet,{...defaults,fit:"page"})).toHaveLength(1);
  });
});
