import { describe,it,expect } from "vitest";
import { traceExtent } from "../src/spreadsheet/FormulaTraceLines.js";
import { parseFormulaTrace,traceLabel } from "../src/spreadsheet/formulaTrace.js";
import { point } from "../src/spreadsheet/selectionGeometry.js";

describe("追踪箭头与窗口边界",()=>{
  it("冻结区、滚动裁切和屏幕外单元格均使用相同的坐标系",()=>{
    const pos=(i:number)=>i*40;
    const extent=(a:number,b=a)=>traceExtent(a,b,2,90,220,26,pos);
    expect(extent(0)).toEqual({start:0,length:40});
    expect(extent(2)).toBeUndefined();
    expect(extent(4)).toEqual({start:80,length:30});
    expect(extent(1,3)).toEqual({start:40,length:40});
    expect(extent(1,4)).toEqual({start:40,length:70});
    expect(extent(6,25)).toEqual({start:150,length:70});
    expect(extent(8)).toBeUndefined();
    expect(extent(26)).toBeUndefined();
    expect(traceExtent(3,3,0,0,100,10,i=>i<4 ? 20*i : 20*(i-1))).toBeUndefined();
  });
  it("用整列、整行标签展示未展开的大范围",()=>{
    expect(traceLabel({...point(0,26),endRow:1048575,endColumn:28})).toBe("AA:AC");
    expect(traceLabel({...point(100,0),endRow:104,endColumn:16383})).toBe("101:105");
    expect(traceLabel(point(8,6))).toBe("G9");
  });
  it("核对来源、目标工作表、坐标、层数和状态的类型",()=>{
    const arrow={level:2,sheetId:"a",source:point(0,1),formula:{sheetId:"b",row:3,column:5}};
    const ans={arrows:[arrow],more:true,hidden:false,cyclic:false,dynamic:false,external:false};
    const read=(a:unknown)=>parseFormulaTrace(JSON.stringify(a),new Set(["a","b"]),2);
    expect(read(ans)).toEqual(ans);
    for(const invalid of [{level:3},{level:0},{sheetId:"c"},{formula:{...arrow.formula,sheetId:"c"}},
      {formula:{...arrow.formula,column:16384}},{source:point(-1,0)},{source:point(1048576,0)}])
      expect(()=>read({...ans,arrows:[{...arrow,...invalid}]})).toThrow();
    expect(()=>read({...ans,more:1})).toThrow();
  });
});
