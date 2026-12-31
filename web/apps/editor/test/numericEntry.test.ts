import { describe,expect,it } from "vitest";
import { EMPTY_CELL_STYLE, formatDisplayValue, parseSpreadsheetClipboard } from "@open-office/spreadsheet-ui";
import type { CellModel, DataValidationRule } from "@open-office/schema/artifact";
import { externalPaste, inputLiteral, typedEntry } from "../src/spreadsheet/spreadsheetInput.js";
import { groupedAmounts, numberEntry, percentEditText } from "../src/spreadsheet/numericEntry.js";
const area={startRow:0,endRow:0,startColumn:0,endColumn:3};
const target=(numberFormat:string|null):CellModel=>({row:0,column:0,value:null,attrs:{},style:{...EMPTY_CELL_STYLE,numberFormat}});
const entry=(s:string,f:string|null=null)=>typedEntry(s,[],0,0,target(f));
const display=(s:string)=>{
  const result=entry(s);
  return formatDisplayValue(result.value,result.numberFormat);
};

describe("单元格输入与格式推断",()=>{
  it("百分比目标中的整数字面量表示百分点，小数保留比例，显式百分号只缩放一次",()=>{
    for (const [text,value] of [
      ["10",0.1],["0.1",0.1],["1",0.01],["-1",-0.01],["-.25",-0.25],["-25%",-0.25],
      ["10.5％",0.105],[".5%",0.005],["0%",0],["0.29%",0.0029],["1.5e2%",1.5],["1.0e-1",0.1],
      ["1,234.5%",12.345],["50.0125%",0.500125],["00123","00123"],
    ] as const) expect(entry(text,"0.00%").value,text).toBe(value);
    expect(entry("=1/10","0.00%").value).toBeUndefined();
    expect(entry("0.000001%")).toMatchObject({value:1e-8,numberFormat:"0.000000%"});
    for (const n of [0,0.29,0.123456789012345,12.345,-0.1,123456789012345,1e-15,1e24,0.0029]) {
      const text=percentEditText(n,"0.0%")!;
      expect(text).toContain("%");
      expect(entry(text,"0.0%").value,text).toBe(n);
    }
  });
  it("显式货币、千位、负数、百分比与全角标点推断原值和小数位",()=>{
    expect(entry("￥1,234.50")).toEqual({value:1234.5,numberFormat:"¥#,##0.00"});
    expect(display("€12")).toBe("€12.00");
    expect(display("($1,250.008)")).toBe("-$1,250.008");
    expect(display("£-1.01")).toBe("-£1.01");
    expect(display("1,234.0")).toBe("1,234.0");
    expect(display("1,234")).toBe("1,234");
    expect(display("15.0％")).toBe("15.0%");
    expect(entry("-¥12.5","¥#,##0.000")).toEqual({value:-12.5});
    expect(entry("€10","¥#,##0.00").value).toBe("€10");
    for(const s of ["1,2","1,,222","1,234,56","1,23.45","12,345.6.7","%","(.5)","45%%",
      "$10%","€1,234.00元","+-3%","12%a","-(-£10)","1e309%","1e-323%","$1234567890123456","00123%"])
      expect(entry(s).value,s).toBe(s);
  });
  it("日期、日期时间、时刻和累计时长采用工作簿日期系统，避免误判短编号",()=>{
    expect(entry("2024-02-29")).toEqual({value:45351,numberFormat:"yyyy-mm-dd"});
    expect(display("2024/2/29")).toBe("2024/02/29");
    expect(display("2024年2月29日 9:01 PM")).toBe("2024-02-29 21:01:00");
    expect(display("2024-2-29T12:03:04")).toBe("2024-02-29 12:03:04");
    expect(typedEntry("1904-01-01 12:00",[],0,0,undefined,undefined,"excel1904").value).toBe(0.5);
    expect(entry("09:30")).toEqual({value:9.5/24,numberFormat:"hh:mm"});
    expect(entry("36:00")).toEqual({value:1.5,numberFormat:"[h]:mm:ss"});
    expect(display("1:05:06 pm")).toBe("13:05:06");
    for(const s of ["4-1","01/03","2024.12.31","2028-02-30","1900-02-29","2024-06-01Z","23:60","36:10 pm"])
      expect(entry(s).value,s).toBe(s);
  });
  it("显式文本、下拉、隐私与数字校验的优先级",()=>{
    const list:DataValidationRule={range:area,id:"a",allowBlank:true,errorMessage:null,kind:{type:"list",value:["12%","￥100","2026-07-15"]}};
    for(const s of ["12%","￥100","2026-07-15","03:30"]) {
      expect(entry(s,"@").value).toBe(s);
      expect(entry("'"+s).value).toBe(s);
      expect(inputLiteral(s,null,undefined,[list])).toBe(s);
      for(const policy of [{},{wholeRow:true}]) expect(inputLiteral(s,null,policy,[])).toBe(s);
    }
    expect(inputLiteral("11","0.00%",{wholeRow:true},[])).toBe(0.11);
    expect(inputLiteral("11","0.00%",{},[])).toBe("11");
    expect(entry("'=1+1").value).toBe("=1+1");
    expect(entry("13800001111","@").value).toBe("13800001111");
    expect(entry("123456789012345678").value).toBe("123456789012345678");
    expect(entry("001234").value).toBe("001234");
  });
  it("外部剪贴板数值不重复换算，带单位数值仍可运算，CSV 列分隔不受影响",()=>{
    const source=parseSpreadsheetClipboard("10\t10%\t¥1,234.56\t20%",{asText:true})!;
    const cells=externalPaste(source,area,"all",[],(_,c)=>target(c===3?"@":c===0?"0.0%":null),()=>undefined,undefined).cells;
    expect(cells.map(c=>c.value)).toEqual([10,.1,1234.56,"20%"]);
    expect(cells.map(c=>c.style?.numberFormat)).toEqual(["0.0%","0%","¥#,##0.00","@"]);
    expect(groupedAmounts("1,234")).toBe(false);
    expect(groupedAmounts("1,234","0.00")).toBe(true);
    expect(groupedAmounts("1,234.56\n-2,345.67")).toBe(true);
    expect(groupedAmounts("¥1,234")).toBe(true);
    expect(groupedAmounts("¥1,234","@")).toBe(true);
    expect(groupedAmounts("¥1,234.50\n120","@")).toBe(true);
    expect(groupedAmounts("2,3.00,4")).toBe(false);
    expect(numberEntry("1,234.56","@",false)).toBeUndefined();
  });
});
