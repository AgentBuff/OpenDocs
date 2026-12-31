import { describe, expect, it } from "vitest";
import { nextRosterBlank, accountRange, matchAccounts, rosterChanges, rosterProgress } from "../src/spreadsheet/rosterTools.js";

describe("按工作表账号列生成待核对名单", () => {
  it("使用实际行号，校验单列、边界和只读表头", () => {
    const parse = (text: string) => accountRange(text, 27, 1000, true);
    expect(parse("A")).toEqual({ column: 0, start: 1, end: 999 });
    expect(parse("aA1 ： AA20")).toEqual({ column: 26, start: 1, end: 19 });
    expect(parse("A1000")).toEqual({ column: 0, start: 999, end: 999 });
    expect(accountRange("A1", 1, 1, false)).toEqual({ column: 0, start: 0, end: 0 });
    for (const text of ["", "AB", "A1", "A1:B3", "C9:C3", "A2:A1001", "A0", "A2:A", "工作表!A", "AC1", "A:A"]) {
      expect(parse(text)).toBeUndefined();
    }
  });
  it("只接收编辑者账号原文，不将姓名、数字、公式、近似值或已有行转换为授权", () => {
    const saved = [{ row: 11, userId: "old" }], draft = [{ row: 5, userId: "old" }];
    const users = ["bob", "12345", "张 三"];
    const cells = ["bob","bob","Bob","bob "," 张 三","bob","张 三",12345,"12345","陈某","bob","bob","bob","bob",""]
      .map((value,row) => ({row,column:0,value,formula: row===10 ? '="bob"' : null})).reverse();
    cells.push({row:1,column:1,value:"张 三",formula:null});
    const result = matchAccounts(cells, accountRange("A1:A13", 2, 100, true)!, users, saved, draft);
    expect(result.available).toBe(4);
    expect(result.matches.filter(m=>m.userId)).toEqual([
      {row:1,userId:"bob"}, {row:6,userId:"张 三"}, {row:8,userId:"12345"}, {row:12,userId:"bob"},
    ]);
    expect(result.matches.filter(m=>m.reason).map(m=>m.reason)).toEqual([
      "未匹配","未匹配","未匹配","名单中已有此行","非文本","未匹配","公式","已分配",
    ]);
    expect(JSON.stringify(result)).not.toContain("陈某");
  });
  it("按行区分新增、改派和收回，不受名单重新排序影响", () => {
    const a = { row: 1, userId:"a" }, b = { row:10, userId:"b" };
    expect(rosterChanges([a,b], [b,a])).toEqual({ added:0, reassigned:0, removed:0 });
    expect(rosterChanges([a,b], [{row:10,userId:"a"}, {row:20,userId:"b"}])).toEqual({added:1,reassigned:1,removed:1});
  });
});

describe("按名单检查指定填写列", () => {
  it("只统计已分配行，0、false 和公式有值，空白字符不算，保留真实行号与首个空位", () => {
    const result = rosterProgress([
      {row:0,column:1,value:"表头"}, {row:1,column:0,value:"工号"}, {row:1,column:1,value:"  "},
      {row:2,column:1,value:0}, {row:2,column:5,value:false}, {row:3,column:1,value:"未分配记录"},
      {row:999999,column:5,formula:'=""'},
    ], [{row:1,userId:"writer"},{row:2,userId:"writer"},{row:999999,userId:"second"}], [1,5]);
    expect(result.totals).toEqual({empty:1,partial:1,full:1});
    expect(result.rows.map(r=>[r.row,r.next,r.count])).toEqual([[1,1,0],[2,undefined,2],[999999,1,1]]);
  });
});

describe("填写人定位空白", () => {
  const common = {
    rows: [1,7,12], columns: [1,4,9], visible: (r: number) => r !== 7,
    editable: (_r: number, c: number) => c > 1,
    read: (row: number,column: number) => {
      if (row === 7 || column <= 1) throw Error("不应读取隐藏或受保护单元格");
      return column === 4 ? {row,column,value:0} : undefined;
    },
    restrictions: [{startRow:0,endRow:20,startColumn:0,endColumn:3}],
  };
  it("按实际行列循环一次，跳过隐藏、只读和已填 0 的格子", () => {
    const next = (row: number,column: number) => nextRosterBlank({...common,focus:{row,column}});
    expect(next(0,0)).toEqual({row:1,column:9});
    expect(next(1,4)).toEqual({row:1,column:9});
    expect(next(1,9)).toEqual({row:12,column:9});
    expect(next(6,0)).toEqual({row:12,column:9});
    expect(next(12,9)).toEqual({row:1,column:9});
    expect(next(35,0)).toEqual({row:1,column:9});
  });
  it("仅剩当前空格时能定位，全部已填、整表只读或没有分配时都返回空", () => {
    const opt = {...common,rows:[1],focus:{row:1,column:9}};
    expect(nextRosterBlank(opt)).toEqual(opt.focus);
    expect(nextRosterBlank({...opt,read:(row,column)=>({row,column,formula:"=1"})})).toBeUndefined();
    expect(nextRosterBlank({...opt,restrictions:[null]})).toBeUndefined();
    expect(nextRosterBlank({...opt,rows:[]})).toBeUndefined();
  });
});
