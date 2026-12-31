import { movedRosterDraft, type RosterDraft } from "../src/spreadsheet/movedRosterDraft.js";
import { describe, expect, it } from "vitest";
import { parseRoster } from "../src/spreadsheet/SpreadsheetRoster.js";
import { cellAccess, rangeEditable, rangeVisible } from "../src/spreadsheet/SpreadsheetProtection.js";
import type { SpreadsheetPolicy } from "../src/api.js";

describe("指定人员分行填写", () => {
  it("按表面行号导入并检查重复、越界、只读表头和未知账号", () => {
    const parse = (v: string) => parseRoster(v, ["bob", "张 三"], true, 1000);
    expect(parse("2\tbob\r\n1000\t张 三\n")).toEqual({ assignments: [{ row: 1, userId: "bob" }, { row: 999, userId: "张 三" }] });
    expect(parse("")).toEqual({ assignments: [] });
    for (const text of ["2 bob\n2 张 三", "1001 bob", "1 bob", "2 unknown", "2", "0 bob", "2.5 bob"]) expect(parse(text).error).toBeTruthy();
  });
  it("缺省隐藏所有未分配行，整段操作检查中间的空隙，已有区域保护优先", () => {
    const policy: SpreadsheetPolicy = { version: 1, rules: [], privateColumns: [
      { sheetId: "s", column: 0, publicHeader: true, wholeRow: true, hiddenRows: [], assignedRows: [1,2,4,999999] }
    ] };
    const range = (startRow: number, endRow: number) => ({ startRow, endRow, startColumn: 0, endColumn: 16383 });
    expect(cellAccess(policy, "s", 0, 0)).toBe("view");
    expect(cellAccess(policy, "s", 3, 16383)).toBe("hidden");
    expect(cellAccess(policy, "s", 999999, 0)).toBe("edit");
    expect(rangeVisible(policy, "s", range(0,2))).toBe(true);
    expect(rangeEditable(policy, "s", range(0,2))).toBe(false);
    expect(rangeEditable(policy, "s", range(1,2))).toBe(true);
    expect(rangeVisible(policy, "s", range(2,4))).toBe(false);
    expect(rangeEditable(policy, "s", range(1,999999))).toBe(false);
    policy.rules.push({ sheetId: "s", defaultAccess: "hidden", range: range(2,2), members: {} });
    expect(rangeVisible(policy, "s", range(1,2))).toBe(false);
    expect(cellAccess(policy, "s", 2, 1)).toBe("hidden");
    expect(cellAccess(policy, "other", 2, 1)).toBe("edit");
  });
});

describe("名单调整时恢复草稿", () => {
  const saved: RosterDraft = {
    id: "file",
    policy: { version: 5, rules: [], privateColumns: [
      { sheetId: "s", column: 0, wholeRow: true, hiddenRows: [], assignedRows: [1, 5] }
    ] },
    draft: { sheetId: "s", kind: "grid", cell: { row: 5, column: 2 }, value: "草稿", baseline: "原文" }
  };
  const rule = { ...saved.policy.privateColumns![0], assignedRows: [1, 8], axisRevision: 6, columnMoves: [
    { at: 2, count: 3, insert: true }, { at: 1, count: 2, insert: false }
  ] };
  const next: SpreadsheetPolicy = { version: 6, rules: [], privateColumns: [rule] };
  it("按分配序号和连续列操作恢复，保留用于冲突检测的原文", () => {
    expect(movedRosterDraft(saved, "file", next)).toEqual({ ...saved.draft, cell: { row: 8, column: 3 } });
    expect(saved.draft.cell).toEqual({ row: 5, column: 2 });
  });
  it("删除原列、撤权、间隔多个版本、不同文档或公式都不迁移", () => {
    for (const change of [{ columnMoves: [{ at: 2, count: 1, insert: false }] },
      { assignedRows: [1] }, { columnMoves: undefined }, { axisRevision: undefined }]) {
      expect(movedRosterDraft(saved, "file", { ...next, privateColumns: [{...rule, ...change}] })).toBeUndefined();
    }
    const range = {startRow: 8, endRow: 8, startColumn: 3, endColumn: 3};
    expect(movedRosterDraft(saved, "file", {...next, rules: [{sheetId: "s", range, defaultAccess: "view", members: {}}]})).toBeUndefined();
    expect(movedRosterDraft(saved, "other", next)).toBeUndefined();
    expect(movedRosterDraft(saved, "file", {...next, version: 7})).toBeUndefined();
    expect(movedRosterDraft({...saved, draft: {...saved.draft, value: " =B3"}}, "file", next)).toBeUndefined();
  });
});
