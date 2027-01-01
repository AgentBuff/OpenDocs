import { nextSheetAccess } from "../src/spreadsheet/sharedSheetAccess.js";
import { movedRosterDraft, reconnectedDraft, reconnectLifetime, type RosterDraft } from "../src/spreadsheet/movedRosterDraft.js";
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
  it("重连只恢复同一账号和权限内的短期输入，拒绝跨文件、换人、过期及改派", () => {
    const principal = JSON.stringify(["tenant", "bob"]);
    const draft = {...saved, principal, disconnectedAt: Date.now()};
    expect(reconnectedDraft(draft,"file",principal,saved.policy)).toMatchObject({...saved.draft, reconnected:true});
    for (const other of [undefined, JSON.stringify(["other","bob"]), JSON.stringify(["tenant","ann"])]) {
      expect(reconnectedDraft(draft,"file",other,saved.policy)).toBeUndefined();
    }
    expect(reconnectedDraft(draft,"other",principal,saved.policy)).toBeUndefined();
    expect(reconnectedDraft({...draft,disconnectedAt:Date.now()-reconnectLifetime},"file",principal,saved.policy)).toBeUndefined();
    expect(reconnectedDraft(draft,"file",principal,next)).toBeUndefined();
    expect(reconnectedDraft(draft,"file",principal,{...saved.policy, version:6})).toBeUndefined();
    expect(movedRosterDraft(draft,"file",next)).toBeUndefined();
  });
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

describe("权限变更与编辑会话", () => {
  const base = { sheetId: "s", column: 0, wholeRow: true, hiddenRows: [] };
  const assigned = { ...base, assignedRows: [1] };
  const policy: SpreadsheetPolicy = { version: 3, rules: [], privateColumns: [assigned] };
  const session = nextSheetAccess(undefined, policy);

  it("只保留连续且本人授权不变的会话，页面代次不进入权限对象", () => {
    expect(nextSheetAccess(session, structuredClone(policy))).toBe(session);
    const next = { ...policy, version: 4 };
    const kept = nextSheetAccess(session, next);
    expect(kept.generation).toBe(session.generation);
    expect(kept.policy).toBe(next);
    expect(nextSheetAccess(kept, { ...next, version: 6 }).generation).not.toBe(kept.generation);
    expect(nextSheetAccess(session, { ...next, privateColumns: [{ ...assigned, assignedRows: [] }] }).generation)
      .not.toBe(session.generation);
  });
  it("同版合并范围与填写列变更必须重置编辑器，连续多次改变也不能复用代次", () => {
    const view = { sheetId: "s", defaultAccess: "view" as const, members: {},
      range: { startRow: 1, endRow: 1, startColumn: 0, endColumn: 1 } };
    const restricted = nextSheetAccess(session, { ...policy, rules: [view] });
    const restored = nextSheetAccess(restricted, policy);
    expect(new Set([session.generation, restricted.generation, restored.generation]).size).toBe(3);
    const paused = { ...assigned, inputPolicy: { columns: [], allColumns: true, paused: true } };
    expect(nextSheetAccess(restored, { ...policy, privateColumns: [paused] }).generation).not.toBe(restored.generation);
  });
  it("同版先填先得刷新隐藏行，修改脱敏提示保留编辑，跳过中间权限则重置", () => {
    const first = nextSheetAccess(undefined, { ...policy, privateColumns: [base] });
    const claimed = { ...base, hiddenRows: [2, 3] };
    const changed = nextSheetAccess(first, { ...policy, privateColumns: [claimed] });
    expect(changed.generation).toBe(first.generation);
    expect(cellAccess(changed.policy, "s", 3, 1)).toBe("hidden");
    const masked = { ...claimed, maskRules: [{ column: 0, kind: "mobile" as const }] };
    const update = (version: number) => nextSheetAccess(changed, { ...policy, version, privateColumns: [masked] });
    expect(update(4).generation).toBe(changed.generation);
    expect(update(5).generation).not.toBe(changed.generation);
  });
});
