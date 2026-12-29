import { expect, it } from "vitest";
import { parseSpreadsheetModel, type SmartTable } from "../src/artifact.js";

const table: SmartTable = {
  version: 1,
  fields: [
    { name: "活动", kind: "text", options: [] },
    { name: "日期", kind: "date", options: [] },
    { name: "阶段", kind: "select", options: ["准备", "完成"] },
    { name: "人数", kind: "number", options: [] },
    { name: "启动", kind: "checkbox", options: [] },
    { name: "封面", kind: "image", options: [] },
  ],
  announcement: "活动组",
  views: [{ name: "日历", kind: "calendar", start: 1, query: "", descending: false }],
};
const headers = table.fields.map(({ name: value }, column) => ({ column, row: 0, value, attrs: {} }));
const parse = (smartTable: unknown, records: unknown[] = [], head: unknown[] = headers) =>
  parseSpreadsheetModel({
    sheets: [{ name: "计划", id: "tasks", metadata: { smartTable }, cells: [...head, ...records] }],
  });
it("retains typed smart views and allows a sparse record with false and zero", () => {
  const values = ["校对", "2024-02-29", "准备", 0, false];
  const model = parse(
    table,
    values.map((value, column) => ({ row: 2, column, attrs: {}, value })),
  );
  expect(model.sheets[0].metadata.smartTable).toEqual(table);
  expect(model.sheets[0].cells.slice(-5).map((c) => c.value)).toEqual(values);
});
it("rejects invalid headers, field choices, versions and dangling view dependencies", () => {
  const v = table.views[0];
  for (const update of [
    { version: 2 },
    { fields: [] },
    { fields: [...table.fields, table.fields[0]] },
    { extra: 1 },
    { fields: table.fields.map((f) => (f.kind === "select" ? { ...f, options: ["甲", "甲"] } : f)) },
    ...[
      {},
      { start: 0 },
      { start: undefined },
      { filter: 6 },
      { sort: 5 },
      { group: -1 },
      { kind: "board" },
      { kind: "gantt" },
      { kind: "other" },
    ].map((p) => ({ views: Object.keys(p).length ? [{ ...v, ...p }] : [v, v] })),
  ])
    expect(() => parse({ ...table, ...update })).toThrow();
  expect(() => parse(table, [], headers.slice(1))).toThrow();
});
it("checks every non-empty cell against its field on the snapshot boundary", () => {
  for (const [column, value] of [
    false,
    "2023-02-29",
    "无效状态",
    "3",
    1,
    "https://example.org/test.png",
    "越界",
  ].entries())
    expect(() => parse(table, [{ row: 1, column, attrs: {}, value }])).toThrow();
  expect(() => parse(table, [{ row: 1, column: 3, formula: "SUM(A1:A2)", attrs: {} }])).toThrow();
});

it("validates chart measures and referenced trigger, filter and date columns", () => {
  const chart = { title: "活动人数", group: 2, value: 3, aggregation: "sum", kind: "column", wide: false };
  const rule = { id: "daily", trigger: "due", name: "活动提醒", column: 1, enabled: true, recipient: "", filter: 2, equals: "准备" };
  const definition = { ...table, dashboard: [chart], automations: [rule] };
  expect(parse(definition).sheets[0].metadata.smartTable).toEqual(definition);
  for (const change of [
    { kind: "metric" }, { kind: "pie" }, { group: 5 }, { value: 1 }, { aggregation: "count" },
    { title: "" }, { value: undefined }, { wide: 1 }, { sql: "other" },
  ]) expect(() => parse({ ...table, dashboard: [{ ...chart, ...change }] })).toThrow();
  for (const change of [
    { column: 999 }, { column: 3 }, { column: undefined }, { equals: "" }, { id: "" }, { filter: 5 },
    { trigger: "created" }, { trigger: "other" }, { enabled: "true" }, { recipient: " " }, { extra: [] },
  ]) expect(() => parse({ ...table, automations: [{ ...rule, ...change }] })).toThrow();
  expect(() => parse({ ...table, automations: [rule, rule] })).toThrow();
  expect(() => parse({ ...table, dashboard: Array(33).fill(chart) })).toThrow();
});

it("validates smart view grouping, ordering and additional filters", () => {
  const view = { ...table.views[0], kind: "grid", group: 0, subgroups: [2, 3], sort: 2,
    thenBy: [{ column: 3, descending: true }], conditions: [{ column: 0, query: "课程" }] };
  const read = (patch: object) => parse({ ...table, views: [{ ...view, ...patch }] });
  expect(read({}).sheets[0].metadata.smartTable?.views[0]).toEqual(view);
  expect(read({kind:"board"}).sheets[0].metadata.smartTable?.views[0]).toEqual({...view,kind:"board"});
  for (const patch of [{ subgroups: [0] }, { subgroups: [5] }, { kind:"board", subgroups:[2,2] },
    {kind:"board",group:undefined}, {kind:"board",subgroups:[1,2,3]}, {kind:"calendar"}, { sort: 3 },
    { thenBy: [{ column: 99, descending: true }] }, { conditions: [{ column: 1, query: " " }] },
    { conditions: [{ column: 5, query: "图片" }] }]) expect(() => read(patch)).toThrow();
});

it("accepts only unique configured choices and valid deleted row references", () => {
  const meta = { ...table, fields: table.fields.map((f, i) => i === 2 ? { ...f, kind: "multiSelect" } : f),
    deletedRecords: [{ row: 3, revision: 4 }] };
  const row = (value: string) => [{ row: 1, column: 2, attrs: {}, value }];
  expect(parse(meta, row("完成,准备")).sheets[0].metadata.smartTable).toEqual(meta);
  for (const value of ["完成,完成", "准备,", "未知"]) expect(() => parse(meta, row(value))).toThrow();
  for (const deletedRecords of [[{ row: 0, revision: 1 }], [{ row: 1, revision: 0 }], [...meta.deletedRecords, ...meta.deletedRecords]])
    expect(() => parse({ ...meta, deletedRecords })).toThrow();
});

it("成员和关联记录仅接受单个账号和规范的版本引用", () => {
  const ref = "ef56da99-e55d-4ebd-b83a-e63213fd8209@5:0:12";
  for (const [kind, good, bad] of [
    ["member", "design-01", ["a,b", "user role", "a".repeat(129)]],
    ["relation", ref, ["a", ref + "#text", ref.replace("@5", "@0"), ref.replace(":12", ":0"), ref.replace(":12", ":1048576")]],
  ] as const) {
    const model = { ...table, fields: [{ ...table.fields[0], kind }, ...table.fields.slice(1)] };
    const read = (value: string) => parse(model, [{ row: 1, column: 0, attrs: {}, value }]);
    expect(read(good).sheets[0].cells.at(-1)?.value).toBe(good);
    for (const value of bad) expect(() => read(value)).toThrow();
  }
});
