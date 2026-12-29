import { expect, it } from "vitest";
import { summarize } from "../src/spreadsheet/SmartDashboard.js";
import type { SmartChart } from "@open-office/schema/artifact";

const byStage: SmartChart = { title: "工时", kind: "bar", aggregation: "average", group: 0, value: 1, wide: false };
const rows = [
  { row: 2, values: ["设计", 0] },
  { row: 4, values: ["设计", -3] },
  { row: 5, values: ["设计"] },
  { row: 6, values: ["开发", null] },
  { row: 8, values: [undefined, 8] },
];

it("keeps a real zero, includes negative measures, and excludes missing values from averages", () => {
  expect(summarize(rows, byStage)).toEqual([
    { key: "设计", label: "设计", value: -1.5 },
    { key: "开发", label: "开发", value: null },
    { key: "", label: "（空白）", value: 8 },
  ]);
  expect(summarize(rows, { ...byStage, aggregation: "sum" }).map(g => g.value)).toEqual([-3, null, 8]);
});

it("counts sparse rows in the input projection and distinguishes unchecked from missing", () => {
  const count = { ...byStage, aggregation: "count" as const, value: undefined };
  expect(summarize(rows.slice(1), { ...count, kind: "metric", group: undefined })[0].value).toBe(4);
  const flags = [{ row: 1, values: [false] }, { row: 2, values: [null] }, { row: 3, values: [true] }];
  expect(summarize(flags, count).map(g => g.label)).toEqual(["否", "（空白）", "是"]);
  expect(summarize([], count)).toEqual([]);
});
