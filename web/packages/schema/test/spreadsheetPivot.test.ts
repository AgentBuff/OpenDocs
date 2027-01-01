import { expect, it } from "vitest";
import { parseSpreadsheetModel } from "../src/artifact.js";

const range = { startRow: 0, endRow: 15, startColumn: 0, endColumn: 3 };
const source = { sheetId: "src", range };
const output = { startRow: 1, endRow: 4, startColumn: 1, endColumn: 4 };
const fields = { rowField: 0, columnField: 1, valueField: 3, aggregation: "sum", filterField: 2, filterValue: "",
  rowLabel: null, columnLabel: null, valueLabel: "销售额", rowSort: "ascending", columnSort: null };
const pivot = { id: "p", source, fields, output };
const parse = (pivots: object[]) => parseSpreadsheetModel({ sheets: [
  { id: "out", name: "结果", metadata: { pivots }, cells: [] },
  { id: "src", name: "明细", cells: [] },
] });

it("retains blank-value filters and forward references", () => {
  expect(parse([pivot]).sheets[0].metadata.pivots).toEqual([pivot]);
});

it("rejects invalid sources, fields, collisions and unbounded results", () => {
  for (const bad of [
    { source: { sheetId: "missing", range } }, { source: { sheetId: "out", range } },
    { source: { ...source, range: { ...range, endRow: 0 } } }, { source: { ...source, range: { ...range, endRow: 999999 } } },
    { output: { ...output, endRow: 700000 } }, { output: { ...output, endColumn: 16384 } },
    { output: { ...output, startRow: 4 } }, { extra: true },
    ...[{ rowField: -1 }, { columnField: 4 }, { valueField: 1.5 }, { filterField: null }, { aggregation: "custom" },
      { rowSort: "desc" }, { valueLabel: " " }, { unsafe: true }].map(patch => ({ fields: { ...fields, ...patch } })),
  ]) expect(() => parse([{ ...pivot, ...bad }])).toThrow();
  expect(() => parse([pivot, { ...pivot, id: "other" }])).toThrow();
  expect(() => parse([pivot, { ...pivot, output: { ...output, startRow: 6, endRow: 9 } }])).toThrow();
});

it("validates each nested field, sort, caption and measure pair against the source", () => {
  const level = { field: 2, sort: "descending", label: "渠道" };
  const measure = { field: 3, aggregation: "average", label: null };
  const multi = { ...pivot, output: { ...output, endRow: 12, endColumn: 10 },
    fields: { ...fields, rowLevels: [level], columnLevels: [{ ...level, field: 0 }], additionalValues: [measure] } };
  expect(parse([multi]).sheets[0].metadata.pivots).toEqual([multi]);
  for (const patch of [
    { rowLevels: [{ field: 0 }] }, { rowLevels: [level, level] }, { columnLevels: [{ field: 1 }] },
    { columnField: null }, { columnLevels: [{ field: 4 }] }, { rowLevels: [{ ...level, sort: "asc" }] },
    { rowLevels: [{ ...level, label: " " }] }, { columnLevels: null }, { rowLevels: [{ ...level, unknown: 1 }] },
    { additionalValues: [measure, measure] }, { additionalValues: [{ ...measure, aggregation: "sum" }] },
    { additionalValues: [{ ...measure, field: 4 }] }, { additionalValues: [{ ...measure, aggregation: "avg" }] },
    { additionalValues: [{ ...measure, label: "a".repeat(129) }] },
    { additionalValues: Array.from({ length: 8 }, (_, i) => ({ field: i % 4, aggregation: i < 4 ? "max" : "min" })) },
  ]) expect(() => parse([{ ...multi, fields: { ...multi.fields, ...patch } }])).toThrow();
});

it("preserves explicit blank members and refuses ambiguous filters or orphaned subtotals", () => {
  const level = { field: 2, sort: null, label: null };
  const multi = { ...pivot, output: { ...output, endRow: 12, endColumn: 10 },
    fields: { ...fields, rowLevels: [level], columnLevels: [level], rowSubtotals: true, columnSubtotals: true,
      additionalFilterValues: ["门店", "线上"] } };
  expect(parse([multi]).sheets[0].metadata.pivots).toEqual([multi]);
  for (const patch of [
    { rowLevels: [] }, { columnLevels: [] }, { rowSubtotals: 1 }, { columnSubtotals: null },
    { additionalFilterValues: [""] }, { additionalFilterValues: ["A", "A"] }, { additionalFilterValues: [12] },
    { filterValue: null }, { filterField: null }, { additionalFilterValues: null }
  ]) expect(() => parse([{ ...multi, fields: { ...multi.fields, ...patch } }])).toThrow();
});

it("allows only ordered, distinct omissions of parent levels on enabled axes", () => {
  const level = (field: number) => ({ field, sort: null, label: null });
  const nested = { ...fields, rowLevels: [level(1), level(2), level(3)], columnLevels: [level(0), level(2)],
    rowSubtotals: true, columnSubtotals: true, hiddenRowSubtotals: [0, 2], hiddenColumnSubtotals: [1] };
  expect(parse([{ ...pivot, fields: nested }]).sheets[0].metadata.pivots![0].fields).toEqual(nested);
  for (const patch of [
    { rowSubtotals: false }, { columnSubtotals: false }, { hiddenColumnSubtotals: [2] },
    ...[null, "0", [3], [-1], [0.5], [1, 1], [2, 1], [0, 1, 2]].map(hiddenRowSubtotals => ({ hiddenRowSubtotals })),
  ]) expect(() => parse([{ ...pivot, fields: { ...nested, ...patch } }])).toThrow();
});

it("allows distinct displays of one aggregate and normalizes the default", () => {
  const measure = { field: 3, aggregation: "sum", label: null };
  const read = (showAs: unknown, other: unknown) => parse([{ ...pivot, fields: { ...fields, showAs,
    additionalValues: [{ ...measure, showAs: other }] } }]).sheets[0].metadata.pivots![0].fields;
  for (const mode of ["percentOfGrandTotal","percentOfRow","percentOfColumn","percentOfParentRow","percentOfParentColumn","index"]) {
    expect(read("normal",mode)).toEqual({ ...fields, additionalValues: [{ ...measure, showAs: mode }] });
    expect(read(mode,"normal")).toEqual({ ...fields, showAs: mode, additionalValues: [measure] });
    expect(() => read(mode,mode)).toThrow();
  }
  for (const invalid of ["normal", undefined, null, false, "pct"]) {
    expect(() => read(invalid,"normal")).toThrow();
    expect(() => read("normal",invalid)).toThrow();
  }
});

it("identifies each pivot series by axis, grouped source field and optional raw member", () => {
  const row = { axis: "row", field: 0 };
  const col = { axis: "column", field: 1 };
  const read = (patch: object) => parse([{ ...pivot, fields: { ...fields, ...patch } }]).sheets[0].metadata.pivots![0].fields;
  for (const showAs of ["runningTotal", "percentRunningTotal", "rankAscending", "rankDescending"]) {
    expect(read({ showAs, base: col }).base).toEqual(col);
    for (const base of [undefined, { ...row, item: "previous" }, { ...col, field: 0 }, { ...row, extra: 2 }, { ...row, axis: "sheet" }])
      expect(() => read({ showAs, base })).toThrow();
  }
  for (const showAs of ["differenceFrom", "percentDifferenceFrom", "percentOfBase"]) {
    const measure = { field: 3, aggregation: "sum", label: null, showAs };
    const base = { ...row, item: { value: "" } };
    const additionalValues = ["previous", "next", { value: "previous" }].map(item => ({ ...measure, base: { ...row, item } }));
    expect(read({ showAs, base, additionalValues })).toEqual({ ...fields, showAs, base, additionalValues });
    for (const other of [base, row, { ...row, item: "bad" }, { ...row, item: { value: "", extra: true } }])
      expect(() => read({ showAs, base, additionalValues: [{ ...measure, base: other }] })).toThrow();
  }
  expect(() => read({ base: row })).toThrow();
});

it("a report filter reserves its label and spacer only with a filter field", () => {
  const outputWithHeader = { ...output, endRow: 6 };
  const withHeader = { ...pivot, output: outputWithHeader, fields: { ...fields, filterHeader: true } };
  expect(parse([withHeader]).sheets[0].metadata.pivots).toEqual([withHeader]);
  expect(() => parse([{ ...withHeader, output }])).toThrow();
  expect(() => parse([{ ...withHeader, fields: { ...withHeader.fields, filterField: null, filterValue: null } }])).toThrow();
  expect(() => parse([{ ...withHeader, fields: { ...withHeader.fields, filterHeader: "true" } }])).toThrow();
});
