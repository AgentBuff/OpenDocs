import { expect, it } from "vitest";
import { parseSpreadsheetModel } from "../src/artifact.js";
import { parseSpreadsheetGridProjection } from "../src/api.js";

const workbook = (hyperlink: unknown, extra = {}) =>
  parseSpreadsheetModel({
    sheets: [
      { id: "s", name: "数据", metadata: {}, cells: [{ row: 0, column: 0, value: 3, attrs: { ...extra, hyperlink } }] },
    ],
  });
const grid = (hyperlink: unknown, extra = {}) =>
  parseSpreadsheetGridProjection({
    sheetId: "s",
    startRow: 0,
    endRow: 1,
    startColumn: 0,
    endColumn: 1,
    cellCount: 1,
    sparse: true,
    values: {},
    cells: [{ address: { sheetId: "s", row: 0, column: 0 }, value: 3, attrs: { ...extra, hyperlink } }],
  });

it("preserves hyperlinks separately from numeric values", () => {
  const hyperlink = "https://example.org/产品?a=1&b=2#季度";
  for (const cell of [workbook(hyperlink).sheets[0].cells[0], grid(hyperlink).cells[0]]) {
    expect(cell).toMatchObject({ value: 3, attrs: { hyperlink } });
  }
});
it.each([
  null,
  1,
  {},
  "//example.org",
  "javascript:alert(1)",
  "https://user:p@example.org",
  "file:///a",
  "https://example.org/\npath",
  "https://example.org/\\path",
  "https://example.org/" + "界".repeat(2800),
])("rejects invalid links in both snapshots and projections (%#)", (value) => {
  expect(() => workbook(value)).toThrow(/hyperlink/);
  expect(() => grid(value)).toThrow(/hyperlink/);
});

it("validates internal targets after reading all worksheet IDs", () => {
  const parse = (attrs: object) => parseSpreadsheetModel({ sheets: [
    { id: "a", name: "目录", metadata: {}, cells: [{ row: 0, column: 0, value: 1, attrs }] },
    { id: "b", name: "目标", metadata: {}, cells: [] },
  ] });
  const range = { startRow: 1, startColumn: 1, endRow: 2, endColumn: 2 };
  const internalLink = { sheetId: "b", range };
  expect(parse({ internalLink }).sheets[0].cells[0].attrs.internalLink).toEqual(internalLink);
  for (const attrs of [
    { hyperlink: "https://example.org", internalLink }, { internalLink: "b!A1" },
    { internalLink: { sheetId: "missing", range } }, { internalLink: { ...internalLink, extra: true } },
    ...[{ endRow: 0 }, { endColumn: 16384 }, { endRow: 1048576 }, { startRow: -1 }].map((patch) =>
      ({ internalLink: { sheetId: "b", range: { ...range, ...patch } } })),
  ]) expect(() => parse(attrs)).toThrow(/internalLink/);
});

it("checks the exact name, scope and cached address of bound internal links", () => {
  const range = { startRow: 0, endRow: 1, startColumn: 1, endColumn: 1 };
  const key = { name: "销售额", scopeSheetId: "s" };
  const target = { sheetId: "s", range, namedRange: key };
  const parse = (internalLink: unknown) => parseSpreadsheetModel({
    metadata: { namedRanges: [{ ...key, sheetId: "s", range }] },
    sheets: [{ id: "s", name: "表", metadata: {}, cells: [{ row: 0, column: 0, attrs: { internalLink } }] }],
  });
  expect(parse(target).sheets[0].cells[0].attrs.internalLink).toEqual(target);
  for (const namedRange of [{ ...key, name: "销售" }, { ...key, scopeSheetId: null }, { ...key, extra: true }]) {
    expect(() => parse({ ...target, namedRange })).toThrow(/internalLink/);
  }
  expect(() => parse({ ...target, range: { ...range, endRow: 2 } })).toThrow(/internalLink/);
});

it("checks link tips at both workbook and grid boundaries and rejects orphan tips", () => {
  const url = "https://example.org/";
  const tip = "🚀".repeat(127) + "甲";
  for (const parse of [workbook, grid]) {
    expect(() => parse(url, { linkTooltip: tip })).not.toThrow();
    for (const linkTooltip of [null, 1, true, {}, " ", "\n", "标题\u0000", "A\u2028B", "\ud800", tip + "乙"]) {
      expect(() => parse(url, { linkTooltip })).toThrow(/linkTooltip/);
    }
  }
  expect(() => parseSpreadsheetModel({ sheets: [{ id: "s", name: "S", metadata: {},
    cells: [{ row: 0, column: 0, value: 1, attrs: { linkTooltip: "orphan" } }] }] })).toThrow(/linkTooltip/);
});
