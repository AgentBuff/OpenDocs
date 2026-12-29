import { expect, it } from "vitest";
import { parseSpreadsheetModel } from "../src/artifact.js";

const chart = {
  id: "c", title: "支出", type: "bar", seriesInRows: true, showLegend: false, showDataLabels: true,
  range: { startRow: 0, startColumn: 0, endRow: 5, endColumn: 1 },
};
const parse = (charts: unknown) => parseSpreadsheetModel({
  sheets: [{ id: "s", name: "数据", cells: [], metadata: { charts } }],
}).sheets[0].metadata;

it("keeps charts on their worksheet and accepts sheets without charts", () => {
  expect(parse(undefined).charts).toBeUndefined();
  expect(parse([chart]).charts).toEqual([chart]);
  expect(parse([{ ...chart, type: "donut" }]).charts?.[0].type).toBe("donut");
});

it("rejects invalid chart types, identities, ranges, flags and renderer data", () => {
  for (const charts of [
    null, {}, [chart, chart], [{ ...chart, id: " " }], [{ ...chart, type: "unknown" }],
    [{ ...chart, showLegend: "true" }], [{ ...chart, svg: "<svg />" }],
    ...[{ endColumn: 16_384 }, { endRow: 1_048_576 }, { startRow: 6 }, { startColumn: -1 }]
      .map(patch => [{ ...chart, range: { ...chart.range, ...patch } }]),
  ]) expect(() => parse(charts)).toThrow();
});

it("validates worksheet chart positions and extents independently of their source range", () => {
  const frame = { x: 0, y: 32_000_000, width: 4096, height: 128 };
  expect(parse([{ ...chart, frame }]).charts?.[0].frame).toEqual(frame);
  for (const patch of [{ x: 16_000_001 }, { y: 32_000_001 }, { x: -1 }, { y: 1.5 },
    { width: 199 }, { height: 127 }, { height: 4097 }, { width: 4097 }, { x: undefined }, { zoom: 2 }]) {
    expect(() => parse([{ ...chart, frame: { ...frame, ...patch } }])).toThrow();
  }
});
