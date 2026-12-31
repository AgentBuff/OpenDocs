import { expect, it } from "vitest";
import { selectionWindows } from "../src/spreadsheet/useSelectionStats.js";

it("bounds sparse requests tightly and splits spills across both engine limits", () => {
  const plan = selectionWindows();
  plan.include(901, 158);
  plan.include(990, 164);
  expect([...plan.tiles.values()]).toEqual([{ startRow: 901, startColumn: 158, endRow: 990, endColumn: 164 }]);
  const crossing = selectionWindows();
  crossing.include(999, 199, 1000, 200);
  expect(crossing.tiles.size).toBe(4);
  for (const range of crossing.tiles.values()) {
    expect(range.startRow).toBe(range.endRow);
    expect(range.startColumn).toBe(range.endColumn);
  }
  const huge = selectionWindows();
  huge.include(0, 0, 1048575, 16383);
  expect(huge.tiles.size).toBe(33);
});
