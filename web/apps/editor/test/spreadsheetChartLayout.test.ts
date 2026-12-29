import { expect, it } from "vitest";
import { changeChartFrame, chartFrame, chartHandles } from "../src/spreadsheet/chartLayout.js";

const box = { x: 300, y: 280, width: 416, height: 256 };

it("keeps the opposite edges fixed for every chart resize handle", () => {
  for (const handle of Object.keys(chartHandles) as (keyof typeof chartHandles)[]) {
    const next = changeChartFrame(box, handle, -20, 35);
    expect(next.x).toBe(handle.includes("w") ? 280 : 300);
    expect(next.y).toBe(handle.includes("n") ? 315 : 280);
    expect(next.x + next.width).toBe(handle.includes("e") ? 696 : 716);
    expect(next.y + next.height).toBe(handle.includes("s") ? 571 : 536);
  }
});

it("keeps chart geometry inside schema limits even when dragging past the opposite corner", () => {
  expect(changeChartFrame(box, "nw", 800, 800)).toEqual({ x: 516, y: 408, width: 200, height: 128 });
  expect(changeChartFrame(box, "nw", -500, -500)).toEqual({ x: 0, y: 0, width: 716, height: 536 });
  expect(changeChartFrame(box, "se", 8000, 8000)).toEqual({ ...box, width: 4096, height: 4096 });
  expect(changeChartFrame(box, "move", -500, 12.52)).toEqual({ ...box, x: 0, y: 293 });
  expect(changeChartFrame(box, "move", 2e8, 2e8)).toEqual({ ...box, x: 16_000_000, y: 32_000_000 });
  expect(chartFrame(box, 2)).toEqual(box);
  expect(chartFrame(undefined, 2).y).toBeGreaterThan(chartFrame(undefined, 1).y);
});
