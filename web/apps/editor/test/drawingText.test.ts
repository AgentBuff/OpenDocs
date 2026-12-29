import { it, expect } from "vitest";
import { drawingLines } from "../src/runtime/drawingText.js";

it("keeps punctuation with the preceding word beside a drawing and widens below it", () => {
  const lines = drawingLines(
    "请先检查，确认后继续编写。",
    () => 1,
    (i) => (i ? 6 : 4),
  );
  expect(lines).toEqual(["请先检", "查，确认后继", "续编写。"]);
  expect(
    drawingLines(
      "填写《测试》",
      () => 1,
      () => 3,
    ),
  ).toEqual(["填写", "《测", "试》"]);
  expect(
    drawingLines(
      "安排？！请看",
      () => 1,
      () => 3,
    ),
  ).toEqual(["安", "排？！", "请看"]);
});

it("preserves emoji, combining marks, and intentional blank lines in drawing text", () => {
  expect(
    drawingLines(
      "👩🏽‍💻e\u0301\r\n\n完\n",
      () => 1,
      () => 1,
    ),
  ).toEqual(["👩🏽‍💻", "e\u0301", "", "完", ""]);
  expect(
    drawingLines(
      "项目，",
      () => 1,
      () => 2,
      Infinity,
      true,
    ),
  ).toEqual(["项目", "，"]);
  expect(
    drawingLines(
      "（检）测",
      () => 1,
      () => 0,
      3,
    ),
  ).toEqual(["（", "检", "）"]);
});
