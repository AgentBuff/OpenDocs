import { expect, it } from "vitest";
import { drawingTabLines } from "../src/runtime/drawingTabs.js";

const width = (text: string) => Array.from(text).length * 10;

it("projects all four tab alignments and leader spans including a fullwidth decimal", () => {
  const rows = drawingTabLines(
    "名\tA\tBC\tDE\t73．45\t甲\t乙",
    width,
    () => 666,
    {
      fontSize: 14,
      interval: 600,
      stops: [
        { positionTwips: 1200, align: "left", leader: "hyphen" },
        { positionTwips: 2880, align: "center", leader: "dot" },
        { positionTwips: 4560, align: "right", leader: "underscore" },
        { positionTwips: 6480, align: "decimal", leader: "middleDot" },
      ],
    },
  );
  expect(rows).toHaveLength(1);
  const parts = rows[0]!.fragments;
  expect(parts.map((p) => p.x)).toEqual([0, 80, 182, 284, 412, 480, 520]);
  expect(parts.slice(1, 5).map((p) => p.leader?.width)).toEqual([
    70, 92, 82, 108,
  ]);
  expect(parts.slice(5).every((p) => !p.leader)).toBe(true);
});

it("skips consumed stops, retains blank fields and resets after hard line breaks", () => {
  const rows = drawingTabLines("A\tB\r\n\t\tC\n\nD\t", width, () => 140, {
    fontSize: 14,
    indent: 30,
    stops: [
      { positionTwips: 600, align: "left", leader: "heavy" },
      { positionTwips: 1200, align: "right", leader: "none" },
    ],
  });
  expect(rows.map((r) => r.fragments.map((p) => p.x))).toEqual([
    [30, 70],
    [0, 40, 70],
    [0],
    [0, 40],
  ]);
  expect(rows[3]!.fragments[1]!.leader).toEqual({
    kind: "heavy",
    width: 30,
    fontSize: 14,
  });
});

it("a stop outside the text area wraps without splitting the next grapheme or losing its leader", () => {
  const rows = drawingTabLines("A\t👩🏽‍💻X\tZ", width, (i) => (i ? 90 : 45), {
    fontSize: 14,
    stops: [{ positionTwips: 1200, align: "left", leader: "dot" }],
  });
  expect(rows.map((r) => r.fragments.map((p) => p.text))).toEqual([
    ["A", ""],
    ["👩🏽‍💻X", "Z"],
  ]);
  expect(rows[0]!.fragments[1]!.leader?.width).toBe(35);
  expect(rows[1]!.fragments[1]!.x).toBe(80);
});

it("uses the 21 pt default for repeated tabs and never moves backwards on a tight right stop", () => {
  expect(
    drawingTabLines("\t\tA", width, () => 240, { fontSize: 14 })[0]!.width,
  ).toBe(66);
  const tight = drawingTabLines("AB\t123", width, () => 240, {
    fontSize: 14,
    stops: [{ positionTwips: 450, align: "right", leader: "dot" }],
  });
  expect(tight[0]!.fragments[1]).toMatchObject({ x: 20, text: "123" });
  expect(tight[0]!.fragments[1]!.leader).toBeUndefined();
});
