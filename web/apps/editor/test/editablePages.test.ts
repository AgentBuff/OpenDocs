import { describe, it, expect } from "vitest";
import { placeBlocks, pageColumns } from "../src/runtime/editablePages.js";

describe("editable document pages", () => {
  it("uses full column widths after subtracting gutters", () => {
    expect(pageColumns(328, "left")).toEqual([
      { left: 0, width: 100 },
      { left: 128, width: 200 },
    ]);
    expect(pageColumns(328, "right")).toEqual([
      { left: 0, width: 200 },
      { left: 228, width: 100 },
    ]);
    expect(pageColumns(344, "three").map((x) => x.left)).toEqual([0, 122, 244]);
  });
  it("places a fitting row on the same sheet and starts forced breaks on column one", () => {
    const result = placeBlocks(
      5,
      2,
      100,
      40,
      () => 50,
      (i) => i === 3,
    );
    expect(result.ends).toEqual([100, 240]);
    expect(result.positions.map((r) => [r.page, r.column, r.top])).toEqual([
      [0, 0, 0],
      [0, 0, 50],
      [0, 1, 0],
      [1, 0, 140],
      [1, 0, 190],
    ]);
  });
  it("remeasures after a column change and keeps oversized blocks from covering later pages", () => {
    const result = placeBlocks(
      4,
      2,
      100,
      40,
      (i, c) => [80, c === 1 ? 120 : 42, 62, 32][i]!,
      () => false,
    );
    expect(result.ends).toEqual([120, 260]);
    expect(result.positions.map((r) => r.top)).toEqual([0, 0, 160, 222]);
  });
  it("moves a keep-next chain together at the next column width, but respects a forced page", () => {
    const result = placeBlocks(6, 2, 100, 15,
      (i, column) => [65, 20, 20, column ? 50 : 80, 10, 10][i]!,
      i => i === 4, undefined, i => i >= 1 && i <= 3);
    expect(result.positions.map(r => [r.page, r.column, r.top])).toEqual([
      [0, 0, 0], [0, 1, 0], [0, 1, 20], [0, 1, 40], [1, 0, 115], [1, 0, 125],
    ]);
  });

  it("does not waste a column on an oversized chain, and retains its fitting suffix", () => {
    const result = placeBlocks(4, 1, 100, 15, i => [50, 40, 30, 40][i]!,
      () => false, undefined, i => i === 1 || i === 2);
    expect(result.positions.map(r => [r.page, r.top])).toEqual([[0, 0], [0, 50], [1, 115], [1, 145]]);
  });

  it("allows consecutive paragraphs beside a frame and clears at objects or a forced break", () => {
    const kinds = [
      "frame",
      "text",
      "text",
      undefined,
      "frame",
      "text",
    ] as const;
    const remaining: (number | undefined)[] = [];
    const result = placeBlocks(
      6,
      1,
      500,
      20,
      (i, _, beside) => {
        remaining.push(beside?.remaining);
        return [130, 32, 48, 20, 90, 42][i]!;
      },
      (i) => i === 5,
      (i) => kinds[i],
    );
    expect(remaining).toEqual([
      undefined,
      130,
      98,
      undefined,
      undefined,
      undefined,
    ]);
    expect(result.positions.map((r) => r.top)).toEqual([
      0, 0, 32, 130, 150, 520,
    ]);
  });
  it("remeasures an overflowing paragraph at full width in the next column", () => {
    const result = placeBlocks(
      4,
      2,
      200,
      20,
      (i, _, beside) => [100, 80, beside ? 140 : 70, 30][i]!,
      () => false,
      (i) => (i === 1 ? "frame" : "text"),
    );
    expect(result.positions.map((r) => [r.column, r.top])).toEqual([
      [0, 0],
      [0, 100],
      [1, 0],
      [1, 70],
    ]);
  });
  it("does not add an empty first page and accounts for the original page height on resize", () => {
    for (const h of [40, 140]) {
      const result = placeBlocks(
        2,
        1,
        100,
        40,
        (i) => (i === 0 ? h : 20),
        () => true,
      );
      expect(result.positions[0]!.page).toBe(0);
      expect(result.positions[1]!.top).toBe(Math.max(100, h) + 40);
    }
  });
});

it("reserves parity blanks and moves to the next column even with keep-next", () => {
  const {positions, ends} = placeBlocks(3, 2, 100, 40, () => 15, () => false,
    undefined, () => true, i => i > 0, true);
  expect(positions.map(p => [p.page, p.column])).toEqual([[1,0], [1,1], [2,0]]);
  expect(ends).toEqual([100,240,380]);
});

it("clears the tallest column for a spanning table, then restarts both below it", () => {
  const sizes = [40,15,20,35,30];
  const {positions,ends} = placeBlocks(sizes.length,2,100,10,i=>sizes[i]!,()=>false,
    undefined,undefined,i=>i===1,false,i=>i===2);
  expect(positions.map(p=>[p.top,p.column])).toEqual([[0,0],[0,1],[40,0],[60,0],[60,1]]);
  expect(ends).toEqual([100]);
});

it("moves a spanning image or its follower to a fresh sheet without overlap", () => {
  const sizes = [75,40,72];
  const {positions,ends} = placeBlocks(sizes.length,3,100,10,i=>sizes[i]!,()=>false,
    undefined,()=>true,undefined,false,i=>i===1);
  expect(positions.map(p=>[p.top,p.column])).toEqual([[0,0],[110,0],[220,0]]);
  expect(ends).toEqual([100,210,320]);
});
