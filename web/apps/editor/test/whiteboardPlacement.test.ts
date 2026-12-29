import { describe, expect, it } from "vitest";
import { defaultPlacement, drawPlacement } from "../src/whiteboard/whiteboardPlacement.js";
import { SHAPE_PRESETS } from "../src/whiteboard/whiteboardTypes.js";

describe("whiteboard placements", () => {
  const anchor = { x: -100, y: 50 };
  const shape = SHAPE_PRESETS[0]!;

  it("centers stickers and every preset at the drop point", () => {
    for (const preset of SHAPE_PRESETS) {
      const { x, y, width, height } = defaultPlacement({ preset }, anchor);
      expect([width, height]).toEqual([preset.defaultWidth, preset.defaultHeight]);
      expect(Math.abs(x + width / 2 - anchor.x)).toBeLessThanOrEqual(0.5);
      expect(Math.abs(y + height / 2 - anchor.y)).toBeLessThanOrEqual(0.5);
    }
    expect(defaultPlacement({ emoji: "👍" }, anchor)).toMatchObject({ x: -138, y: 12, width: 76, height: 76 });
  });

  it("distinguishes clicks from drags in screen pixels, with a minimum scene size", () => {
    const end = { x: -106, y: 50 };
    expect(drawPlacement(shape, anchor, end, 0.5, false)).toBeNull();
    expect(drawPlacement(shape, anchor, end, 2, false)).toMatchObject({ x: -124, y: 50, width: 24, height: 24 });
  });

  it.each([[1, 1], [-1, 1], [1, -1], [-1, -1]] as const)("anchors the first corner when dragging %i, %i", (dx, dy) => {
    const end = { x: anchor.x + dx * 41, y: anchor.y + dy * 80 };
    expect(drawPlacement(shape, anchor, end, 1, false)).toMatchObject({
      x: Math.min(end.x, anchor.x), y: Math.min(end.y, anchor.y), width: 41, height: 80,
    });
    expect(drawPlacement(shape, anchor, end, 1, true)).toMatchObject({
      x: anchor.x - (dx < 0 ? 80 : 0), y: Math.min(end.y, anchor.y), width: 80, height: 80,
    });
  });
});
