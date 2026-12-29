import { describe, expect, it } from "vitest";
import type { DocumentModel } from "@open-office/schema/artifact";
import {
  anchorOffset,
  changeLayer,
  floating,
  floatingFrames,
  zIndex,
} from "../src/blocks/shapes/floating.js";

function fixture() {
  const root = ["a", "b", "c", "under", "other"];
  return {
    root,
    blocks: root.map((id) => ({
      id,
      children: [],
      data: {
        type: "extension",
        data: {
          typeId: "oo.shape",
          raw: { label: id, floating: { order: 41, behind: id === "under" } },
        },
      },
    })),
    pageSemantics: {
      sections: [{ startBlockId: "a" }, { startBlockId: "other" }],
    },
  } as unknown as DocumentModel;
}

describe("浮动对象", () => {
  it("同高度沿用正文顺序，调整只触及本节同一文字层，保留图形属性", () => {
    const doc = fixture();
    const frames = floatingFrames(doc, "a");
    expect(frames.map((f) => f.key)).toEqual(["under", "a", "b", "c"]);
    const b = frames[2]!.frame;
    const moves = changeLayer(doc, "b", b, "lower");
    expect(moves).toEqual(
      ["b", "a", "c"].map((id, i) => ({
        type: "setExtensionData",
        blockId: id,
        data: {
          typeId: "oo.shape",
          raw: { label: id, floating: { ...b, order: i + 1 } },
        },
      })),
    );
    expect(changeLayer(doc, "b", b, "first")).toEqual(
      changeLayer(doc, "b", b, "raise"),
    );
    expect(changeLayer(doc, "a", b, "last")).toEqual([]);
    expect(() => changeLayer(doc, "b", { ...b, y: 1 }, "raise")).toThrow(
      /位置已被修改/,
    );
    expect(doc).toEqual(fixture());
  });
  it("互斥环绕、受限坐标、前后层级不会越过正文", () => {
    for (const raw of [{ wrapSide: "right" }, { groupMembers: ["a", "b"] }])
      expect(floating({ ...raw, floating: {} })).toBeNull();
    const f = floating({
      floating: {
        x: -999999,
        y: 999999,
        relativeH: "bad",
        order: 2 ** 34,
        behind: true,
      },
    })!;
    expect(f).toMatchObject({
      x: -8192,
      y: 8192,
      relativeH: "column",
      order: 4294967295,
    });
    expect(zIndex(f)).toBeLessThan(0);
    expect(zIndex({ ...f, behind: false, order: 0 })).toBeGreaterThan(0);
  });
  it("两轴基准独立，相对页面、页边距与段落时保留带符号的偏移", () => {
    const column = { left: 120, top: 300, width: 300, height: 100 };
    const margin = { left: 80, top: 90, width: 640, height: 820 };
    const paper = { left: 0, top: 0, width: 800, height: 1000 };
    const f = floating({ floating: { x: -12, y: 7, relativeV: "margin" } })!;
    expect(anchorOffset(f, 200, 100, column, margin, paper)).toEqual({
      x: -12,
      y: -203,
    });
    expect(
      anchorOffset(
        { ...f, relativeH: "page", alignH: "center", alignV: "bottom" },
        200,
        100,
        column,
        margin,
        paper,
      ),
    ).toEqual({ x: 180, y: 510 });
  });
});
