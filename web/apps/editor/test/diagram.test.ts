import { describe, expect, it } from "vitest";
import type { SceneElement } from "@open-office/schema/artifact";
import { diagramCommands, paperFirst } from "../src/whiteboard/diagram.js";
import { frameSelection } from "../src/whiteboard/whiteboardFrameSelection.js";
import { SHAPE_PRESETS, EXTRA_SHAPE_PATHS } from "../src/whiteboard/whiteboardTypes.js";

function frame(id: string, diagram: unknown, width = 600, height = 300): SceneElement {
  return {
    id,
    typeId: "whiteboard.frame",
    attrs: { diagram },
    children: [],
    transform: { x: 0, y: 0, width, height, rotation: 0 },
  };
}
const pool = frame("pool", { kind: "pool", vertical: false, lanes: ["提交", "审批"] });
const page = frame("paper", { kind: "page", grid: "none" }, 680, 360);
const shape: SceneElement = {
  id: "shape",
  typeId: "whiteboard.shape",
  transform: { x: 270, y: 50, width: 60, height: 50, rotation: 0 },
  attrs: {},
  children: [],
};
const vertical = frame("pool", { kind: "pool", vertical: true, lanes: ["审批", "提交"] });
const scene = (...items: SceneElement[]) => new Map(items.map((el) => [el.id, el]));
describe("diagram commands", () => {
  it("moves a nested pool exactly once, excluding ordinary frames and other pages", () => {
    const other = { ...page, id: "other" };
    const frame2 = frame("section", undefined);
    const items = scene(pool, page, other, shape, frame2);
    expect([pool, page].sort(paperFirst)).toEqual([page, pool]);
    expect(frameSelection([page, pool], items, new Map()).map((e) => e.id)).toEqual(["pool", "paper", "shape"]);
  });
  it("maps an object by lane identity across direction changes without mutating the snapshot", () => {
    const commands = diagramCommands(vertical, [1, 0], scene(page, pool, shape), new Map());
    expect(commands).toHaveLength(2);
    expect(commands[1]?.payload).toMatchObject({
      elementId: "shape",
      transform: { x: 420, y: 125, width: 60, height: 50 },
    });
    expect(shape.transform).toMatchObject({ x: 270, y: 50 });
  });
  it("rejects a locked child and a deleted occupied lane", () => {
    expect(() =>
      diagramCommands(vertical, [1, 0], scene(pool, { ...shape, attrs: { locked: true } }), new Map()),
    ).toThrow("解锁");
    expect(() =>
      diagramCommands(
        frame("pool", { kind: "pool", vertical: false, lanes: ["审批"] }),
        [1],
        scene(pool, shape),
        new Map(),
      ),
    ).toThrow("仍有内容");
  });
  it("keeps one unique label and geometry for each added shape", () => {
    expect(new Set(SHAPE_PRESETS.map((p) => p.kind)).size).toBe(52);
    expect(new Set(SHAPE_PRESETS.map((p) => p.label)).size).toBe(52);
    expect(new Set(SHAPE_PRESETS.map((p) => p.category)).size).toBe(7);
    expect(new Set(EXTRA_SHAPE_PATHS.values()).size).toBe(40);
  });
});
