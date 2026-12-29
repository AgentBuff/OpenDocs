import { describe, expect, it } from "vitest";
import { containsTransform, frameSelection, layoutGroups, movementBlocked, translateGroup } from "../src/whiteboard/whiteboardFrameSelection.js";
import { topicParents } from "../src/whiteboard/WhiteboardTopics.js";
import type { SceneElement, WhiteboardModel } from "@open-office/schema/artifact";

import {
  buildConnectorPath,
  buildDuplicateWhiteboardCommands,
  buildSmoothStrokePath,
  collectWhiteboardAssetIds,
  computeElementsBounds,
  extractElementSearchText,
  resolveConnectorEndpoints,
  resizeElement,
  layerTargets,
  textAlignment,
} from "../src/whiteboard/whiteboardTypes.js";
import {
  buildWhiteboardTemplateCommands,
  parseMermaidToWhiteboardCommands,
  WHITEBOARD_TEMPLATES,
} from "../src/whiteboard/whiteboardTemplates.js";

function makeEl(
  id: string,
  typeId: string,
  x: number,
  y: number,
  width: number,
  height: number,
  attrs: Record<string, unknown> = {},
  children: string[] = [],
): SceneElement {
  return {
    id,
    typeId,
    transform: { x, y, width, height, rotation: 0 },
    attrs,
    children,
  };
}

describe("whiteboardTypes utilities", () => {
  it("uses layer peers for positions and rejects missing, locked or multiple selections", () => {
    const scene = ["frame", "text", "path", "shape", "connector", "sticky", "frame", "image"]
      .map((type, index) => makeEl(String(index), "whiteboard." + type, 0, 0, 40, 40));
    const [, text, path, shape] = scene;
    expect(layerTargets(scene, [shape])).toEqual({ back: 1, backward: 1, forward: 5, front: 7 });
    expect(layerTargets(scene, [scene[6]])).toEqual({ back: 0, backward: 0 });
    expect(layerTargets(scene, [path])).toEqual({});
    expect(layerTargets(scene, [text, shape])).toEqual({});
    expect(layerTargets(scene, [{ ...shape, id: "absent" }])).toEqual({});
    expect(layerTargets(scene, [{ ...shape, attrs: { locked: true } }])).toEqual({});
    expect(textAlignment(text)).toBe("left");
    expect(textAlignment(shape)).toBe("center");
    expect(textAlignment({ ...shape, attrs: { align: "left" } })).toBe("left");
  });

  it("resolves connector endpoints with horizontal and vertical edge snapping", () => {
    const left = makeEl("n1", "whiteboard.shape", 100, 100, 120, 60);
    const right = makeEl("n2", "whiteboard.shape", 340, 110, 120, 60);
    const bottom = makeEl("n3", "whiteboard.shape", 110, 320, 120, 60);
    const map = new Map<string, SceneElement>([
      [left.id, left],
      [right.id, right],
      [bottom.id, bottom],
    ]);

    const hConn = makeEl("c1", "whiteboard.connector", 0, 0, 10, 10, {
      fromElementId: "n1",
      toElementId: "n2",
    });
    const hPts = resolveConnectorEndpoints(hConn, map);
    expect(hPts).toEqual({ x1: 220, y1: 130, x2: 340, y2: 140 });

    const vConn = makeEl("c2", "whiteboard.connector", 0, 0, 10, 10, {
      fromElementId: "n1",
      toElementId: "n3",
    });
    const vPts = resolveConnectorEndpoints(vConn, map);
    expect(vPts).toEqual({ x1: 160, y1: 160, x2: 170, y2: 320 });

    const freeConn = makeEl("c3", "whiteboard.connector", 10, 20, 90, 40, {
      x1: 15,
      y1: 25,
      x2: 95,
      y2: 75,
    });
    expect(resolveConnectorEndpoints(freeConn, map)).toEqual({ x1: 15, y1: 25, x2: 95, y2: 75 });
  });

  it("builds straight, elbow, and curved SVG connector paths", () => {
    const straight = buildConnectorPath(10, 20, 110, 60, "straight");
    expect(straight.d).toBe("M 10.0 20.0 L 110.0 60.0");
    expect(straight.midX).toBe(60);
    expect(straight.midY).toBe(40);

    const elbow = buildConnectorPath(10, 20, 110, 60, "elbow");
    expect(elbow.d).toBe("M 10.0 20.0 L 60.0 20.0 L 60.0 60.0 L 110.0 60.0");

    const curved = buildConnectorPath(10, 20, 110, 60, "curved");
    expect(curved.d.startsWith("M 10.0 20.0 C ")).toBe(true);
    expect(curved.d.endsWith("110.0 60.0")).toBe(true);
  });

  it("builds smooth quadratic bezier freehand paths", () => {
    expect(buildSmoothStrokePath([])).toBe("");
    expect(buildSmoothStrokePath([{ x: 4, y: 8 }])).toContain("M 4.0 8.0");
    const d = buildSmoothStrokePath([
      { x: 0, y: 0 },
      { x: 10, y: 12 },
      { x: 24, y: 18 },
      { x: 40, y: 10 },
    ]);
    expect(d).toContain("Q 10.0 12.0");
    expect(d).toContain("Q 24.0 18.0");
    expect(d).toContain("L 40.0 10.0");
  });

  it("extracts searchable text across sticky, frame, connector, and table elements", () => {
    expect(extractElementSearchText(makeEl("s1", "whiteboard.sticky", 0, 0, 100, 100, { text: "季度复盘" }))).toBe(
      "季度复盘",
    );
    expect(extractElementSearchText(makeEl("f1", "whiteboard.frame", 0, 0, 300, 200, { title: "架构分区" }))).toBe(
      "架构分区",
    );
    expect(
      extractElementSearchText(
        makeEl("t1", "whiteboard.table", 0, 0, 300, 200, {
          cells: [
            ["模块", "负责人"],
            ["白板", "Alice"],
          ],
        }),
      ),
    ).toBe("模块 负责人 白板 Alice");
  });

  it("computes bounding boxes, collects asset IDs, and duplicates whiteboards with remapped references", () => {
    const model: WhiteboardModel = {
      camera: { x: 120, y: -40, scale: 1.25 },
      elements: [
        makeEl("parent-group", "whiteboard.frame", 20, 30, 500, 300, { title: "主区" }, ["node-a"]),
        makeEl("node-a", "whiteboard.shape", 50, 80, 120, 60, { text: "起点" }),
        makeEl("img-1", "whiteboard.image", 240, 80, 160, 120, { assetId: "asset-orig-1", alt: "原型图" }),
        makeEl("conn-1", "whiteboard.connector", 170, 110, 70, 20, {
          fromElementId: "node-a",
          toElementId: "img-1",
          label: "引用",
        }),
      ],
    };

    const bounds = computeElementsBounds(model.elements);
    expect(bounds).toEqual({ minX: 20, minY: 30, maxX: 520, maxY: 330, width: 500, height: 300 });
    expect(collectWhiteboardAssetIds(model)).toEqual(["asset-orig-1"]);

    const cmds = buildDuplicateWhiteboardCommands(model, new Map([["asset-orig-1", "asset-copy-9"]]), "copy");
    expect(cmds).toHaveLength(5);
    const addCmds = cmds.slice(0, 4).map((c) => c.payload as { type: string; element: SceneElement });
    const clonedFrame = addCmds.find((c) => c.element.typeId === "whiteboard.frame")!.element;
    const clonedNode = addCmds.find((c) => c.element.typeId === "whiteboard.shape")!.element;
    const clonedImg = addCmds.find((c) => c.element.typeId === "whiteboard.image")!.element;
    const clonedConn = addCmds.find((c) => c.element.typeId === "whiteboard.connector")!.element;

    // Children must be added before parent referencing them
    const nodeIdx = addCmds.findIndex((c) => c.element.id === clonedNode.id);
    const frameIdx = addCmds.findIndex((c) => c.element.id === clonedFrame.id);
    expect(nodeIdx).toBeLessThan(frameIdx);
    expect(clonedFrame.children).toEqual([clonedNode.id]);
    expect(clonedImg.attrs.assetId).toBe("asset-copy-9");
    expect(clonedConn.attrs.fromElementId).toBe(clonedNode.id);
    expect(clonedConn.attrs.toElementId).toBe(clonedImg.id);

    const cameraCmd = cmds[4]!;
    expect(cameraCmd.typeId).toBe("whiteboard.setCamera");
    expect(cameraCmd.payload).toEqual({ type: "setCamera", camera: { x: 120, y: -40, scale: 1.25 } });
  });
});

describe("whiteboardTemplates & Mermaid parser", () => {
  it("builds valid canonical addElement commands for all 8 free templates", () => {
    expect(WHITEBOARD_TEMPLATES).toHaveLength(8);
    for (const tpl of WHITEBOARD_TEMPLATES) {
      const { commands, createdIds } = buildWhiteboardTemplateCommands(tpl.id, 3, 200, 150);
      expect(commands.length).toBeGreaterThan(0);
      expect(createdIds.length).toBe(commands.length);
      commands.forEach((cmd, idx) => {
        expect(cmd.typeId).toBe("whiteboard.addElement");
        const payload = cmd.payload as { type: string; element: SceneElement; index: number };
        expect(payload.type).toBe("addElement");
        expect(payload.index).toBe(3 + idx);
        expect(payload.element.id).toBe(createdIds[idx]);
      });
    }
  });

  it("keeps chained edges, directions, disconnected cycles and punctuation inside labels", () => {
    const source = 'flowchart RL; A["方案 (一); 甲 --> 乙"] -->|通过| B{审核} --> C((完成))\nD---E-->D';
    const result = parseMermaidToWhiteboardCommands(source, 2);
    expect([result.nodeCount, result.edgeCount]).toEqual([5, 4]);
    const all = result.commands.map(command => (command.payload as { element: SceneElement }).element);
    expect(all[0].attrs.text).toBe("方案 (一); 甲 --> 乙");
    expect(all[0].transform.x).toBeGreaterThan(all[2].transform.x);
    expect(all[5].attrs).toMatchObject({ label:"通过", fromElementId: all[0].id });
    expect(all[7].attrs.endArrow).toBe("none");
    expect(new Set(all.slice(0,5).map(e => [e.transform.x, e.transform.y].join(","))).size).toBe(5);
    const vertical = parseMermaidToWhiteboardCommands("graph BT\n开始-->结束",0).commands.map(c => (c.payload as {element: SceneElement}).element);
    expect(vertical[0].transform.y).toBeGreaterThan(vertical[1].transform.y);
  });

  it("reports the line number instead of committing part of a Mermaid diagram", () => {
    for (const malformed of ["B -->", "B --> C{没有闭合]", "B -->|缺少 C", "subgraph 子图", "B --> C[一] --> ??"]) {
      expect(() => parseMermaidToWhiteboardCommands("flowchart LR\nA-->B\n" + malformed, 0)).toThrow("第 3 行");
    }
  });

  it("parses Mermaid flowchart LR/TD syntax into positioned shapes and labeled connectors", () => {
    const src = `
      flowchart LR
        A[提交需求] --> B{评审通过?}
        B -->|通过| C((进入排期))
        B -->|驳回| D[退回修改]
    `;
    const parsed = parseMermaidToWhiteboardCommands(src, 0, 100, 100);
    expect(parsed.nodeCount).toBe(4);
    expect(parsed.edgeCount).toBe(3);
    expect(parsed.commands).toHaveLength(7);

    const elements = parsed.commands.map((c) => (c.payload as { element: SceneElement }).element);
    const shapes = elements.filter((e) => e.typeId === "whiteboard.shape");
    const connectors = elements.filter((e) => e.typeId === "whiteboard.connector");
    expect(shapes).toHaveLength(4);
    expect(connectors).toHaveLength(3);
    expect(shapes.find((s) => s.attrs.text === "评审通过?")?.attrs.shape).toBe("diamond");
    expect(shapes.find((s) => s.attrs.text === "进入排期")?.attrs.shape).toBe("ellipse");
    expect(connectors.some((c) => c.attrs.label === "通过")).toBe(true);
    expect(connectors.some((c) => c.attrs.label === "驳回")).toBe(true);
  });
});

describe("whiteboard resize geometry", () => {
  const origin = { x: 10, y: 20, width: 200, height: 100, rotation: 0 };

  it("keeps the opposite point fixed for every proportional handle", () => {
    for (const handle of ["nw", "n", "ne", "e", "se", "s", "sw", "w"] as const) {
      const left = handle.includes("w"), top = handle.includes("n");
      const xAnchor = left ? 1 : handle.includes("e") ? 0 : 0.5;
      const yAnchor = top ? 1 : handle.includes("s") ? 0 : 0.5;
      const t = resizeElement(origin, handle, left ? -100 : 100, top ? -20 : 20, true);
      expect(t.width / t.height).toBeCloseTo(2);
      expect(t.width).toBeGreaterThan(origin.width);
      expect(t.x + xAnchor * t.width).toBeCloseTo(origin.x + xAnchor * origin.width);
      expect(t.y + yAnchor * t.height).toBeCloseTo(origin.y + yAnchor * origin.height);
    }
  });

  it("clamps scale jointly and allows independent dragging without Shift", () => {
    expect(resizeElement(origin, "se", -500, -160, true)).toMatchObject({ width: 64, height: 32 });
    expect(resizeElement(origin, "nw", -60, -10, false)).toMatchObject({ x: -50, y: 10, width: 260, height: 110 });
  });

  it("resolves rotated handles in their local axes", () => {
    const next = resizeElement({ ...origin, rotation: 90 }, "e", 0, 100, true);
    expect(next.width).toBeCloseTo(300);
    expect(next.height).toBeCloseTo(150);
    expect(next.x + next.width / 2).toBeCloseTo(110);
    expect(next.y + next.height / 2 - next.width / 2).toBeCloseTo(-30);
  });
});

describe("whiteboard frame selection", () => {
  const frame = makeEl("f", "whiteboard.frame", 0, 0, 480, 200);
  const items = (scene: SceneElement[], selected = [frame]) =>
    frameSelection(selected, new Map(scene.map(el => [el.id, el])), topicParents(scene));

  it("respects the rotated footprint including exact edge contact", () => {
    const edge = makeEl("edge", "whiteboard.shape", 0, 0, 100, 100);
    expect(containsTransform(frame.transform, edge.transform)).toBe(true);
    expect(containsTransform(frame.transform, { ...edge.transform, rotation: 45 })).toBe(false);
    const vertical = { ...frame.transform, rotation: 90 };
    expect(containsTransform(vertical, { ...edge.transform, x: 140, y: -140 })).toBe(true);
    expect(containsTransform(vertical, { ...edge.transform, x: 139, y: -140 })).toBe(false);
  });

  it("avoids splitting a topic tree at the boundary and deduplicates explicit branches", () => {
    const parent = makeEl("p", "whiteboard.topic", 20, 40, 100, 50, { text: "季度计划" }, ["c"]);
    const child = makeEl("c", "whiteboard.topic", 200, 40, 120, 40, { text: "日期" });
    const all = [parent, child, frame];
    expect(items(all, [frame, parent, child])).toEqual(all);
    expect(items(all)).toEqual(all);
    child.transform.x = 380;
    expect(items(all)).toEqual([frame]);
    expect(items(all, [parent])).toEqual([parent, child]);
    parent.attrs.locked = true;
    expect(movementBlocked(items(all))).toBe(false);
    child.transform.x = 210;
    expect(movementBlocked(items(all))).toBe(true);
  });

  it("uses resolved bindings instead of stale connector bounds and leaves cross-frame links alone", () => {
    const a = makeEl("a", "whiteboard.shape", 12, 50, 88, 60);
    const b = makeEl("b", "whiteboard.shape", 320, 50, 90, 60);
    const link = makeEl("l", "whiteboard.connector", 1000, 450, 200, 1, { fromElementId: "a", toElementId: "b" });
    const scene = [a, b, frame, link];
    expect(items(scene)).toEqual(scene);
    b.transform.x = 460;
    expect(items(scene)).toEqual([a, frame]);
    const loose = makeEl("free", "whiteboard.connector", 120, 30, 160, 20, { x1: 280, y1: 30, x2: 120, y2: 50 });
    const preview = new Map([[loose.id, { ...loose.transform, x: 140, y: 15 }]]);
    const endpoints = { x1: 300, y1: 15, x2: 140, y2: 35 };
    expect(resolveConnectorEndpoints(loose, new Map(), preview)).toEqual(endpoints);
    expect(translateGroup([loose], 20, -15)[0]).toMatchObject({ payload: { attrs: endpoints } });
  });

  it("moves shared contents only once and prevents conflicting alignment of overlapping frames", () => {
    const other = makeEl("other", "whiteboard.frame", 240, 10, 500, 360);
    const object = makeEl("item", "whiteboard.sticky", 300, 20, 100, 120);
    const scene = [other, frame, object];
    expect(items(scene, scene)).toEqual(scene);
    const map = new Map(scene.map(el => [el.id, el]));
    expect(layoutGroups(scene, map, new Map()).size).toBe(0);
    object.transform.x = 50;
    const groups = layoutGroups(scene, map, new Map());
    expect(groups.size).toBe(2);
    expect(groups.get(frame)).toEqual([frame, object]);
  });
});
