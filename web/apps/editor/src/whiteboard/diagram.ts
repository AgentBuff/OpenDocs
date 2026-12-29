import { diagramFrame, type SceneElement, type DiagramFrame } from "@open-office/schema/artifact";
import type { SemanticCommandInput } from "@open-office/sdk";
import { frameSelection, moveCommand, containsTransform } from "./whiteboardFrameSelection.js";
import { computeElementsBounds, isLocked, resolveConnectorEndpoints } from "./whiteboardTypes.js";

export function paperFirst(a: SceneElement, b: SceneElement) {
  return Number(diagramFrame(b)?.kind === "page") - Number(diagramFrame(a)?.kind === "page");
}

export function newPage(elements: SceneElement[] = []): SceneElement {
  const bounds = computeElementsBounds(elements);
  const number = elements.filter((el) => diagramFrame(el)?.kind === "page").length + 1;
  return {
    id: crypto.randomUUID(),
    typeId: "whiteboard.frame",
    children: [],
    transform: {
      x: bounds ? Math.ceil(bounds.maxX) + 96 : 80,
      y: bounds ? Math.round(bounds.minY) : 80,
      width: 1123,
      height: 794,
      rotation: 0,
    },
    attrs: {
      title: "页面 " + number,
      fill: "#ffffff",
      stroke: "#b6c2d4",
      strokeWidth: 1,
      diagram: { kind: "page", grid: "dots" },
    },
  };
}

export function newPool(elements: SceneElement[], page?: SceneElement): SceneElement {
  const el = newPage(elements);
  if (page) {
    const { x, y, width, height } = page.transform;
    if (width < 228 || height < 192) throw new Error("请先扩大页面再插入泳池");
    const pools = elements.filter(
      (e) => diagramFrame(e)?.kind === "pool" && containsTransform(page.transform, e.transform),
    );
    const top = Math.max(y + 48, ...pools.map((p) => p.transform.y + p.transform.height + 48));
    if (y + height - top - 16 < 144) throw new Error("本页没有足够的空白位置，请缩小已有泳池或新建页面");
    el.transform = {
      x: x + 24,
      y: top,
      width: Math.floor(width - 48),
      height: Math.min(480, Math.floor(y + height - top - 16)),
      rotation: 0,
    };
  } else el.transform = { ...el.transform, width: 900, height: 480 };
  el.attrs = {
    ...el.attrs,
    title: "泳池 " + (elements.filter((e) => diagramFrame(e)?.kind === "pool").length + 1),
    diagram: { kind: "pool", vertical: false, lanes: ["申请", "审核", "执行"] },
  };
  return el;
}

type Pool = Extract<DiagramFrame, { kind: "pool" }>;
type Point = { x: number; y: number };

export function diagramCommands(
  next: SceneElement,
  order: number[],
  byId: ReadonlyMap<string, SceneElement>,
  parents: ReadonlyMap<string, SceneElement>,
): SemanticCommandInput[] {
  const config = diagramFrame(next);
  const old = byId.get(next.id);
  if (!old)
    return [{ typeId: "whiteboard.addElement", payload: { type: "addElement", element: next, index: byId.size } }];
  if (isLocked(old)) throw new Error("请先解锁分区");
  const commands: SemanticCommandInput[] = [
    {
      typeId: "whiteboard.updateElement",
      payload: { type: "updateElement", elementId: old.id, attrs: next.attrs, transform: next.transform },
    },
  ];
  const prev = diagramFrame(old);
  if (prev?.kind !== "pool" || config?.kind !== "pool") return commands;
  const a = old.transform,
    b = next.transform;
  if (
    prev.vertical === config.vertical &&
    a.width === b.width &&
    a.height === b.height &&
    prev.lanes.length === order.length &&
    order.every((v, i) => i === v)
  )
    return commands;
  function mapPoint(p: Point, from: Pool, to: Pool) {
    const u = (p.x - a.x) / a.width,
      v = (p.y - a.y) / a.height;
    const pos = (from.vertical ? u : v) * from.lanes.length;
    const lane = Math.min(from.lanes.length - 1, Math.max(0, Math.floor(pos)));
    const index = order.indexOf(lane);
    if (index < 0) throw new Error("泳道中仍有内容，请移出后再删除泳道");
    const across = (index + pos - lane) / order.length;
    const along = from.vertical ? v : u;
    return {
      x: b.x + b.width * (to.vertical ? across : along),
      y: b.y + b.height * (to.vertical ? along : across),
    };
  }
  for (const item of frameSelection([old], byId, parents)) {
    if (item.id === old.id) continue;
    if (isLocked(item)) throw new Error("请先解锁泳池内的对象");
    const t = item.transform;
    if (item.typeId === "whiteboard.connector") {
      const { x1, y1, x2, y2 } = resolveConnectorEndpoints(item, byId);
      const start = mapPoint({ x: x1, y: y1 }, prev, config),
        end = mapPoint({ x: x2, y: y2 }, prev, config);
      commands.push({
        typeId: "whiteboard.updateElement",
        payload: {
          type: "updateElement",
          elementId: item.id,
          attrs: { ...item.attrs, x1: start.x, y1: start.y, x2: end.x, y2: end.y },
          transform: {
            ...t,
            x: Math.min(start.x, end.x),
            y: Math.min(start.y, end.y),
            width: Math.max(1, Math.abs(end.x - start.x)),
            height: Math.max(1, Math.abs(end.y - start.y)),
          },
        },
      });
    } else {
      const center = mapPoint({ x: t.x + t.width / 2, y: t.y + t.height / 2 }, prev, config);
      const transform = { ...t, x: center.x - t.width / 2, y: center.y - t.height / 2 };
      if (!containsTransform(b, transform)) throw new Error("对象将超出泳池，请调整尺寸或位置");
      commands.push(moveCommand(item, transform));
    }
  }
  return commands;
}
