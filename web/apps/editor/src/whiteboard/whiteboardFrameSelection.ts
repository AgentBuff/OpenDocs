import { diagramFrame, isWhiteboardTopic, type SceneElement } from "@open-office/schema/artifact";
import type { SemanticCommandInput } from "@open-office/sdk";
import { withBranches } from "./WhiteboardTopics.js";
import { computeElementsBounds, isLocked, resolveConnectorEndpoints, strAttr, type Transform } from "./whiteboardTypes.js";

// Project the object's half-extents onto the frame's local axes. Touching an
// edge is allowed. A frame is a viewport, never a second parent in the graph.
export function containsTransform(frame: Transform, object: Transform) {
  const angle = frame.rotation * Math.PI / 180;
  const dx = object.x + object.width / 2 - frame.x - frame.width / 2;
  const dy = object.y + object.height / 2 - frame.y - frame.height / 2;
  const x = Math.abs(dx * Math.cos(angle) + dy * Math.sin(angle));
  const y = Math.abs(dy * Math.cos(angle) - dx * Math.sin(angle));
  const relative = object.rotation * Math.PI / 180 - angle;
  const c = Math.abs(Math.cos(relative)), s = Math.abs(Math.sin(relative));
  return 2 * x + object.width * c + object.height * s <= frame.width + 1e-7 &&
    2 * y + object.width * s + object.height * c <= frame.height + 1e-7;
}

export function frameSelection(items: readonly SceneElement[], byId: ReadonlyMap<string, SceneElement>,
  parents: ReadonlyMap<string, SceneElement>) {
  const frames = items.filter(item => item.typeId === "whiteboard.frame");
  const explicit = withBranches(items, byId);
  if (!frames.length) return explicit;
  const included = new Set(explicit.map(el => el.id));
  for (const frame of frames) {
    const inside = new Set<string>([frame.id]);
    for (const el of byId.values()) {
      if (el.typeId === "whiteboard.connector" || parents.has(el.id)) continue;
      if (el.typeId === "whiteboard.frame" && !(diagramFrame(frame)?.kind === "page" && diagramFrame(el)?.kind === "pool")) continue;
      if (!containsTransform(frame.transform, el.transform)) continue;
      if (isWhiteboardTopic(el)) {
        const tree = withBranches([el], byId);
        if (tree.some(node => !containsTransform(frame.transform, node.transform))) continue;
        for (const node of tree) inside.add(node.id);
      } else inside.add(el.id);
    }
    for (const el of byId.values()) {
      if (el.typeId !== "whiteboard.connector") continue;
      const { x1, y1, x2, y2 } = resolveConnectorEndpoints(el, byId);
      const belongs = (id: string, x: number, y: number) => id && byId.has(id) ? inside.has(id)
        : containsTransform(frame.transform, { x, y, width: 0, height: 0, rotation: 0 });
      if (belongs(strAttr(el, "fromElementId"), x1, y1) && belongs(strAttr(el, "toElementId"), x2, y2)) inside.add(el.id);
    }
    for (const id of inside) included.add(id);
  }
  return [...byId.values()].filter(el => included.has(el.id));
}

export function movementBlocked(items: readonly SceneElement[]) {
  const frame = items.some(item => item.typeId === "whiteboard.frame");
  return items.some(item => (frame || isWhiteboardTopic(item)) && isLocked(item));
}

export function translatedAttrs(el: SceneElement, dx: number, dy: number) {
  const attrs = { ...el.attrs };
  if (el.typeId === "whiteboard.connector") {
    for (const key of ["x1", "x2"]) if (typeof attrs[key] === "number") attrs[key] += dx;
    for (const key of ["y1", "y2"]) if (typeof attrs[key] === "number") attrs[key] += dy;
  }
  return attrs;
}

export function moveCommand(el: SceneElement, transform: Transform): SemanticCommandInput {
  const attrs = el.typeId === "whiteboard.connector"
    ? translatedAttrs(el, transform.x - el.transform.x, transform.y - el.transform.y) : undefined;
  return { typeId: "whiteboard.updateElement",
    payload: { type: "updateElement", elementId: el.id, transform, ...(attrs && { attrs }) } };
}

// Keep copies away from existing content so subsequent drags cannot pick up
// originals. The caller focuses the new area after a successful transaction.
export function duplicateOffset(source: readonly SceneElement[], scene: readonly SceneElement[], offset: number) {
  const ordinary = { dx: offset, dy: offset };
  if (!source.some(item => item.typeId === "whiteboard.frame")) return ordinary;
  const bounds = computeElementsBounds(source)!;
  let left = bounds.maxX + 48;
  for (const { transform: t } of scene) {
    if (t.y + t.height >= bounds.minY && t.y <= bounds.maxY) left = Math.max(left, t.x + t.width + 48);
  }
  return { dx: left - bounds.minX, dy: 0 };
}

// Layout operations assign one displacement per group. If overlapping frames
// share content, no single displacement can keep both layouts intact.
export function layoutGroups(items: readonly SceneElement[], byId: ReadonlyMap<string, SceneElement>,
  parents: ReadonlyMap<string, SceneElement>) {
  const groups = new Map<SceneElement, SceneElement[]>();
  if (items.length < 2) return groups;
  const assigned = new Set<string>();
  for (const item of items) {
    if (item.typeId !== "whiteboard.frame") continue;
    const members = frameSelection([item], byId, parents);
    if (members.some(member => assigned.has(member.id) || isLocked(member))) {
      groups.clear();
      return groups;
    }
    for (const member of members) assigned.add(member.id);
    groups.set(item, members);
  }
  for (const item of items) {
    if (!assigned.has(item.id) && !isLocked(item)) groups.set(item, [item]);
  }
  return groups;
}

export function translateGroup(group: readonly SceneElement[], dx: number, dy: number) {
  if (!dx && !dy) return [];
  return group.map(item => moveCommand(item, {
    ...item.transform, x: item.transform.x + dx, y: item.transform.y + dy,
  }));
}
