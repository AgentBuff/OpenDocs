import type {
  DocumentCommand,
  DocumentModel,
} from "@open-office/schema/artifact";

export const ports = ["top", "right", "bottom", "left"] as const;
export type Port = (typeof ports)[number];
export type Connection = {
  source: string;
  target: string;
  start: Port;
  end: Port;
  line: "straight" | "elbow";
};
export const maxLinks = 32;
export function connections(source: string, value: unknown): Connection[] {
  if (!Array.isArray(value) || value.length > maxLinks) return [];
  return value.filter(
    (c): c is Connection =>
      c &&
      c.source === source &&
      typeof c.target === "string" &&
      c.target &&
      c.target !== source &&
      ports.includes(c.start) &&
      ports.includes(c.end) &&
      (c.line === "straight" || c.line === "elbow"),
  );
}

export function sectionFrames(model: DocumentModel, source: string) {
  const starts = new Set(
    model.pageSemantics.sections.map((s) => s.startBlockId),
  );
  const result = new Map<string, Record<string, unknown>>();
  const blocks = new Map(model.blocks.map((b) => [b.id, b.data]));
  for (const id of model.root) {
    if (starts.has(id)) {
      if (result.has(source)) break;
      result.clear();
    }
    const data = blocks.get(id);
    if (data?.type !== "extension" || data.data.typeId !== "oo.shape") continue;
    const raw = data.data.raw;
    if (raw && typeof raw === "object" && !Array.isArray(raw))
      result.set(id, raw as Record<string, unknown>);
  }
  if (!result.has(source)) result.clear();
  return result;
}

// Always re-read both endpoints. A concurrent style change may be preserved,
// but a changed edge list must never be overwritten by a stale drag.
export function changeLink(
  model: DocumentModel,
  source: string,
  before: unknown,
  edit: Connection | number,
): DocumentCommand {
  const frames = sectionFrames(model, source);
  const raw = frames.get(source);
  if (!raw || JSON.stringify(raw.connections) !== JSON.stringify(before))
    throw new Error("连线已变化，请重新打开连接设置。");
  const links = connections(source, before);
  if (
    before !== undefined &&
    (!Array.isArray(before) || links.length !== before.length)
  )
    throw new Error("连线数据异常，已保留原始内容。");
  if (typeof edit === "number") {
    if (!links[edit]) throw new Error("该连线已移除。");
    links.splice(edit, 1);
  } else {
    if (!frames.has(edit.target) || !connections(source, [edit]).length)
      throw new Error("请连接同一节中的其他形状或文本框。");
    if (links.length >= maxLinks)
      throw new Error("每个形状最多引出 32 条连线。");
    if (
      links.some(
        (c) =>
          c.target === edit.target &&
          c.start === edit.start &&
          c.end === edit.end,
      )
    )
      throw new Error("这两个端点已经连接。");
    links.push(edit);
  }
  const updated = { ...raw };
  if (links.length) updated.connections = links;
  else delete updated.connections;
  return {
    type: "setExtensionData",
    blockId: source,
    data: { typeId: "oo.shape", raw: updated },
  };
}

type Rect = Pick<DOMRect, "left" | "top" | "width" | "height">;
export type Point = { x: number; y: number };
const directions = {
  top: [0, -1],
  right: [1, 0],
  bottom: [0, 1],
  left: [-1, 0],
} as const;
export function anchor(r: Rect, port: Port, out = 0) {
  const [dx, dy] = directions[port];
  return {
    x: r.left + (r.width * (1 + dx)) / 2 + out * dx,
    y: r.top + (r.height * (1 + dy)) / 2 + out * dy,
  };
}
export function nearestPort(rect: Rect, p: Point, radius: number) {
  const dx = p.x - rect.left,
    dy = p.y - rect.top;
  if (
    dx < -radius ||
    dy < -radius ||
    dx > rect.width + radius ||
    dy > rect.height + radius
  )
    return;
  let best: { port: Port; distance: number } | undefined;
  for (const port of ports) {
    const a = anchor(rect, port);
    const distance = Math.hypot(p.x - a.x, p.y - a.y);
    if (!best || distance < best.distance) best = { port, distance };
  }
  return best;
}

export function route(a: Rect, b: Rect, link: Connection): Point[] {
  const start = anchor(a, link.start),
    end = anchor(b, link.end);
  if (link.line === "straight") return [start, end];
  const [dx, dy] = directions[link.start],
    [ex, ey] = directions[link.end];
  const horizontal = !!dx;
  const gap = (end.x - start.x) * dx + (end.y - start.y) * dy;
  if (dx * ex + dy * ey === -1 && gap > 0) {
    const mid = anchor(a, link.start, gap / 2);
    return [
      start,
      mid,
      horizontal ? { x: mid.x, y: end.y } : { x: end.x, y: mid.y },
      end,
    ];
  }
  const s = anchor(a, link.start, 18),
    t = anchor(b, link.end, 18);
  const out = [start, s];
  if (dx === ex && dy === ey) {
    const outer = dx
      ? dx * Math.max(dx * s.x, dx * t.x)
      : dy * Math.max(dy * s.y, dy * t.y);
    out.push(
      horizontal ? { x: outer, y: s.y } : { x: s.x, y: outer },
      horizontal ? { x: outer, y: t.y } : { x: t.x, y: outer },
    );
  } else if (dx * ex + dy * ey === -1) {
    const x = Math.max(a.left + a.width, b.left + b.width) + 18,
      y = Math.max(a.top + a.height, b.top + b.height) + 18;
    out.push(
      horizontal ? { x: s.x, y } : { x, y: s.y },
      horizontal ? { x: t.x, y } : { x, y: t.y },
    );
  } else {
    const corner = horizontal ? { x: t.x, y: s.y } : { x: s.x, y: t.y };
    if (
      (corner.x - s.x) * dx + (corner.y - s.y) * dy >= 0 &&
      (corner.x - t.x) * ex + (corner.y - t.y) * ey >= 0
    )
      out.push(corner);
    else {
      const x = horizontal ? s.x : t.x,
        y = horizontal ? t.y : s.y;
      out.push({ x, y });
    }
  }
  return [...out, t, end];
}
