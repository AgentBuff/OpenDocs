import type { SceneElement, WhiteboardModel } from "@open-office/schema/artifact";
import type { SemanticCommandInput } from "@open-office/sdk";

export type Camera = WhiteboardModel["camera"];
export type Transform = SceneElement["transform"];

export type ResizeHandle = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w";

/** Drag deltas are in world coordinates. Keep the opposite corner (or the
 * midpoint of the opposite edge) fixed, including for rotated shapes. */
export function resizeElement(origin: Transform, handle: ResizeHandle, dx: number, dy: number, proportional: boolean): Transform {
  const sx = handle.includes("e") ? 1 : handle.includes("w") ? -1 : 0;
  const sy = handle.includes("s") ? 1 : handle.includes("n") ? -1 : 0;
  const radians = origin.rotation * Math.PI / 180;
  const c = Math.cos(radians), s = Math.sin(radians);
  const dw = sx * (dx * c + dy * s);
  const dh = sy * (dy * c - dx * s);
  let width = sx ? Math.max(48, Math.round(origin.width + dw)) : origin.width;
  let height = sy ? Math.max(32, Math.round(origin.height + dh)) : origin.height;
  if (proportional && origin.width > 0 && origin.height > 0) {
    const rx = dw / origin.width, ry = dh / origin.height;
    const scale = Math.max(48 / origin.width, 32 / origin.height, 1 + (Math.abs(rx) >= Math.abs(ry) ? rx : ry));
    width = origin.width * scale;
    height = origin.height * scale;
  }
  const shiftX = sx * (width - origin.width) / 2;
  const shiftY = sy * (height - origin.height) / 2;
  return {
    ...origin, width, height,
    x: origin.x + (origin.width - width) / 2 + c * shiftX - s * shiftY,
    y: origin.y + (origin.height - height) / 2 + s * shiftX + c * shiftY,
  };
}

export type WhiteboardTool =
  | "select"
  | "hand"
  | "frame"
  | "customFrame"
  | "text"
  | "sticky"
  | "topic"
  | "shape"
  | "connector"
  | "pen"
  | "eraser"
  | "comment";

import diagramShapes from "../../../../../shared/diagram-shapes.json" with { type: "json" };

export const EXTRA_SHAPE_PATHS = new Map(diagramShapes.map(([kind,,,path]) => [kind!,path!]));

export type WhiteboardShapeKind =
  | (string & {})
  | "rectangle"
  | "roundedRect"
  | "ellipse"
  | "diamond"
  | "triangle"
  | "parallelogram"
  | "star"
  | "hexagon"
  | "callout"
  | "cylinder"
  | "cloud"
  | "arrowRight"
  | "line";

export type ConnectorRouting = "straight" | "elbow" | "curved";
export type StrokeStyle = "solid" | "dashed" | "dotted";
export type CanvasGridKind = "dots" | "grid" | "isometric" | "cross" | "dashed" | "lined" | "none";

export interface PathPoint {
  x: number;
  y: number;
}

export interface ShapePreset {
  kind: WhiteboardShapeKind;
  label: string;
  category: "basic" | "flowchart" | "arrow" | "uml" | "er" | "network" | "bpmn";
  defaultWidth: number;
  defaultHeight: number;
}

export const SHAPE_PRESETS: readonly ShapePreset[] = [
  { kind: "rectangle", label: "矩形", category: "basic", defaultWidth: 180, defaultHeight: 110 },
  { kind: "roundedRect", label: "圆角矩形", category: "basic", defaultWidth: 180, defaultHeight: 110 },
  { kind: "ellipse", label: "圆形 / 椭圆", category: "basic", defaultWidth: 140, defaultHeight: 140 },
  { kind: "diamond", label: "菱形（判断）", category: "flowchart", defaultWidth: 160, defaultHeight: 120 },
  { kind: "triangle", label: "三角形", category: "basic", defaultWidth: 150, defaultHeight: 130 },
  { kind: "parallelogram", label: "平行四边形", category: "flowchart", defaultWidth: 180, defaultHeight: 100 },
  { kind: "hexagon", label: "六边形", category: "flowchart", defaultWidth: 170, defaultHeight: 110 },
  { kind: "star", label: "五角星", category: "basic", defaultWidth: 140, defaultHeight: 140 },
  { kind: "callout", label: "对话标注", category: "basic", defaultWidth: 190, defaultHeight: 115 },
  { kind: "cylinder", label: "数据库", category: "flowchart", defaultWidth: 140, defaultHeight: 130 },
  { kind: "cloud", label: "云朵", category: "basic", defaultWidth: 190, defaultHeight: 120 },
  { kind: "arrowRight", label: "粗箭头", category: "arrow", defaultWidth: 190, defaultHeight: 84 },
  ...diagramShapes.map(([kind,label,category]) => ({
    kind:kind!, label:label!, category:category as ShapePreset["category"], defaultWidth:160, defaultHeight:100,
  })),
];

export const STICKY_COLORS = [
  { hex: "#fff3a8", label: "暖黄" },
  { hex: "#ffd6e7", label: "樱花粉" },
  { hex: "#d3f9d8", label: "薄荷绿" },
  { hex: "#d0ebff", label: "天空蓝" },
  { hex: "#e5dbff", label: "淡紫" },
  { hex: "#ffe8cc", label: "蜜桃橙" },
  { hex: "#ffffff", label: "纯白" },
] as const;

export const SHAPE_FILL_COLORS = [
  "#e8f0ff",
  "#ffffff",
  "#fff3a8",
  "#d3f9d8",
  "#ffd6e7",
  "#e5dbff",
  "#ffe8cc",
  "#f1f5f9",
  "#2458d3",
  "#0f172a",
  "transparent",
] as const;

export const STROKE_COLORS = [
  "#1d2129",
  "#2458d3",
  "#00b42a",
  "#f53f3f",
  "#ff7d00",
  "#722ed1",
  "#0fc6c2",
  "#86909c",
] as const;

export const PEN_COLORS = [
  "#1d2129",
  "#2458d3",
  "#f53f3f",
  "#00b42a",
  "#ff7d00",
  "#722ed1",
  "#0fc6c2",
  "#f59f00",
  "#e64980",
] as const;

export const CANVAS_BG_COLORS = [
  { id: "white", label: "白色", value: "#f8f9fc" },
  { id: "pure", label: "纯白", value: "#ffffff" },
  { id: "gray", label: "浅灰色", value: "#f0f2f6" },
  { id: "blue", label: "浅蓝色", value: "#eef5ff" },
  { id: "yellow", label: "暖黄色", value: "#fdfaf0" },
  { id: "mint", label: "薄荷绿", value: "#effaf3" },
  { id: "pink", label: "浅粉色", value: "#fdf2f6" },
  { id: "purple", label: "淡紫色", value: "#f5f2ff" },
  { id: "dark-gray", label: "深灰色", value: "#1e222b" },
  { id: "dark-blue", label: "深蓝色", value: "#131b2e" },
] as const;

export const CANVAS_GRID_OPTIONS: ReadonlyArray<{ id: CanvasGridKind; label: string }> = [
  { id: "dots", label: "点阵" },
  { id: "grid", label: "网格" },
  { id: "isometric", label: "等距网格" },
  { id: "cross", label: "十字标记" },
  { id: "dashed", label: "虚线网格" },
  { id: "lined", label: "横线纸" },
  { id: "none", label: "无网格" },
];

export const FRAME_PRESETS = [
  { id: "free", label: "标准分区 (880×560)", width: 880, height: 560 },
  { id: "16:9", label: "16:9 演示屏 (1280×720)", width: 1280, height: 720 },
  { id: "4:3", label: "4:3 幻灯片 (1024×768)", width: 1024, height: 768 },
  { id: "1:1", label: "1:1 方形 (800×800)", width: 800, height: 800 },
  { id: "a4", label: "A4 文档 (595×842)", width: 595, height: 842 },
  { id: "phone", label: "手机屏幕 (360×640)", width: 360, height: 640 },
] as const;

export const STICKER_PACKS: ReadonlyArray<{ label: string; items: readonly string[] }> = [
  { label: "官方表情", items: ["👍", "❤️", "🎉", "🔥", "💡", "⭐", "🚀", "👏", "😄", "🤔", "🎯", "✅"] },
  { label: "效率标记", items: ["📌", "⚡", "⚠️", "❗", "❓", "🔒", "🔑", "🧭", "🛠️", "📊", "📈", "📝"] },
  { label: "状态徽章", items: ["🟢", "🟡", "🔴", "🔵", "🟣", "🏁", "🏆", "💎", "🧠", "🤝", "💬", "📅"] },
];

export const FONT_SIZES = [12, 14, 15, 16, 18, 20, 24, 28, 36, 48, 64] as const;

export type LayerDirection = "front" | "forward" | "backward" | "back";
export type LayerTargets = Partial<Record<LayerDirection, number>>;

// Only peers rendered in the same layer can occlude one another.
// Targets are indices in the complete snapshot, including intervening layers.
export function layerTargets(elements: readonly SceneElement[], selected: readonly SceneElement[]): LayerTargets {
  if (selected.length !== 1 || isLocked(selected[0])) return {};
  const layer = (el: SceneElement) => {
    switch (el.typeId) {
      case "whiteboard.frame":
      case "whiteboard.path":
      case "whiteboard.connector": return el.typeId;
      default: return "nodes";
    }
  };
  const target = selected[0];
  const kind = layer(target);
  const result: LayerTargets = {};
  let found = false;
  for (const [index, peer] of elements.entries()) {
    if (layer(peer) !== kind) continue;
    if (peer.id === target.id) found = true;
    else if (found) {
      result.forward ??= index;
      result.front = index;
    } else {
      result.back ??= index;
      result.backward = index;
    }
  }
  return found ? result : {};
}

export function textAlignment(el: SceneElement): "left" | "center" | "right" {
  const value = el.attrs.align;
  if (value === "left" || value === "right" || value === "center") return value;
  return el.typeId === "whiteboard.shape" ? "center" : "left";
}

export function strAttr(el: SceneElement, key: string, fallback = ""): string {
  const val = el.attrs[key];
  return typeof val === "string" ? val : fallback;
}

export function numAttr(el: SceneElement, key: string, fallback: number): number {
  const val = el.attrs[key];
  return typeof val === "number" && Number.isFinite(val) ? val : fallback;
}

export function boolAttr(el: SceneElement, key: string, fallback = false): boolean {
  const val = el.attrs[key];
  return typeof val === "boolean" ? val : fallback;
}

export function isLocked(el: SceneElement): boolean {
  return boolAttr(el, "locked", false);
}

/**
 * Resolve world-space start & end points for a `whiteboard.connector` element,
 * snapping cleanly to the nearest edge anchor when linked to source/target
 * elements.
 */
export function resolveConnectorEndpoints(
  el: SceneElement,
  elementsById: ReadonlyMap<string, SceneElement>,
  previewMap?: ReadonlyMap<string, Transform>,
): { x1: number; y1: number; x2: number; y2: number } {
  const getTransform = (id: string) => previewMap?.get(id) ?? elementsById.get(id)?.transform;
  const fromId = strAttr(el, "fromElementId");
  const toId = strAttr(el, "toElementId");
  const src = fromId ? getTransform(fromId) : undefined;
  const dst = toId ? getTransform(toId) : undefined;

  const preview = previewMap?.get(el.id);
  const dx = preview ? preview.x - el.transform.x : 0;
  const dy = preview ? preview.y - el.transform.y : 0;
  let x1 = numAttr(el, "x1", el.transform.x) + dx;
  let y1 = numAttr(el, "y1", el.transform.y) + dy;
  let x2 = numAttr(el, "x2", el.transform.x + el.transform.width) + dx;
  let y2 = numAttr(el, "y2", el.transform.y + el.transform.height) + dy;

  if (src && dst) {
    const scx = src.x + src.width / 2;
    const scy = src.y + src.height / 2;
    const dcx = dst.x + dst.width / 2;
    const dcy = dst.y + dst.height / 2;
    const dx = dcx - scx;
    const dy = dcy - scy;
    if (Math.abs(dx) >= Math.abs(dy)) {
      x1 = dx >= 0 ? src.x + src.width : src.x;
      y1 = scy;
      x2 = dx >= 0 ? dst.x : dst.x + dst.width;
      y2 = dcy;
    } else {
      x1 = scx;
      y1 = dy >= 0 ? src.y + src.height : src.y;
      x2 = dcx;
      y2 = dy >= 0 ? dst.y : dst.y + dst.height;
    }
  } else if (src) {
    const scx = src.x + src.width / 2;
    const scy = src.y + src.height / 2;
    const dx = x2 - scx;
    const dy = y2 - scy;
    if (Math.abs(dx) >= Math.abs(dy)) {
      x1 = dx >= 0 ? src.x + src.width : src.x;
      y1 = scy;
    } else {
      x1 = scx;
      y1 = dy >= 0 ? src.y + src.height : src.y;
    }
  } else if (dst) {
    const dcx = dst.x + dst.width / 2;
    const dcy = dst.y + dst.height / 2;
    const dx = x1 - dcx;
    const dy = y1 - dcy;
    if (Math.abs(dx) >= Math.abs(dy)) {
      x2 = dx >= 0 ? dst.x + dst.width : dst.x;
      y2 = dcy;
    } else {
      x2 = dcx;
      y2 = dy >= 0 ? dst.y + dst.height : dst.y;
    }
  }
  return { x1, y1, x2, y2 };
}

export function buildConnectorPath(
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  routing: ConnectorRouting,
): { d: string; midX: number; midY: number } {
  const midX = (x1 + x2) / 2;
  const midY = (y1 + y2) / 2;
  if (routing === "straight") {
    return { d: `M ${x1.toFixed(1)} ${y1.toFixed(1)} L ${x2.toFixed(1)} ${y2.toFixed(1)}`, midX, midY };
  }
  if (routing === "elbow") {
    return {
      d: `M ${x1.toFixed(1)} ${y1.toFixed(1)} L ${midX.toFixed(1)} ${y1.toFixed(1)} L ${midX.toFixed(1)} ${y2.toFixed(1)} L ${x2.toFixed(1)} ${y2.toFixed(1)}`,
      midX,
      midY,
    };
  }
  const dx = Math.max(40, Math.abs(x2 - x1) * 0.45);
  const c1x = x1 + (x2 >= x1 ? dx : -dx);
  const c2x = x2 - (x2 >= x1 ? dx : -dx);
  return {
    d: `M ${x1.toFixed(1)} ${y1.toFixed(1)} C ${c1x.toFixed(1)} ${y1.toFixed(1)}, ${c2x.toFixed(1)} ${y2.toFixed(1)}, ${x2.toFixed(1)} ${y2.toFixed(1)}`,
    midX,
    midY,
  };
}

/** Build a smooth quadratic Bezier SVG path string from local polyline points. */
export function buildSmoothStrokePath(points: readonly PathPoint[]): string {
  if (points.length === 0) return "";
  if (points.length === 1) {
    const p = points[0]!;
    return `M ${p.x.toFixed(1)} ${p.y.toFixed(1)} l 0.1 0.1`;
  }
  let d = `M ${points[0]!.x.toFixed(1)} ${points[0]!.y.toFixed(1)}`;
  for (let i = 1; i < points.length - 1; i += 1) {
    const curr = points[i]!;
    const next = points[i + 1]!;
    const midX = (curr.x + next.x) / 2;
    const midY = (curr.y + next.y) / 2;
    d += ` Q ${curr.x.toFixed(1)} ${curr.y.toFixed(1)}, ${midX.toFixed(1)} ${midY.toFixed(1)}`;
  }
  const last = points[points.length - 1]!;
  d += ` L ${last.x.toFixed(1)} ${last.y.toFixed(1)}`;
  return d;
}

export function extractElementSearchText(el: SceneElement): string {
  if (el.typeId === "whiteboard.table" && Array.isArray(el.attrs.cells)) {
    return (el.attrs.cells as unknown[])
      .flatMap((row) => (Array.isArray(row) ? row : []))
      .map((cell) => (typeof cell === "string" ? cell : ""))
      .join(" ");
  }
  return [
    strAttr(el, "title"),
    strAttr(el, "text"),
    strAttr(el, "label"),
    strAttr(el, "fileName"),
    strAttr(el, "href"),
    strAttr(el, "alt"),
    strAttr(el, "author"),
  ]
    .filter(Boolean)
    .join(" ");
}

export function computeElementsBounds(
  elements: readonly SceneElement[],
): { minX: number; minY: number; maxX: number; maxY: number; width: number; height: number } | null {
  if (elements.length === 0) return null;
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (const el of elements) {
    minX = Math.min(minX, el.transform.x);
    minY = Math.min(minY, el.transform.y);
    maxX = Math.max(maxX, el.transform.x + Math.max(24, el.transform.width));
    maxY = Math.max(maxY, el.transform.y + Math.max(24, el.transform.height));
  }
  if (!Number.isFinite(minX)) return null;
  return { minX, minY, maxX, maxY, width: Math.max(1, maxX - minX), height: Math.max(1, maxY - minY) };
}

/** Collect all image asset IDs referenced on a WhiteboardModel for full-fidelity duplication. */
export function collectWhiteboardAssetIds(model: WhiteboardModel): string[] {
  const seen = new Set<string>();
  for (const el of model.elements) {
    const assetId = strAttr(el, "assetId").trim();
    if (assetId) seen.add(assetId);
  }
  return [...seen];
}

/** Build canonical semantic commands to clone an entire WhiteboardModel into a fresh whiteboard artifact. */
export function buildDuplicateWhiteboardCommands(
  model: WhiteboardModel,
  assetIdMap: ReadonlyMap<string, string> = new Map(),
  idPrefix = `dup-${Date.now()}`,
): SemanticCommandInput[] {
  const idMap = new Map<string, string>();
  model.elements.forEach((el, idx) => {
    idMap.set(el.id, `${idPrefix}-el-${idx}`);
  });
  const cmds: SemanticCommandInput[] = [];
  // Insert non-group children first so any parent element referencing `children`
  // validates cleanly inside `WhiteboardModel::validate()`.
  const ordered = [...model.elements].sort((a, b) => a.children.length - b.children.length);
  ordered.forEach((source, idx) => {
    const cloned = JSON.parse(JSON.stringify(source)) as SceneElement;
    cloned.id = idMap.get(source.id)!;
    cloned.children = source.children.map((cid) => idMap.get(cid)).filter((v): v is string => Boolean(v));
    if (typeof cloned.attrs.fromElementId === "string" && idMap.has(cloned.attrs.fromElementId)) {
      cloned.attrs.fromElementId = idMap.get(cloned.attrs.fromElementId)!;
    }
    if (typeof cloned.attrs.toElementId === "string" && idMap.has(cloned.attrs.toElementId)) {
      cloned.attrs.toElementId = idMap.get(cloned.attrs.toElementId)!;
    }
    if (typeof cloned.attrs.assetId === "string" && assetIdMap.has(cloned.attrs.assetId)) {
      cloned.attrs.assetId = assetIdMap.get(cloned.attrs.assetId)!;
    }
    cmds.push({
      typeId: "whiteboard.addElement",
      payload: { type: "addElement", element: cloned, index: idx },
    });
  });
  cmds.push({
    typeId: "whiteboard.setCamera",
    payload: { type: "setCamera", camera: { ...model.camera } },
  });
  return cmds;
}
