import type { DragEvent } from "react";
import { ShapeGeometrySvg } from "./WhiteboardElements.js";
import type { PathPoint, ShapePreset } from "./whiteboardTypes.js";

export type PaletteItem = { preset: ShapePreset } | { emoji: string };
export type Placement = { item: PaletteItem; x: number; y: number; width: number; height: number };
export const paletteMime = "application/x-agentbuff-whiteboard-tool";

export function beginPaletteDrag(event: DragEvent<HTMLButtonElement>, title: string) {
  event.dataTransfer.effectAllowed = "copy";
  event.dataTransfer.setData(paletteMime, title);
}

export function defaultPlacement(item: PaletteItem, center: PathPoint): Placement {
  const width = "preset" in item ? item.preset.defaultWidth : 76;
  const height = "preset" in item ? item.preset.defaultHeight : 76;
  return { item, x: Math.round(center.x - width / 2), y: Math.round(center.y - height / 2), width, height };
}

/** Measure the click threshold in screen pixels and the rectangle in scene units. */
export function drawPlacement(preset: ShapePreset, start: PathPoint, end: PathPoint, zoom: number, shift: boolean): Placement | null {
  const dx = end.x - start.x, dy = end.y - start.y;
  if (Math.hypot(dx, dy) * zoom < 4) return null;
  let width = Math.max(24, Math.round(Math.abs(dx)));
  let height = Math.max(24, Math.round(Math.abs(dy)));
  if (shift) width = height = Math.max(width, height);
  return {
    item: { preset }, width, height,
    x: Math.round(start.x) - (dx < 0 ? width : 0),
    y: Math.round(start.y) - (dy < 0 ? height : 0),
  };
}

export const shapeStyle = { fill: "#e8f0ff", stroke: "#2458d3", strokeWidth: 2, strokeStyle: "solid" };

export function shapeDrawHint(preset: ShapePreset, placement: Placement | null): string {
  if (placement) return `${preset.label} · ${placement.width} × ${placement.height}`;
  return `绘制「${preset.label}」· 在画布上按住拖动绘制（Shift 等比），单击默认大小，Esc / 右键取消`;
}

export function PlacementPreview({ placement }: { placement: Placement }) {
  const { x, y, width, height, item } = placement;
  return <div aria-hidden="true" className="wb-placement" style={{ left: x, top: y, width, height }}>
    {"emoji" in item ? item.emoji : <ShapeGeometrySvg shape={item.preset.kind} width={width} height={height} {...shapeStyle} />}
  </div>;
}

export async function imageSize(file: File) {
  const url = URL.createObjectURL(file);
  try {
    const image = new Image();
    image.src = url;
    await image.decode();
    const { naturalWidth: width, naturalHeight: height } = image;
    if (!width || !height) throw new Error("图片没有有效尺寸");
    const scale = Math.min(1, 640 / width, 480 / height);
    return { width: Math.max(24, Math.round(width * scale)), height: Math.max(24, Math.round(height * scale)) };
  } finally {
    URL.revokeObjectURL(url);
  }
}
