import type { SpreadsheetChartFrame as Frame } from "@open-office/schema/artifact";

export const chartHandles = {
  nw: "左上", n: "上", ne: "右上", e: "右", se: "右下", s: "下", sw: "左下", w: "左",
};
export type ChartGesture = keyof typeof chartHandles | "move";

const clamp = (n: number, min: number, max: number) => Math.max(min, Math.min(max, Math.round(n)));

export function chartFrame(frame: Frame | undefined, index: number): Frame {
  return frame ?? { x: 400, y: 28 + index * 504, width: 520, height: 320 };
}

export function changeChartFrame(frame: Frame, action: ChartGesture, dx: number, dy: number): Frame {
  const { x, y, width, height } = frame;
  if (action === "move") {
    return { ...frame, x: clamp(x + dx, 0, 16_000_000), y: clamp(y + dy, 0, 32_000_000) };
  }
  const right = x + width;
  const bottom = y + height;
  const left = action.includes("w") ? clamp(x + dx, Math.max(0, right - 4096), Math.min(right - 200, 16_000_000)) : x;
  const top = action.includes("n") ? clamp(y + dy, Math.max(0, bottom - 4096), Math.min(bottom - 128, 32_000_000)) : y;
  return {
    x: left, y: top,
    width: action.includes("e") ? clamp(width + dx, 200, 4096) : right - left,
    height: action.includes("s") ? clamp(height + dy, 128, 4096) : bottom - top,
  };
}

export function sameFrame(a: Frame, b: Frame) {
  return a.x === b.x && a.y === b.y && a.width === b.width && a.height === b.height;
}
