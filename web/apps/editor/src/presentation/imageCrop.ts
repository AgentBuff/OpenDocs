import type { PresentationV5NodeKind, PresentationV5Transform } from "@open-office/schema";

export type SlideImage = Extract<PresentationV5NodeKind, { type: "image" }>["data"];
export type Crop = SlideImage["crop"];
export const emptyCrop: Crop = { left: 0, right: 0, top: 0, bottom: 0 };
export const edges = ["left", "right", "top", "bottom"] as const;
export const equalCrop = (a: Crop, b: Crop) => edges.every(edge => Math.abs(a[edge] - b[edge]) < 1e-10);

export function sourceWindow({ left, top, right, bottom }: Crop) {
  return { left, top, width: 1 - left - right, height: 1 - top - bottom };
}

// The preview is mirrored but the stored crop always uses the original source axes.
// Mirroring twice also maps displayed handle positions back to the source.
export function mirrored(c: Crop, horizontal: boolean, vertical: boolean): Crop {
  return { left: horizontal ? c.right : c.left, right: horizontal ? c.left : c.right,
    top: vertical ? c.bottom : c.top, bottom: vertical ? c.top : c.bottom };
}

// A crop changes the frame and keeps the retained pixels in place, including for
// rotated objects. A flip alone leaves the frame anchored at the same location.
export function reframed(t: PresentationV5Transform, before: SlideImage, after: SlideImage): PresentationV5Transform {
  const next = after.crop;
  if (equalCrop(before.crop, next)) return t;
  const old = sourceWindow(mirrored(before.crop, before.flipH, before.flipV));
  const width = t.width / old.width;
  const height = t.height / old.height;
  const area = sourceWindow(mirrored(next, after.flipH, after.flipV));
  const w = Math.round(area.width * width);
  const h = Math.round(area.height * height);
  // Both frames are measured in the same preview coordinates. This also
  // handles restoring after several edits while the source is mirrored.
  const dx = (area.left - old.left + (area.width - old.width) / 2) * width;
  const dy = (area.top - old.top + (area.height - old.height) / 2) * height;
  const angle = t.rotation * Math.PI / 180;
  const cos = Math.cos(angle), sin = Math.sin(angle);
  return { ...t, width: w, height: h,
    x: Math.round(t.x + (t.width - w) / 2 + dx * cos - dy * sin),
    y: Math.round(t.y + (t.height - h) / 2 + dx * sin + dy * cos) };
}

export function centeredCrop(aspect: number, ratio: number): Crop {
  const left = Math.max(0, (1 - ratio / aspect) / 2);
  const top = Math.max(0, (1 - aspect / ratio) / 2);
  return { left, top, right: left, bottom: top };
}

export const handles = {
  nw: "左上角", n: "上边", ne: "右上角", e: "右边",
  se: "右下角", s: "下边", sw: "左下角", w: "左边", move: "移动裁剪框",
};
export type Handle = keyof typeof handles;
const clamp = (n: number, min: number, max: number) => Math.max(min, Math.min(n, max));

export function adjustCrop(initial: Crop, handle: Handle, dx: number, dy: number): Crop {
  const { left, right, top, bottom } = initial;
  if (handle === "move") {
    const x = clamp(dx, -left, right), y = clamp(dy, -top, bottom);
    return { left: left + x, right: right - x, top: top + y, bottom: bottom - y };
  }
  return {
    left: handle.includes("w") ? clamp(left + dx, 0, 0.99 - right) : left,
    right: handle.includes("e") ? clamp(right - dx, 0, 0.99 - left) : right,
    top: handle.includes("n") ? clamp(top + dy, 0, 0.99 - bottom) : top,
    bottom: handle.includes("s") ? clamp(bottom - dy, 0, 0.99 - top) : bottom,
  };
}

export async function imageSize(file: File) {
  const url = URL.createObjectURL(file);
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    if (!img.naturalWidth || !img.naturalHeight) throw new Error("图片尺寸无效");
    return { width: img.naturalWidth, height: img.naturalHeight };
  } catch {
    throw new Error("无法读取图片，请检查格式和文件内容。");
  } finally {
    URL.revokeObjectURL(url);
  }
}
