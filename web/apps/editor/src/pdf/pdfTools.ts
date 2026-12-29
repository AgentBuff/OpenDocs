import type { PdfRect, PdfSelection } from "@open-office/schema/api";

export const labels = { highlight: "高亮", underline: "下划线", strikeout: "删除线", note: "批注" } as const;
export const palette = {
  yellow: ["黄色", "#ffcd24"],
  red: ["红色", "#f35256"],
  blue: ["蓝色", "#3284fa"],
  green: ["绿色", "#21ab79"],
} as const;
export type PdfRange = Pick<PdfSelection, "rects" | "quote" | "page">;

export function readRange(node: HTMLElement, page: number): PdfRange | null {
  const sel = window.getSelection();
  if (!sel?.rangeCount || sel.isCollapsed) return null;
  const range = sel.getRangeAt(0).cloneRange();
  if (!range.intersectsNode(node)) return null;
  if (!node.contains(range.startContainer)) range.setStart(node, 0);
  if (!node.contains(range.endContainer)) range.setEnd(node, node.childNodes.length);
  const quote = range.toString().trim();
  if (!quote) return null;
  const box = node.getBoundingClientRect();
  const rects: PdfRect[] = [];
  for (const r of range.getClientRects()) {
    const x = Math.max(r.left, box.left),
      y = Math.max(r.top, box.top);
    const w = Math.min(r.right, box.right) - x,
      h = Math.min(r.bottom, box.bottom) - y;
    if (w < 0.5 || h < 0.5) continue;
    const rect: PdfRect = [(x - box.left) / box.width, (y - box.top) / box.height, w / box.width, h / box.height];
    if (!rects.some((prev) => prev.every((v, i) => Math.abs(v - rect[i]!) < 0.00001))) rects.push(rect);
  }
  if (!rects.length) return null;
  if (rects.length > 128 || [...quote].length > 4096) throw new Error("选择的文字过长，请分段标注");
  return { rects, quote, page };
}

export function rangePages(input: string, total: number) {
  const out = new Set<number>();
  for (const part of input.split(/[,，]/)) {
    const m = /^\s*(\d+)\s*(?:[-–]\s*(\d+))?\s*$/.exec(part);
    if (!m) throw new Error("请按 1,3-5 的格式填写页码");
    const start = Number(m[1]),
      end = Number(m[2] ?? m[1]);
    if (start < 1 || end < start || end > total) throw new Error("页码超出范围或顺序有误");
    for (let i = start; i <= end; i++) out.add(i);
  }
  return [...out];
}
export function drawMark(ctx: CanvasRenderingContext2D, mark: PdfSelection, width: number, height: number) {
  ctx.save();
  ctx.fillStyle = palette[mark.color][1];
  for (const [x, y, w, h] of mark.rects) {
    if (mark.style === "note" || mark.style === "highlight") {
      ctx.globalAlpha = mark.quote.length ? 0.43 : 0.9;
      ctx.fillRect(x * width, y * height, w * width, h * height);
    } else {
      ctx.fillRect(
        x * width,
        (y + h * (mark.style === "underline" ? 0.94 : 0.5)) * height,
        w * width,
        Math.max(1, h * height * 0.083),
      );
    }
  }
  ctx.restore();
}
export function pageBudget(w: number, h: number) {
  if (Math.max(w, h) > 12000 || w * h > 28_000_000) throw new Error("页面过大，请降低清晰度或缩放比例");
}
