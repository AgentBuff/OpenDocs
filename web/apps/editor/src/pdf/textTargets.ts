import { OPS, Util, type PDFPageProxy } from "pdfjs-dist";
import type { PdfRange } from "./pdfTools.js";
import type { ReplacementLine } from "./replacementFile.js";

export interface TextTarget extends ReplacementLine {
  occurrence: number;
  count: number;
  center: [number, number];
  ink: [number, number][] | null;
}

export function shownText(args: unknown) {
  if (!Array.isArray(args) || !Array.isArray(args[0])) return "";
  return args[0].map((g) => g?.unicode ?? "").join("");
}

// Approximate each printed glyph's horizontal advance. If the source groups
// several characters into a single glyph, don't infer their visibility.
function advances(args: unknown): [number, number][] | null {
  if (!Array.isArray(args) || !Array.isArray(args[0])) return null;
  const spans: [number, number][] = [];
  let left = 0;
  for (const glyph of args[0]) {
    if (typeof glyph === "number") {
      left -= glyph;
      continue;
    }
    if (
      !glyph ||
      !Number.isFinite(glyph.width) ||
      glyph.width <= 0 ||
      !glyph.unicode ||
      Array.from(glyph.unicode).length !== 1
    )
      return null;
    if (glyph.unicode.trim()) spans.push([left, left + glyph.width]);
    left += glyph.width;
  }
  if (!(left > 0) || !spans.length || spans.some(([a, b]) => a < 0 || b > left))
    return null;
  return spans.map(([a, b]) => [a / left, b / left]);
}

export async function textTargets(page: PDFPageProxy) {
  const view = page.getViewport({ scale: 1 });
  const ops = await page.getOperatorList();
  const operators = new Map<string, number[]>();
  let annotation = false;
  for (let i = 0; i < ops.fnArray.length; i++) {
    if (ops.fnArray[i] === OPS.beginAnnotation) annotation = true;
    if (ops.fnArray[i] === OPS.endAnnotation) annotation = false;
    if (annotation || ops.fnArray[i] !== OPS.showText) continue;
    const text = shownText(ops.argsArray[i]);
    const group = operators.get(text);
    if (group) group.push(i);
    else operators.set(text, [i]);
  }
  // PDF.js reports text items and painting operators in stream order. Match
  // repeated runs by ordinal only when the complete counts agree. The final
  // paint comparison must also prove that the selected coordinates changed.
  const { items } = await page.getTextContent();
  const counts = new Map<string, number>(),
    seen = new Map<string, number>();
  for (const item of items)
    if ("str" in item) counts.set(item.str, (counts.get(item.str) ?? 0) + 1);
  const lines: TextTarget[] = [];
  for (const item of items) {
    if (!("str" in item) || !item.str.trim()) continue;
    const group = operators.get(item.str);
    if (!group || counts.get(item.str) !== group.length) continue;
    const index = seen.get(item.str) ?? 0;
    seen.set(item.str, index + 1);
    const operator = group[index]!;
    const [a, b, c, d, x, y] = Util.transform(view.transform, item.transform);
    const size = Math.abs(d),
      width = item.width * view.scale;
    if (
      item.dir !== "ltr" ||
      a <= 0 ||
      d >= 0 ||
      Math.abs(b) + Math.abs(c) > 0.01 ||
      !Number.isFinite(x + y + size + width) ||
      size < 4 ||
      x < 0 ||
      width < 2 ||
      y < size ||
      y > view.height ||
      x + width > view.width + 1
    )
      continue;
    lines.push({
      text: item.str,
      x,
      y,
      size,
      width,
      operator,
      occurrence: index + 1,
      count: group.length,
      center: [(x + width / 2) / view.width, (y - size * 0.35) / view.height],
      ink: advances(ops.argsArray[operator]),
    });
  }
  return lines;
}

export function selectedTarget(lines: TextTarget[], range?: PdfRange) {
  if (!range?.quote) return 0;
  const rect = range.rects[0];
  let best = Infinity,
    index = 0;
  lines.forEach((line, i) => {
    if (!line.text.includes(range.quote)) return;
    const [x, y] = line.center;
    const distance = rect
      ? Math.hypot(x - rect[0] - rect[2] / 2, y - rect[1] - rect[3] / 2)
      : 0;
    if (distance < best) {
      best = distance;
      index = i;
    }
  });
  return index;
}
