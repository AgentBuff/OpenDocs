import { OPS, Util, type PDFPageProxy } from "pdfjs-dist";
import type { Rule } from "./ruledTable.js";

const strokes = new Set([OPS.stroke, OPS.closeStroke, OPS.fillStroke, OPS.closeFillStroke, OPS.eoFillStroke, OPS.closeEOFillStroke]);

// PDF.js emits constructPath as a paint operator and a packed DrawOPS stream.
// Unsupported paths (curves, clips, etc.) do not contribute structural lines.
export function pdfRules(ops: Awaited<ReturnType<PDFPageProxy["getOperatorList"]>>, viewport: number[]) {
  const rules: Rule[] = [];
  const stack: number[][] = [];
  let matrix = viewport;
  let remaining = 250000;
  for (let i = 0; i < ops.fnArray.length; i++) {
    const op = ops.fnArray[i], args = ops.argsArray[i];
    if (op === OPS.save) stack.push(matrix);
    else if (op === OPS.restore || op === OPS.paintFormXObjectEnd) matrix = stack.pop() ?? viewport;
    else if (op === OPS.transform) matrix = Util.transform(matrix, args);
    else if (op === OPS.paintFormXObjectBegin) {
      stack.push(matrix);
      if (args?.[0]) matrix = Util.transform(matrix, args[0]);
    } else if (op === OPS.constructPath) {
      const path: unknown = args?.[1]?.[0];
      if (!(path instanceof Float32Array)) continue;
      if ((remaining -= path.length) < 0) return [];
      if (!strokes.has(args[0])) {
        // Thin filled rectangles are also common in exported spreadsheets.
        const box = args[2];
        if (![OPS.fill, OPS.eoFill].includes(args[0]) || !box || path.length > 16
          || Math.min(box[2] - box[0], box[3] - box[1]) > 1.2) continue;
      }
      const start = rules.length;
      let first: number[] | undefined, prev: number[] | undefined;
      for (let j = 0; j < path.length;) {
        const verb = path[j++]!;
        let point: number[];
        if ((verb === 0 || verb === 1) && j+1 < path.length) {
          point = [path[j++]!, path[j++]!];
          Util.applyTransform(point, matrix);
          if (verb === 0) {
            first = prev = point;
            continue;
          }
        } else if (verb === 4 && first) point = first;
        else {
          rules.length = start;
          break;
        }
        if (!prev) break;
        const dx = Math.abs(prev[0]! - point[0]!), dy = Math.abs(prev[1]! - point[1]!);
        if (Math.min(dx, dy) < 0.25 && Math.max(dx, dy) > 3) {
          const a = dx > dy ? 0 : 1;
          rules.push({ vertical: a === 1, position: point[1-a]!,
            from: Math.min(prev[a]!,point[a]!), to: Math.max(prev[a]!,point[a]!) });
          if (rules.length > 4096) return [];
        }
        prev = point;
      }
    }
  }
  return rules;
}
