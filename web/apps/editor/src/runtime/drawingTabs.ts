import type { ParagraphTabStop } from "@open-office/schema/artifact";
import { drawingLines, firstDrawingCluster } from "./drawingText.js";
import {
  DEFAULT_TAB_TWIPS,
  nextTabStop,
  tabGap,
} from "./paragraphTabLayout.js";

export type DrawingLeader = {
  kind: Exclude<ParagraphTabStop["leader"], "none">;
  width: number;
  fontSize: number;
};
type Fragment = { text: string; x: number; leader?: DrawingLeader };
type Row = { fragments: Fragment[]; width: number };

// Canvas treats a tab in fillText as a space. Lay out the fields first so
// wrapping, background height and painting all see the same line breaks.
export function drawingTabLines(
  text: string,
  measure: (text: string) => number,
  available: (line: number) => number,
  {
    stops = [],
    interval = DEFAULT_TAB_TWIPS,
    fontSize,
    indent = 0,
    anywhere = false,
  }: {
    stops?: readonly ParagraphTabStop[];
    interval?: number;
    fontSize: number;
    indent?: number;
    anywhere?: boolean;
  },
): Row[] {
  const rows: Row[] = [];
  const step = interval / 15;
  const newRow = () => {
    const row: Row = { fragments: [], width: rows.length ? 0 : indent };
    rows.push(row);
    return row;
  };
  for (const paragraph of text.split(/\r\n?|\n/)) {
    let row = newRow();
    for (const [index, field] of paragraph.split("\t").entries()) {
      let leader: DrawingLeader | undefined;
      if (index) {
        const x = row.width;
        const stop = nextTabStop(stops, x);
        const target = stop
          ? x +
            tabGap(
              stop,
              x,
              stop.align === "left"
                ? 0
                : measure(
                    stop.align === "decimal"
                      ? field.split(/[.．]/, 1)[0]!
                      : field,
                  ),
            )
          : (Math.floor(x / step) + 1) * step;
        row.width = Math.max(x, Math.min(available(rows.length - 1), target));
        if (stop && stop.leader !== "none" && row.width > x)
          leader = { kind: stop.leader, width: row.width - x, fontSize };
      }
      const start = rows.length - 1;
      const firstWidth = available(start) - row.width;
      if (
        field &&
        row.width > 0 &&
        measure(firstDrawingCluster(field)) > firstWidth
      ) {
        if (leader) row.fragments.push({ text: "", x: row.width, leader });
        leader = undefined;
        row = newRow();
      }
      const base = rows.length - 1;
      const parts = drawingLines(
        field,
        measure,
        (i) => available(base + i) - (i === 0 ? row.width : 0),
        Infinity,
        anywhere,
      );
      parts.forEach((part, i) => {
        if (i) row = newRow();
        row.fragments.push({
          text: part,
          x: row.width,
          leader: i ? undefined : leader,
        });
        row.width += measure(part);
      });
    }
  }
  return rows;
}

export function drawTabLeader(
  ctx: CanvasRenderingContext2D,
  leader: DrawingLeader,
  x: number,
  baseline: number,
  color: string,
) {
  const { width, kind, fontSize } = leader;
  const middle = kind === "middleDot" || kind === "hyphen";
  const y = baseline + (middle ? -fontSize * 0.35 : kind === "dot" ? 0 : 2);
  ctx.save();
  ctx.strokeStyle = color;
  ctx.lineWidth = kind === "heavy" ? 2 : 1;
  if (kind === "dot" || kind === "middleDot") {
    ctx.lineCap = "round";
    ctx.lineWidth = 1.7;
    ctx.setLineDash([0.1, kind === "dot" ? 3.9 : 4.9]);
  } else if (kind === "hyphen") ctx.setLineDash([5, 3]);
  ctx.beginPath();
  ctx.moveTo(x - width, y);
  ctx.lineTo(x, y);
  ctx.stroke();
  ctx.restore();
}
