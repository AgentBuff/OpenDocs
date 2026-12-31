import type { GridRange } from "@open-office/schema/artifact";

export interface PrintSettings {
  paper: "A4" | "A3" | "Letter";
  landscape: boolean;
  margin: number;
  fit: "width" | "page" | "actual";
  header: "none" | "first" | "frozen";
  grid: boolean;
  footer: boolean;
}
export const defaultPrintSettings: PrintSettings = {
  paper: "A4", landscape: false, margin: 12, fit: "width", header: "none", grid: true, footer: true,
};

export function paperSize(settings: PrintSettings) {
  const [short, long] = { A4: [210,297], A3: [297,420], Letter: [215.9,279.4] }[settings.paper];
  const mm = 96 / 25.4;
  const width = Math.floor((settings.landscape ? long : short) * mm);
  const height = Math.floor((settings.landscape ? short : long) * mm);
  const inset = Math.round(settings.margin * mm);
  return { width, height, inset, innerWidth: width - 2 * inset,
    innerHeight: height - 2 * inset - (settings.footer ? 26 : 0) };
}

export type Track = { index: number; size: number };
export type PrintArea = {
  rows: Track[];
  columns: Track[];
  joined: GridRange[];
  freeze: { rows: number; columns: number };
};
export type PrintTile = { rows: Track[]; columns: Track[]; scale: number };
const sum = (tracks: Track[]) => tracks.reduce((n,t) => n + t.size, 0);

// A page break may not cut through a merged cell or a floating image.
// Take the union of overlapping intervals, including chains of merges.
function groups(tracks: Track[], joined: GridRange[], rows: boolean) {
  const spans = joined.map(r => rows ? [r.startRow,r.endRow] : [r.startColumn,r.endColumn])
    .filter(([a,b]) => a < b).sort(([a],[b]) => a-b);
  let cursor = 0, until = -1;
  const parts: Track[][] = [];
  for (const track of tracks) {
    if (track.index > until) parts.push([]);
    while (cursor < spans.length && spans[cursor][0] <= track.index)
      until = Math.max(until, spans[cursor++][1]);
    parts[parts.length-1].push(track);
  }
  return parts;
}

function axis(parts: Track[][], repeatUntil: number) {
  const head: Track[] = [];
  let start = 0;
  while (start < parts.length && parts[start][0].index < repeatUntil) {
    for (const t of parts[start++]) head.push(t);
  }
  let largest = 0;
  for (let i = start; i < parts.length; i++) largest = Math.max(largest, sum(parts[i]));
  const minimum = sum(head) + largest;
  function split(available: number) {
    const pages = [[...head]];
    let used = sum(head);
    for (let i = start; i < parts.length; i++) {
      const size = sum(parts[i]);
      if (used + size > available + 0.001) {
        if (pages.length >= 500) throw new Error("超过 500 页，请缩小打印范围或调整缩放。");
        pages.push([...head]);
        used = sum(head);
      }
      for (const track of parts[i]) pages[pages.length-1].push(track);
      used += size;
    }
    return pages;
  }
  return { minimum, split };
}

export function paginate(area: PrintArea, settings: PrintSettings): PrintTile[] {
  const { rows, columns, joined, freeze } = area;
  if (!rows.length || !columns.length) return [];
  const paper = paperSize(settings);
  const frozen = settings.header === "frozen";
  const y = axis(groups(rows, joined, true), frozen ? freeze.rows : settings.header === "first" ? rows[0].index + 1 : 0);
  const x = axis(groups(columns, joined, false), frozen ? freeze.columns : 0);
  const scale = Math.min(1, paper.innerWidth / (settings.fit === "actual" ? x.minimum : sum(columns)),
    paper.innerHeight / (settings.fit === "page" ? sum(rows) : y.minimum));
  const across = x.split(paper.innerWidth / scale);
  const down = y.split(paper.innerHeight / scale);
  if (across.length * down.length > 500) throw new Error("超过 500 页，请缩小打印范围或调整缩放。");
  return down.flatMap(rows => across.map(columns => ({ rows, columns, scale })));
}
