import { groupLines, sheetGrid, type Fragment } from "./officeLayout.js";

export type Rule = { vertical: boolean; position: number; from: number; to: number };
export interface RuledTable {
  rows: (string | undefined)[][];
  xs: number[];
  ys: number[];
  cellLines: Map<number, Fragment[][]>;
  merges: { top: number; left: number; bottom: number; right: number }[];
}

const tolerance = 1.25;

// Cluster parallel strokes, including the two sides of a thin filled rectangle.
// A partly drawn divider is ambiguous. Never interpret a broken border as a merge.
function axis(rules: Rule[]) {
  const groups: Rule[][] = [];
  for (const rule of rules.sort((a, b) => a.position - b.position)) {
    const last = groups.at(-1);
    if (last && rule.position - last[0]!.position <= tolerance) last.push(rule);
    else groups.push([rule]);
  }
  for (const group of groups) group.sort((a, b) => a.from - b.from);
  return groups;
}

function coverage(rules: Rule[], from: number, to: number) {
  let end = from;
  for (const rule of rules) {
    if (rule.to <= from + tolerance || rule.from >= to - tolerance) continue;
    if (rule.from > end + tolerance) return -1;
    end = Math.max(end, rule.to);
    if (end >= to - tolerance) return 1;
  }
  return end === from ? 0 : -1;
}

// Use a closed rectangular grid only. If the geometry is uncertain the caller
// retains all original fragments and falls back to the borderless projection.
function parseGrid(rules: Rule[], fragments: Fragment[]): RuledTable | undefined {
  if (rules.length < 6 || rules.length > 4096) return;
  const vertical = axis(rules.filter(rule => rule.vertical));
  const horizontal = axis(rules.filter(rule => !rule.vertical));
  const xs = vertical.map(group => group[0]!.position);
  const ys = horizontal.map(group => group[0]!.position);
  const width = xs.length - 1, height = ys.length - 1;
  if (width < 2 || height < 2 || width > 256 || height > 1024 || width * height > 65536) return;
  if ([xs, ys].some(points => points.some((p, i) => i > 0 && p - points[i-1]! < 4))) return;

  const v = vertical.map(group => ys.slice(1).map((y, i) => coverage(group, ys[i]!, y)));
  const h = horizontal.map(group => xs.slice(1).map((x, i) => coverage(group, xs[i]!, x)));
  for (const edges of [v,h]) {
    if (edges.some((row, i) => row.some(edge => edge < 0 || (!edge && (i === 0 || i === edges.length-1))))) return;
  }

  const owner = new Int32Array(width * height).fill(-1);
  const merges: RuledTable["merges"] = [];
  for (let top = 0; top < height; top++) for (let left = 0; left < width; left++) {
    const index = top * width + left;
    if (owner[index] !== -1) continue;
    let right = left, bottom = top;
    while (!v[right + 1]![top]) right++;
    while (!h[bottom + 1]![left]) bottom++;
    for (let r = top; r <= bottom; r++) for (let c = left; c <= right; c++) {
      if (!!v[c]![r] !== (c === left) || !!v[c+1]![r] !== (c === right)
        || !!h[r]![c] !== (r === top) || !!h[r+1]![c] !== (r === bottom)) return;
      owner[r * width + c] = index;
    }
    if (bottom > top || right > left) merges.push({ top, left, bottom, right });
  }

  const cells = new Map<number, Fragment[]>();
  const locate = (x: number, y: number) => {
    const r = ys.findIndex(p => p > y) - 1;
    const c = xs.findIndex(p => p > x) - 1;
    return r < 0 || c < 0 ? -1 : owner[r * width + c]!;
  };
  for (const item of fragments) {
    const {x, y, dx, dy} = midpoint(item);
    const id = locate(x, y);
    // Both ends must still belong to the same (possibly merged) cell.
    const extent = Math.max(0, item.width / 2 - tolerance);
    if (id < 0 || locate(x - dx * extent, y - dy * extent) !== id ||
        locate(x + dx * extent, y + dy * extent) !== id) return;
    if (!cells.has(id)) cells.set(id, []);
    cells.get(id)!.push(item);
  }
  if (cells.size < 2) return;
  const cellLines = new Map<number, Fragment[][]>();
  const rows = Array.from({length: height}, () => new Array<string | undefined>(width).fill(undefined));
  for (const [id, items] of cells) {
    // Group lines in the cell's reading direction, not in page coordinates.
    const turn = items[0]!.turn;
    const lines = turn && items.every(i => i.turn === turn)
      ? groupLines(items.map(i => {
        const {dx, dy} = midpoint(i);
        return {...i, x: i.x * dx + i.y * dy, y: i.y * dx - i.x * dy};
      }))
      : groupLines(items);
    cellLines.set(id, lines);
    rows[Math.floor(id / width)]![id % width] = lines
      .map(line => line.map(item => item.text.trim()).join(" ")).join("\n");
  }
  return { xs, ys, cellLines, rows, merges };
}

function midpoint(item: Fragment) {
  const dx = item.turn === 2 ? -1 : item.turn ? 0 : 1;
  const dy = item.turn === 1 ? 1 : item.turn === 3 ? -1 : 0;
  return {dx, dy, x: item.x + dx * item.width / 2 + dy * item.size * 0.35,
    y: item.y + dy * item.width / 2 - dx * item.size * 0.35};
}

interface Band {
  above: Fragment[][];
  tables: RuledTable[];
}

export interface RuledPage {
  bands: Band[];
  below: Fragment[][];
  rows: RuledTable["rows"];
  merges: RuledTable["merges"];
  rotations: Map<number, Map<number, 1 | 3>>;
}

// A strip of whitespace separates independent grids. Split top to bottom,
// then left to right. This also excludes unrelated page rules and underlines.
function strips(rules: Rule[], alongX: boolean) {
  const result: {from:number; to:number; rules:Rule[]}[] = [];
  const start = (r: Rule) => r.vertical === alongX ? r.position : r.from;
  for (const rule of [...rules].sort((a,b) => start(a) - start(b))) {
    const from = start(rule), to = rule.vertical === alongX ? rule.position : rule.to;
    const last = result.at(-1);
    if (last && from <= last.to + tolerance) {
      last.to = Math.max(last.to, to);
      last.rules.push(rule);
    } else result.push({from, to, rules:[rule]});
  }
  return result.filter(group => group.rules.length >= 6);
}

export function cellRotation(lines?: Fragment[][]) {
  const turn = lines?.[0]?.[0]?.turn;
  return (turn === 1 || turn === 3) && lines?.every(row => row.every(item => item.turn === turn))
    ? turn : undefined;
}

export function ruledTable(rules: Rule[], fragments: Fragment[]): RuledPage | undefined {
  if (rules.length < 6 || rules.length > 4096) return;
  const ordered = fragments.map(item => ({item, ...midpoint(item)})).sort((a,b) => a.y - b.y);
  const bands: Band[] = [];
  const rows: RuledPage["rows"] = [], merges: RuledPage["merges"] = [];
  const rotations: RuledPage["rotations"] = new Map();
  let cursor = 0, cellCount = 0;
  for (const strip of strips(rules, false)) {
    let begin = cursor;
    while (begin < ordered.length && ordered[begin]!.y < strip.from) begin++;
    let end = begin;
    while (end < ordered.length && ordered[end]!.y <= strip.to) end++;
    if (begin === end) continue;
    const groups = strips(strip.rules, true);
    const parts = groups.map(() => [] as Fragment[]);
    let valid = groups.length > 0;
    for (let i = begin; i < end && valid; i++) {
      const {item, x} = ordered[i]!;
      const index = groups.findIndex(g => g.from <= x && x <= g.to);
      if (index < 0) valid = false;
      else parts[index]!.push(item);
    }
    if (!valid) continue;
    const tables: RuledTable[] = [];
    for (const [i, group] of groups.entries()) {
      const table = parseGrid(group.rules, parts[i]!);
      if (!table) break;
      tables.push(table);
    }
    // Leave ambiguous bands in the ordinary text stream, including any
    // captions beside the grid. Advance only after every fragment is accounted for.
    if (tables.length !== groups.length) continue;
    const above = groupLines(ordered.slice(cursor, begin).map(({item}) => item));
    if (bands.length && !above.length) rows.push([]);
    for (const row of sheetGrid(above)) rows.push(row);
    const offset = rows.length;
    const columns = tables.reduce((n, t) => n + t.xs.length, -1);
    const height = Math.max(...tables.map(t => t.rows.length));
    cellCount += height * columns;
    if (columns > 512 || cellCount > 65536) return;
    for (let r = 0; r < height; r++) rows.push(new Array(columns).fill(undefined));
    let left = 0;
    for (const table of tables) {
      const width = table.xs.length - 1;
      table.rows.forEach((row,r) => row.forEach((value,c) => {
        rows[offset + r]![left + c] = value;
        const turn = cellRotation(table.cellLines.get(r * width + c));
        if (turn) {
          if (!rotations.has(offset+r)) rotations.set(offset+r, new Map());
          rotations.get(offset+r)!.set(left+c, turn);
        }
      }));
      for (const m of table.merges) merges.push({top:m.top+offset, bottom:m.bottom+offset,
        left:m.left+left, right:m.right+left});
      left += width + 1;
    }
    bands.push({above, tables});
    cursor = end;
  }
  if (!bands.length) return;
  const below = groupLines(ordered.slice(cursor).map(({item}) => item));
  for (const row of sheetGrid(below)) rows.push(row);
  return {bands, below, rows, merges, rotations};
}
