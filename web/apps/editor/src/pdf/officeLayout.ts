// All distances in this transient download projection are PDF points, with the origin at top left.
export type OfficeFormat = "docx" | "xlsx" | "pptx";
export const formatNames = { docx: "Word", xlsx: "Excel", pptx: "PPT" } as const;
export interface Fragment {
  text: string;
  x: number;
  y: number; // baseline
  width: number;
  size: number;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  /** Clockwise quarter turns relative to the normalized page. */
  turn?: 1 | 2 | 3;
}
export interface PdfPageOutput {
  number: number;
  width: number;
  height: number;
  lines: Fragment[][];
  background?: Uint8Array;
  table?: import("./ruledTable.js").RuledPage;
}

export function groupLines(input: Fragment[]): Fragment[][] {
  const lines: Fragment[][] = [];
  for (const item of [...input].sort((a, b) => a.y - b.y || a.x - b.x)) {
    if (!item.text.trim()) continue;
    const row = lines.at(-1);
    if (row && Math.abs(item.y - row[0]!.y) <= Math.max(1.8, Math.min(item.size, row[0]!.size) * 0.32))
      row.push(item);
    else lines.push([item]);
  }
  return lines.map((row) => {
    const out: Fragment[] = [];
    for (const item of row.sort((a, b) => a.x - b.x)) {
      const prev = out.at(-1);
      const gap = prev ? item.x - prev.x - prev.width : Infinity;
      if (
        prev &&
        gap < Math.min(item.size, prev.size) * 0.76 &&
        gap >= -prev.size * 0.4 &&
        !prev.turn && !item.turn &&
        prev.color === item.color &&
        prev.bold === item.bold &&
        prev.italic === item.italic &&
        Math.abs(prev.size - item.size) < 0.5
      ) {
        const space = gap > item.size * 0.14 && !/\s$/.test(prev.text) && !/^\s/.test(item.text);
        prev.text += (space ? " " : "") + item.text;
        prev.width = item.x + item.width - prev.x;
      } else out.push({ ...item });
    }
    return out;
  });
}

// Align sparse rows by geometry, not the index of the next text item. Handle
// right-aligned number columns and keep missing cells empty.
export function sheetGrid(lines: Fragment[][]) {
  const columns: { left: number; right: number; anchor: number }[] = [];
  const rows = lines.map(() => new Map<(typeof columns)[number], string>());
  const byDensity = lines.map((cells, i) => ({ cells, i })).sort((a, b) => b.cells.length - a.cells.length);
  for (const { cells, i } of byDensity) {
    const row = rows[i]!;
    let last: (typeof columns)[number] | undefined;
    for (const cell of cells) {
      let column: typeof last;
      let distance = Math.max(5, cell.size * 0.82);
      for (const candidate of columns) {
        if (candidate.anchor <= (last?.anchor ?? -Infinity)) continue;
        const delta = Math.min(
          Math.abs(candidate.left - cell.x),
          Math.abs(candidate.right - cell.x - cell.width),
          Math.abs((candidate.left + candidate.right) / 2 - cell.x - cell.width / 2),
        );
        if (delta < distance) {
          column = candidate;
          distance = delta;
        }
      }
      if (!column) {
        column = { left: cell.x, right: cell.x + cell.width, anchor: cell.x };
        columns.push(column);
        if (columns.length > 512) throw new Error("检测到过多列，请缩小转换范围或改用 Word。");
      }
      row.set(column, cell.text.trim());
      last = column;
    }
  }
  columns.sort((a, b) => a.anchor - b.anchor);
  if (columns.length * rows.length > 2_000_000) throw new Error("表格过大，请缩小转换范围。");
  return rows.map((row) => columns.map((col) => row.get(col)));
}

export function numericValue(text: string): number | null {
  // Preserve identifiers and long integers, never interpret formulas from the source.
  if (!/^-?(?:0|[1-9]\d{0,14})(?:\.\d+)?$/.test(text) || text.replace(/\D/g, "").length > 15) return null;
  return Number(text);
}
