import type { CellModel, SheetRowLayout } from "@open-office/schema/artifact";

import { naturalOrder } from "./personalOrder.js";

const DEFAULT_HEIGHT = 28;

/** Sparse view geometry: large fonts grow only their own row, without changing cells. */
export function spreadsheetRowMetrics(
  total: number,
  cells: readonly CellModel[],
  layout: readonly SheetRowLayout[] = [],
  filtered?: FilteredRows,
  order = naturalOrder,
  collapsedRuns?: readonly [number, number][],
) {
  const effectiveFiltered = !order.changed && collapsedRuns?.length
    ? combineFilteredRows(filtered, collapsedRuns)
    : filtered;
  const heights = new Map<number, number>();
  for (const cell of cells) {
    const points = cell.style?.font?.size;
    if (points == null || !Number.isFinite(points) || cell.row >= total) continue;
    const height = Math.max(DEFAULT_HEIGHT, Math.ceil(points * 4 / 3 * 1.3 + 8));
    const slot=order.slot(cell.row);
    if (height > DEFAULT_HEIGHT) heights.set(slot, Math.max(heights.get(slot) ?? 0, height));
  }
  for (const entry of layout) {
    if (entry.row < total && (entry.hidden || entry.height !== null)) heights.set(order.slot(entry.row), entry.hidden ? 0 : entry.height! * 4 / 3);
  }
  if (order.changed && collapsedRuns?.length) {
    for (const [start, end] of collapsedRuns) {
      const limit = Math.min(total, end);
      for (let row = Math.max(0, start); row < limit; row += 1) {
        heights.set(order.slot(row), 0);
      }
    }
  }
  if (effectiveFiltered) for (const row of heights.keys()) if (effectiveFiltered.has(row)) heights.delete(row);
  const rows = [...heights.keys()].sort((a, b) => a - b);
  const extra = [0];
  for (const row of rows) extra.push(extra.at(-1)! + heights.get(row)! - DEFAULT_HEIGHT);
  const top = (row: number) => {
    let low = 0, high = rows.length;
    while (low < high) {
      const mid = (low + high) >>> 1;
      if (rows[mid]! < row) low = mid + 1; else high = mid;
    }
    return (row - (effectiveFiltered?.before(row) ?? 0)) * DEFAULT_HEIGHT + extra[low]!;
  };
  const rowAt = (position: number) => {
    let low = 0, high = total;
    while (low < high) {
      const mid = Math.ceil((low + high) / 2);
      if (top(mid) <= position) low = mid; else high = mid - 1;
    }
    return Math.min(total - 1, Math.max(0, low));
  };
  return { top, rowAt, height: (row: number) => effectiveFiltered?.has(row) ? 0 : heights.get(row) ?? DEFAULT_HEIGHT };
}

export function combineFilteredRows(filtered: FilteredRows | undefined, extraRuns?: readonly [number, number][]): FilteredRows {
  const base = filtered?.intervals ?? [];
  if (!extraRuns?.length) return filtered ?? noFilteredRows;
  const all = [...base, ...extraRuns].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const merged: [number, number][] = [];
  for (const [start, end] of all) {
    if (end <= start) continue;
    const prev = merged.at(-1);
    if (prev && start <= prev[1]) prev[1] = Math.max(prev[1], end);
    else merged.push([start, end]);
  }
  return new FilteredRows(merged);
}

/** Binary search on disjoint, half-open runs, retaining the original sheet coordinates. */
export class FilteredRows {
  private prefix = [0];
  constructor(private runs: readonly [number,number][]) {
    for (const [start,end] of runs) this.prefix.push(this.prefix.at(-1)! + end - start);
  }
  get size() { return this.prefix.at(-1)!; }
  get intervals(): readonly [number, number][] { return this.runs; }
  private index(row: number) {
    let lo = 0, hi = this.runs.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (this.runs[mid][1] <= row) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  }
  before(row: number) {
    const i = this.index(row);
    return this.prefix[i] + (i === this.runs.length ? 0 : Math.max(0, row - this.runs[i][0]));
  }
  has(row: number) { return this.skip(row) !== row; }
  skip(row: number, step = 1) {
    const run = this.runs[this.index(row)];
    return run && run[0] <= row ? (step > 0 ? run[1] : run[0] - 1) : row;
  }
  keeping(row: number) {
    if (!this.has(row)) return this;
    const i = this.index(row), [start,end] = this.runs[i];
    const copy = [...this.runs];
    copy.splice(i, 1, ...([[start,row],[row+1,end]] as [number,number][]).filter(([a,b]) => a < b));
    return new FilteredRows(copy);
  }
}

export const noFilteredRows = new FilteredRows([]);
