import type { GridRange, SheetModel } from "@open-office/schema/artifact";
import { clampCoordinate, mergedAnchor, mergedRangeAt, type CellCoordinate as Point,
  type CellSelection, type GridBounds, type NavKey } from "@open-office/spreadsheet-ui";
import { type PersonalOrder, naturalOrder } from "./personalOrder.js";
import { FilteredRows, noFilteredRows } from "./row-metrics.js";
import { collectCollapsedOutlineRuns, mergeHiddenRuns } from "./spreadsheetOutline.js";
import { currentRegion } from "./spreadsheetSort.js";

export type GridTravel = (point: Point, key: NavKey, jump?: boolean) => Point;
type NavigationSource = {
  sheet?: SheetModel;
  bounds: GridBounds;
  readable: (row: number, column: number) => boolean;
  order?: PersonalOrder;
  filtered?: FilteredRows;
  derived?: readonly Point[];
  filterRange?: GridRange;
};

const inArea = (p: Point, r: GridRange) => p.row >= r.startRow && p.row <= r.endRow &&
  p.column >= r.startColumn && p.column <= r.endColumn;

// Keyboard coordinates stay in the source sheet. Only movement and ordering
// use display slots. Never inspect inaccessible values to determine a data edge.
export function gridNavigation({sheet, bounds, readable, order = naturalOrder, filtered = noFilteredRows,
  derived = [], filterRange}: NavigationSource) {
  const meta = sheet?.metadata;
  const merges = meta?.mergedRanges ?? [];
  const manual = (meta?.rowLayout ?? []).filter(l => l.hidden).map(({row}): [number, number] => [row,row+1]);
  const rows = new FilteredRows(mergeHiddenRuns(filtered.intervals,
    mergeHiddenRuns(collectCollapsedOutlineRuns(meta?.rowGroups), manual)));
  const hiddenColumns = (meta?.columnLayout ?? []).filter(c => c.hidden)
    .map(({column}): [number,number] => [column,column+1]);
  const cols = new FilteredRows(mergeHiddenRuns(collectCollapsedOutlineRuns(meta?.columnGroups),hiddenColumns));
  const at = (slot: number, column: number) => mergedAnchor({row: order.source(slot), column}, merges);

  // Ordinary arrows need no cell index. Data jumps build one lazily even
  // when the sheet dimensions extend far past its last populated cell.
  let index: {points: Point[]; last: Point} | undefined;
  function data() {
    if (index) return index;
    const points: Point[] = [];
    let lastSlot = rows.skip(0), lastColumn = cols.skip(0);
    function include(p: Point, occupied: boolean) {
      if (p.row >= bounds.rows || p.column >= bounds.columns || !readable(p.row,p.column)) return;
      if (occupied) points.push(p);
      const slot = order.slot(p.row);
      if (rows.has(slot) || cols.has(p.column)) return;
      lastSlot = Math.max(lastSlot,slot);
      lastColumn = Math.max(lastColumn,p.column);
    }
    for (const c of sheet?.cells ?? []) {
      const occupied = !!c.formula || (c.value != null && c.value !== "") || Object.keys(c.attrs).length > 0;
      if (occupied || c.style) include(c,occupied);
    }
    for (const p of derived) include(p,true);
    for (const m of meta?.media ?? []) {
      if (m.relationship !== "floatingImage") include({row:m.anchor.startRow,column:m.anchor.startColumn},true);
    }
    for (const m of merges) {
      if (readable(m.startRow,m.startColumn)) include({row:m.endRow,column:m.endColumn},false);
    }
    index = {points, last: at(Math.min(lastSlot,bounds.rows-1),Math.min(lastColumn,bounds.columns-1))};
    return index;
  }

  function region(p: Point): GridRange | undefined {
    if (!readable(p.row,p.column)) return;
    if (filterRange && inArea(p,filterRange)) return filterRange;
    return currentRegion(data().points,p,true);
  }

  const travel: GridTravel = (point,key,jump = false) => {
    const from = mergedAnchor(clampCoordinate(point.row,point.column,bounds),merges);
    const slot = order.slot(from.row);
    if (key === "home" || key === "end") {
      if (jump && key === "end") return data().last;
      const column = key === "home" ? cols.skip(0) : cols.skip(bounds.columns-1,-1);
      const row = jump ? rows.skip(0) : slot;
      return column < 0 || column >= bounds.columns || row >= bounds.rows ? from : at(row,column);
    }
    const vertical = key === "up" || key === "down" || key === "pageUp" || key === "pageDown";
    const step = key === "left" || key === "up" || key === "shiftTab" || key === "pageUp" ? -1 : 1;
    const hidden = vertical ? rows : cols;
    const limit = vertical ? bounds.rows : bounds.columns;
    const start = vertical ? slot : from.column;
    const edge = hidden.skip(step > 0 ? limit-1 : 0,-step);
    const target = (axis:number) => vertical ? at(axis,from.column) : at(slot,axis);
    const nextIndex = (axis:number) => {
      const merge = mergedRangeAt(target(axis),merges);
      if (merge) axis = vertical ? order.slot(step > 0 ? merge.endRow : merge.startRow)
        : step > 0 ? merge.endColumn : merge.startColumn;
      return hidden.skip(axis+step,step);
    };
    if (step*(edge-start) <= 0) return from;
    if (key === "pageUp" || key === "pageDown") {
      let axis = start;
      for (let i=0;i<20;i++) {
        const next = nextIndex(axis);
        if (step*(next-edge)>0 || step*(next-axis)<=0) break;
        axis=next;
      }
      return target(axis);
    }
    const next = nextIndex(start);
    if (step*(next-edge)>0 || step*(next-start)<=0) return from;
    if (!jump) return target(next);

    const occupied = new Set<number>();
    let nearest = edge;
    for (const p of data().points) {
      if (vertical ? p.column !== from.column : p.row !== from.row) continue;
      const axis = vertical ? order.slot(p.row) : p.column;
      if (hidden.has(axis)) continue;
      occupied.add(axis);
      if (step*(axis-next)>=0 && step*(axis-nearest)<0) nearest=axis;
    }
    if (!occupied.has(start) || !occupied.has(next)) return target(nearest);
    let axis=next;
    while (true) {
      const candidate=nextIndex(axis);
      if (step*(candidate-axis)<=0 || !occupied.has(candidate)) break;
      axis=candidate;
    }
    return target(axis);
  };
  // Traverse the visible rectangle in row-major (Tab) or column-major
  // (Enter) order. Work in display slots and never expand it to a cell list.
  function cycle(from: Point, area: GridRange, byRow: boolean, reverse: boolean, wrap=true) {
    const step = reverse ? -1 : 1;
    const top = rows.skip(area.startRow), bottom = rows.skip(area.endRow,-1);
    const left = cols.skip(area.startColumn), right = cols.skip(area.endColumn,-1);
    if (bottom < top || right < left) return;
    const fast = byRow ? cols : rows, slow = byRow ? rows : cols;
    const first = byRow ? left : top, last = byRow ? right : bottom;
    const low = byRow ? top : left, high = byRow ? bottom : right;
    let inner = byRow ? from.column : order.slot(from.row);
    let outer = byRow ? order.slot(from.row) : from.column;
    const point = () => byRow ? {row:order.source(outer),column:inner} : {row:order.source(inner),column:outer};
    if (inner < first || inner > last || outer < low || outer > high) return;
    // Each merge can be crossed at most twice (before and after wrapping).
    // Personal sorts are disallowed where merged rows intersect the sort.
    for (let visits=0; visits<=merges.length*2+2; visits++) {
      const m = mergedRangeAt(point(),merges);
      if (m) {
        const start = byRow ? m.startColumn : m.startRow, end = byRow ? m.endColumn : m.endRow;
        const a = byRow ? m.startRow : m.startColumn, b = byRow ? m.endRow : m.endColumn;
        // When travelling backwards the anchor itself is a valid stop.
        if (reverse && outer === a && inner !== start) inner = start+1;
        else {
          inner = reverse ? start : end;
          if (start <= first && end >= last) outer = reverse ? Math.min(outer,a+1) : b;
        }
      }
      inner = fast.skip(inner+step,step);
      if (inner < first || inner > last) {
        inner = reverse ? last : first;
        outer = slow.skip(outer+step,step);
        if (outer < low || outer > high) {
          if (!wrap) return;
          outer = reverse ? high : low;
        }
      }
      const next = point();
      if (next.row === from.row && next.column === from.column) return;
      const anchor = mergedAnchor(next,merges);
      if (anchor.row === next.row && anchor.column === next.column) return next;
    }
  }
  function entry(area:GridRange,byRow:boolean,reverse:boolean) {
    const row=rows.skip(area.startRow), column=cols.skip(area.startColumn);
    if (row>area.endRow || column>area.endColumn) return;
    const first=mergedAnchor({row,column},merges);
    if (!inArea(first,area) || !readable(first.row,first.column)) return;
    return reverse ? cycle(first,area,byRow,true) ?? first : first;
  }
  return {travel,region,cycle,entry};
}

// Shift keeps the original anchor while moving the other end. Whole-axis
// selections stay whole-axis when expanded along the matching direction.
export function extendSelection(selection: CellSelection | null, active: Point, focus: Point,
  key: NavKey): CellSelection {
  if (selection?.kind === "row" && ["up","down","pageUp","pageDown"].includes(key)) {
    return {kind:"row",row:selection.row,endRow:focus.row};
  }
  if (selection?.kind === "column" && (key === "left" || key === "right")) {
    return {kind:"column",column:selection.column,endColumn:focus.column};
  }
  return selection?.kind === "cells" && selection.active ? {...selection, focus} : {kind:"cells",anchor:active,focus};
}

export function selectionTip(selection: CellSelection | null, active: Point): Point {
  if (selection?.kind === "cells") return selection.focus;
  if (selection?.kind === "row") return {...active,row:selection.endRow ?? selection.row};
  if (selection?.kind === "column") return {...active,column:selection.endColumn ?? selection.column};
  return active;
}
