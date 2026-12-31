import { colorEntries, normalizeFilterColor, type Paint } from "./effectiveColors.js";
import type { CellModel, GridRange, SheetModel, SortKey } from "@open-office/schema/artifact";
import type { CellSelection } from "@open-office/spreadsheet-ui";
import type { PersonalSpec } from "../api.js";
import { personalSortColumn } from "./personalOrder.js";

export interface SortScope {
  area: GridRange;
  original?: GridRange;
  key: SortKey;
  header: boolean;
  fixedHeader: boolean;
  confirm: boolean;
  labels: Map<number, string>;
}

export function sortBody(area: GridRange, header: boolean) {
  return { ...area, startRow: area.startRow + Number(header) };
}

type Point = { row: number; column: number };
function contains(r: GridRange, p: Point) {
  return r.startRow <= p.row && p.row <= r.endRow && r.startColumn <= p.column && p.column <= r.endColumn;
}

// Trim repeatedly at blank separators. A second table off to the right can
// otherwise bridge a gap between two tables stacked in the same columns.
export function currentRegion(points: Point[], anchor: Point, allowBlank = false): GridRange | undefined {
  if (!points.some(p => p.row === anchor.row && p.column === anchor.column)) {
    if (!allowBlank || !points.some(p => p.row === anchor.row && Math.abs(p.column-anchor.column) === 1 ||
        p.column === anchor.column && Math.abs(p.row-anchor.row) === 1)) return;
    points = [...points, anchor];
  }
  let group = points;
  for (let pass = 0; pass < 32; pass++) {
    const rows = new Set<number>(), cols = new Set<number>();
    for (const p of group) { rows.add(p.row); cols.add(p.column); }
    let startRow = anchor.row, endRow = anchor.row, startColumn = anchor.column, endColumn = anchor.column;
    while (rows.has(startRow - 1)) startRow--;
    while (rows.has(endRow + 1)) endRow++;
    while (cols.has(startColumn - 1)) startColumn--;
    while (cols.has(endColumn + 1)) endColumn++;
    const area = { startRow, endRow, startColumn, endColumn };
    const next = group.filter(p => contains(area, p));
    if (next.length === group.length) return area;
    group = next;
  }
}

export function sortScope(sheet: SheetModel, selection: GridRange, kind: CellSelection["kind"], key: SortKey,
  fromFilter = false): SortScope | undefined {
  const { column } = key;
  const points: Point[] = sheet.cells.filter(c => (c.value != null && c.value !== "") || c.formula || Object.keys(c.attrs).length);
  for (const item of sheet.metadata.media) {
    if (item.relationship !== "floatingImage") points.push({ row: item.anchor.startRow, column: item.anchor.startColumn });
  }
  const filter = sheet.metadata.autoFilter?.range;
  const single = kind === "cells" && selection.startRow === selection.endRow && selection.startColumn === selection.endColumn;
  const inFilter = filter && column >= filter.startColumn && column <= filter.endColumn &&
    (fromFilter || (single && contains(filter, {row:selection.startRow,column})));
  let original: GridRange | undefined, area = selection;
  let confirm = false;
  if (inFilter) area = filter;
  else if (single) {
    const region = currentRegion(points, {row:selection.startRow,column});
    if (!region) return;
    area = region;
  } else {
    if (kind !== "cells") {
      const used = { startRow: Infinity, endRow: -1, startColumn: Infinity, endColumn: -1 };
      for (const p of points) if (contains(selection, p)) {
        used.startRow = Math.min(used.startRow,p.row);
        used.endRow = Math.max(used.endRow,p.row);
        used.startColumn = Math.min(used.startColumn,p.column);
        used.endColumn = Math.max(used.endColumn,p.column);
      }
      if (used.endRow < 0) return;
      area = used;
      confirm = true;
    }
    if (area.startColumn === area.endColumn) {
      const columns = new Set(points.filter(p => p.row >= area.startRow && p.row <= area.endRow).map(p => p.column));
      let {startColumn, endColumn} = area;
      while (columns.has(startColumn - 1)) startColumn--;
      while (columns.has(endColumn + 1)) endColumn++;
      if (startColumn !== area.startColumn || endColumn !== area.endColumn) {
        original = area;
        area = {...area,startColumn,endColumn};
        confirm = true;
      }
    }
  }
  if (area.startRow >= area.endRow) return;
  const fixedHeader = !!filter && area.startRow === filter.startRow &&
    area.startColumn <= filter.endColumn && area.endColumn >= filter.startColumn;
  const labels = new Map<number,string>();
  const typed = new Set<number>();
  let nonText = false;
  for (const c of sheet.cells) {
    if (!contains(area,c)) continue;
    if (c.row === area.startRow) {
      if (typeof c.value === "string" && !c.formula && c.value.trim()) labels.set(c.column,c.value.trim().slice(0,80));
      else if (c.value != null || c.formula) nonText = true;
    } else if (typeof c.value === "number" || typeof c.value === "boolean" || c.formula) typed.add(c.column);
  }
  const textTop = !nonText && labels.size > 0;
  const header = fixedHeader || (textTop && ([...typed].some(c => labels.has(c)) ||
    sheet.metadata.freeze?.rows === area.startRow + 1));
  return { area, original, header, fixedHeader, labels, confirm: confirm || (textTop && !header),
    key: column < area.startColumn || column > area.endColumn ? {...key,column:area.startColumn} : key };
}

export function personalSortScope(
  sheet: { cells: readonly CellModel[] },
  spec: PersonalSpec,
  column: number,
): SortScope {
  const labels = new Map<number, string>();
  for (const cell of sheet.cells) {
    if (
      cell.row === spec.range.startRow &&
      cell.column >= spec.range.startColumn &&
      cell.column <= spec.range.endColumn &&
      typeof cell.value === "string" &&
      !cell.formula &&
      cell.value.trim()
    ) {
      labels.set(cell.column, cell.value.trim().slice(0, 80));
    }
  }
  const targetColumn = personalSortColumn(spec, column);
  const key = spec.sort && spec.sort.column >= spec.range.startColumn && spec.sort.column <= spec.range.endColumn
    ? { column: spec.sort.column, direction: spec.sort.direction }
    : { column: targetColumn, direction: "ascending" as const };
  return {
    area: spec.range,
    header: true,
    fixedHeader: true,
    confirm: false,
    labels,
    key,
  };
}

export const sortPresets = [
  { name:"优先级", text:"高\n中\n低" },
  { name:"星期", text:"星期一\n星期二\n星期三\n星期四\n星期五\n星期六\n星期日" },
  { name:"月份", text:Array.from({length:12},(_,i)=>(i+1)+"月").join("\n") },
];

export function sortList(text: string) {
  const values = text.split(/\r?\n/).map(v=>v.trim()).filter(Boolean);
  const error = values.length===0 ? "请每行输入一项。" :
    values.length>256 ? "最多输入 256 项。" :
    values.some(v=>Array.from(v).length>128) ? "每项最多 128 个字符。" :
    new Set(values).size!==values.length ? "序列中有重复项，请删除重复项。" : "";
  return { values, error };
}

export function sortPalette(cells: readonly SheetModel["cells"][number][], body: GridRange, overrides?:ReadonlyMap<string,Paint>) {
  const colors = new Map<number,{fillColor:Set<string>;fontColor:Set<string>}>();
  for (const [,column,bg,fg] of colorEntries(cells,body,undefined,overrides)) {
    const fill=normalizeFilterColor(bg),font=normalizeFilterColor(fg);
    if (!fill && !font) continue;
    const palette = colors.get(column) ?? {fillColor:new Set<string>(),fontColor:new Set<string>()};
    if (fill) palette.fillColor.add(fill);
    if (font) palette.fontColor.add(font);
    colors.set(column,palette);
  }
  return colors;
}
