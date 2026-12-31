import { mayExpandGrid } from "./arrayFormula.js";
import { iconLabel } from "./ConditionalIcons.js";
import { colorEntries, dataRows, normalizeFilterColor, readColors } from "./effectiveColors.js";
export { normalizeFilterColor } from "./effectiveColors.js";
import { useCallback, useEffect, useMemo, useState } from "react";
import { filteredSpreadsheetRows, personalSpreadsheetOrder, type FilterCellStyleEntry } from "@open-office/artifact-engine";
import type { CellModel, FilterPredicate, FilterSpec, GridRange, SheetModel } from "@open-office/schema/artifact";
import type { SpreadsheetGridProjection, SpreadsheetProjectionRequest } from "@open-office/schema/api";
import { columnToLetters, rangeRef } from "@open-office/spreadsheet-ui";
import type { PersonalSpec, PersonalSort } from "../api.js";
import { buildPersonalSort, naturalOrder, occupiedRows, PersonalOrder, personalSortColumn, sortDescription, sortLevels, sortRestriction } from "./personalOrder.js";
import { FilteredRows, noFilteredRows } from "./row-metrics.js";

export type ProjectWindow = (request: SpreadsheetProjectionRequest) => Promise<{ revision: number; data: SpreadsheetGridProjection }>;
type Value = string | number | boolean | null;
type Entry = [number, number, Value];
export type FilterItem = { key: string; raw: Value; label: string; count: number };

export function collectFilterStyles(
  cells: readonly CellModel[],
  range: GridRange,
  columns: Set<number>,
): FilterCellStyleEntry[] {
  return colorEntries(cells,dataRows(range),columns);
}

function formatScalarLabel(value: unknown): string {
  if (value === null || value === undefined || value === "") return "（空白）";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return String(value);
}

function formatScalarLiteral(value: unknown): string {
  if (value === null || value === undefined || value === "") return "（空白）";
  if (typeof value === "string") return `"${value}"`;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return String(value);
}

export function describeFilterPredicate(predicate: FilterPredicate): string {
  switch (predicate.type) {
    case "values": {
      const count = predicate.value.length;
      if (count === 0) return "无匹配项";
      if (count === 1) return `按值：${formatScalarLabel(predicate.value[0])}`;
      if (count === 2) {
        const joined = `${formatScalarLabel(predicate.value[0])}、${formatScalarLabel(predicate.value[1])}`;
        if (joined.length <= 18) return `按值：${joined}`;
      }
      return `已选 ${count} 项`;
    }
    case "contains":
      return `包含 "${predicate.value}"`;
    case "notContains":
      return `不包含 "${predicate.value}"`;
    case "equals":
      return predicate.value === null || predicate.value === undefined || predicate.value === ""
        ? "为空"
        : `等于 ${formatScalarLiteral(predicate.value)}`;
    case "notEquals":
      return predicate.value === null || predicate.value === undefined || predicate.value === ""
        ? "非空"
        : `不等于 ${formatScalarLiteral(predicate.value)}`;
    case "startsWith":
      return `开头是 "${predicate.value}"`;
    case "endsWith":
      return `结尾是 "${predicate.value}"`;
    case "greaterThan":
      return `大于 ${predicate.value}`;
    case "greaterThanOrEqual":
      return `大于等于 ${predicate.value}`;
    case "lessThan":
      return `小于 ${predicate.value}`;
    case "lessThanOrEqual":
      return `小于等于 ${predicate.value}`;
    case "between":
      return `介于 ${predicate.value.min} ~ ${predicate.value.max}`;
    case "isBlank":
      return "为空";
    case "isNotBlank":
      return "非空";
    case "icon": return "按图标 "+iconLabel(predicate.value);
    case "fillColor": {
      const color = normalizeFilterColor(predicate.value);
      return color ? `按填充色 ${color}` : "按填充色（无填充）";
    }
    case "fontColor": {
      const color = normalizeFilterColor(predicate.value);
      return color ? `按字体色 ${color}` : "按字体色（自动字体色）";
    }
  }
}

export function describeFilterSpec(
  spec: PersonalSpec,
  options: { compact?: boolean; includeRange?: boolean } = {},
): string {
  const { compact = false, includeRange = false } = options;
  const parts: string[] = [];
  if (includeRange) parts.push(rangeRef(spec.range));
  if (spec.columns.length) {
    const columnLabels = spec.columns.map(c => `${columnToLetters(c.column)} 列${describeFilterPredicate(c.predicate)}`);
    if (compact && columnLabels.length > 1) {
      parts.push(`${columnLabels[0]} 等 ${columnLabels.length} 列条件`);
    } else if (!compact && columnLabels.length > 3) {
      parts.push(`${columnLabels.slice(0, 2).join("、")} 等 ${columnLabels.length} 列条件`);
    } else {
      parts.push(columnLabels.join("、"));
    }
  }
  if (spec.sort) parts.push(sortDescription(spec.sort, compact));
  return parts.join(" · ");
}

export function changedFilter(spec: PersonalSpec, column: number, predicate: FilterPredicate | null): PersonalSpec {
  const columns = spec.columns.filter(item => item.column !== column);
  if (predicate) columns.push({ column, predicate });
  return { ...spec, columns: columns.sort((a,b) => a.column - b.column) };
}

export function inferredFilter(cells: readonly CellModel[], selection: GridRange | null): FilterSpec | undefined {
  if (selection && (selection.startColumn !== selection.endColumn || selection.startRow !== selection.endRow)) {
    return { range: selection, columns: [] };
  }
  let startRow = Infinity, endRow = -1, startColumn = Infinity, endColumn = -1;
  for (const { row, column, value, formula } of cells) {
    if (value == null && !formula) continue;
    startRow = Math.min(startRow,row); endRow = Math.max(endRow,row);
    startColumn = Math.min(startColumn,column); endColumn = Math.max(endColumn,column);
  }
  if (endRow < 0) return;
  return { range: { startRow, endRow, startColumn, endColumn }, columns: [] };
}

function scalar(raw: unknown): Value {
  return raw !== "" && (typeof raw === "string" || typeof raw === "number" || typeof raw === "boolean") ? raw : null;
}

// Use the session's existing projector for manual calculation, cross-file access and off-screen formulas.
export async function filterCells(sheetId: string, source: readonly CellModel[], range: GridRange,
  columns: Set<number>, project: ProjectWindow, cancelled: () => boolean): Promise<Entry[]> {
  const values: Entry[] = [];
  if (!columns.size) return values;
  const lastColumn = Math.max(...columns);
  const blocks = new Map<string, SpreadsheetProjectionRequest>();
  // A spill can start outside the filter, including to the left of its
  // column. Follow only tiles touched by an anchor or a spill edge.
  const width = source.some(c => c.row <= range.endRow && c.column <= lastColumn && mayExpandGrid(c.formula)) ? 200 : 1;
  function include(row:number, column:number) {
    if (row > range.endRow || column > lastColumn) return;
    const startRow = Math.floor(row / 1000) * 1000;
    const startColumn = Math.floor(column / width) * width;
    blocks.set(startRow + ":" + startColumn, {sheetId, startRow, startColumn,
      endRow: Math.min(startRow + 1000, range.endRow + 1), endColumn: Math.min(startColumn + width, lastColumn + 1)});
  }
  for (const {row,column,formula,value} of source) {
    if (row > range.endRow || column > lastColumn) continue;
    if (formula && mayExpandGrid(formula)) include(row,column);
    if (row < range.startRow || !columns.has(column)) continue;
    if (formula) include(row,column);
    else {
      const raw = scalar(value);
      if (raw !== null) values.push([row,column,raw]);
    }
  }
  for (const request of blocks.values()) {
    if (cancelled()) return [];
    const { data } = await project(request);
    if (cancelled()) return [];
    for (const cell of data.cells) {
      const { row, column } = cell.address;
      if (!cell.formula && cell.value != null) continue;
      if (data.spillExtent && (!cell.formula || mayExpandGrid(cell.formula))) {
        if (row + 1 === request.endRow && request.endRow < data.spillExtent.rows) include(row+1,column);
        if (column + 1 === request.endColumn && request.endColumn < data.spillExtent.columns) include(row,column+1);
      }
      if (row < range.startRow || row > range.endRow || !columns.has(column)) continue;
      const calc = data.values[row + ":" + column];
      const raw = calc && calc.type !== "blank" && calc.type !== "error" ? scalar(calc.value) : null;
      if (raw !== null) values.push([row,column,raw]);
    }
  }
  return values;
}

export function filterItems(entries: Entry[], range: GridRange): FilterItem[] {
  const values = new Map<string, FilterItem>();
  const skipHeader = range.startRow < range.endRow;
  let blanks = skipHeader ? range.endRow - range.startRow : 1;
  for (const [row,,raw] of entries) {
    if ((skipHeader && row === range.startRow) || raw == null) continue;
    blanks--;
    const key = JSON.stringify(raw), item = values.get(key);
    if (item) item.count++;
    else values.set(key, { key, raw, label: String(raw), count: 1 });
  }
  if (blanks > 0) values.set("null", { key: "null", raw: null, label: "（空白）", count: blanks });
  const labels = new Set<string>();
  const repeated = new Set<string>();
  for (const { label } of values.values()) {
    if (labels.has(label)) repeated.add(label);
    labels.add(label);
  }
  for (const item of values.values()) {
    if (repeated.has(item.label) && item.raw !== null) item.label += typeof item.raw === "string" ? "（文本）" :
      typeof item.raw === "number" ? "（数字）" : "（逻辑值）";
  }
  const collator = new Intl.Collator("zh-CN", { numeric: true });
  return [...values.values()].sort((a,b) => Number(a.raw === null) - Number(b.raw === null) || collator.compare(a.label,b.label));
}

export async function projectedRows(active:SheetModel,current:PersonalSpec,project:ProjectWindow,cancelled:()=>boolean,sorting:boolean) {
  const valueColumns = new Set<number>();
  const styleColumns = new Set<number>();
  for (const col of current.columns) {
    if (col.predicate.type === "fillColor" || col.predicate.type === "fontColor" || col.predicate.type === "icon") {
      styleColumns.add(col.column);
    } else {
      valueColumns.add(col.column);
    }
  }
  const key=sorting ? current.sort : undefined;
  const colors = new Set<number>();
  const byValue = new Set<number>();
  if (key) sortLevels(key).forEach(({column},index)=>{
    const mode=key.criteria?.[index]?.type;
    if (mode==="fillColor" || mode==="fontColor" || mode==="icon") colors.add(column);
    else {
      valueColumns.add(column);
      byValue.add(column);
    }
  });
  if (!valueColumns.size && !styleColumns.size && !key) return {rows:noFilteredRows,order:naturalOrder};
  const entries = valueColumns.size
    ? await filterCells(active.id, active.cells, current.range, valueColumns, project, cancelled)
    : [];
  if (cancelled()) return {rows:noFilteredRows,order:naturalOrder};
  const colorColumns=new Set([...styleColumns,...colors]);
  const body=dataRows(current.range);
  const overrides=colorColumns.size && active.metadata.conditionalFormats?.length
    ? await readColors({sheetId:active.id,formats:active.metadata.conditionalFormats,project},body,colorColumns,cancelled) : undefined;
  if (cancelled()) return {rows:noFilteredRows,order:naturalOrder};
  const styles=colorColumns.size ? colorEntries(active.cells,body,colorColumns,overrides) : [];
  const rows = current.columns.length ? new FilteredRows(await filteredSpreadsheetRows(current, entries, styles)) : noFilteredRows;
  if (cancelled()) return {rows:noFilteredRows,order:naturalOrder};
  let order=naturalOrder;
  if (key) {
    const slots=occupiedRows(active,current.range,rows,entries);
    const visible=new Set(slots);
    const values:[number,number,unknown][]=entries.filter(([row,col])=>byValue.has(col) && visible.has(row));
    for (const [row,col,fillColor,fontColor,icon] of styles) {
      if (colors.has(col) && visible.has(row)) values.push([row,col,{fillColor,fontColor,...(icon ? {icon} : {})}]);
    }
    const sorted=await personalSpreadsheetOrder(key,slots,values);
    order=new PersonalOrder(slots,sorted);
  }
  return {rows,order};
}

export function useFilterView(sheet: SheetModel | undefined, project: ProjectWindow, editingRow?: number, allowSort=true) {
  const [personal, setPersonal] = useState<Map<string, { spec: PersonalSpec; base: string }>>(() => new Map());
  const id = sheet?.id;
  const local = id ? personal.get(id) : undefined;
  const own = local?.spec;
  const shared = sheet?.metadata.autoFilter ?? null;
  const base = useMemo(() => JSON.stringify(shared), [shared]);
  const stale = !!local && local.base !== base;
  const spec:PersonalSpec|null = own ?? shared;
  const sortIssue=!allowSort ? "隐私填写或存在不可见区域时无法个人排序。" :
    sheet && spec ? sortRestriction(sheet,spec.range) : "";
  const sorting=!!own?.sort && !sortIssue;
  const update = useCallback((next?: PersonalSpec, fromSaved=false) => {
    if (!id) return;
    setPersonal(old => {
      const copy = new Map(old);
      if (next) copy.set(id, { spec: next, base: fromSaved ? base : old.get(id)?.base ?? base }); else copy.delete(id);
      return copy;
    });
  }, [id, base]);
  const [result, show] = useState<{ id: string; spec: PersonalSpec; rows: FilteredRows; order:PersonalOrder; error?: string }>();
  useEffect(() => {
    if (!spec || !sheet || (!spec.columns.length && !sorting)) return;
    let stopped = false;
    void projectedRows(sheet,spec,project,()=>stopped,sorting).then(({rows,order})=>{
      if (!stopped) show({id:sheet.id,spec,rows,order});
    }).catch(() => {
      if (!stopped) show({ id:sheet.id, spec, rows: noFilteredRows, order:naturalOrder, error: "无法计算筛选或排序条件，请刷新表格。" });
    });
    return () => { stopped = true; };
  }, [sheet, spec, project, sorting]);
  const current = result && result.id === id && result.spec===spec ? result : undefined;
  const rows = useMemo(() => {
    const excluded = current?.rows ?? noFilteredRows;
    return editingRow === undefined ? excluded : excluded.keeping(editingRow);
  }, [current, editingRow]);
  const order=sorting && current ? current.order : naturalOrder;
  const sortBy=(column:number,sort:PersonalSort,predicate?:FilterPredicate|null)=>{
    if (!spec || sortIssue) return;
    const inRange = (c: number) => c >= spec.range.startColumn && c <= spec.range.endColumn;
    const levels = sortLevels(sort);
    const keepIdx = levels.map((l, i) => (inRange(l.column) ? i : -1)).filter(i => i >= 0);
    const safeSort: PersonalSort = keepIdx.length
      ? buildPersonalSort(
          keepIdx.map(i => levels[i]!),
          sort.criteria ? keepIdx.map(i => sort.criteria![i] ?? { type: "values" as const }) : [],
        )
      : { column: personalSortColumn(spec, column), direction: sort.direction };
    const next=predicate===undefined ? spec : changedFilter(spec,column,predicate);
    update({...next,sort:safeSort});
  };
  const summary = useMemo(
    () => (spec && (spec.columns.length || spec.sort) ? describeFilterSpec(spec, { compact: true }) : ""),
    [spec],
  );
  return { personal, own, spec, update, sortBy, rows, stale, order, sortIssue, summary,
    error:own?.sort && sortIssue || current?.error };
}

// A compact viewport may span millions of original addresses. Only request blocks with visible rows.
export function splitProjection(request: SpreadsheetProjectionRequest, rows: FilteredRows, order=naturalOrder):SpreadsheetProjectionRequest[] {
  if (order.changed) {
    // A short run in the viewport may refer to distant source rows.
    const blocks=new Map<number,SpreadsheetProjectionRequest>();
    for(let slot=rows.skip(request.startRow); slot<request.endRow; slot=rows.skip(slot+1)) {
      const row=order.source(slot), group=Math.floor(row/1000);
      const block=blocks.get(group);
      if (!block) blocks.set(group,{...request,startRow:row,endRow:row+1});
      else {
        block.startRow=Math.min(block.startRow,row);
        block.endRow=Math.max(block.endRow,row+1);
      }
    }
    return [...blocks.values()].flatMap(block=>splitProjection(block,rows));
  }
  const parts: SpreadsheetProjectionRequest[] = [];
  for (let startRow = rows.skip(request.startRow); startRow < request.endRow;) {
    const endRow = Math.min(startRow + 1000, request.endRow);
    for (let startColumn = request.startColumn; startColumn < request.endColumn; startColumn += 200) {
      parts.push({ ...request, startRow, endRow, startColumn, endColumn: Math.min(startColumn + 200, request.endColumn) });
    }
    startRow = rows.skip(endRow);
  }
  return parts;
}
