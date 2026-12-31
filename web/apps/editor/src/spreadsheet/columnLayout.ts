import type { SheetColumnLayout, SheetMetadata, SheetModel, DateSystem, CellModel } from "@open-office/schema/artifact";
import { formatDisplayValue } from "@open-office/spreadsheet-ui";
import { collectCollapsedOutlineIndices } from "./spreadsheetOutline.js";
import { cellContent, COL_WIDTH, inRange } from "./spreadsheetCellDisplay.js";
import { calculated } from "./spreadsheetCalculated.js";
import type { ProjectWindow } from "./spreadsheetFilterView.js";

export type ColumnSpan = {start: number; end: number};

export function hiddenColumns(meta: SheetMetadata) {
  const result = collectCollapsedOutlineIndices(meta.columnGroups);
  for (const entry of meta.columnLayout ?? []) if (entry.hidden) result.add(entry.column);
  return result;
}

export function hiddenRuns(layout: readonly SheetColumnLayout[] = []) {
  const runs: ColumnSpan[] = [];
  for (const {column} of layout.filter(c => c.hidden).sort((a,b) => a.column-b.column)) {
    const last = runs.at(-1);
    if (last && last.end+1 === column) last.end = column;
    else runs.push({start:column, end:column});
  }
  return runs;
}

export function columnSpans(column: number, selection: {kind:string;column?:number;endColumn?:number} | null,
  extra: readonly {startColumn:number;endColumn:number}[]): ColumnSpan[] {
  if (selection?.kind !== "column" || selection.column == null) return [{start:column,end:column}];
  const anchor = selection.column, focus = selection.endColumn ?? anchor;
  const spans = extra.map(r => ({start:r.startColumn,end:r.endColumn}));
  spans.push({start:Math.min(anchor,focus),end:Math.max(anchor,focus)});
  if (!spans.some(r => r.start <= column && column <= r.end)) return [{start:column,end:column}];
  const result: ColumnSpan[] = [];
  for (const span of spans.sort((a,b)=>a.start-b.start)) {
    const last = result.at(-1);
    if (last && span.start <= last.end+1) last.end = Math.max(last.end,span.end);
    else result.push(span);
  }
  return result;
}

// Only submitted indices change. Preserve custom sizes during visibility changes
// and preserve manual visibility when a neighbour's resize includes hidden columns.
export function layoutChanges(layout: readonly SheetColumnLayout[] | undefined, spans: ColumnSpan[],
  patch: (column: number) => Partial<Pick<SheetColumnLayout,"width" | "hidden">>) {
  const prior = new Map(layout?.map(e => [e.column,e]));
  const changes: SheetColumnLayout[] = [];
  for (const span of spans) for (let column=span.start;column<=span.end;column++) {
    const before = prior.get(column) ?? {column,width:null,hidden:false};
    const entry = {...before,...patch(column)};
    if (before.width !== entry.width || before.hidden !== entry.hidden) changes.push(entry);
  }
  return changes;
}

// Measure at 100% zoom, including formatted formula results and offscreen rows.
export async function fitWidths(sheet: SheetModel, spans: ColumnSpan[], options: {
  project: ProjectWindow; revision: number; dateSystem?: DateSystem;
  formulas: boolean; zero: boolean; readable: (row:number,column:number) => boolean;
}, signal: AbortSignal) {
  const widths = new Map<number,number>();
  const ctx = document.createElement("canvas").getContext("2d");
  const hidden = hiddenColumns(sheet.metadata);
  const eligible = (column:number) => !hidden.has(column) && spans.some(span => column >= span.start && column <= span.end);
  const values = await calculated(sheet,{...options,includeColumn:eligible},signal);
  const seen = new Set<string>();
  function add(row:number,column:number,cell?:CellModel) {
    if (!eligible(column) || !options.readable(row,column) || widths.get(column) === 1785) return;
    if (sheet.metadata.mergedRanges.some(m => m.startColumn !== m.endColumn && inRange(row,column,m))) return;
    const key = row+":"+column;
    const value = cellContent(cell,values.get(key));
    const text = options.formulas && cell?.formula ? cell.formula : value === 0 && !options.zero
      ? "" : formatDisplayValue(value,cell?.style?.numberFormat,options.dateSystem);
    if (!text) return;
    const font = cell?.style?.font;
    if (ctx) ctx.font = (font?.italic ? "italic " : "")+(font?.bold ? "bold " : "")+
      (font?.size ? font.size+"pt " : "13px ")+(font?.family || "system-ui")+", sans-serif";
    let pixels = 0;
    for (const line of text.split(/\r?\n/))
      pixels = Math.max(pixels,ctx?.measureText(line).width ?? line.length*10);
    const filter = sheet.metadata.autoFilter?.range;
    const padding = filter && row === filter.startRow && inRange(row,column,filter) ? 38 : 18;
    widths.set(column,Math.min(1785,Math.max(widths.get(column) ?? 44,Math.ceil(pixels)+padding)));
  }
  for (const cell of sheet.cells) {
    if (!eligible(cell.column)) continue;
    add(cell.row,cell.column,cell);
    if (cell.formula || cell.value == null) seen.add(cell.row+":"+cell.column);
  }
  for (const key of values.keys()) if (!seen.has(key)) {
    const [row,column] = key.split(":").map(Number);
    add(row,column);
  }
  return (column:number) => hidden.has(column) ? {} : {width:widths.get(column) ?? COL_WIDTH};
}
