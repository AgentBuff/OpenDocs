import type { GridRange, SheetModel, SortKey } from "@open-office/schema/artifact";
import type { PersonalSort, PersonalSpec } from "../api.js";
import { columnToLetters, type SortCriterion } from "@open-office/spreadsheet-ui";
import type { FilteredRows } from "./row-metrics.js";

export function sortLevels(sort:PersonalSort) {
  return [{column:sort.column,direction:sort.direction}, ...sort.thenBy ?? []];
}

export function personalSortColumn(spec: PersonalSpec, focusedColumn: number): number {
  return focusedColumn >= spec.range.startColumn && focusedColumn <= spec.range.endColumn
    ? focusedColumn
    : spec.range.startColumn;
}

export function buildPersonalSort(keys: readonly SortKey[], criteria: readonly SortCriterion[]): PersonalSort {
  const [first, ...thenBy] = keys;
  return {
    ...first,
    ...(thenBy.length ? { thenBy } : {}),
    ...(criteria.some(c => c.type !== "values") ? { criteria: [...criteria] } : {}),
  };
}

export function sortDescription(sort:PersonalSort,compact=false) {
  const levels=sortLevels(sort);
  if (compact && levels.length>1) return levels.length+" 级排序";
  return levels.map(({column,direction},i)=>{
    const mode=sort.criteria?.[i]?.type ?? "values";
    const name={values:"",pinyin:"拼音",custom:"自定义",fillColor:"填充色",fontColor:"字体色",icon:"图标"}[mode];
    const color=mode==="fillColor" || mode==="fontColor" || mode==="icon";
    return columnToLetters(column)+" 列"+name+(direction==="ascending" ? color?"置顶":"升序" : color?"置底":"降序");
  }).join(" → ");
}

/** Slots use the sheet's existing sparse geometry. Cell identity, edits,
 * permissions, formulas and remote cursors always use source addresses. */
export class PersonalOrder {
  private readonly sources=new Map<number,number>();
  private readonly slots=new Map<number,number>();
  constructor(displaySlots:readonly number[], sourceRows:readonly number[]) {
    displaySlots.forEach((slot,i)=>{
      const source=sourceRows[i];
      if (slot!==source) {
        this.sources.set(slot,source);
        this.slots.set(source,slot);
      }
    });
  }
  source(slot:number) {return this.sources.get(slot) ?? slot;}
  slot(source:number) {return this.slots.get(source) ?? source;}
  get changed(){return this.slots.size>0;}
  // A peer's contiguous source selection can split into several visible
  // strips. Only inspect the current viewport, never the whole worksheet.
  spans(range:GridRange,visibleSlots:readonly number[]):GridRange[] {
    if (!this.changed) return [range];
    if (range.startRow===range.endRow) return [this.displayRange(range)];
    const spans:GridRange[]=[];
    let last:GridRange|undefined;
    for (const slot of visibleSlots) {
      const row=this.source(slot);
      if (row<range.startRow || row>range.endRow) {last=undefined;continue;}
      if (last) last.endRow=slot;
      else {
        last={...range,startRow:slot,endRow:slot};
        spans.push(last);
      }
    }
    return spans;
  }
  displayRange(range:GridRange) {
    const a=this.slot(range.startRow), b=this.slot(range.endRow);
    return {...range,startRow:Math.min(a,b),endRow:Math.max(a,b)};
  }
}
export const naturalOrder=new PersonalOrder([],[]);

export function sortRestriction(sheet:SheetModel, range:GridRange) {
  if (range.endRow<=range.startRow) return "个人排序至少需要一行表头和一行数据。";
  if ((sheet.metadata.freeze?.rows ?? 0)>range.startRow+1) return "个人排序范围包含冻结的数据行，请先调整冻结范围。";
  if (sheet.metadata.mergedRanges?.some(m=>m.endRow>range.startRow && m.startRow<=range.endRow))
    return "个人排序范围的行中有合并单元格，请先取消合并。";
  return "";
}

// Hidden rows, collapsed outline rows, and empty separators keep their slots.
// Include rows with no key but occupied fields, even when the only field is an inline attachment.
export function occupiedRows(sheet:SheetModel,range:GridRange,excluded:FilteredRows, projected:readonly [number,number,unknown][] = []) {
  const hidden=new Set(sheet.metadata.rowLayout?.filter(e=>e.hidden).map(e=>e.row));
  const collapsedGroups=(sheet.metadata.rowGroups ?? []).filter(g=>g.collapsed);
  const occupied=new Set<number>();
  function include(row:number,column:number) {
    if (row>range.startRow && row<=range.endRow && column>=range.startColumn && column<=range.endColumn &&
      !hidden.has(row) && !excluded.has(row) &&
      !collapsedGroups.some(g=>row>=g.start && row<=g.end)) occupied.add(row);
  }
  for (const cell of sheet.cells) include(cell.row,cell.column);
  for (const [row,column] of projected) include(row,column);
  for (const item of sheet.metadata.media ?? []) {
    if (item.relationship!=="floatingImage") include(item.anchor.startRow,item.anchor.startColumn);
  }
  return [...occupied].sort((a,b)=>a-b);
}
