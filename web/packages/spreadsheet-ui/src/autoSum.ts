import type { GridRange } from "@open-office/schema/artifact";
import type { CellSelection } from "./selection.js";
import { cellRef } from "./address.js";

export const autoFunctions = {
  SUM: { label: "求和", subtotal: 109 },
  AVERAGE: { label: "平均值", subtotal: 101 },
  COUNT: { label: "计数", subtotal: 102 },
  MAX: { label: "最大值", subtotal: 104 },
  MIN: { label: "最小值", subtotal: 105 },
} as const;
export type AutoFunction = keyof typeof autoFunctions;
export type SumDirection = "auto" | "rows" | "columns";
export type AutoSumTarget = { row: number; column: number; range: GridRange };
type Predicate = (row: number, column: number) => boolean;
type Source = { row: number; column: number; numeric: boolean };

export function sumFormula(range: GridRange, fn: AutoFunction = "SUM", filtered = false) {
  const a = cellRef(Math.min(range.startRow,range.endRow), Math.min(range.startColumn,range.endColumn));
  const b = cellRef(Math.max(range.startRow,range.endRow), Math.max(range.startColumn,range.endColumn));
  const prefix = filtered ? "SUBTOTAL(" + autoFunctions[fn].subtotal + "," : fn + "(";
  return "=" + prefix + a + ":" + b + ")";
}

export function autoSumTarget(selection: GridRange, numeric: Predicate, direction: SumDirection = "auto",
  filter?: GridRange): AutoSumTarget | null {
  const {startRow:row,startColumn:column,endRow,endColumn} = selection;
  if (row !== endRow || column !== endColumn) {
    if (row!==endRow && column!==endColumn) return null;
    return { row:endRow + Number(column===endColumn), column:endColumn + Number(row===endRow), range:selection };
  }
  if (direction!=="rows") {
    // The last records of a filtered list can be empty or filtered out.
    if (filter && row===filter.endRow+1 && column>=filter.startColumn && column<=filter.endColumn) {
      const startRow=filter.startRow+1;
      for (let i=row-1;i>=startRow;i--) if (numeric(i,column)) {
        return {row,column,range:{startRow,endRow:row-1,startColumn:column,endColumn:column}};
      }
    }
    let first=row;
    while (first>0 && numeric(first-1,column)) first--;
    if (first<row) return {row,column,range:{startRow:first,endRow:row-1,startColumn:column,endColumn:column}};
  }
  if (direction!=="columns") {
    let first=column;
    while (first>0 && numeric(row,first-1)) first--;
    if (first<column) return {row,column,range:{startRow:row,endRow:row,startColumn:first,endColumn:column-1}};
  }
  return null;
}

export function sumUsesFilter(range: GridRange, filter?: GridRange) {
  return !!filter && range.startColumn>=filter.startColumn && range.endColumn<=filter.endColumn &&
    range.startRow<=filter.endRow && range.endRow>filter.startRow;
}

// Sparse row and column sets keep whole-axis selections proportional to the
// stored records. Numeric classification is supplied by the workbook projection.
export function planAutoSum(area: GridRange, kind: CellSelection["kind"], cells: Iterable<Source>,
  numeric: Predicate, direction: SumDirection = "auto", filter?: GridRange): AutoSumTarget[] {
  const {startRow:r,startColumn:c,endRow:b,endColumn:d}=area;
  const rows=new Set<number>(), columns=new Set<number>();
  const inFilter = !!filter && c>=filter.startColumn && d<=filter.endColumn;
  const startsAtHeader = inFilter && r===filter.startRow && b>r &&
    (kind==="column" || b<=filter.endRow+1);
  const firstDataRow = startsAtHeader ? r+1 : r;
  let lastRow=-1, lastColumn=-1;
  for (const cell of cells) {
    const {row,column}=cell;
    if (row<r || row>b || column<c || column>d) continue;
    lastRow=Math.max(lastRow,row);
    lastColumn=Math.max(lastColumn,column);
    if (cell.numeric && row>=firstDataRow) {
      rows.add(row);
      columns.add(column);
    }
  }
  const targets: AutoSumTarget[]=[];
  const infer=(row:number,column:number,axis:SumDirection)=>{
    const target=autoSumTarget({startRow:row,endRow:row,startColumn:column,endColumn:column},numeric,axis,filter);
    if (target) targets.push(target);
  };
  if (kind==="cells" && lastRow<0) {
    if (r===b && c===d) infer(r,c,direction);
    else if (r===b && direction!=="rows") {
      for (let col=c;col<=d;col++) infer(r,col,"columns");
    } else if (c===d && direction!=="columns") {
      for (let row=r;row<=b;row++) infer(row,c,"rows");
    }
    return targets;
  }
  if (!rows.size) return [];
  if (kind==="cells" && r===b && c===d) {
    // A single occupied numeric cell is the end of the input, never the output.
    const across=direction==="rows" || (direction==="auto" && !(r && numeric(r-1,c)) && c>0 && numeric(r,c-1));
    infer(r+Number(!across),c+Number(across),across?"rows":"columns");
    return targets;
  }

  const emptyBottom=lastRow<b && !(inFilter && filter.endRow===b);
  const emptyRight=lastColumn<d;
  const both=kind==="cells" && direction==="auto" && b>r && d>c && emptyBottom && emptyRight;
  const across=direction==="rows" || (direction==="auto" &&
    (kind==="row" || (kind==="cells" && (b===r || (emptyRight && d>c)))));
  const bottom=kind==="column" ? Math.max(lastRow,
    inFilter ? filter.endRow : -1) :
    b-Number(b>r && emptyBottom && (!across || both));
  const right=kind==="row" ? lastColumn : d-Number(d>c && emptyRight && across);
  if (!across || both) {
    for (const column of columns) {
      if (column>right || bottom<firstDataRow) continue;
      targets.push({row:bottom+1,column,range:{startRow:firstDataRow,endRow:bottom,startColumn:column,endColumn:column}});
    }
  }
  if (across) {
    for (const row of rows) {
      if (row>bottom || row<firstDataRow) continue;
      targets.push({row,column:right+1,range:{startRow:row,endRow:row,startColumn:c,endColumn:right}});
    }
  }
  // Aggregate the original block, not its totals. This matters for means and counts.
  if (both && bottom>=firstDataRow) targets.push({row:bottom+1,column:right+1,
    range:{startRow:firstDataRow,endRow:bottom,startColumn:c,endColumn:right}});
  return targets.sort((a,b)=>a.row-b.row || a.column-b.column);
}
