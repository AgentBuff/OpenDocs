import { mayExpandGrid } from "./arrayFormula.js";
import type { CellModel, SheetModel } from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import type { ProjectWindow } from "./spreadsheetFilterView.js";
import { MAX_COLUMNS, MAX_ROWS } from "./sheetDimensions.js";

// Never use cached XLSX formula values. The same session projection as the
// visible grid enforces manual recalculation and live external references.
// Spill cells are virtual and rectangular. Only follow spill edges into
// adjacent tiles, even if the workbook spans a million sparse rows.
export async function calculated(sheet: SheetModel, input: { project: ProjectWindow; revision: number; spillsOnly?: boolean; includeColumn?: (column:number) => boolean }, signal: AbortSignal,
  spillAnchors?:Map<string,{row:number;column:number}>) {
  const blocks = new Set<string>(), values = new Map<string,SpreadsheetCalculatedValue>();
  const source = new Map<string,CellModel>();
  for (const c of sheet.cells) {
    source.set(c.row+":"+c.column,c);
    if (c.formula && ((!input.spillsOnly && (!input.includeColumn || input.includeColumn(c.column))) ||
        mayExpandGrid(c.formula))) blocks.add(Math.floor(c.row/1000)+":"+Math.floor(c.column/200));
  }
  for (const block of blocks) {
    signal.throwIfAborted();
    const [y,x] = block.split(":").map(Number);
    const startRow = y*1000, startColumn = x*200;
    const endRow = Math.min(startRow+1000,MAX_ROWS), endColumn = Math.min(startColumn+200,MAX_COLUMNS);
    const {revision,data} = await input.project({sheetId:sheet.id,startRow,endRow,startColumn,endColumn});
    signal.throwIfAborted();
    if (revision !== input.revision || data.sheetId !== sheet.id) throw new Error("工作表已更新，请重新操作。");
    for (const cell of data.cells) {
      const {row,column}=cell.address, key=row+":"+column;
      if (cell.spillAnchor) spillAnchors?.set(key,cell.spillAnchor);
      const original=source.get(key);
      if (original?.formula || original?.value == null) {
        const value = data.values[key];
        if (value && (!input.spillsOnly || !original?.formula)) values.set(key,value);
        if (data.spillExtent && (!original?.formula || mayExpandGrid(original.formula))) {
          if (row+1===endRow && endRow<data.spillExtent.rows) blocks.add((y+1)+":"+x);
          if (column+1===endColumn && endColumn<data.spillExtent.columns) blocks.add(y+":"+(x+1));
        }
      }
    }
  }
  return values;
}
