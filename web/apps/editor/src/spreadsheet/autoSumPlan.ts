import type { CellModel, GridRange, SheetModel } from "@open-office/schema/artifact";
import { cellRef, planAutoSum, spreadsheetAreasOverlap, sumFormula, sumUsesFilter,
  type AutoFunction, type AutoSumTarget, type CellSelection, type GridBounds, type SumDirection } from "@open-office/spreadsheet-ui";
import type { ProjectWindow } from "./spreadsheetFilterView.js";
import { selectionWindows } from "./useSelectionStats.js";

type Point = {row:number;column:number};
const contains = (a:GridRange,{row,column}:Point) =>
  row>=a.startRow && row<=a.endRow && column>=a.startColumn && column<=a.endColumn;

type AutoSumInput = {
  sheetId:string;
  cells:readonly CellModel[];
  media:SheetModel["metadata"]["media"];
  areas:readonly GridRange[];
  kind:CellSelection["kind"];
  direction:SumDirection;
  fn:AutoFunction;
  filter?:GridRange;
  bounds:GridBounds;
  spillExtent?:GridBounds;
  revision:number;
  project:ProjectWindow;
};

export async function autoSumPlan(input:AutoSumInput) {
  const {areas,kind,cells,bounds,project,sheetId,spillExtent,filter,direction,fn}=input;
  if (kind==="all" || !areas.length || spreadsheetAreasOverlap(areas)) {
    throw new Error("请选择一个或多个互不重叠的数据区域。");
  }
  const entries = new Map<string,Point & {numeric:boolean}>();
  const {include,tiles}=selectionWindows();
  // An empty result strip can refer to data above or to its left. Only
  // project relevant formula tiles and array spills, including destinations.
  const windows:GridRange[]=[];
  for (const area of areas) {
    const {startRow:r,startColumn:c,endRow:b,endColumn:d}=area;
    windows.push({...area,endRow:Math.min(b+1,bounds.rows-1),endColumn:Math.min(d+1,bounds.columns-1)});
    if (kind==="cells" && r===b && r>0 && direction!=="rows") windows.push({...area,startRow:0,endRow:r-1});
    if (kind==="cells" && c===d && c>0 && direction!=="columns") windows.push({...area,startColumn:0,endColumn:c-1});
  }
  const mark=(row:number,column:number,numeric=false)=>entries.set(row+":"+column,{row,column,numeric});
  for (const cell of cells) {
    if (!windows.some(w=>contains(w,cell))) continue;
    if (cell.formula || cell.value!=null || Object.keys(cell.attrs).length) {
      mark(cell.row,cell.column,!cell.formula && typeof cell.value==="number");
    }
    if (cell.formula) include(cell.row,cell.column);
  }
  if (spillExtent) for (const w of windows) {
    include(w.startRow,w.startColumn,Math.min(w.endRow,spillExtent.rows-1),Math.min(w.endColumn,spillExtent.columns-1));
  }
  if (tiles.size>32) throw new Error("汇总涉及的公式分布过广，请缩小选区。");
  for (const w of tiles.values()) {
    const {revision,data}=await project({...w,sheetId,endRow:w.endRow+1,endColumn:w.endColumn+1});
    if (revision!==input.revision) throw new Error("工作表已更新，请重新汇总。");
    for (const cell of data.cells) if (cell.spillAnchor) mark(cell.address.row,cell.address.column);
    for (const [key,value] of Object.entries(data.values)) {
      if (value.type==="blank" && !entries.has(key)) continue;
      const [row,column]=key.split(":").map(Number);
      mark(row,column,value.type==="number");
    }
  }
  for (const media of input.media) if (media.relationship!=="floatingImage") {
    mark(media.anchor.startRow,media.anchor.startColumn);
  }
  const numeric=(r:number,c:number)=>entries.get(r+":"+c)?.numeric===true;
  const plans: (AutoSumTarget & {area:GridRange})[]=[];
  // A result in one selection must not silently become input to another.
  // Most references are contained in the selected areas. Track only the
  // extensions created by inference into adjacent rows or columns.
  const extensions: GridRange[]=[];
  for (const area of areas) {
    const next=planAutoSum(area,kind,entries.values(),numeric,direction,filter);
    if (!next.length) {
      if (areas.length===1 && kind==="cells" && area.startRow===area.endRow && area.startColumn===area.endColumn &&
          !entries.has(area.startRow+":"+area.startColumn)) return [];
      throw new Error(cellRef(area.startRow,area.startColumn)+" 所在选区没有可汇总的数字。");
    }
    if (plans.length+next.length>10000) throw new Error("一次最多生成 10,000 个汇总结果，请缩小选区。");
    for (const target of next) {
      const source = target.range;
      if (areas.length>1 && (source.startRow<area.startRow || source.startColumn<area.startColumn ||
          source.endRow>area.endRow || source.endColumn>area.endColumn)) extensions.push(source);
      plans.push({...target,area});
    }
  }
  const keys=new Set<string>();
  return plans.map(({area,...t})=>{
    if (t.row>=bounds.rows || t.column>=bounds.columns) throw new Error("汇总结果超出工作表，请先添加行或列。");
    const key=t.row+":"+t.column;
    if (entries.has(key)) throw new Error(cellRef(t.row,t.column)+" 已有内容，请为汇总留出空格。");
    if (keys.has(key) || areas.some(a=>a!==area && contains(a,t)) || extensions.some(a=>contains(a,t))) throw new Error("汇总结果与其他区域重叠，请调整选区。");
    keys.add(key);
    const filtered=t.row>t.range.endRow && sumUsesFilter(t.range,filter);
    return {...t,formula:sumFormula(t.range,fn,filtered)};
  });
}
