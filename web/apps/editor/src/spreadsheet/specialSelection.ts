import { readFormulaTrace } from "./formulaTrace.js";
import type { GridRange, SheetModel, SnapshotEnvelope } from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue as Computed } from "@open-office/schema/api";
import type { CellCoordinate as Point, GridBounds } from "@open-office/spreadsheet-ui";
import { rangeRef } from "@open-office/spreadsheet-ui";
import type { SpreadsheetPolicy, PersonalSpec } from "../api.js";
import { cellAccess, rangeEditable, rangeVisible } from "./SpreadsheetProtection.js";
import { hiddenColumns } from "./columnLayout.js";
import { referenceHighlights } from "./formulaReferences.js";
import { calculated } from "./spreadsheetCalculated.js";
import { collectCollapsedOutlineRuns } from "./spreadsheetOutline.js";
import { combineFilteredRows, noFilteredRows } from "./row-metrics.js";
import { projectedRows, type ProjectWindow } from "./spreadsheetFilterView.js";
import { currentRegion } from "./spreadsheetSort.js";
import { searchAreas } from "./spreadsheetSearch.js";
import { areaSize, covers, point, selectBands } from "./selectionGeometry.js";

export const kinds={
  address:"地址定位", blanks:"空值", constants:"常量", formulas:"公式", errors:"错误值",
  visible:"可见单元格", region:"当前区域", array:"当前数组", last:"最后一个单元格",
  rowDifferences:"行内容差异", columnDifferences:"列内容差异", precedents:"引用单元格",
  dependents:"从属单元格", validation:"数据验证", conditional:"条件格式",
};
export type SpecialKind=keyof typeof kinds;
export const typeNames={number:"数字",text:"文本",bool:"逻辑值",error:"错误"};
export type ResultKind=keyof typeof typeNames;
export type SpecialOptions={
  kind:SpecialKind; types:readonly ResultKind[]; same:boolean; editable:boolean;
  indirect?:boolean; address:string; scope:"used"|"selection"|"custom";
};
export type SpecialContext={
  sheet:SheetModel; bounds:GridBounds; focus:Point; selection:readonly GridRange[];
  revision:number; project:ProjectWindow; policy?:SpreadsheetPolicy;
  personal?:PersonalSpec; resultSheet?:boolean; snapshot?:SnapshotEnvelope;
};
export function parseSelection(text:string,bounds:GridBounds) {
  const parts=text.split(/[,，、;]/);
  return searchAreas(text).map((a,i)=>{
    const raw=parts[i].replace(/[\s$]/g,"");
    if (/^[a-z]+:[a-z]+$/i.test(raw)) a.endRow=bounds.rows-1;
    if (/^\d+:\d+$/.test(raw)) a.endColumn=bounds.columns-1;
    if (a.endRow>=bounds.rows || a.endColumn>=bounds.columns)
      throw Error("地址超出现有工作表，请先添加行列。");
    return a;
  });
}

function gaps(sorted:readonly number[],end:number,from=0) {
  const result:[number,number][]=[];
  for (const n of sorted) {
    if (n<from) continue;
    if (n>end) break;
    if (from<n) result.push([from,n-1]);
    from=n+1;
  }
  if (from<=end) result.push([from,end]);
  return result;
}

function restrictions({policy,sheet,bounds,resultSheet}:SpecialContext,editable:boolean) {
  const all={...point(0,0),endRow:bounds.rows-1,endColumn:bounds.columns-1};
  const blocked:GridRange[]=[];
  if (editable) {
    if (resultSheet) return [all];
    for (const p of sheet.metadata.pivots ?? []) blocked.push(p.output);
  }
  for (const rule of policy?.rules ?? []) {
    if (rule.sheetId===sheet.id && (rule.defaultAccess==="hidden" || (editable && rule.defaultAccess==="view")))
      blocked.push(rule.range ?? all);
  }
  for (const p of policy?.privateColumns ?? []) {
    if (p.sheetId!==sheet.id) continue;
    const columns=p.wholeRow ? all : {...all,startColumn:p.column,endColumn:p.column};
    if (p.assignedRows) {
      for (const [startRow,endRow] of gaps(p.assignedRows,all.endRow,p.publicHeader ? 1 : 0))
        blocked.push({...columns,startRow,endRow});
    } else for (const row of p.hiddenRows) blocked.push({...columns,startRow:row,endRow:row});
    if (!editable) continue;
    if (p.publicHeader) blocked.push({...columns,endRow:0});
    const inputs=p.inputPolicy;
    if (inputs?.paused) blocked.push(columns);
    else if (inputs && !inputs.allColumns) {
      for (const [startColumn,endColumn] of gaps(inputs.columns,columns.endColumn,columns.startColumn))
        blocked.push({...columns,startColumn,endColumn});
    }
  }
  return blocked;
}

type RecordCell=Point & {formula?:string; type:ResultKind|"blank"; value:unknown; occupied:boolean};
const key=(p:Point)=>p.row+":"+p.column;
const box=(p:Point)=>point(p.row,p.column);
function dataCell(p:Point,raw:unknown,formula?:string|null,value?:Computed):RecordCell {
  const type=value?.type ?? (formula || raw==null ? "blank" : typeof raw==="number" ? "number" : typeof raw==="boolean" ? "bool":"text");
  return {row:p.row,column:p.column,formula:formula ?? undefined,type,occupied:!!formula || raw!=null || !!value,
    value:value ? value.type==="blank" ? null : value.type==="error" ? value.value.code : value.value : raw};
}

// Compare each line with the active column (or row). A nonempty reference
// makes missing cells differences too, so subtract equal points from the line.
function differences(records:Map<string,RecordCell>,focus:Point,byRow:boolean,scope:GridRange[],
  readable:(p:Point)=>boolean,holes:GridRange[]) {
  if (scope.length!==1 || !covers(scope[0],box(focus))) throw Error("请在包含活动格的单个区域内比较。");
  const hits:GridRange[]=[];
  const reference=(p:Point)=>byRow ? {row:p.row,column:focus.column} : {row:focus.row,column:p.column};
  for (const cell of records.values()) {
    if (!covers(scope[0],box(cell))) continue;
    const p=reference(cell);
    if (!readable(p)) continue;
    const base=records.get(key(p));
    if (base && base.type!=="blank") {
      if (base===cell) hits.push(byRow ? {...scope[0],startRow:p.row,endRow:p.row} :
        {...scope[0],startColumn:p.column,endColumn:p.column});
      if (cell.type===base.type && cell.value===base.value) holes.push(box(cell));
    } else if (cell.type!=="blank") hits.push(box(cell));
  }
  return hits;
}

export async function specialSelection(ctx:SpecialContext,opts:SpecialOptions,signal:AbortSignal) {
  const {sheet,bounds,focus,selection,personal,policy}=ctx;
  const {metadata,id}=sheet, {kind,editable}=opts;
  const full={...point(0,0),endRow:bounds.rows-1,endColumn:bounds.columns-1};
  if (personal?.sort) throw Error("请先清除个人排序，避免选区跨越不同的原始行。");
  if (metadata.visibility!=="visible") throw Error("请先切换到可见工作表。");
  const custom=kind==="address" || opts.scope==="custom" ? parseSelection(opts.address,bounds) : undefined;
  const spec=personal ?? metadata.autoFilter;
  const excluded=spec?.columns.length ? (await projectedRows(sheet,spec,ctx.project,()=>signal.aborted,false)).rows : noFilteredRows;
  signal.throwIfAborted();
  const hidden=collectCollapsedOutlineRuns(metadata.rowGroups);
  for (const r of metadata.rowLayout ?? []) if (r.hidden) hidden.push([r.row,r.row+1]);
  hidden.sort((a,b)=>a[0]-b[0]);
  const rows=combineFilteredRows(excluded,hidden);
  const cols=hiddenColumns(metadata);
  const readable=(p:Point)=>!rows.has(p.row) && !cols.has(p.column) && cellAccess(policy,id,p.row,p.column)!=="hidden";
  const holes=restrictions(ctx,editable);
  for (const [startRow,end] of rows.intervals) holes.push({...full,startRow,endRow:end-1});
  for (const c of cols) holes.push({...full,startColumn:c,endColumn:c});
  function finish(scope:GridRange[],hits:GridRange[]|undefined,expandMerges:boolean) {
    const areas=selectBands(scope,hits,holes,metadata.mergedRanges,expandMerges);
    if (areas.some(a=>!covers(full,a) || !rangeVisible(policy,id,a) ||
      (editable && !rangeEditable(policy,id,a,metadata.pivots)))) throw Error("选区已超出可用范围，请重新定位。");
    return {areas,count:areas.reduce((n,a)=>n+areaSize(a),0),preview:areas.slice(0,4).map(rangeRef)};
  }
  const anchors=new Map<string,Point>();
  const needValues=["formulas","errors","rowDifferences","columnDifferences"].includes(kind);
  const needSpills=editable || kind==="array" || kind==="blanks" || kind==="region" || kind==="last" || (kind!=="address" && opts.scope==="used");
  const values=needValues || needSpills
    ? await calculated(sheet,{...ctx,spillsOnly:!needValues},signal,anchors)
    : new Map<string,Computed>();
  signal.throwIfAborted();
  if (editable) for (const k of anchors.keys()) {
    const [row,column]=k.split(":").map(Number);
    holes.push(point(row,column));
  }
  // A plain address only needs visibility and merge geometry. Editable
  // selections also exclude spill children, without scanning other records.
  if (kind==="address") return finish(custom!,undefined,true);
  // The engine also emits a blank result for style-only cells in a formula
  // window. Only real spill children reserve an otherwise empty position.
  for (const [k,v] of values) if (v.type==="blank" && !anchors.has(k)) values.delete(k);
  for (const k of anchors.keys()) if (!values.has(k)) values.set(k,{type:"blank"});
  const records=new Map<string,RecordCell>();
  let used:GridRange|undefined;
  function include(p:Point) {
    if (!used) used=box(p);
    else {
      used.startRow=Math.min(used.startRow,p.row); used.endRow=Math.max(used.endRow,p.row);
      used.startColumn=Math.min(used.startColumn,p.column); used.endColumn=Math.max(used.endColumn,p.column);
    }
  }
  for (const cell of sheet.cells) {
    if (!readable(cell)) continue;
    const k=key(cell);
    const record=dataCell(cell,cell.value,cell.formula,values.get(k));
    if (Object.keys(cell.attrs).length) record.occupied=true;
    if (record.occupied || cell.style) include(cell);
    if (record.occupied) records.set(k,record);
  }
  for (const [k,v] of values) {
    if (records.has(k)) continue;
    const [row,column]=k.split(":").map(Number), p={row,column};
    if (!readable(p)) continue;
    include(p);
    records.set(k,dataCell(p,null,null,v));
  }
  for (const media of metadata.media ?? []) {
    if (media.relationship==="floatingImage") continue;
    const p={row:media.anchor.startRow,column:media.anchor.startColumn};
    if (!readable(p)) continue;
    include(p);
    if (!records.has(key(p))) records.set(key(p),{...p,value:null,type:"blank",occupied:true});
  }
  for (const m of metadata.mergedRanges) {
    const start={row:m.startRow,column:m.startColumn}, end={row:m.endRow,column:m.endColumn};
    if (readable(start) && readable(end) && rangeVisible(policy,id,m)) {include(start);include(end);}
  }
  let scope:GridRange[]=custom ?? (opts.scope==="selection" ? [...selection] : used ? [used] : []);
  let hits:GridRange[]|undefined;
  const cells=[...records.values()];
  const source=records.get(key(focus));
  if (kind==="blanks") {
    for (const c of cells) holes.push(box(c));
  } else if (kind==="constants" || kind==="formulas" || kind==="errors") {
    hits=cells.filter(c=>{
      if (kind==="errors") return c.type==="error";
      const formula=!!c.formula;
      if (formula!==(kind==="formulas") || anchors.has(key(c))) return false;
      if (c.type==="blank") return formula && opts.types.length===4;
      return opts.types.includes(c.type);
    }).map(box);
  } else if (kind==="conditional" || kind==="validation") {
    const rules=kind==="conditional" ? metadata.conditionalFormats : metadata.dataValidations;
    hits=rules.filter(rule=>!opts.same || (readable(focus) && covers(rule.range,box(focus)))).map(rule=>rule.range);
    if (opts.scope==="used") scope=[full];
  } else if (kind==="region") {
    const region=readable(focus) && currentRegion(cells,focus,true);
    scope=region ? [region] : [];
  } else if (kind==="last") {
    scope=used ? [point(used.endRow,used.endColumn)] : [];
  } else if (kind==="array") {
    const anchor=anchors.get(key(focus)) ?? focus;
    scope=[full]; hits=[];
    if (readable(anchor)) {
      for (const c of cells) {
        const origin=anchors.get(key(c));
        if (origin && key(origin)===key(anchor)) hits.push(box(c));
      }
      if (hits.length) hits.push(box(anchor));
    }
  } else if (kind==="rowDifferences" || kind==="columnDifferences") {
    hits=differences(records,focus,kind==="rowDifferences",scope,readable,holes);
  } else if (kind==="precedents" || kind==="dependents") {
    scope=[full];
    if (!readable(focus)) hits=[];
    else if (ctx.snapshot && !policy?.privateColumns?.length && !policy?.rules.some(r=>r.defaultAccess==="hidden")) {
      if (ctx.snapshot.artifact.revision!==ctx.revision) throw Error("工作表已更新，请重新操作。");
      const downstream=kind==="dependents";
      const trace=await readFormulaTrace(ctx.snapshot,{sheetId:id,...focus},downstream,opts.indirect ? 32:1,signal);
      signal.throwIfAborted();
      if (opts.indirect && trace.more) throw Error("引用关系超过 32 层，请从更近的单元格开始。");
      hits=trace.arrows.flatMap(a=>downstream ? a.formula.sheetId===id ? [box(a.formula)]:[] :
        a.sheetId===id ? [a.source]:[]);
    }
    else if (kind==="precedents") hits=referenceHighlights(source?.formula,sheet,true).map(x=>x.range);
    else hits=cells.filter(c=>c.formula && referenceHighlights(c.formula,sheet,true).some(x=>covers(x.range,box(focus)))).map(box);
  }
  return finish(scope,hits,kind==="last");
}
