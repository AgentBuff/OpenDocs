import { useCallback, useEffect, useLayoutEffect, useState } from "react";
import { loadArtifactEngine } from "@open-office/artifact-engine";
import { parseGridRange, type GridRange, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { rangeRef, type CellCoordinate } from "@open-office/spreadsheet-ui";
import { MAX_COLUMNS, MAX_ROWS } from "./sheetDimensions.js";
import { point } from "./selectionGeometry.js";

export type TracePoint = CellCoordinate & {sheetId:string};
export type TraceArrow = {level:number; sheetId:string; source:GridRange; formula:TracePoint};
export type TraceResult = {arrows:TraceArrow[]; more:boolean; cyclic:boolean; hidden:boolean; dynamic:boolean; external:boolean};
type TraceRequest = {root:TracePoint; downstream:boolean; depth:number; scope:string};
type Loaded = {request:TraceRequest; snapshot:SnapshotEnvelope; result?:TraceResult; error?:string};
export const atPoint=(p:CellCoordinate)=>point(p.row,p.column);

export function traceLabel(area:GridRange) {
  const label=rangeRef(area);
  if (!area.startRow && area.endRow===MAX_ROWS-1) return label.replace(/\d+/g,"");
  if (!area.startColumn && area.endColumn===MAX_COLUMNS-1) return label.replace(/[A-Z]+/g,"");
  return label;
}

export function parseFormulaTrace(input:string,visible:Set<string>,depth:number):TraceResult {
  const result:TraceResult=JSON.parse(input);
  const invalid=()=>new Error("公式引擎返回了无效的引用关系。");
  if (!result || !Array.isArray(result.arrows) || result.arrows.length>2048 ||
      [result.more,result.hidden,result.cyclic,result.dynamic,result.external].some(b=>typeof b!=="boolean")) throw invalid();
  for (const a of result.arrows) {
    if (!a?.formula || !visible.has(a.formula.sheetId) || !visible.has(a.sheetId) ||
        !Number.isInteger(a.level) || a.level<1 || a.level>depth) throw invalid();
    a.source=parseGridRange(a.source,"引用区域");
    const f=parseGridRange(atPoint(a.formula),"公式地址");
    for (const r of [a.source,f]) if (r.endColumn>=MAX_COLUMNS || r.endRow>=MAX_ROWS) throw invalid();
  }
  return result;
}

export async function readFormulaTrace(snapshot:SnapshotEnvelope,root:TracePoint,downstream:boolean,depth:number,signal:AbortSignal) {
  const payload=snapshot.artifact.payload;
  if (payload.kind!=="spreadsheet") throw Error("请先打开工作簿。");
  const visible=new Set(payload.data.sheets.filter(s=>s.metadata.visibility==="visible").map(s=>s.id));
  const engine=await loadArtifactEngine();
  signal.throwIfAborted();
  try {
    const raw=engine.traceSpreadsheetFormula(JSON.stringify(snapshot),JSON.stringify(root),downstream,depth);
    return parseFormulaTrace(raw,visible,depth);
  } catch (error) {
    throw typeof error==="string" ? new Error(error):error;
  }
}

export function useFormulaTrace(snapshot:SnapshotEnvelope|null|undefined,scope:string,allowed:boolean) {
  const [current,setCurrent]=useState<TraceRequest>();
  const [loaded,load]=useState<Loaded>();
  const [selected,select]=useState<number>();
  const request=allowed && current?.scope===scope ? current : undefined;
  const close=useCallback(()=>{setCurrent(undefined);load(undefined);select(undefined);},[]);
  useLayoutEffect(()=>{if (!allowed || current?.scope!==scope) close();},[scope,allowed,current,close]);
  const start=useCallback((root:TracePoint,downstream:boolean)=>{
    if (!allowed) return;
    setCurrent(previous=>{
      const same=previous?.scope===scope && previous.downstream===downstream &&
        previous.root.sheetId===root.sheetId && previous.root.row===root.row && previous.root.column===root.column;
      return {root,downstream,depth:same ? Math.min(32,previous.depth+1):1,scope};
    });
  },[scope,allowed]);
  const step=(delta:number)=>setCurrent(previous=>previous &&
    {...previous,depth:Math.max(1,Math.min(32,previous.depth+delta))});
  useEffect(()=>{
    load(undefined);
    select(undefined);
    if (!request || !snapshot || snapshot.artifact.payload.kind!=="spreadsheet") return;
    if (!snapshot.artifact.payload.data.sheets.some(s=>s.metadata.visibility==="visible" && s.id===request.root.sheetId)) {
      close();
      return;
    }
    const controller=new AbortController();
    const {signal}=controller;
    // Coalesce snapshots while typing or receiving remote edits. Never publish
    // an answer for a selection or access policy that has since changed.
    const timer=setTimeout(()=>{
      void readFormulaTrace(snapshot,request.root,request.downstream,request.depth,signal).then(result=>{
        if (!signal.aborted) load({request,snapshot,result});
      }).catch(e=>{
        if (!signal.aborted) load({request,snapshot,error:e instanceof Error ? e.message:"无法读取公式引用，请重试。"});
      });
    },60);
    return ()=>{controller.abort();clearTimeout(timer);};
  },[request,snapshot,close]);
  const answer=request && loaded?.request===request && loaded.snapshot===snapshot ? loaded : undefined;
  const result=answer?.result;
  const arrows=result?.arrows;
  const highlighted=selected===undefined ? undefined : arrows?.[selected];
  const follow=(a:TraceArrow,active:string,locate:(sheetId:string,range:GridRange)=>void)=>{
    const target=a.sheetId===a.formula.sheetId ? request?.downstream : a.sheetId===active;
    if (target) locate(a.formula.sheetId,atPoint(a.formula));
    else locate(a.sheetId,a.source);
  };
  return {request,start,step,close,select,selected,result,follow,error:answer?.error,arrows:highlighted ? [highlighted]:arrows};
}
