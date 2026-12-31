import { useEffect, useMemo, useState } from "react";
import type { CellModel, ConditionalIcon, ConditionalFormatRule, GridRange } from "@open-office/schema/artifact";
import type { SpreadsheetGridProjection } from "@open-office/schema/api";
import type { FilterCellStyleEntry } from "@open-office/artifact-engine";
import type { ProjectWindow } from "./spreadsheetFilterView.js";

export type Paint = NonNullable<SpreadsheetGridProjection["conditionalColors"]>[string];
export type ColorSource = { sheetId:string; formats:readonly ConditionalFormatRule[]; project:ProjectWindow };

export function normalizeFilterColor(raw: string | null | undefined): string | null {
  if (!raw) return null;
  const s = raw.trim().toLowerCase();
  if (!s) return null;
  return /^#[\da-f]{3,4}$/.test(s) ? "#" + s.slice(1).split("").map(d => d + d).join("") : s;
}

export function dataRows(range:GridRange):GridRange {
  return range.startRow<range.endRow ? {...range,startRow:range.startRow+1} : range;
}

// Manual formatting is already in the authorized sparse snapshot. Only visit
// windows intersecting a color or icon rule, including unmaterialized blanks.
function requests(source:ColorSource,body:GridRange,columns:ReadonlySet<number>) {
  const blocks = new Map<string,Parameters<ProjectWindow>[0]>();
  for (const {range,style,predicate} of source.formats) {
    if (predicate.type!=="colorScale" && predicate.type!=="iconSet" && !style.fill?.background && !style.fill?.foreground && !style.font?.color) continue;
    const lo=Math.max(body.startRow,range.startRow), hi=Math.min(body.endRow,range.endRow);
    for (const column of columns) {
      if (column<range.startColumn || column>range.endColumn || lo>hi) continue;
      for (let r=Math.floor(lo/1000)*1000; r<=hi; r+=1000) {
        const key=r+":"+column;
        const request=blocks.get(key);
        const startRow=Math.max(r,lo), endRow=Math.min(r+1000,hi+1);
        if (request) {
          request.startRow=Math.min(request.startRow,startRow);
          request.endRow=Math.max(request.endRow,endRow);
        } else blocks.set(key,{sheetId:source.sheetId,startRow,endRow,startColumn:column,endColumn:column+1});
      }
    }
  }
  return blocks;
}

export function colorEntries(cells:readonly CellModel[],body:GridRange,columns:ReadonlySet<number>|undefined,overrides?:ReadonlyMap<string,Paint>) {
  const entries=new Map<string,FilterCellStyleEntry>();
  for (const {row,column,style} of cells) {
    if (!style || row<body.startRow || row>body.endRow || column<body.startColumn || column>body.endColumn || (columns && !columns.has(column))) continue;
    const fill=style.fill?.background ?? null, font=style.font?.color ?? null;
    if (fill || font) entries.set(row+":"+column,[row,column,fill,font]);
  }
  for (const [key,paint] of overrides ?? []) {
    const [r,c]=key.split(":").map(Number);
    const raw=entries.get(key);
    const entry = [r,c,paint.fillColor??raw?.[2]??null,paint.fontColor??raw?.[3]??null] as const;
    entries.set(key,paint.icon ? [...entry,paint.icon] : entry);
  }
  return [...entries.values()];
}

export function iconKey(icon:ConditionalIcon|null) {
  return icon ? icon.icons+"-"+icon.index : "none";
}

export function iconChoices(overrides:ReadonlyMap<string,Paint>|undefined, column:number, body:GridRange, saved?:ConditionalIcon|null) {
  let remaining = Math.max(0, body.endRow-body.startRow+1);
  const groups = new Map<string,{icon:ConditionalIcon;count:number}>();
  if (saved) groups.set(iconKey(saved),{icon:saved,count:0});
  for (const [key,{icon}] of overrides ?? []) {
    if (!icon) continue;
    const [r,c] = key.split(":").map(Number);
    if (c!==column || r<body.startRow || r>body.endRow) continue;
    const id = iconKey(icon);
    const group = groups.get(id);
    if (group) group.count++;
    else groups.set(id,{icon,count:1});
    remaining--;
  }
  const choices = [...groups.values()].sort((a,b)=>
    a.icon.icons.localeCompare(b.icon.icons) || b.icon.index-a.icon.index);
  return [...choices,{icon:null,count:remaining}];
}

export async function readColors(source: ColorSource, body:GridRange, columns:ReadonlySet<number>, cancelled:()=>boolean) {
  const overrides=new Map<string,Paint>();
  let revision:number|undefined;
  for (const block of requests(source,body,columns).values()) {
    if (cancelled()) break;
    const result=await source.project(block);
    if (revision!==undefined && revision!==result.revision) throw new Error("读取颜色时工作簿已更新");
    revision=result.revision;
    for (const [key,paint] of Object.entries(result.data.conditionalColors??{})) overrides.set(key,paint);
  }
  return overrides;
}

export function useColors(source:ColorSource|undefined,body:GridRange,columns:readonly number[]) {
  const {sheetId,formats,project}=source??{};
  const {startRow,endRow,startColumn,endColumn}=body;
  const selected=[...new Set(columns)].sort((a,b)=>a-b).join(",");
  const plan=useMemo(()=>{
    if (!selected || !sheetId || !formats?.length || !project) return;
    const cols=new Set(selected.split(",").map(Number)), range={startRow,endRow,startColumn,endColumn};
    const input={sheetId,formats,project};
    if (requests(input,range,cols).size) return {input,range,cols};
  },[sheetId,formats,project,startRow,endRow,startColumn,endColumn,selected]);
  const [state,setState]=useState<{plan:typeof plan; overrides?:ReadonlyMap<string,Paint>; error?:string}>();
  useEffect(()=>{
    if (!plan) return;
    let stopped=false;
    void readColors(plan.input,plan.range,plan.cols,()=>stopped).then(overrides=>{
      if(!stopped) setState({plan,overrides});
    }).catch(()=>{if(!stopped) setState({plan,error:"无法读取条件格式，请重新打开。"});});
    return ()=>{stopped=true;};
  },[plan]);
  const current=state?.plan===plan ? state : undefined;
  return {overrides:current?.overrides, error:current?.error, loading:!!plan && !current};
}
