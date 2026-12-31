import { useMemo, useState } from "react";
import { Select } from "@open-office/ui";
import { cellRef, EMPTY_CELL_STYLE } from "@open-office/spreadsheet-ui";
import type { SheetModel } from "@open-office/schema/artifact";
import { formatLabels, type FormatPart, type FormatSample } from "./searchFormat.js";
import { hiddenColumns } from "./columnLayout.js";
import { collectCollapsedOutlineRuns } from "./spreadsheetOutline.js";

export type FormatFilter = {part:FormatPart; source?:FormatSample; target?:FormatSample};
type Props = {
  sheet?:SheetModel; point?:{row:number;column:number}; replace:boolean;
  filter:FormatFilter; change(filter:FormatFilter):void;
};

export function FindFormat({sheet,point,replace,filter,change}:Props) {
  const [expanded,expand]=useState(false);
  const {source,target,part}=filter;
  const sample=useMemo(()=>{
    if (!sheet || !point || sheet.metadata.visibility!=="visible") return;
    const {row,column}=point;
    if (hiddenColumns(sheet.metadata).has(column) ||
      sheet.metadata.rowLayout?.some(r=>r.row===row && r.hidden) ||
      collectCollapsedOutlineRuns(sheet.metadata.rowGroups).some(([start,end])=>row>=start && row<end)) return;
    const cell=sheet.cells.find(c=>c.row===row && c.column===column);
    return {address:sheet.name+"!"+cellRef(row,column),style:cell?.style ?? EMPTY_CELL_STYLE};
  },[sheet,point?.row,point?.column]);
  function picker(key:"source"|"target",label:string) {
    const chosen=filter[key];
    const style=chosen?.style;
    const color=part==="fill" ? style?.fill?.background : part==="color" ? style?.font?.color : undefined;
    return <div className="ss__find-sample">
      <button type="button" disabled={!sample} title={sample?.address} onClick={()=>change({...filter,[key]:sample})}>{label}</button>
      {chosen ? <>
        {color && <i style={{backgroundColor:color}} title={color}/>}
        <span title={chosen.address}>{chosen.address}</span>
        <button type="button" aria-label={key==="source"?"移除查找格式":"移除替换格式"}
          onClick={()=>change({...filter,[key]:undefined})}>×</button>
      </> : <span>{key==="source"?"不限格式":"保留原格式"}</span>}
    </div>;
  }
  const summary=[source && "查找",replace && target && "替换"].filter(Boolean).join("和");
  return <div className="ss__find-format">
    <button type="button" aria-expanded={expanded} onClick={()=>expand(!expanded)}>
      格式选项{summary && " · "+summary+formatLabels[part]}
    </button>
    {expanded && <>
      <label>格式属性<Select size="sm" aria-label="格式属性" value={part}
        onChange={e=>change({...filter,part:e.target.value as FormatPart})}>
        {Object.entries(formatLabels).map(([k,label])=><option key={k} value={k}>{label}</option>)}
      </Select></label>
      <small>先点表格中的样本格，再取其格式。查找留空时仅匹配有内容或格式的单元格。</small>
      {picker("source","取查找格式")}
      {replace && picker("target","取替换格式")}
    </>}
    {replace && target && <small>“替换为”留空时只改格式，保留内容和公式。</small>}
  </div>;
}
