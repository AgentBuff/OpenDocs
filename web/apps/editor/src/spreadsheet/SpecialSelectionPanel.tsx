import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { GridRange, SpreadsheetModel, SnapshotEnvelope } from "@open-office/schema/artifact";
import type { CellCoordinate, GridBounds } from "@open-office/spreadsheet-ui";
import { cellRef, rangeRef } from "@open-office/spreadsheet-ui";
import { Select } from "@open-office/ui";
import { areaSize } from "./selectionGeometry.js";
import { kinds, specialSelection, typeNames, type ResultKind, type SpecialKind,
  type SpecialOptions, type SpecialContext } from "./specialSelection.js";
import { workbookLocation } from "./workbookLocation.js";
import { matchingName, visibleNames } from "./namedRanges.js";
import type { SearchHighlight, SearchInput } from "./spreadsheetSearch.js";

export type Locator={
  snapshot?:SnapshotEnvelope;
  bounds:GridBounds;
  focus:CellCoordinate;
  boundsFor(sheetId:string):GridBounds;
  apply(sheetId:string,areas:GridRange[]):void;
};

type Props=Pick<SearchInput,"policy"|"protection"|"revision"|"personal"|"project"|"areas"> & {
  locator:Locator; model:SpreadsheetModel; active:string; readonly:boolean; quick:boolean;
  highlight(value?:SearchHighlight):void; close():void;
};
type Query={context:SpecialContext; options:SpecialOptions};
type Result={query:Query; data?:Awaited<ReturnType<typeof specialSelection>>; error?:string};
const allTypes=Object.keys(typeNames) as ResultKind[];
const conditions=Object.keys(kinds) as SpecialKind[];
const byFocus=["array","region","precedents","dependents","last"];
const tips:Partial<Record<SpecialKind,string>>={
  blanks:"不含公式、数组展开结果、复选框及空格文本。",
  formulas:"按公式计算结果的类型定位，只选公式所在格。",
  visible:"跳过手动隐藏、折叠、筛除及无权查看的单元格。",
  precedents:"定位活动格公式中直接引用的本表地址，不解析名称或动态引用。",
  dependents:"查找本表中直接引用活动格地址的公式，不解析名称或动态引用。",
  rowDifferences:"每行与活动格所在列比较，按值和类型判断差异。",
  columnDifferences:"每列与活动格所在行比较，按值和类型判断差异。",
  last:"定位已有数据或格式范围的右下角。",
  array:"选择当前动态数组的公式格和展开结果。",
};
export function SpecialSelectionPanel({model,active,revision,policy,protection,project,personal,areas,
  locator,readonly,quick,highlight,close}:Props) {
  const {bounds,focus}=locator;
  const [kind,choose]=useState<SpecialKind>(quick ? "visible":"address");
  const [scope,setScope]=useState<SpecialOptions["scope"]>(()=>quick || (areas && (areas.length>1 || (areas[0] && areaSize(areas[0])>1))) ? "selection":"used");
  const [text,write]=useState("");
  const [types,check]=useState<readonly ResultKind[]>(allTypes);
  const [same,setSame]=useState(false);
  const [indirect,setIndirect]=useState(false);
  const [editable,setEditable]=useState(false);
  const [loaded,load]=useState<Result>();
  const [submitted,submit]=useState<Query>();
  const runOnce=useRef(quick);
  const {boundsFor}=locator;
  const selectionKey=JSON.stringify(areas ?? []);
  const selection=useMemo<GridRange[]>(()=>JSON.parse(selectionKey),[selectionKey]);
  const target=kind==="address" || (!byFocus.includes(kind) && scope==="custom");
  const allowNames=!policy?.privateColumns?.length && !policy?.rules.some(r=>r.defaultAccess==="hidden");
  const snapshot=allowNames && (kind==="dependents" || kind==="precedents") ? locator.snapshot:undefined;
  const names=useMemo(()=>allowNames ?
    visibleNames(model.metadata.namedRanges,active).filter(n=>kind==="address"
      ? model.sheets.some(s=>s.id===n.sheetId && s.metadata.visibility==="visible") : n.sheetId===active)
    : [],[allowNames,model,active,kind]);
  const address=target ? text.trim() : "";
  const location=useMemo(()=>{
    if (kind==="address" && address) {
      try { return workbookLocation(model,active,address,allowNames); }
      catch (e) {return {error:e instanceof Error ? e.message : "无效的引用位置。"};}
    }
    const named=matchingName(names,address);
    return {sheet:model.sheets.find(s=>s.id===active),address:named ? rangeRef(named.range):address};
  },[kind,model,active,address,allowNames,names]);
  const sheet=location.sheet;
  const remote=sheet && sheet.id!==active;
  const extent=useMemo(()=>remote ? boundsFor(sheet.id) : bounds,[remote,sheet,boundsFor,bounds]);
  const local=sheet && personal.get(sheet.id)?.spec;
  const resultSheet=!!sheet && protection?.collectionSheetId===sheet.id;
  const query=useMemo<Query|undefined>(()=>{
    if (!sheet || (target && !address)) return;
    return {context:{sheet,revision,project,snapshot,personal:local,policy,bounds:extent,focus,selection,resultSheet},
      options:{kind,indirect,scope:byFocus.includes(kind) ? "used":scope,address:location.address,types,same,editable}};
  },[sheet,revision,project,local,policy,extent.rows,extent.columns,focus.row,focus.column,selection,resultSheet,
    target,kind,scope,address,location.address,types,same,editable,snapshot,indirect]);
  useEffect(()=>{
    if (!query) return;
    const controller=new AbortController();
    const {signal}=controller;
    void specialSelection(query.context,query.options,signal).then(data=>{
      if (!signal.aborted) load({query,data});
    },e=>{
      if (!signal.aborted) load({query,error:e instanceof Error ? e.message : "定位失败，请重试。"});
    });
    return ()=>controller.abort();
  },[query]);
  const result=loaded?.query===query ? loaded : undefined;
  const data=result?.data;
  useLayoutEffect(()=>{
    if (!data?.areas.length || quick || remote) return;
    highlight({sheetId:active,keys:new Set(),areas:data.areas});
    return ()=>highlight(undefined);
  },[highlight,data,active,quick,remote]);
  function apply(ranges:GridRange[]) {if (sheet) {locator.apply(sheet.id,ranges);close();}}
  useEffect(()=>{
    if (!result) return;
    const enter=submitted===result.query || runOnce.current;
    runOnce.current=false;
    if (enter && result.data?.areas.length) apply(result.data.areas);
  },[result,submitted]);
  const selectionText=selection.slice(0,3).map(rangeRef).join("、")+(selection.length>3?" 等":"");
  const hint=snapshot ? "只选本表结果。可在公式追踪面板查看跨表关系。":tips[kind] ?? "仅选择可见且有查看权限的单元格。";
  return <div className="ss-locate">
    <div className="ss-locate__options" role="group" aria-label="定位条件">
      {conditions.map(k=><button type="button" key={k} aria-pressed={k===kind}
        onClick={()=>{choose(k);runOnce.current=false;}}>{kinds[k]}</button>)}
    </div>
    {kind!=="address" && !byFocus.includes(kind) && <label className="ss-locate__field">定位范围
      <Select size="sm" aria-label="定位范围" value={scope} onChange={e=>setScope(e.target.value as SpecialOptions["scope"])}>
        <option value="selection" disabled={!selection.length}>当前选区</option>
        <option value="used">{kind==="conditional" || kind==="validation" ? "当前工作表":"已用区域"}</option>
        <option value="custom">指定范围</option>
      </Select></label>}
    {target ? <label className="ss-locate__field">引用位置
      <input aria-label="引用位置" autoFocus className="ss__find-query" value={text} placeholder={kind==="address" ? "A1, C3:D8 或 明细!F:F" : "A1, C3:D8, F:F 或本表名称"}
        onKeyDown={event=>{
          if (event.key==="Enter" && !event.nativeEvent.isComposing) {
            event.preventDefault();
            if (data?.areas.length) apply(data.areas);
            else if (query && !result) submit(query);
          }
        }} onChange={e=>write(e.target.value)}/></label> :
      <small>{byFocus.includes(kind) ? "活动格 "+cellRef(focus.row,focus.column) :
        scope==="selection" ? selectionText : sheet?.name}</small>}
    {target && !!names.length && <div className="ss-locate__names">{names.map(n=>
      <button type="button" key={n.name} title={rangeRef(n.range)} onClick={()=>write(n.name)}>{n.name}</button>)}</div>}
    {(kind==="constants" || kind==="formulas") && <div className="ss__find-options">
      {allTypes.filter(t=>kind==="formulas" || t!=="error").map(t=><label key={t}>
        <input type="checkbox" checked={types.includes(t)}
          onChange={e=>check(e.target.checked ? [...types,t] : types.filter(v=>v!==t))}/>{typeNames[t]}</label>)}
    </div>}
    {(kind==="conditional" || kind==="validation") && <label>
      <input type="checkbox" checked={same} onChange={e=>setSame(e.target.checked)}/>与活动格共用规则</label>}
    {snapshot && <label><input type="checkbox" checked={indirect} onChange={e=>setIndirect(e.target.checked)}/>包含间接引用（最多 32 层）</label>}
    {!readonly && <label><input type="checkbox" checked={editable} onChange={e=>setEditable(e.target.checked)}/>仅选可编辑单元格</label>}
    <small>{hint}</small>
    <div className="ss-locate__summary" role="status">
      {remote && <span>目标工作表 · {sheet.name}</span>}
      {location.error || result?.error || (!query ? "可输入多个地址，用逗号分隔。" : !data ? "正在定位…" : !data.count ?
        "未找到符合条件的可见单元格" : <>
          <strong>{data.count.toLocaleString("zh-CN")} 个单元格 · {data.areas.length} 个区域</strong>
          <span>{data.preview.join("、")}{data.areas.length>4?"…":""}</span>
        </>)}
    </div>
    <div className="ss__find-actions"><button type="button" onClick={close}>取消</button>
      <button type="button" disabled={!data?.areas.length} onClick={()=>data && apply(data.areas)}>选中全部</button>
    </div>
  </div>;
}
