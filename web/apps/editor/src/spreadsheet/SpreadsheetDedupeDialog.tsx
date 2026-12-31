import { useLayoutEffect, useMemo, useRef, useState } from "react";
import type { GridRange, SheetModel } from "@open-office/schema/artifact";
import { columnToLetters, rangeRef } from "@open-office/spreadsheet-ui";
import { buildRemoveDuplicatesCommands, resolveCellScalar, resolveDuplicatesScope } from "./spreadsheetDataTools.js";
import { useDataPreview } from "./useDataPreview.js";
import type { ProjectWindow } from "./spreadsheetFilterView.js";
import "./spreadsheet-split.css";

export type DuplicatePlan = ReturnType<typeof buildRemoveDuplicatesCommands>;

export function RemoveDuplicatesDialog({range,sheet,busy,project,revision,save,close}:{
  range: GridRange;
  sheet: SheetModel;
  busy: boolean;
  project: ProjectWindow;
  revision: number;
  save: (plan: DuplicatePlan)=>Promise<boolean>;
  close: ()=>void;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  const {computed,loadingError}=useDataPreview(sheet,project,revision);
  const [header,setHeader]=useState(true);
  const [options,configure]=useState({keepLast:false,ignoreCase:false,trim:true});
  const [query,search]=useState("");
  const [offset,showPage]=useState(0);
  const [posting,post]=useState(false);
  const [error,notify]=useState("");
  const locked=busy || posting;
  const cells=useMemo(()=>new Map(sheet.cells.map(c=>[c.row+":"+c.column,c])),[sheet]);
  const effectiveRange=useMemo(
    ()=>resolveDuplicatesScope(range,sheet.cells,sheet.metadata.autoFilter?.range),
    [range,sheet],
  );
  const columns=useMemo(
    ()=>Array.from({length:effectiveRange.endColumn-effectiveRange.startColumn+1},(_,i)=>effectiveRange.startColumn+i),
    [effectiveRange],
  );
  const [keys,select]=useState(()=>new Set(columns));
  const preview=useMemo(()=>{
    if (!computed || !keys.size) return;
    try {
      return {plan:buildRemoveDuplicatesCommands(sheet.id,cells,computed,effectiveRange,[...keys],header,options)};
    } catch (reason) { return {error:(reason as Error).message}; }
  },[sheet,cells,computed,effectiveRange,keys,header,options]);
  const plan=preview?.plan;
  const start=plan && offset<plan.removedCount ? offset : 0;
  const issue=loadingError || preview?.error || error;
  const label=(column:number)=>{
    const key=effectiveRange.startRow+":"+column;
    const cell=cells.get(key);
    const title=header && (!cell?.formula || computed?.has(key)) ? resolveCellScalar(cell,computed?.get(key)) : null;
    return columnToLetters(column)+" 列"+(title!=null ? " · "+title : "");
  };
  const filtered=query ? columns.filter(c=>label(c).toLowerCase().includes(query.toLowerCase())) : columns;
  useLayoutEffect(()=>{
    const node=dialog.current!;
    node.showModal();
    return ()=>node.close();
  },[]);
  return <dialog ref={dialog} className="ss-split ss-dedupe" aria-label="删除重复项"
    onCancel={e=>{e.preventDefault();if(!locked)close();}} onKeyDown={e=>e.stopPropagation()}>
    <form onSubmit={async event=>{
      event.preventDefault();
      if (!plan?.removedCount || locked) return;
      post(true);
      try {
        if (await save(plan)) close();
        else notify("未删除重复行，请核对数据验证和最新工作表。");
      } finally { post(false); }
    }}>
      <header><strong>删除重复项</strong><button type="button" aria-label="关闭删除重复项" disabled={locked} onClick={close}>×</button></header>
      <fieldset disabled={locked} onChange={()=>{notify("");showPage(0);}}>
        <div className="ss-split__row"><strong>{rangeRef(effectiveRange)}</strong>
          <label><input type="checkbox" checked={header} onChange={e=>setHeader(e.target.checked)} />首行包含列标题</label>
          <label>重复时<select value={options.keepLast?"last":"first"} onChange={e=>configure({...options,keepLast:e.target.value==="last"})}>
            <option value="first">保留第一条</option><option value="last">保留最后一条</option>
          </select></label>
        </div>
        <div className="ss-split__row">
          <strong>判重列（{keys.size}/{columns.length}）</strong>
          <button type="button" onClick={()=>select(new Set(columns))}>全选</button>
          <button type="button" onClick={()=>select(new Set())}>清空选择</button>
          {columns.length>6 && <input type="text" aria-label="搜索判重列" placeholder="搜索列" value={query} onChange={e=>search(e.target.value)}/>}
        </div>
        <div className="ss-dedupe__columns">
          {filtered.map(col=><label key={col}>
            <input type="checkbox" checked={keys.has(col)} onChange={e=>{
              const next=new Set(keys);
              if (e.target.checked) next.add(col); else next.delete(col);
              select(next);
            }}/>
            <span title={label(col)}>{label(col)}</span>
          </label>)}
          {!filtered.length && <span>未找到列</span>}
        </div>
        <div className="ss-split__row">
          <label><input type="checkbox" checked={options.trim} onChange={e=>configure({...options,trim:e.target.checked})}/>忽略首尾空格</label>
          <label><input type="checkbox" checked={options.ignoreCase} onChange={e=>configure({...options,ignoreCase:e.target.checked})}/>忽略大小写</label>
        </div>
        {issue && <p role="alert">{issue}</p>}
        {!issue && <div role="status">{!computed ? "正在计算…" : !keys.size ? "请选择用于判重的列" :
          plan?.removedCount ? "将删除 "+plan.removedCount+" 行重复数据" : "未检测到重复数据行"}</div>}
        {!!plan?.removedCount && <div className="ss-dedupe__preview">
          {plan.duplicates.slice(start,start+10).map(({kept,removed})=><div key={removed}>删除第 {removed+1} 行，保留第 {kept+1} 行</div>)}
        </div>}
        {plan && plan.removedCount>10 && <div className="ss-split__row">
          <button type="button" disabled={!start} onClick={()=>showPage(start-10)}>上一页</button>
          <span>{start+1}–{Math.min(start+10,plan.removedCount)} / {plan.removedCount} 行</span>
          <button type="button" disabled={start+10>=plan.removedCount} onClick={()=>showPage(start+10)}>下一页</button>
        </div>}
        <span className="ss-split__muted">判重列全空的记录保留。仅选区内的数据和格式上移，批注和选区外的内容留在原处。</span>
      </fieldset>
      <footer>
        <button type="button" className="ss-btn" disabled={locked} onClick={close}>取消</button>
        <button type="submit" className="ss-btn ss-btn--primary" disabled={locked || !plan?.removedCount}>删除重复行</button>
      </footer>
    </form>
  </dialog>;
}
