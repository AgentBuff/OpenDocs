import { useEffect, useLayoutEffect, useRef, useState } from "react";
import { cellRef } from "@open-office/spreadsheet-ui";
import type { CellModel } from "@open-office/schema/artifact";
import { ApiRequestError } from "../api.js";
import {
  actionNames, readCellHistory, sameInput,
  type CellChange, type CellInput, type HistoryAddress, type HistoryPage,
} from "./cellHistory.js";
import "./cell-history.css";

type Props = {
  id:string;
  address:HistoryAddress;
  sheetName:string;
  revision:number;
  current?:CellModel;
  restore?:(value:CellInput)=>Promise<boolean>;
  close:()=>void;
};

function InputText({input}:{input:CellInput}) {
  if (input.type==="blank") return <em>空白</em>;
  const kind=input.type==="formula" ? "公式" : typeof input.value==="string" ? "文本" :
    typeof input.value==="number" ? "数值" : "逻辑值";
  return <><small>{kind}</small><code dir="auto">{typeof input.value==="boolean" ?
    (input.value ? "TRUE" : "FALSE") : input.value==="" ? '""' : input.value}</code></>;
}

function displayTime(raw:string) {
  return new Date(raw).toLocaleString("zh-CN",{hour12:false,year:"numeric",month:"2-digit",day:"2-digit",hour:"2-digit",minute:"2-digit",second:"2-digit"});
}

export function CellHistoryDialog({id,address,sheetName,revision,current,restore,close}:Props) {
  const dialog=useRef<HTMLDialogElement>(null);
  const controller=useRef<AbortController | null>(null);
  const [page,setPage]=useState<HistoryPage>();
  const [loading,setLoading]=useState(false);
  const [error,setError]=useState("");
  const [saving,setSaving]=useState(false);
  const [pick,setPick]=useState<{value:CellInput; label:string}>();
  const ref=cellRef(address.row,address.column);
  const {sheetId,row,column}=address;
  useLayoutEffect(()=>{
    const node=dialog.current!;
    node.showModal();
    return ()=>node.close();
  },[]);

  async function load(through:number) {
    controller.current?.abort();
    const request=new AbortController();
    controller.current=request;
    setLoading(true);
    setError("");
    try {
      const data=await readCellHistory(id,{sheetId,row,column},revision,through,request.signal);
      if(!request.signal.aborted) setPage(prev=>({...data,changes:[...(prev?.changes ?? []),...data.changes]}));
    } catch(err) {
      if (request.signal.aborted) return;
      const status=err instanceof ApiRequestError ? err.status : 0;
      if (status===403 || status===404 || status===409) setPage(undefined);
      setError(status===403 || status===404 ? "当前无法访问此单元格的编辑记录。" :
        status===409 ? "工作簿已更新，请关闭后重新选择单元格。" : "读取记录失败，请检查网络后重试。");
    } finally {
      if (!request.signal.aborted) setLoading(false);
    }
  }
  useEffect(()=>{
    setPage(undefined);
    void load(revision);
    return ()=>controller.current?.abort();
  },[id,sheetId,row,column,revision]);

  async function confirmRestore() {
    if (!pick || !restore || saving) return;
    setSaving(true);
    setError("");
    try {
      if (await restore(pick.value)) { close(); return; }
    } catch { /* The session reports server validation and permission errors. */ }
    setSaving(false);
    setError("恢复未获确认，请核对同步状态、填写权限和数据验证规则。");
  }

  function entry(change:CellChange,input:CellInput,prior:boolean) {
    const title=prior ? "修改前" : "修改后";
    const label="版本 "+change.version+" "+title;
    const same=sameInput(current,input);
    const widgetMismatch=current?.attrs.widget==="checkbox" && input.type!=="blank" &&
      !(input.type==="literal" && typeof input.value==="boolean");
    return <div className="ss-cell-log__value">
      <span>{title}</span>
      <div><InputText input={input}/></div>
      {same ? <span>当前内容</span> : restore && !widgetMismatch &&
        <button type="button" aria-label={"恢复"+label} disabled={loading}
          onClick={()=>{setError("");setPick({value:input,label});}}>恢复</button>}
    </div>;
  }

  return <dialog className="ss-cell-log" ref={dialog} aria-label={ref+" 编辑记录"}
    onKeyDown={e=>e.stopPropagation()} onCancel={e=>{
      e.preventDefault();
      if(saving) return;
      if(pick) { setPick(undefined); setError(""); } else close();
    }}>
    <header>
      <h2>{ref} · 编辑记录</h2>
      <button type="button" aria-label="关闭编辑记录" disabled={saving} onClick={close}>×</button>
    </header>
    <p className="ss-cell-log__address">{sheetName} · 按单元格地址追溯，排序或插删行列后可能对应不同记录。</p>
    {pick ? <section className="ss-cell-log__confirm">
      <h3>将 {ref} 恢复为{pick.label}的内容？</h3>
      <div><InputText input={pick.value}/></div>
      <p>只替换这一格的内容，保留当前格式和批注。恢复后会生成新版本。</p>
      {pick.value.type==="formula" && <p>公式将按当前工作簿重新计算，结果可能与当时不同。</p>}
      <footer>
        <button type="button" autoFocus disabled={saving} onClick={()=>{setPick(undefined);setError("");}}>取消</button>
        <button type="button" disabled={saving} onClick={()=>void confirmRestore()}>{saving ? "正在恢复…" : "确认恢复"}</button>
      </footer>
    </section> : <>
      <section className="ss-cell-log__list" aria-label="历史内容" aria-busy={loading}>
        {page?.changes.map(change=><article key={change.version} aria-label={"版本 "+change.version}>
          <div className="ss-cell-log__by">
            <strong>{change.authorId ?? "未记录作者"}</strong>
            <span>{actionNames[change.action]} · 版本 {change.version}</span>
            <time dateTime={change.createdAt}>{displayTime(change.createdAt)}</time>
          </div>
          {change.before && entry(change,change.before,true)}
          {entry(change,change.after,false)}
        </article>)}
        {!loading && page && !page.changes.length &&
          <p role="status">{page.nextThrough ? "这一批版本没有内容变化，可继续查看更早记录。" : "没有找到此单元格的内容变更。"}</p>}
        {loading && <p role="status">正在读取编辑记录…</p>}
      </section>
      <footer>
        <span>仅记录输入的值和公式</span>
        {!loading && (page?.nextThrough || !page && error)
          ? <button type="button" onClick={()=>void load(page?.nextThrough ?? revision)}>{error ? "重新读取" : "查看更早记录"}</button>
          : page && !loading && <span>已到最早版本</span>}
      </footer>
    </>}
    {error && <p role="alert">{error}</p>}
  </dialog>;
}
