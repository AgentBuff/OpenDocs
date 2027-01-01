import { useLayoutEffect, useMemo, useRef, useState } from "react";
import type { GridRange, SheetLink, SpreadsheetModel, SpreadsheetNamedRange as Named } from "@open-office/schema/artifact";
import { rangeRef } from "@open-office/spreadsheet-ui";
import { matchingName, namedAddress, nameIssue, visibleNames } from "./namedRanges.js";
import "./spreadsheet-names.css";

export interface NamesProps {
  book: SpreadsheetModel;
  sheetId: string;
  selected?: GridRange;
  locate: (link: SheetLink) => void;
  save?: (before: Named | null, after: Named | null) => Promise<boolean>;
}

export function NameBox({book,sheetId,selected,save,label,manage,goTo}: NamesProps & {
  label:string; manage:()=>void; goTo:(address:string,signal:AbortSignal)=>Promise<void>;
}) {
  const [draft, setDraft] = useState<string>();
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const names = useMemo(() => visibleNames(book.metadata.namedRanges, sheetId), [book,sheetId]);
  const active = selected && names.find(n => n.sheetId === sheetId && rangeRef(n.range) === rangeRef(selected));
  const pending=useRef<AbortController | undefined>(undefined);
  useLayoutEffect(()=>()=>pending.current?.abort(),[]);
  function close() { pending.current?.abort(); setError(""); setDraft(undefined); }
  async function jump(text:string) {
    pending.current?.abort();
    const controller=new AbortController();
    pending.current=controller;
    try {
      await goTo(text,controller.signal);
      if (!controller.signal.aborted) {
        close();
        document.querySelector<HTMLElement>(".ss .ss-grid__viewport")?.focus({preventScroll:true});
      }
    } catch (e) {
      if (!controller.signal.aborted) setError(e instanceof Error ? e.message : "定位失败，请重试。");
    }
  }
  async function enter() {
    if (busy) return;
    const name = draft?.trim() ?? "";
    if (!name) return close();
    if (matchingName(names,name) || /[!$:,，、;]/.test(name) || /^[a-z]{1,4}\d+$/i.test(name)) return jump(name);
    if (!selected || !save) return setError("请输入地址或已有名称。");
    const issue = nameIssue(name,null,book.metadata.namedRanges);
    if (issue) return setError(issue);
    setBusy(true);
    try {
      if (await save(null,{sheetId,range:selected,name,scopeSheetId:null})) close();
      else setError("未保存，请检查同步状态和权限。");
    } finally { setBusy(false); }
  }
  return <div className="ss-name-box" onBlur={e=>{
    if (!busy && !e.currentTarget.contains(e.relatedTarget as Node | null)) close();
  }} onKeyDown={e=>{
    e.stopPropagation();
    if (!busy && e.key === "Escape") { e.preventDefault(); close(); }
  }}>
    {draft === undefined ?
      <button type="button" className="ss__formula-cell" aria-label="名称框" title="输入地址定位，或为选区命名"
        onClick={()=>setDraft(active?.name ?? label)}>{active?.name ?? label}</button> :
      <input aria-label="名称框" autoFocus value={draft} readOnly={busy} onFocus={e=>e.target.select()}
        onChange={e=>{pending.current?.abort();setDraft(e.target.value);setError("");}}
        onKeyDown={e=>{if(e.key==="Enter" && !e.nativeEvent.isComposing){e.preventDefault();void enter();}}}/>}
    <button type="button" disabled={busy} aria-label="打开名称管理器" title="名称管理器" onClick={()=>{close();manage();}}>▾</button>
    {draft !== undefined && <div className="ss-name-box__menu" onMouseDown={e=>e.preventDefault()}>
      {error && <div role="alert">{error}</div>}
      <p>{save && selected ? "输入新名称并回车，为当前选区命名" : "输入名称或地址定位"}</p>
      <p>定位示例　B2:D8、A:A、明细!C3</p>
      {names.map(n=><button type="button" key={n.name} disabled={busy} onClick={()=>void jump(n.name)}>
        <strong>{n.name}</strong><span>{n.sheetId!==sheetId && book.sheets.find(s=>s.id===n.sheetId)?.name+"!"}{rangeRef(n.range)}</span>
      </button>)}
    </div>}
  </div>;
}

export function NameManager({book,sheetId,selected,save,locate,close}: NamesProps & {close:()=>void}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [query,setQuery] = useState("");
  const [editing,setEditing] = useState<Named | null>();
  const [deleting,setDeleting] = useState<Named>();
  const [scope,setScope] = useState("");
  const [name,setName] = useState("");
  const [target,setTarget] = useState(sheetId);
  const [ref,setRef] = useState("");
  const [busy,setBusy] = useState(false);
  const [error,setError] = useState("");
  const names = book.metadata.namedRanges;
  const sheets = book.sheets.filter(s=>s.metadata.visibility==="visible");
  const sheetName = (id:string) => book.sheets.find(s=>s.id===id)?.name ?? "未知工作表";
  const scopeName = (n:Named) => n.scopeSheetId ? sheetName(n.scopeSheetId) : "工作簿";
  const shown = names.filter(n=>[n.name,scopeName(n),sheetName(n.sheetId),rangeRef(n.range)]
    .some(s=>s.toLowerCase().includes(query.trim().toLowerCase())));
  useLayoutEffect(()=>{
    const node=dialog.current!;
    node.showModal();
    return ()=>node.close();
  },[]);
  function edit(entry:Named | null) {
    setError("");
    setName(entry?.name ?? "");
    setScope(entry?.scopeSheetId ?? "");
    setTarget(entry?.sheetId ?? sheetId);
    setRef(entry ? rangeRef(entry.range) : selected ? rangeRef(selected) : "");
    setEditing(entry);
  }
  function cancel() {
    if (busy) return;
    if (editing===undefined && !deleting) return close();
    setEditing(undefined);
    setDeleting(undefined);
    setError("");
  }
  async function commit() {
    if (!save || busy) return;
    const before = deleting ?? editing ?? null;
    let next:Named|null=null;
    if (!deleting) {
      const issue=nameIssue(name.trim(),scope||null,names,before);
      if (issue) return setError(issue);
      const range=namedAddress(ref);
      if (!range) return setError("请输入有效地址，例如 B2 或 B2:D10。");
      next={name:name.trim(), scopeSheetId:scope||null, sheetId:target,range};
      if (before && before.name===next.name && before.sheetId===target && rangeRef(range)===rangeRef(before.range)) return cancel();
    }
    setBusy(true);
    try {
      if (await save(before,next)) close();
      else setError("未保存。请核对名称冲突、工作簿版本和编辑权限。");
    } finally { setBusy(false); }
  }
  return <dialog className="ss-names" ref={dialog} aria-label="名称管理器"
    onKeyDown={e=>e.stopPropagation()} onCancel={e=>{e.preventDefault();cancel();}}>
    <header><h2>{deleting ? "删除名称" : editing===undefined ? "名称管理器" : editing ? "编辑名称" : "新建名称"}</h2>
      <button type="button" aria-label="关闭名称管理器" disabled={busy} onClick={close}>×</button>
    </header>
    {editing===undefined && !deleting ? <>
      <div className="ss-names__tools">
        <input type="search" aria-label="搜索名称" placeholder="搜索名称、工作表或地址" value={query} onChange={e=>setQuery(e.target.value)}/>
        <button className="primary" disabled={!save} onClick={()=>edit(null)}>新建名称</button>
      </div>
      <section aria-label="已定义名称">
        {shown.map(n=>{
          const visible = sheets.some(s=>s.id===n.sheetId);
          return <article key={JSON.stringify([n.scopeSheetId,n.name])} aria-label={n.name+" · "+scopeName(n)}>
            <div><strong>{n.name}</strong> <small>{scopeName(n)}</small>
              <div>{sheetName(n.sheetId)}!{rangeRef(n.range)}</div></div>
            <button disabled={!visible} onClick={()=>{close();locate(n);}}>定位</button>
            <button disabled={!save || !visible} onClick={()=>edit(n)}>编辑</button>
            <button disabled={!save} onClick={()=>setDeleting(n)}>删除</button>
          </article>;
        })}
        {!shown.length && <p>{names.length ? "未找到匹配的名称。" : "选中连续区域后新建名称，即可在公式中引用。"}</p>}
      </section>
      <p>{save ? "同名时优先使用当前工作表的名称。" : "当前只能查看和定位名称。"}</p>
    </> : <form onSubmit={e=>{e.preventDefault();void commit();}}>
      {deleting ? <p>删除「{deleting.name}」后，引用该名称的公式会变为 #REF!。表内链接保留最后的地址，区域里的数据会保留。</p> : <>
        <label>名称<input autoFocus value={name} placeholder="例如 销售额" onChange={e=>setName(e.target.value)}/></label>
        <label>作用域<select value={scope} disabled={!!editing} onChange={e=>setScope(e.target.value)}>
          <option value="">工作簿</option>
          {book.sheets.map(s=><option key={s.id} value={s.id}>{s.name}</option>)}
        </select></label>
        <label>引用工作表<select value={target} onChange={e=>setTarget(e.target.value)}>
          {sheets.map(s=><option key={s.id} value={s.id}>{s.name}</option>)}
        </select></label>
        <label>引用区域<input value={ref} placeholder="B2:D10" onChange={e=>setRef(e.target.value)}/></label>
        {selected && <button type="button" onClick={()=>{setTarget(sheetId);setRef(rangeRef(selected));}}>使用当前选区</button>}
        <p>{editing ? "改名会同步更新引用该名称的公式。" : "工作簿名称可在各工作表直接使用，例如 =SUM(销售额)。"}</p>
      </>}
      {error && <div role="alert">{error}</div>}
      <footer><button type="button" disabled={busy} onClick={cancel}>取消</button>
        <button type="submit" className="primary" disabled={busy || !save}>{busy?"正在保存…":deleting?"确认删除":"保存"}</button>
      </footer>
    </form>}
  </dialog>;
}
