import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { Select } from "@open-office/ui";
import { cellRef, rangeRef } from "@open-office/spreadsheet-ui";
import type { SemanticCommandInput } from "@open-office/sdk";
import {
  replacementPlan, searchAreas, searchCells, searchPattern, type SearchHighlight, type SearchInput,
  type SearchMatch, type SearchMode, type SearchTarget,
} from "./spreadsheetSearch.js";

import { FindFormat, type FormatFilter } from "./FindFormat.js";
import { formatKey, formatLabels } from "./searchFormat.js";
import { cellAccess } from "./SpreadsheetProtection.js";

import { SpecialSelectionPanel, type Locator } from "./SpecialSelectionPanel.js";

type Tab = "find" | "replace" | "locate" | "visible";
type Scope = "sheet" | "book" | "selection" | "custom";
type Props = Omit<SearchInput,"mode"|"sheetId"> & {
  locator:Locator;
  sample?: {row:number;column:number} | null; canFormat?:boolean;
  active: string; saving?: boolean; tab: Tab; open(tab:Tab): void;
  onSelect(cell: SearchTarget): void;
  onReplace?(commands: SemanticCommandInput[]): Promise<boolean>;
  highlight(value?:SearchHighlight): void; onClose(): void;
};

export function useSpreadsheetFind(available: boolean, readonly = false) {
  const [tab,setTab] = useState<Tab>();
  const [matches,highlight] = useState<SearchHighlight>();
  const open = useCallback((requested:Tab) => {
    if (!available) return;
    setTab(readonly && requested==="replace" ? "find" : requested);
    document.querySelector<HTMLInputElement>(".ss__find-query")?.select();
  },[available,readonly]);
  useEffect(() => {
    const keydown = (event:KeyboardEvent) => {
      if (event.defaultPrevented || event.isComposing || document.querySelector("dialog[open]")) return;
      const target = event.target;
      if (target instanceof Element && !target.closest(".ss__find-replace") &&
        target.closest("input,textarea,select,[contenteditable=true],[role=dialog]")) return;
      const key = event.key.toLowerCase();
      const visible=event.altKey && !event.metaKey && !event.ctrlKey && !event.shiftKey &&
        (event.code==="Semicolon" || key===";") && target instanceof Element && !!target.closest(".ss-grid");
      if (event.altKey && !visible) return;
      const locate=!event.shiftKey && ((key==="g" && (event.ctrlKey || event.metaKey)) ||
        (key==="f5" && !event.ctrlKey && !event.metaKey));
      const find = (event.ctrlKey || event.metaKey) && key === "f";
      const replace = !readonly && (event.ctrlKey || (event.metaKey && event.shiftKey)) && key === "h";
      if (!available || (!find && !replace && !locate && !visible)) return;
      event.preventDefault();
      open(visible ? "visible" : locate ? "locate" : replace ? "replace" : "find");
    };
    window.addEventListener("keydown",keydown,true);
    return () => window.removeEventListener("keydown",keydown,true);
  },[open,readonly,available]);
  function onClose() {
    setTab(undefined);
    document.querySelector<HTMLElement>(".ss .ss-grid__viewport")?.focus({preventScroll:true});
  }
  return {tab,open,matches,highlight,onClose};
}

type Loaded = {input: SearchInput; list: SearchMatch[]; error?: string};
const empty: SearchMatch[] = [];
const address = (m: SearchMatch) => m.sheetName + "!" + cellRef(m.row,m.column);
const key = (m: SearchTarget) => m.row+":"+m.column;
const describe = (e:unknown) => e instanceof Error ? e.message : "无法完成查找，请重试。";
const pageSize = 6;

function snippet(text:string,pattern:ReturnType<typeof searchPattern>) {
  const hit=pattern.span(text);
  if (!hit) return text || "（空白）";
  const start=Math.max(0,hit.start-8);
  return <>{start>0 && "…"}{text.slice(start,hit.start)}<mark>{text.slice(hit.start,hit.end)}</mark>{text.slice(hit.end)}</>;
}

export function SpreadsheetFindPanel({
  model, revision, active, personal, policy, protection, project, zero, areas, saving, tab, open,
  onSelect, onReplace, highlight, onClose, sample, canFormat, locator,
}: Props) {
  const [search,setSearch] = useState("");
  const [replacement,setReplacement] = useState("");
  const [wildcards,setWildcards]=useState(false);
  const [byColumn,setByColumn]=useState(false);
  const [filter,setFilter]=useState<FormatFilter>({part:"fill"});
  const {source,part}=filter;
  const target=canFormat && tab==="replace" ? filter.target : undefined;
  const [matchCase,setMatchCase] = useState(false);
  const [exact,setExact] = useState(false);
  const [scope,setScope] = useState<Scope>("sheet");
  const [mode,setMode] = useState<SearchMode>("display");
  const [original,capture] = useState(()=>({id:active,areas}));
  const [customSheet,setCustomSheet] = useState(active);
  const [custom,setCustom] = useState(()=>areas?.map(rangeRef).join(", ") ?? "");
  const [current,select] = useState<SearchTarget>();
  const [notice,notify] = useState("");
  const [expanded,expand] = useState(false);
  const [page,setPage] = useState(0);
  const [submitting,submit] = useState(false);
  const [loaded,load] = useState<Loaded>();
  const [pending,confirm] = useState<{input:SearchInput; plan:ReturnType<typeof replacementPlan>}>();
  const panel = useRef<HTMLDivElement>(null);
  const [left, setLeft] = useState(false);
  const sheetId = scope==="book" ? undefined : scope==="selection" ? original.id : scope==="custom" ? customSheet : active;
  const ranges = useMemo(() => {
    try {
      return {areas:scope==="custom" ? searchAreas(custom) : scope==="selection" ? original.areas : undefined};
    } catch(e) { return {error:describe(e)}; }
  },[scope,custom,original]);
  const includeStyledBlanks=!!source && !search;
  const input = useMemo<SearchInput>(()=>({model,revision,policy,protection,zero,project,personal,sheetId,
    areas:ranges.areas,mode,byColumn,includeStyledBlanks}),
    [model,revision,policy,protection,zero,project,personal,sheetId,ranges,mode,byColumn,includeStyledBlanks]);
  const tooLong=search.length>32767;
  const locating=tab==="locate" || tab==="visible";
  const enabled = !locating && (!!search || !!source) && !ranges.error && !tooLong;
  useLayoutEffect(()=>{
    setFilter({part:"fill"});
    confirm(undefined);
  },[policy?.version,protection?.version,canFormat]);
  useEffect(()=>{
    if (!enabled) { load(undefined); return; }
    const controller = new AbortController();
    void searchCells(input,controller.signal).then(list=>{
      if (!controller.signal.aborted) load({input,list});
    }).catch(e=>{
      if (!controller.signal.aborted) load({input,list:[],error:describe(e)});
    });
    return ()=>controller.abort();
  },[enabled,input]);
  const data = enabled && loaded?.input===input ? loaded : undefined;
  const pattern = useMemo(()=>searchPattern(tooLong ? "" : search,matchCase,exact,wildcards),[search,matchCase,exact,wildcards,tooLong]);
  const matches = useMemo(()=>{
    const style=source && formatKey(source.style,part);
    return data?.list.filter(m=>(!search || pattern.test(m.text)) &&
      (!source || formatKey(m.original?.style,part)===style)) ?? empty;
  },[data,pattern,search,source,part]);
  const index = current ? matches.findIndex(m=>m.sheetId===current.sheetId && m.row===current.row && m.column===current.column) : -1;
  const selected = matches[index];
  const pageNumber = Math.min(page,Math.max(0,Math.ceil(matches.length/pageSize)-1));
  useLayoutEffect(()=>{
    if (locating) return;
    const keys = new Set(matches.filter(m=>m.sheetId===active).map(key));
    highlight(keys.size ? {sheetId:active,keys,current:selected?.sheetId===active ? key(selected) : undefined} : undefined);
    return ()=>highlight(undefined);
  },[matches,selected,active,highlight,locating]);
  useEffect(()=>{
    const node = panel.current;
    const container = node?.closest(".ss");
    if (!node || !container || selected?.sheetId !== active) return;
    // A distant match may mount after the grid scrolls to its new window.
    let frame = 0;
    function position() {
      const cell = container?.querySelector('.ss-grid__cell[data-search="current"]');
      if (!cell || !node || !container) return;
      const target = cell.getBoundingClientRect(), box = node.getBoundingClientRect();
      if (target.bottom <= box.top || target.top >= box.bottom || target.right <= box.left || target.left >= box.right) return;
      const bounds = container.getBoundingClientRect();
      setLeft(target.left + target.right > bounds.left + bounds.right);
    }
    const queue = () => {
      cancelAnimationFrame(frame);
      frame = requestAnimationFrame(position);
    };
    const resize = new ResizeObserver(queue);
    resize.observe(node);
    resize.observe(container);
    container.addEventListener("scroll",queue,true);
    queue();
    return ()=>{
      cancelAnimationFrame(frame);
      resize.disconnect();
      container.removeEventListener("scroll",queue,true);
    };
  },[active,selected,current]);
  useEffect(()=>{
    if (pending && pending.input !== input) {
      confirm(undefined);
      notify("表格或权限已更新，请重新核对匹配项。");
    }
  },[input,pending]);
  function reset() {
    confirm(undefined); select(undefined); setPage(0); notify("");
  }
  function locate(i:number) {
    const m=matches[i];
    if (!m) return;
    const point={sheetId:m.sheetId,row:m.row,column:m.column};
    select(point); setPage(Math.floor(i/pageSize)); onSelect(point);
    notify(""); confirm(undefined);
  }
  function navigate(step:number) {
    if (matches.length) locate(index<0 ? step>0 ? 0 : matches.length-1 : (index+step+matches.length)%matches.length);
  }
  async function apply(plan: ReturnType<typeof replacementPlan>) {
    if (saving || submitting || !onReplace) return;
    confirm(undefined); submit(true);
    try {
      if (await onReplace(plan.commands)) {
        notify("已替换 "+plan.count+" 个单元格");
        select(undefined); setPage(0);
      } else notify("未保存更改，请检查权限、版本和数据验证规则。");
    } catch(e) { notify(describe(e)); }
    finally { submit(false); }
  }
  function replace(all:boolean) {
    const targets = all ? matches : [selected ?? matches[0]];
    if (!matches.length || saving || submitting) return;
    try {
      const plan=replacementPlan(targets,pattern,search ? replacement : "",target && {part,style:target.style});
      if (plan.count>1 || mode==="formula" || wildcards || target) {
        notify(""); confirm({input,plan});
      } else void apply(plan);
    } catch(e) {notify(describe(e));}
  }
  const busy=!!saving || submitting;
  const cannotReplace=busy || !matches.length || (!search && !target);
  const status=(tooLong && "查找内容最多 32767 个字符") || ranges.error || data?.error || notice || (!enabled ? "查找可见单元格，不含隐藏行列和筛除行" :
    !data ? "正在查找…" : !matches.length ? (source ? "没有找到匹配的单元格":"没有找到匹配的文本") :
    (index>=0 ? (index+1)+" / " : "共 ")+matches.length+" 个匹配"+(selected ? " · "+address(selected) : ""));
  return <div ref={panel} style={left ? {left:20,right:"auto"} : undefined} className="ss__find-replace" role="dialog" aria-label={onReplace?"查找替换":"查找"} onKeyDown={event=>{
    event.stopPropagation();
    if (event.nativeEvent.isComposing || event.defaultPrevented) return;
    if (event.key==="Escape") { if (pending) confirm(undefined); else onClose(); }
    if (!locating && event.key==="Enter" && event.target instanceof HTMLInputElement && event.target.type!=="checkbox") {
      event.preventDefault(); navigate(event.shiftKey ? -1 : 1);
    }
  }}>
    <div className="ss__find-heading"><div role="tablist" aria-label="查找与替换">
      <button type="button" role="tab" aria-selected={tab==="find"} onClick={()=>{open("find");confirm(undefined);}}>查找</button>
      {onReplace && <button type="button" role="tab" aria-selected={tab==="replace"} onClick={()=>open("replace")}>替换</button>}
      <button type="button" role="tab" aria-selected={locating} onClick={()=>{open("locate");confirm(undefined);}}>定位条件</button>
    </div><button type="button" aria-label={onReplace?"关闭查找替换":"关闭查找"} onClick={onClose}>×</button></div>
    {locating && <SpecialSelectionPanel key={active+tab} locator={locator} model={model} revision={revision}
      active={active} policy={policy} protection={protection} project={project} personal={personal} areas={areas}
      quick={tab==="visible"} highlight={highlight} readonly={!onReplace} close={onClose}/>}
    {!locating && <>
    <label>查找内容<input className="ss__find-query" autoFocus value={search} placeholder="输入查找内容" onChange={e=>{setSearch(e.target.value);reset();}}/></label>
    {onReplace && tab==="replace" && <label>替换为<input disabled={includeStyledBlanks} value={includeStyledBlanks ? "" : replacement} placeholder={target ? "留空只改格式" : includeStyledBlanks ? "请先取替换格式" : "输入替换内容"} onChange={e=>{setReplacement(e.target.value);confirm(undefined);notify("");}}/></label>}
    <label>搜索范围<Select size="sm" aria-label="搜索范围" value={scope} onChange={e=>{
      const next=e.target.value as Scope;
      if (next==="custom" && active!==customSheet) { setCustomSheet(active); setCustom(areas?.map(rangeRef).join(", ") ?? ""); }
      setScope(next); reset();
    }}>
      <option value="sheet">当前工作表</option>
      <option value="book">全部工作表</option>
      <option value="selection" disabled={!original.areas?.length}>选定区域</option>
      <option value="custom">指定范围</option>
    </Select></label>
    {(scope==="selection" || scope==="custom") && <div className="ss__find-range">
      <small>{model.sheets.find(s=>s.id===sheetId)?.name}</small>
      {scope==="custom" ? <input aria-label="查找范围地址" value={custom} placeholder="A1:C9, E:E" onChange={e=>{setCustom(e.target.value);reset();}}/> :
        <span>{original.areas?.map(rangeRef).join("、")}</span>}
      <button type="button" disabled={!areas?.length} onClick={()=>{
        if (scope==="selection") capture({id:active,areas});
        else { setCustomSheet(active); setCustom(areas?.map(rangeRef).join(", ") ?? ""); }
        reset();
      }}>使用当前选区</button>
    </div>}
    <label>查找对象<Select size="sm" aria-label="查找对象" value={mode} onChange={e=>{setMode(e.target.value as SearchMode);reset();}}>
      <option value="display">显示值（含公式结果）</option>
      <option value="value">单元格原值</option>
      <option value="formula">公式</option>
    </Select></label>
    <div className="ss__find-options">
      <label><input type="checkbox" checked={matchCase} onChange={e=>{setMatchCase(e.target.checked);reset();}}/>区分大小写</label>
      <label><input type="checkbox" checked={exact} onChange={e=>{setExact(e.target.checked);reset();}}/>单元格完全匹配</label>
      <label><input type="checkbox" checked={wildcards} onChange={e=>{setWildcards(e.target.checked);reset();}}/>使用通配符</label>
      <label><input type="checkbox" checked={byColumn} onChange={e=>{setByColumn(e.target.checked);reset();}}/>按列查找</label>
    </div>
    {wildcards && <small>* 任意长度　? 单个字符　~ 转义，如 ~* 查找星号</small>}
    <FindFormat sheet={model.sheets.find(s=>s.id===active)}
      point={sample && cellAccess(policy,active,sample.row,sample.column)!=="hidden" ? sample : undefined}
      filter={filter} replace={!!onReplace && !!canFormat && tab==="replace"} change={next=>{setFilter(next);reset();}}/>
    <div className="ss__find-notice" role="status">{status}</div>
    {pending && pending.input===input && tab==="replace" ? <div className="ss__find-confirm">
      <b>将替换 {pending.plan.count} 个单元格</b>
      <div>{pending.plan.first.address}　{pending.plan.onlyFormat ? "保留内容" :
        pending.plan.first.before+" → "+(pending.plan.first.after || "（清空）")}
        {target && " · "+formatLabels[part]+"取自 "+target.address}</div>
      <div className="ss__find-actions"><button onClick={()=>confirm(undefined)}>取消</button>
        <button disabled={busy} onClick={()=>void apply(pending.plan)}>确认替换</button></div>
    </div> : <div className="ss__find-actions">
      <button type="button" disabled={!matches.length} onClick={()=>navigate(-1)}>上一个</button>
      <button type="button" disabled={!matches.length} onClick={()=>navigate(1)}>下一个</button>
      {onReplace && tab==="replace" && <>
        <button type="button" disabled={cannotReplace} onClick={()=>replace(false)}>替换</button>
        <button type="button" disabled={cannotReplace} onClick={()=>replace(true)}>全部替换</button>
      </>}
    </div>}
    {!!matches.length && <div className="ss__find-results">
      <button type="button" aria-label={expanded?"收起结果":"查看全部结果"} aria-expanded={expanded} onClick={()=>expand(!expanded)}>{expanded?"收起结果":"查看全部结果"}</button>
      {expanded && <>
        {matches.slice(pageNumber*pageSize,(pageNumber+1)*pageSize).map((m,i)=>
          <button type="button" className="ss__find-hit" key={m.sheetId+":"+key(m)} onClick={()=>locate(pageNumber*pageSize+i)}
            aria-current={m===selected} title={address(m)+"  "+m.text}>
            <span>{address(m)}</span><span>{snippet(m.text,pattern)}</span>
          </button>)}
        {matches.length>pageSize && <div className="ss__find-actions"><button disabled={pageNumber===0} onClick={()=>setPage(pageNumber-1)}>上一页</button>
          {pageNumber+1} / {Math.ceil(matches.length/pageSize)}
          <button disabled={(pageNumber+1)*pageSize>=matches.length} onClick={()=>setPage(pageNumber+1)}>下一页</button></div>}
      </>}
    </div>}
    </>}
  </div>;
}
