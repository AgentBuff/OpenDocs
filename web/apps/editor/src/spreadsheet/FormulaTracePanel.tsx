import { useMemo, useState } from "react";
import type { GridRange, SpreadsheetModel } from "@open-office/schema/artifact";
import { atPoint, traceLabel, type TracePoint, type useFormulaTrace } from "./formulaTrace.js";
import "./formula-trace.css";

type Props={
  trace:ReturnType<typeof useFormulaTrace>;
  book:SpreadsheetModel;
  active:TracePoint;
  locate(sheetId:string,area:GridRange):void;
  disabled:boolean;
};
export function FormulaTracePanel({trace,book,active,locate,disabled}:Props) {
  const {request,result,step,start,close,selected,select,error}=trace;
  const [filter,setFilter]=useState("");
  const [limit,show]=useState(60);
  const sheets=useMemo(()=>new Map(book.sheets.map(s=>[s.id,s.name])),[book]);
  const formulas=useMemo(()=>{
    const map=new Map<string,string>();
    for (const s of book.sheets) for (const c of s.cells)
      if (c.formula) map.set(s.id+":"+c.row+":"+c.column,c.formula);
    return map;
  },[book]);
  if (!request) return null;
  const {root,downstream,depth}=request;
  const name=(id:string,range:GridRange)=>sheets.get(id)+"!"+traceLabel(range);
  const get=(p:TracePoint)=>formulas.get(p.sheetId+":"+p.row+":"+p.column);
  const home=name(root.sheetId,atPoint(root));
  const rows=result?.arrows.map((a,i)=>({a,i,source:name(a.sheetId,a.source),
    dest:name(a.formula.sheetId,atPoint(a.formula)),formula:get(a.formula)})) ?? [];
  const filtered=rows.filter(r=>[r.source,r.dest,r.formula].some(s=>s?.toLowerCase().includes(filter.trim().toLowerCase())));
  const direction=downstream ? "从属":"引用";
  const restart=active.sheetId!==root.sheetId || active.row!==root.row || active.column!==root.column;
  return <aside className="ss-trace" aria-label="公式追踪" onKeyDown={e=>{
    if (e.key==="Escape") close();
    e.stopPropagation();
  }}>
    <header><strong>公式追踪</strong><button type="button" aria-label="移去所有追踪箭头" title="移去所有追踪箭头" onClick={close}>×</button></header>
    <div className="ss-trace__tabs">
      {[false,true].map(d=><button type="button" key={String(d)} disabled={disabled}
        aria-pressed={d===downstream} onClick={()=>{if(d!==downstream) start(root,d);}}>
        {d ? "从属单元格":"引用单元格"}</button>)}
    </div>
    <div className="ss-trace__root">
      <button type="button" title={home} disabled={disabled} onClick={()=>{select(undefined);locate(root.sheetId,atPoint(root));}}>
        <span>起点</span> {home}</button>
      {get(root) && <code title={get(root)}>{get(root)}</code>}
      {restart && <button type="button" disabled={disabled} onClick={()=>start(active,downstream)}>从 {name(active.sheetId,atPoint(active))} 重新追踪</button>}
    </div>
    <div className="ss-trace__steps">
      <button type="button" disabled={depth<=1 || disabled} onClick={()=>step(-1)}>收起一级</button>
      <span>第 {depth} 层</span>
      <button type="button" disabled={!result?.more || depth>=32 || disabled} onClick={()=>step(1)}>展开一级</button>
    </div>
    <div role="status">
      {error ?? (!result ? "正在分析公式…" : !rows.length ? "没有可追踪的"+direction+"单元格" :
        rows.length+" 条"+direction+"关系")}
      {selected!==undefined && <button type="button" onClick={()=>select(undefined)}>显示全部箭头</button>}
    </div>
    {rows.length>10 && <input aria-label="筛选追踪结果" placeholder="搜索工作表、地址或公式" value={filter}
      onChange={e=>{setFilter(e.target.value);show(60);}}/>}
    <div className="ss-trace__list">
      {result?.cyclic && <p className="is-warning">检测到循环引用，请检查相互依赖的公式。</p>}
      {result?.hidden && <p>未显示隐藏工作表中的引用。</p>}
      {result?.dynamic && <p>动态引用按当前工作簿内容解析。</p>}
      {result?.external && <p>只追踪本工作簿内的地址。</p>}
      {result?.more && depth===32 && <p>已到 32 层上限，可从当前格重新追踪。</p>}
      {!filtered.length && rows.length>0 && <p>没有匹配的地址或公式。</p>}
      {filtered.slice(0,limit).map(({a,i,source,dest,formula},j)=><div key={i}>
        {filtered[j-1]?.a.level!==a.level && <h4>第 {a.level} 层</h4>}
        <div className="ss-trace__row" data-current={selected===i || undefined}>
          <div>
            <button type="button" title={source} disabled={disabled} onClick={()=>{select(i);locate(a.sheetId,a.source);}}>{source}</button>
            <span aria-hidden="true">→</span>
            <button type="button" title={dest} disabled={disabled} onClick={()=>{select(i);locate(a.formula.sheetId,atPoint(a.formula));}}>{dest}</button>
          </div>
          <button type="button" className="ss-trace__expr" title={formula} aria-pressed={selected===i}
            onClick={()=>select(i===selected ? undefined:i)}>{formula}</button>
        </div>
      </div>)}
      {filtered.length>limit && <button type="button" onClick={()=>show(n=>n+60)}>显示更多</button>}
    </div>
    <footer>{rows.length ? "双击空白格上的箭头或点击地址跳转。点击公式单独查看箭头。":"选择单元格后，可切换追踪方向。"}虚线表示跨表引用。</footer>
  </aside>;
}
