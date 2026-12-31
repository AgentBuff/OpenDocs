import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { GridRange, SheetModel } from "@open-office/schema/artifact";
import { cellRef, columnToLetters, rangeRef } from "@open-office/spreadsheet-ui";
import { useDataPreview } from "./useDataPreview.js";
import type { ProjectWindow } from "./spreadsheetFilterView.js";
import {
  choices, delimiters, initialSplit, planSplit, sourceRows, splitRecords, splitValue,
  type Format, type SplitAccess, type SplitOptions, type SplitPlan,
} from "./spreadsheetSplit.js";
import "./spreadsheet-split.css";

type Props = {
  sheet: SheetModel;
  selection: GridRange;
  project: ProjectWindow;
  revision: number;
  access: SplitAccess;
  busy: boolean;
  save: (plan: SplitPlan) => Promise<boolean>;
  close: () => void;
};
const pageSize = 6;
const columnsPerPage = 8;
function attempt<T>(fn: () => T) {
  try { return { data: fn() }; }
  catch (e) { return { error: (e as Error).message }; }
}

export function SplitColumnDialog({sheet,selection,project,revision,access,busy,save,close}:Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [column, chooseColumn] = useState(selection.startColumn);
  const [options, configure] = useState(initialSplit);
  const [formats, setFormats] = useState<Format[]>([]);
  const [dest, setDest] = useState(cellRef(selection.startRow,column));
  const [page, go] = useState(0);
  const [offset, pan] = useState(0);
  const [confirmed, confirm] = useState(false);
  const [message, notify] = useState("");
  const [submitting, post] = useState(false);
  const {computed,loadingError} = useDataPreview(sheet,project,revision);
  const locked = busy || submitting;
  const range = useMemo(()=>({...selection,startColumn:column,endColumn:column}),[column,selection]);

  useLayoutEffect(()=>{
    const node = dialog.current!;
    node.showModal();
    return ()=>node.close();
  },[]);
  useEffect(()=>{ confirm(false); },[computed]);

  const source = useMemo(()=>computed ? sourceRows(sheet,range,computed) : [],[sheet,range,computed]);
  const split = useMemo(()=>attempt(()=>{
    if (!source.length) throw Error("这一列没有可拆分的文本，请选择其他列。");
    return splitRecords(source,options);
  }),[source,options]);
  const result = useMemo(()=>computed && split.data ? attempt(()=>planSplit({
    sheet,range,access,computed,destination:dest,records:split.data!.records,formats,
  })) : undefined,[sheet,range,access,computed,dest,split,formats]);
  const plan = result?.data;
  const splitData = split.data;
  const error = loadingError || (computed ? split.error || result?.error || message : "");
  const needsConfirmation = !!plan?.overwrites;
  const reset = () => { confirm(false); notify(""); };
  const update = (patch: Partial<SplitOptions>) => {
    reset(); go(0); pan(0); setFormats([]); configure({...options,...patch});
  };
  const manual = options.mode === "manual";
  const fixed = options.mode === "fixed";
  const records = splitData?.records ?? [];
  const width = splitData?.width ?? 0;
  const cols = Array.from({length:Math.min(columnsPerPage,Math.max(0,width-offset))},(_,i)=>i+offset);
  const visible = records.slice(page,page+pageSize);
  const output = new Map(plan?.rows.map(r=>[r.source.row,r]));
  const skip = formats.flatMap((mode,i)=>mode==="skip"?[i]:[]);
  const changed = selection.endColumn !== selection.startColumn;

  return <dialog className="ss-split" aria-label="分列" ref={dialog}
    onCancel={e=>{e.preventDefault(); if (!locked) close();}} onKeyDown={e=>e.stopPropagation()}>
    <form onSubmit={async e=>{
      e.preventDefault();
      if (!plan || locked || (needsConfirmation && !confirmed)) return;
      post(true);
      try {
        if (await save(plan)) close();
        else { confirm(false); notify("未完成分列，请核对数据验证、可编辑范围与工作表版本。"); }
      } catch (error) { confirm(false); notify((error as Error).message); }
      finally { post(false); }
    }}>
      <header><strong>智能分列</strong><button type="button" disabled={locked} aria-label="关闭分列" onClick={close}>×</button></header>
      <fieldset disabled={locked}>
        <div className="ss-split__row">
          <label>原数据 {changed ? <select aria-label="来源列" value={column} onChange={e=>{
            const next = +e.target.value;
            if (dest === cellRef(range.startRow,column)) setDest(cellRef(range.startRow,next));
            chooseColumn(next); update({});
          }}>
            {Array.from({length:selection.endColumn-selection.startColumn+1},(_,i)=>{
              const n=selection.startColumn+i;
              return <option key={n} value={n}>{columnToLetters(n)} 列</option>;
            })}
          </select> : <b>{rangeRef(range)}</b>}</label>
          <label>输出到 <input type="text" value={dest} aria-label="输出起始单元格" placeholder="例如 C2"
            onChange={e=>{reset(); setDest(e.target.value);}} /></label>
          <span className="ss-split__muted">{plan && "写入范围 " + rangeRef(plan.extent)}</span>
        </div>
        <div className="ss-split__modes" role="group" aria-label="分列方式">
          {(["auto","manual","fixed"] as const).map((mode,i)=>
            <button key={mode} type="button" aria-pressed={options.mode===mode} onClick={()=>update({mode})}>
              {["自动识别","指定分隔符","固定位置"][i]}
            </button>)}
          {splitData?.detected && <span>已识别{delimiters[splitData.detected][0]}</span>}
        </div>
        {manual && <div className="ss-split__row">
          {choices.map(key=><label key={key}>
            <input type="checkbox" checked={options.selected.includes(key)}
              onChange={e=>update({selected:e.target.checked ? [...options.selected,key] : options.selected.filter(k=>k!==key)})} />
            {delimiters[key][0]}
          </label>)}
          <label>自定义<input type="text" maxLength={48} placeholder="如 ::" value={options.custom}
            onChange={e=>update({custom:e.target.value})} /></label>
        </div>}
        {fixed && <label>在第几个字符后断开<input type="text" value={options.breaks} placeholder="如 3,6"
          onChange={e=>update({breaks:e.target.value})} /></label>}
        <div className="ss-split__row">
          <label><input type="checkbox" checked={options.trim} onChange={e=>update({trim:e.target.checked})}/>去掉首尾空格</label>
          {!fixed && <>
            <label><input type="checkbox" checked={options.combine} onChange={e=>update({combine:e.target.checked})}/>合并连续分隔符</label>
            <label><input type="checkbox" checked={options.quotes} onChange={e=>update({quotes:e.target.checked})}/>识别双引号</label>
          </>}
        </div>
        {!computed && !loadingError && <div role="status">正在计算原数据…</div>}
        {splitData && <section>
          <div className="ss-split__row">
            <strong>拆分预览</strong><span>{records.length} 行，最多 {width} 列</span>
            <span className="ss-split__muted">空行和未拆分行保持原样</span>
          </div>
          <div className="ss-split__scroll">
            <table aria-label="拆分预览">
              <thead><tr><th>原文</th>{cols.map(i=><th key={i}>
                {plan && formats[i]!=="skip" ? columnToLetters(plan.extent.startColumn+i-skip.filter(n=>n<i).length) : "第 "+(i+1)+" 项"}
                <select aria-label={"第 "+(i+1)+" 项格式"} value={formats[i] ?? "auto"} onChange={e=>{
                  const next = [...formats]; next[i] = e.target.value as Format; reset(); setFormats(next);
                }}>
                  <option value="auto">常规</option><option value="text">文本</option><option value="skip">跳过</option>
                </select>
              </th>)}</tr></thead>
              <tbody>{visible.map(r=>{
                const out=output.get(r.row);
                const fields=new Map(out?.fields.map(field=>[field.index,field]));
                return <tr key={r.row}>
                  <th title={r.text}><small>{cellRef(r.row,column)}{r.formula && " · 公式结果"}</small> {r.text}</th>
                  {cols.map(i=>{
                    const field=fields.get(i), raw=r.parts[i];
                    const value=field ? field.value : raw==null ? null : splitValue(raw,formats[i] ?? "auto");
                    const label=out && field ? cellRef(out.row,field.column) : "";
                    return <td key={i} data-overwrite={field?.overwrite || undefined} data-skip={formats[i]==="skip" || undefined}
                      title={label+" "+(value ?? "")}>{raw==null ? "—" : value==null ? "（空）" : String(value)}</td>;
                  })}
                </tr>;
              })}</tbody>
            </table>
          </div>
          {(width>columnsPerPage || records.length>pageSize) && <div className="ss-split__row">
            {records.length>pageSize && <>
              <button type="button" disabled={!page} onClick={()=>go(page-pageSize)}>上一页</button>
              <span>{page+1}–{page+visible.length} / {records.length} 行</span>
              <button type="button" disabled={page+pageSize>=records.length} onClick={()=>go(page+pageSize)}>下一页</button>
            </>}
            {width>columnsPerPage && <>
              <button type="button" disabled={!offset} onClick={()=>pan(offset-columnsPerPage)}>前一组列</button>
              <button type="button" disabled={offset+columnsPerPage>=width} onClick={()=>pan(offset+columnsPerPage)}>后一组列</button>
            </>}
          </div>}
        </section>}
        {needsConfirmation && <label className="ss-split__warning">
          <input type="checkbox" checked={confirmed} onChange={e=>confirm(e.target.checked)}/>
          确认覆盖 {plan.overwrites} 个已有内容的单元格（{plan.examples.join("、")}{plan.overwrites>plan.examples.length?" 等":""}）
        </label>}
        {error && <p role="alert">{error}</p>}
      </fieldset>
      <footer>
        <button type="button" className="ss-btn" disabled={locked} onClick={close}>取消</button>
        <button type="submit" className="ss-btn ss-btn--primary" disabled={locked || !plan || (needsConfirmation && !confirmed)}>执行分列</button>
      </footer>
    </form>
  </dialog>;
}
