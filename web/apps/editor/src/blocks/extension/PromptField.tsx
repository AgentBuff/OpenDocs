import { useMemo, useRef, useState } from "react";
import { parsePromptRuns, type PromptRun } from "@open-office/schema/artifact";
import { editPrompt, formatPrompt } from "./promptFormatting.js";

type Props = {
  raw: unknown;
  label: string;
  value: string;
  disabled: boolean;
  commit(value: string, runs: PromptRun[], typing: boolean): void;
};

export function PromptField({raw,label,value,disabled,commit}:Props) {
  const input = useRef<HTMLInputElement>(null);
  const runs = useMemo(() => parsePromptRuns(raw), [raw]);
  const [open,setOpen] = useState(false);
  const [message,report] = useState("");
  const [selection,select] = useState({value,start:0,end:0});
  const chars = Array.from(value);
  const hasSelection = selection.value === value && selection.start !== selection.end;
  const range = hasSelection ? selection : {start:0,end:chars.length};
  const active = runs.filter(r => r.end > range.start && r.start < range.end);
  const common = active[0]?.style;
  const apply = (patch:PromptRun["style"] | null) => {
    if (disabled || !value || selection.value !== value) return;
    const next = formatPrompt(value,runs,range,patch);
    if (next.length > 4096) {report("格式片段已达上限，请先清除部分格式。");return;}
    report("");
    if (JSON.stringify(next) !== JSON.stringify(runs)) commit(value,next,false);
    const offset = (i:number) => chars.slice(0,i).join("").length;
    input.current?.focus({preventScroll:true});
    input.current?.setSelectionRange(offset(range.start),offset(range.end));
  };
  return <div className="prompt-field" onClick={event => event.stopPropagation()}>
    <div className="prompt-field__entry">
      <input type="text" ref={input} className="block-doc-control__input block-doc-control__input--text"
        value={value} disabled={disabled} placeholder="点击输入内容…" aria-label={label}
        onSelect={e => {
          const {selectionStart,selectionEnd} = e.currentTarget;
          select({value,start:Array.from(value.slice(0,selectionStart ?? 0)).length,
            end:Array.from(value.slice(0,selectionEnd ?? 0)).length});
        }}
        onChange={e => {
          const next = e.currentTarget.value;
          const caret = Array.from(next.slice(0,e.currentTarget.selectionStart ?? next.length)).length;
          const updated = editPrompt(value,next,runs,caret);
          if (updated.length > 4096) { report("格式片段已达上限，请先清除部分格式。");return; }
          report("");
          select({value:next,start:caret,end:caret});
          commit(next,updated,true);
        }}/>
      {!disabled && <button type="button" className="block-extension__chip-btn" aria-label="设置控件文字格式"
        aria-expanded={open} onMouseDown={e => e.preventDefault()}
        onClick={() => {
          if (selection.value !== value) select({value,start:0,end:0});
          setOpen(!open);
        }}>格式</button>}
    </div>
    {open && !disabled && <div role="group" aria-label="控件文字格式" className="prompt-field__tools">
      <small>{selection.value !== value ? "内容已更新，请重新选择" : hasSelection ? "已选文字" : "全部文字"}</small>
      <select aria-label="控件字体" value={active.every(r=>r.style.fontFamily===common?.fontFamily) ? common?.fontFamily ?? "" : ""}
        onChange={e=>apply({fontFamily:e.target.value})}>
        <option value="" disabled>字体</option>
        {["宋体","黑体","微软雅黑","楷体","仿宋","Arial","Times New Roman","Courier New"].map(f=><option key={f}>{f}</option>)}
      </select>
      <select aria-label="控件字号" value={active.every(r=>r.style.fontSize===common?.fontSize) ? common?.fontSize ?? "" : ""}
        onChange={e=>apply({fontSize:Number(e.target.value)})}>
        <option value="" disabled>字号</option>
        {[10,12,14,16,18,20,24,28,32,36,48,64].map(n=><option key={n}>{n}</option>)}
      </select>
      {([["bold","加粗"],["italic","斜体"],["underline","下划线"],["strikethrough","删除线"]] as const).map(([field,title])=>{
        const on = active.length > 0 && active.every(r=>r.style[field]);
        return <button key={field} type="button" aria-pressed={on} onMouseDown={e=>e.preventDefault()}
          onClick={()=>apply({[field]:!on})}>{title}</button>;
      })}
      <button type="button" onMouseDown={e=>e.preventDefault()} onClick={()=>apply(null)}>清除格式</button>
    </div>}
    {message && <small role="alert">{message}</small>}
    {runs.length > 0 && <div aria-label="控件格式预览" className="prompt-field__preview" dir="auto">
      {runs.map(({start,end,style})=><span key={start} style={{
        fontFamily: style.fontFamily, fontSize:style.fontSize, fontWeight:style.bold?700:400,
        fontStyle:style.italic?"italic":undefined,
        textDecoration:[style.underline?"underline":"",style.strikethrough?"line-through":""].join(" ").trim() || undefined,
      }}>{chars.slice(start,end).join("")}</span>)}
    </div>}
  </div>;
}
