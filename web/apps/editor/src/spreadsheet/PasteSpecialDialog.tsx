import { useLayoutEffect, useRef, useState } from "react";
import type { SpreadsheetPasteOperation } from "@open-office/spreadsheet-ui";
import type { PasteChoice } from "./spreadsheetClipboard.js";

const kinds = [
  ["all","全部"],["formulas","公式和常量"],["values","数值"],
  ["formats","格式"],["valuesFormats","数值和格式"],["keepWidths","含源列宽"],
] as const;
const operations = [
  ["","无",""],["add","加","＋"],["subtract","减","−"],["multiply","乘","×"],["divide","除","÷"],
] as const;

export type SpecialOptions = {skipBlanks:boolean;operation?:SpreadsheetPasteOperation};

export function PasteSpecialDialog({target, canLayout, canLink, onClose, onPaste}: {
  target:string; canLayout:boolean; canLink:boolean; onClose:()=>void;
  onPaste:(choice:PasteChoice, transpose:boolean, options:SpecialOptions)=>void;
}) {
  const ref=useRef<HTMLDialogElement>(null);
  const [choice,choose]=useState<PasteChoice>("all");
  const [op,setOp]=useState<SpreadsheetPasteOperation|"">("");
  const [skip,setSkip]=useState(false);
  const [transpose,setTranspose]=useState(false);
  useLayoutEffect(()=>{
    const dialog=ref.current!;
    dialog.showModal();
    return ()=>dialog.close();
  },[]);
  const sign=operations.find(([value])=>value===op)![2];
  return <dialog className="ss-modal ss-paste-special" ref={ref} aria-labelledby="paste-title"
    onCancel={e=>{e.preventDefault();onClose();}} onKeyDown={e=>e.stopPropagation()}>
    <form onSubmit={e=>{e.preventDefault();onPaste(choice,transpose,{skipBlanks:skip,operation:op||undefined});}}>
      <header className="ss-modal__header">
        <div><h2 id="paste-title">选择性粘贴</h2><p>粘贴到 {target}</p></div>
        <button type="button" className="ss-modal__close" aria-label="关闭选择性粘贴" onClick={onClose}>×</button>
      </header>
      <div className="ss-modal__body">
        <fieldset><legend>粘贴内容</legend><div className="ss-paste-special__choices">
          {kinds.map(([value,label])=><label key={value}>
            <input name="paste-kind" type="radio" checked={choice===value}
              disabled={value==="keepWidths" && (!canLayout || transpose)}
              onChange={()=>{choose(value);if(value==="formats") setOp("");}}/>
            {label}
          </label>)}
        </div></fieldset>
        <fieldset disabled={choice==="formats"}><legend>运算</legend>
          <div className="ss-paste-special__ops">
            {operations.map(([value,label])=><label key={value}>
              <input name="paste-op" type="radio" checked={op===value} onChange={()=>setOp(value)}/>{label}
            </label>)}
          </div>
        </fieldset>
        <div className="ss-paste-special__flags">
          <label><input type="checkbox" checked={skip} onChange={e=>setSkip(e.target.checked)}/>跳过空白单元格</label>
          <label><input type="checkbox" checked={transpose} onChange={e=>{
            setTranspose(e.target.checked);
            if (e.target.checked && choice==="keepWidths") choose("all");
          }}/>转置行列</label>
        </div>
        <div className="ss-paste-special__hint" aria-live="polite">{op
          ? "目标 "+sign+" 复制内容。"+(skip?"跳过空白。":"空白按 0 计算。")+"含文本时整批取消。"
          : transpose && (choice==="all" || choice==="formulas")?"行列互换后，公式中的相对引用随位置调整。"
          : skip?"保留源区域空白处对应的目标内容和格式。":"选区是复制区域的整数倍时，重复粘贴填满选区。"}</div>
      </div>
      <footer className="ss-modal__footer">
        <button type="button" className="ss-btn ss-paste-special__link" disabled={!canLink || !!op}
          title={op?"先将运算设为无":canLink?"用公式引用原单元格，源数据更新后自动重算":"请在当前工作簿内复制一个连续区域"}
          onClick={()=>onPaste("links",transpose,{skipBlanks:skip})}>粘贴链接</button>
        <button type="button" className="ss-btn" onClick={onClose}>取消</button>
        <button type="submit" className="ss-btn ss-btn--primary">确定</button>
      </footer>
    </form>
  </dialog>;
}
