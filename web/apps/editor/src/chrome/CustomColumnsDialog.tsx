import { useEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import type { PageColumns } from "@open-office/schema/artifact";

export function CustomColumnsDialog({scope,initial,apply,close}:{
  scope: string; initial: PageColumns; apply: (layout: PageColumns) => void; close: () => void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  const custom = typeof initial === "object" ? initial.custom : undefined;
  const [three,setThree] = useState(custom ? custom.widths[2] > 0 : initial === "three");
  const [first,setFirst] = useState(String(custom?.widths[0] ?? (initial === "right" ? 67 : initial === "left" || three ? 33 : 50)));
  const [second,setSecond] = useState(String(three && custom ? custom.widths[1] : 33));
  const [gap,setGap] = useState(String(custom ? custom.gapTwips/20 : three ? 16.5 : 21));
  const [separator,setSeparator] = useState(custom?.separator ?? true);
  const [changed,setChanged] = useState(false);
  const original = useRef(JSON.stringify(initial));
  const stale = original.current !== JSON.stringify(initial);
  const remaining = 100-Number(first)-(three ? Number(second) : 0);
  const widths: [number,number,number] = three ? [Number(first),Number(second),remaining] : [Number(first),remaining,0];
  const valid = widths.slice(0,three?3:2).every(n => Number.isInteger(n) && n >= 10) &&
    gap !== "" && Number(gap) >= 0 && Number(gap) <= 72 && Number.isInteger(Number(gap)*20);
  useEffect(() => {
    const node = ref.current!;
    node.showModal();
    return () => node.close();
  },[]);
  return createPortal(<dialog ref={ref} className="custom-columns" aria-label="自定义分栏" onCancel={close}
    onKeyDown={e => e.stopPropagation()}>
    <form onSubmit={e => {
      e.preventDefault();
      if (!valid || stale) return;
      apply({custom:{widths,gapTwips:Math.round(Number(gap)*20),separator}});
      close();
    }} onChange={()=>setChanged(true)}>
      <h2>自定义分栏 · {scope}</h2>
      <div className="custom-columns__preview" aria-hidden="true" style={{gap:valid ? Math.max(1, Number(gap)/2) : 6}}>
        {widths.slice(0,three?3:2).map((w,i)=><span key={i} style={{flex:valid?w:1}}>
          {i>0 && separator && <i style={{left:valid ? -Math.max(1,Number(gap)/2)/2 : -3}}/>}
          {valid ? w+"%" : "—"}
        </span>)}
      </div>
      <label>栏数<select value={three?3:2} onChange={e=>{
        const next = e.target.value === "3";
        setThree(next);
        setFirst(next?"33":"50");
        setSecond("33");
      }}><option value="2">两栏</option><option value="3">三栏</option></select></label>
      <label>第一栏宽度 (%)<input type="number" min={10} max={90} value={first} onChange={e=>setFirst(e.target.value)}/></label>
      {three && <label>第二栏宽度 (%)<input type="number" min={10} max={80} value={second} onChange={e=>setSecond(e.target.value)}/></label>}
      <label>栏间距 (磅)<input type="number" min={0} max={72} step={0.05} value={gap} onChange={e=>setGap(e.target.value)}/></label>
      <label>显示栏间线<input type="checkbox" checked={separator} onChange={e=>setSeparator(e.target.checked)}/></label>
      <p role={stale || !valid ? "alert" : undefined}>{stale ? "分栏已更改，请关闭后重新打开。" :
        !valid ? "每栏至少 10%，间距须为 0 到 72 磅，步长 0.05 磅。" : "最后一栏自动分配剩余宽度。窄页面间距最多为正文宽度的四分之一。"}</p>
      <footer><button type="button" className="btn btn--ghost" onClick={close}>取消</button>
        <button type="submit" className="btn btn--primary" disabled={!valid || stale || (!changed && !!custom)}>应用分栏</button></footer>
    </form>
  </dialog>,document.body);
}
