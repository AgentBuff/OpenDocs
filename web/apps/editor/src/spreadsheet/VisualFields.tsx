import { useState } from "react";
import { conditionalIcons, parseVisualPredicate, type ConditionalThreshold, type ConditionalIcons, type VisualPredicate } from "@open-office/schema/artifact";
import { FormatIcon, iconNames } from "./ConditionalIcons.js";

const colors = [
  ["蓝色", "#508be5"], ["绿色", "#2cb487"], ["橙色", "#f29542"],
  ["红色", "#ec625d"], ["紫色", "#9275dc"], ["青色", "#46b6c7"],
];
const scales = [
  ["红 — 绿色阶", "#ffccc7", "#b7eb8f"], ["白 — 蓝色阶", "#f0f5ff", "#69b1ff"],
  ["黄 — 绿色阶", "#fffbe6", "#95de64"], ["红黄绿三色色阶", "#f8696b", "#63be7b", "#ffeb84"],
  ["绿黄红三色色阶", "#63be7b", "#f8696b", "#ffeb84"], ["蓝白红三色色阶", "#5a8ac6", "#ee6666", "#ffffff"],
  ["红白蓝三色色阶", "#ee6666", "#5a8ac6", "#ffffff"], ["红白绿三色色阶", "#f8696b", "#63be7b", "#ffffff"],
];
function cuts(icons: ConditionalIcons) {
  const count = Number(icons[0]);
  return Array.from({length:count}, (_, i) => ({
    threshold: { type:"percent" as const, value:Math.round(i*100/count) }, exclusive:false,
  }));
}
function midpoint(color: string) {
  return { color, threshold: { type:"percentile" as const, value:50 } };
}
function presets(kind: VisualPredicate["type"]): Array<[string, VisualPredicate]> {
  if (kind === "colorScale") return scales.map(([label,min,max,mid]) =>
    [label, { type:kind, value:{min, max, ...(mid ? {middle:midpoint(mid)} : {})} }]);
  if (kind === "dataBar") return colors.map(([label,color]) => [label+"数据条", {
    type:kind, value:{color, low:{type:"min"}, high:{type:"max"}, minLength:10,maxLength:90,showValue:true},
  }]);
  return conditionalIcons.map(icons => [iconNames[icons], { type:kind,
    value:{icons, thresholds:cuts(icons),reverse:false,showValue:true} }]);
}

function pickerColor(value: string) {
  const hex = value.replace(/^#/,"");
  return "#" + (hex.length === 3 ? hex.split("").map(ch => ch + ch).join("") : hex);
}

export function VisualSample({ predicate, small }: { predicate:VisualPredicate; small?:boolean }) {
  if (predicate.type === "iconSet") {
    const { icons, reverse, thresholds } = predicate.value;
    return <span className="ss-cf-icons" aria-hidden="true">{thresholds.map((_,i) =>
      <FormatIcon key={i} icons={icons} index={reverse?i:thresholds.length-1-i} size={small ? 12 : 16}/>)}</span>;
  }
  const stops = predicate.type === "dataBar" ? [predicate.value.color, predicate.value.color+"22"]
    : [pickerColor(predicate.value.min), predicate.value.middle?.color, pickerColor(predicate.value.max)].filter(Boolean);
  return <span aria-hidden="true" className="ssr__cf-scale-bar" style={{background:"linear-gradient(90deg,"+stops.join(",")+")"}}/>;
}

export function visualError(predicate: VisualPredicate) {
  try { parseVisualPredicate(predicate); return ""; }
  catch (error) {
    const message = error instanceof Error ? error.message : "";
    return !message || message.includes(".") ? "请填写有效的数字和长度。" : message;
  }
}

function Point({ label, point, change, color, paint, edge, children }: {
  label:string; point:ConditionalThreshold; change:(p:ConditionalThreshold)=>void;
  color?:string; paint?:(c:string)=>void; edge?:"min"|"max"; children?:React.ReactNode;
}) {
  return <div className="ss-cf-line ss-cf-point">
    {children ?? <span>{label}</span>}
    <select aria-label={label+"类型"} value={point.type} onChange={e=>{
      const type=e.target.value as ConditionalThreshold["type"];
      change(type==="min" || type==="max" ? {type} : {type,value:"value" in point ? point.value : edge==="max"?100:0});
    }}>
      {(edge==="min" || point.type==="min") && <option value="min">最低值</option>}
      {(edge==="max" || point.type==="max") && <option value="max">最高值</option>}
      <option value="num">数字</option><option value="percent">百分比</option><option value="percentile">百分位数</option>
    </select>
    {"value" in point && <input type="number" step="any" aria-label={label+"阈值"} value={Number.isNaN(point.value)?"":point.value}
      onChange={e=>change({...point,value:e.target.valueAsNumber})}/>}
    {paint && <input type="color" aria-label={label+"颜色"} value={color} onChange={e=>paint(e.target.value)}/>}
  </div>;
}

export function VisualFields({ predicate, change }: { predicate:VisualPredicate; change:(p:VisualPredicate)=>void }) {
  const show = predicate.type !== "colorScale" && <label><input type="checkbox" checked={!predicate.value.showValue}
    onChange={e=>change(predicate.type==="dataBar"
      ? {type:"dataBar", value:{...predicate.value,showValue:!e.target.checked}}
      : {type:"iconSet", value:{...predicate.value,showValue:!e.target.checked}})}/>
    {predicate.type==="dataBar"?"仅显示数据条":"仅显示图标"}</label>;
  if (predicate.type==="iconSet") {
    const {value} = predicate;
    const update=(patch:Partial<typeof value>)=>change({type:"iconSet",value:{...value,...patch}});
    return <>
      <div className="ss-cf-line"><select aria-label="图标样式" value={value.icons} onChange={e=>{
        const icons=e.target.value as ConditionalIcons;
        update({icons,thresholds:icons[0]===value.icons[0]?value.thresholds:cuts(icons)});
      }}>{conditionalIcons.map(name=><option key={name} value={name}>{iconNames[name]}</option>)}</select>
      <label><input type="checkbox" checked={value.reverse} onChange={e=>update({reverse:e.target.checked})}/>反转图标顺序</label></div>
      {value.thresholds.map(({threshold,exclusive},index)=>{
        const icon=<FormatIcon icons={value.icons} index={value.reverse?value.thresholds.length-index-1:index}/>;
        if (!index) return <div key={index} className="ss-cf-line">{icon}其余数值</div>;
        const patch=(next:Partial<typeof value.thresholds[number]>)=>update({thresholds:value.thresholds.map((item,i)=>i===index?{...item,...next}:item)});
        return <Point key={index} label={"第"+(index+1)+"级"} point={threshold} change={threshold=>patch({threshold})}>
          {icon}<select aria-label={"第"+(index+1)+"级比较"} value={exclusive?"gt":"gte"} onChange={e=>patch({exclusive:e.target.value==="gt"})}>
            <option value="gte">≥</option><option value="gt">&gt;</option>
          </select>
        </Point>;
      })}
      {show}
    </>;
  }
  if (predicate.type==="dataBar") {
    const {value}=predicate;
    const update=(patch:Partial<typeof value>)=>change({type:"dataBar",value:{...value,...patch}});
    return <>
      <Point label="最低值" point={value.low} edge="min" change={low=>update({low})}/>
      <Point label="最高值" point={value.high} edge="max" change={high=>update({high})}/>
      <div className="ss-cf-line ss-cf-length">{(["minLength","maxLength"] as const).map(field=>
        <label key={field}>{field==="minLength"?"最短":"最长"}<input type="number" min="0" max="100"
          value={Number.isNaN(value[field])?"":value[field]} onChange={e=>update({[field]:e.target.valueAsNumber})}/>%</label>)}</div>
      <div className="ss-cf-line"><label>数据条颜色<input type="color" value={value.color} onChange={e=>update({color:e.target.value})}/></label>{show}</div>
    </>;
  }
  const {value}=predicate;
  const update=(patch:Partial<typeof value>)=>change({type:"colorScale",value:{...value,...patch}});
  const mid=value.middle;
  return <>
    <label><input type="checkbox" checked={!!mid} onChange={e=>update({middle:e.target.checked?midpoint("#ffeb84"):undefined})}/>三色色阶</label>
    <Point label="最低值" point={value.low??{type:"min"}} edge="min" change={low=>update({low:low.type==="min"?undefined:low})} color={pickerColor(value.min)} paint={min=>update({min})}/>
    {mid && <Point label="中间值" point={mid.threshold} change={threshold=>update({middle:{...mid,threshold}})}
      color={mid.color} paint={color=>update({middle:{...mid,color}})}/>}
    <Point label="最高值" point={value.high??{type:"max"}} edge="max" change={high=>update({high:high.type==="max"?undefined:high})} color={pickerColor(value.max)} paint={max=>update({max})}/>
  </>;
}

export function VisualGallery({kind,disabled,apply}:{
  kind:VisualPredicate["type"]; disabled:boolean; apply:(p:VisualPredicate)=>void;
}) {
  const [draft,setDraft] = useState<VisualPredicate>();
  const options = presets(kind);
  if (draft) {
    const error = visualError(draft);
    return <div className="ss-cf-edit">
      <div className="ss-cf-line"><VisualSample predicate={draft}/><button type="button" onClick={()=>setDraft(undefined)}>返回预设</button></div>
      <VisualFields predicate={draft} change={setDraft}/>
      {error && <div role="alert">{error}</div>}
      <div className="ss-cf-line ss-cf-actions"><button type="button" className="primary" disabled={disabled||!!error} onClick={()=>apply(draft)}>应用</button></div>
    </div>;
  }
  return <>
    <div className="ss-cf-line ss-cf-custom"><button type="button" disabled={disabled} onClick={()=>setDraft(options[0][1])}>自定义规则</button></div>
    <div className="ssr__cf-scale-list">{options.map(([label,p])=>
      <button type="button" key={label} disabled={disabled} className="ssr__cf-scale-btn" onClick={()=>apply(p)}>
        <VisualSample predicate={p}/><span>{label}</span>
      </button>)}</div>
  </>;
}
