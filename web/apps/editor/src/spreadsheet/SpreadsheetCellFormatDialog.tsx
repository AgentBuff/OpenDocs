import { useLayoutEffect, useRef, useState } from "react";
import type { CellStyle, DateSystem, GridRange } from "@open-office/schema/artifact";
import {
  DATE_TIME_CODES, decimalFormat, formatDisplayValue, mergeAlignment, mergeBorders,
  mergeFill, mergeFontStyle, rangeRef, type BorderPreset, type CellStyleField,
} from "@open-office/spreadsheet-ui";
import { FONT_OPTIONS } from "../typography/fonts.js";
import { presentationStyle } from "./spreadsheetCellDisplay.js";
import "./spreadsheet-cell-format.css";

export interface FormatTarget {
  context: string;
  sheetId: string;
  areas: GridRange[];
  initial: CellStyle;
  value: unknown;
  error: boolean;
}

interface Props extends FormatTarget {
  dateSystem: DateSystem;
  busy: boolean;
  close: () => void;
  apply: (style: CellStyle, fields: CellStyleField[], border?: BorderPreset) => Promise<boolean>;
}

const categories = {
  常规: "General", 数值: "0.00", 货币: "¥#,##0.00", 百分比: "0.00%",
  日期和时间: "yyyy-mm-dd", 文本: "@", 自定义: "",
};
type Category = keyof typeof categories;
function classify(code: string): Category {
  if (code.toLowerCase() === "general") return "常规";
  if (code === "@") return "文本";
  if (DATE_TIME_CODES.includes(code.toLowerCase())) return "日期和时间";
  const parts = decimalFormat(code);
  if (!parts || parts.digits > 1) return "自定义";
  return parts.percent ? "百分比" : parts.currency ? "货币" : "数值";
}

const edges = { all:"所有框线", outer:"外侧框线", top:"上框线", bottom:"下框线", left:"左框线", right:"右框线", none:"无框线" };
const lines = { thin:"细实线", medium:"中实线", thick:"粗实线", dashed:"虚线", dotted:"点线", double:"双线", hair:"发丝线" };
const toggles = [
  ["bold","加粗","fontBold"], ["italic","斜体","fontItalic"],
  ["underline","下划线","fontUnderline"], ["strikethrough","删除线","fontStrikethrough"],
] as const;
const hex = (color?: string | null) => color && /^#[a-f\d]{6}$/i.test(color) ? color : "#1f2329";

export function SpreadsheetCellFormatDialog({ initial, areas, value, error, dateSystem, busy, close, apply }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  useLayoutEffect(() => {
    const node = dialog.current!;
    node.showModal();
    return () => node.close();
  }, []);
  const [page, setPage] = useState("数字");
  const [draft, setDraft] = useState(initial);
  const [fields, setFields] = useState<CellStyleField[]>([]);
  const [border, setBorder] = useState<BorderPreset>();
  const [failed, setFailed] = useState(false);
  const code = draft.numberFormat ?? "General";
  const [category, setCategory] = useState(() => classify(code));
  const [places, setPlaces] = useState(String(decimalFormat(code)?.places ?? 2));
  const [size, setSize] = useState(String(initial.font?.size ?? 11));
  const parts = decimalFormat(code);
  const invalidCode = fields.includes("numberFormat") && classify(code) === "自定义" && !parts;
  const valid = !invalidCode && (!parts || category === "自定义" || places !== "") &&
    !!size && Number(size) >= 1 && Number(size) <= 409;
  const sample = value ?? (category === "日期和时间" ? 45658.5625 : 1234.5678);
  const preview = border ? mergeBorders(draft, border) : draft;
  const scope = areas.map(rangeRef).join("、");

  function change(field: CellStyleField, patch: Partial<CellStyle>) {
    setFields(prev => prev.includes(field) ? prev : [...prev, field]);
    setDraft(prev => ({ ...prev, ...patch }));
    setFailed(false);
  }
  function numeric(options: Partial<NonNullable<typeof parts>>) {
    const next = { ...parts, ...options };
    const decimals = next.places ? "." + "0".repeat(next.places) : "";
    change("numberFormat", { numberFormat: (next.currency || "") + (next.grouped ? "#,##" : "") + "0" + decimals + (next.percent ? "%" : "") });
  }
  function font(field: CellStyleField, patch: Partial<NonNullable<CellStyle["font"]>>) {
    change(field, { font: mergeFontStyle(draft.font, patch) });
  }
  function background(color: string | null) {
    change("fillBackground", { fill: mergeFill(draft.fill, { background: color }) });
  }
  function edge(patch: Partial<BorderPreset>) {
    setBorder({ side:"all", style:"thin", ...border, ...patch });
  }

  return <dialog ref={dialog} className="ss-cell-format" aria-label="设置单元格格式"
    onKeyDown={e => e.stopPropagation()} onCancel={e => { e.preventDefault(); if (!busy) close(); }}>
    <form onSubmit={async e => {
      e.preventDefault();
      if (busy || !valid) return;
      if (!fields.length && !border) return close();
      if (await apply(draft, fields, border)) close();
      else setFailed(true);
    }}>
      <header><h2>设置单元格格式</h2><button type="button" aria-label="关闭" disabled={busy} onClick={close}>×</button></header>
      <div className="ss-cell-format__tabs" role="group" aria-label="格式类别">
        {["数字","对齐","字体","边框","填充"].map(tab =>
          <button key={tab} type="button" aria-pressed={page === tab} onClick={() => setPage(tab)}>{tab}</button>)}
      </div>
      <div className="ss-cell-format__scope" title={scope}>应用范围　{scope}</div>
      <div className="ss-cell-format__sample" aria-label="格式预览" style={presentationStyle(preview, sample, error)}>
        <span>{invalidCode ? "—" : formatDisplayValue(sample, code, dateSystem)}</span>
      </div>
      <fieldset disabled={busy}>
        {page === "数字" && <>
          <label>数字格式<select value={category} onChange={e => {
            const kind = e.target.value as Category;
            const next = categories[kind] || code;
            setCategory(kind);
            setPlaces(String(decimalFormat(next)?.places ?? 2));
            change("numberFormat", { numberFormat: next });
          }}>{Object.keys(categories).map(kind => <option key={kind}>{kind}</option>)}</select></label>
          {parts && category !== "自定义" && <>
            <label>小数位数<input type="number" required min={0} max={15} value={places} onChange={e => {
              const raw = e.target.value;
              if (!/^\d{0,2}$/.test(raw) || +raw > 15) return;
              setPlaces(raw);
              numeric({ places:+raw });
            }} /></label>
            {category === "货币" && <label>货币符号<select value={parts.currency} onChange={e => numeric({currency:e.target.value})}>
              {["¥","$","€","£"].map(c => <option key={c}>{c}</option>)}</select></label>}
            <label><input type="checkbox" checked={parts.grouped} onChange={e => numeric({grouped:e.target.checked})}/>使用千位分隔符</label>
          </>}
          {category === "日期和时间" && <label>日期时间格式<select value={code.toLowerCase()}
            onChange={e => change("numberFormat", {numberFormat:e.target.value})}>
            {DATE_TIME_CODES.map(item => <option key={item}>{item}</option>)}</select></label>}
          {category === "自定义" && <>
            <label>格式代码<input type="text" value={code} maxLength={80} aria-invalid={invalidCode}
              onChange={e => change("numberFormat", {numberFormat:e.target.value})}/></label>
            <p>{invalidCode && "暂不支持此代码。"}可用 000000 补齐编号，用 #,##0.000 保留三位小数，或用 [h]:mm:ss 显示累计时长。</p>
          </>}
          {category === "常规" && <p>根据单元格内容自动显示数字或文本。</p>}
          {category === "文本" && <p>新输入的内容按文本保存，保留编号开头的零。</p>}
        </>}
        {page === "对齐" && <>
          <label>水平对齐<select value={draft.alignment?.horizontal ?? ""} onChange={e => change("horizontalAlignment",
            {alignment:mergeAlignment(draft.alignment,{horizontal:e.target.value || null})})}>
            <option value="">常规（自动）</option><option value="left">左对齐</option><option value="center">居中</option><option value="right">右对齐</option>
          </select></label>
          <label>垂直对齐<select value={draft.alignment?.vertical === "center" ? "middle" : draft.alignment?.vertical ?? ""}
            onChange={e => change("verticalAlignment",{alignment:mergeAlignment(draft.alignment,{vertical:e.target.value || null})})}>
            <option value="">默认</option><option value="top">顶端对齐</option><option value="middle">垂直居中</option><option value="bottom">底端对齐</option>
          </select></label>
          <label><input type="checkbox" checked={!!draft.alignment?.wrap} onChange={e =>
            change("wrap",{alignment:mergeAlignment(draft.alignment,{wrap:e.target.checked})})}/>自动换行</label>
        </>}
        {page === "字体" && <>
          <label>字体<select value={draft.font?.family ?? ""} onChange={e => font("fontFamily",{family:e.target.value || null})}>
            <option value="">默认字体</option>
            {draft.font?.family && !FONT_OPTIONS.some(opt => opt.value === draft.font?.family) && <option>{draft.font.family}</option>}
            {FONT_OPTIONS.map(opt => <option key={opt.value} value={opt.value} disabled={opt.disabled}>{opt.label}</option>)}
          </select></label>
          <label>字号（磅）<input type="number" value={size} required step="any" min={1} max={409} onChange={e => {
            setSize(e.target.value);
            if (e.target.value) font("fontSize",{size:+e.target.value});
          }}/></label>
          <div className="ss-cell-format__wide">{toggles.map(([key,label,field]) =>
            <label key={key}><input type="checkbox" checked={!!draft.font?.[key]} onChange={e => font(field,{[key]:e.target.checked})}/>{label}</label>)}</div>
          <label>字体颜色<input type="color" value={hex(draft.font?.color)} onChange={e => font("fontColor",{color:e.target.value})}/></label>
          <button type="button" onClick={() => font("fontColor",{color:null})}>自动颜色</button>
        </>}
        {page === "边框" && <>
          <label>框线位置<select value={border?.side ?? ""} onChange={e => e.target.value ? edge({side:e.target.value as BorderPreset["side"]}) : setBorder(undefined)}>
            <option value="">保持原样</option>{Object.entries(edges).map(([v,t]) => <option key={v} value={v}>{t}</option>)}</select></label>
          <label>线型<select disabled={border?.side==="none"} value={border?.style ?? "thin"} onChange={e => edge({style:e.target.value as BorderPreset["style"]})}>
            {Object.entries(lines).map(([v,t]) => <option key={v} value={v}>{t}</option>)}</select></label>
          <label>框线颜色<input type="color" disabled={border?.side==="none"} value={hex(border?.color)} onChange={e => edge({color:e.target.value})}/></label>
        </>}
        {page === "填充" && <>
          <label>背景色<input type="color" value={draft.fill?.background ? hex(draft.fill.background) : "#ffffff"} onChange={e => background(e.target.value)}/></label>
          <button type="button" onClick={() => background(null)}>无填充</button>
          <div className="ss-cell-format__wide">{["#ffe2dc","#ffedce","#fff3b2","#d9f3d6","#d7f4ee","#dcecff","#e9defa","#ebeef1"].map(color =>
            <button type="button" key={color} aria-label={"填充 "+color} style={{backgroundColor:color}} onClick={() => background(color)}/>)}</div>
        </>}
      </fieldset>
      {failed && <p role="alert">格式未保存，请检查选区和编辑权限。</p>}
      <footer><button type="button" disabled={busy} onClick={close}>取消</button>
        <button type="submit" disabled={busy || !valid}>确定</button></footer>
    </form>
  </dialog>;
}
