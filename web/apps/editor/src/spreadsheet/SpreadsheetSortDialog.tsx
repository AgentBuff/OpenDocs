import { FormatIcon, iconLabel } from "./ConditionalIcons.js";
import { iconChoices, iconKey, useColors, type ColorSource } from "./effectiveColors.js";
import { useLayoutEffect, useMemo, useRef, useState } from "react";
import type { CellModel, ConditionalIcon, GridRange, SortDirection, SortKey } from "@open-office/schema/artifact";
import { columnToLetters, rangeRef, type SortCriterion } from "@open-office/spreadsheet-ui";
import { sortBody, sortList, sortPalette, sortPresets, type SortScope } from "./spreadsheetSort.js";
import type { PersonalSort } from "../api.js";
import { sortLevels } from "./personalOrder.js";
import "./spreadsheet-split.css";
import "./spreadsheet-sort.css";

type Level = SortKey & { mode: SortCriterion["type"]; color?:string; icon?:ConditionalIcon|null; list:string };

function initial(key:SortKey, rule?:SortCriterion):Level {
  return {...key,mode:rule?.type ?? "values",color:rule && "color" in rule ? rule.color : undefined,
    icon:rule?.type==="icon" ? rule.icon : undefined,
    list:rule?.type==="custom" ? rule.values.join("\n") : sortPresets[0].text};
}

type Props = {
  cells: readonly CellModel[];
  colorSource?: ColorSource;
  scope: SortScope;
  personal?: PersonalSort;
  busy: boolean;
  issue(range: GridRange): string;
  filtered(range: GridRange): boolean;
  submit(range: GridRange, keys: SortKey[], criteria: SortCriterion[]): Promise<boolean>;
  close(): void;
};

export function SpreadsheetSortDialog({ scope, cells, colorSource, busy, issue, filtered, submit, close, personal }: Props) {
  const ref = useRef<HTMLDialogElement>(null);
  const title=personal ? "个人多级排序" : "自定义排序";
  const [keys, setKeys] = useState(()=>{
    if (!personal) return [initial(scope.key)];
    const valid = sortLevels(personal)
      .map((key, i) => ({ key, rule: personal.criteria?.[i] }))
      .filter(({ key }) => key.column >= scope.area.startColumn && key.column <= scope.area.endColumn);
    return valid.length ? valid.map(({ key, rule }) => initial(key, rule)) : [initial(scope.key)];
  });
  const [expand, setExpand] = useState(true);
  const [header, setHeader] = useState(scope.header);
  const [confirmed, confirm] = useState(false);
  const [pending, post] = useState(false);
  const [message, notify] = useState("");
  const locked = pending || busy;
  const area = !expand && scope.original ? scope.original : scope.area;
  const body = sortBody(area, header);
  const hasColor = keys.some(k=>k.mode==="fillColor" || k.mode==="fontColor");
  const paint=useColors(colorSource,body,keys.filter(k=>k.mode==="icon" || k.mode==="fillColor" || k.mode==="fontColor").map(k=>k.column));
  const palettes = useMemo(()=>hasColor && !paint.loading ? sortPalette(cells,sortBody(area,header),paint.overrides) : undefined,
    [cells,area,header,hasColor,paint.loading,paint.overrides]);
  const seen=new Set<string>();
  const rules = keys.map(({column,mode,color,icon,list},index)=>{
    let criterion:SortCriterion, error="";
    let colors:string[]=[];
    const icons = mode==="icon" && !paint.loading && !paint.error
      ? iconChoices(paint.overrides,column,body,personal ? icon : undefined) : [];
    if (mode==="custom") {
      const parsed=sortList(list);
      criterion={type:mode,values:parsed.values};
      error=parsed.error;
    } else if (mode==="fillColor" || mode==="fontColor") {
      colors=Array.from(palettes?.get(column)?.[mode] ?? []);
      // A color used in a saved view can temporarily disappear after a remote edit.
      if (personal && color && !colors.includes(color)) colors.push(color);
      criterion={type:mode,color:color && colors.includes(color) ? color : color==="" ? "" : colors[0] ?? ""};
      if (!colors.length && !(personal && color==="")) error="此列没有可用的"+(mode==="fillColor"?"填充色":"字体色")+"。";
    } else if (mode==="icon") {
      const chosen = icon!==undefined && icons.some(item=>iconKey(item.icon)===iconKey(icon)) ? icon : icons[0]?.icon;
      criterion={type:mode,icon:chosen??null};
      if (!icons.some(item=>item.icon) && !(personal && icon===null)) error="此列没有条件格式图标。";
    } else criterion={type:mode};
    const id=column+":"+(criterion.type==="icon" ? "icon:"+iconKey(criterion.icon) : "color" in criterion ? criterion.type+":"+criterion.color : "value");
    if (!error && seen.has(id)) error="该列已有相同的排序条件。请选择其他颜色、图标或排序依据。";
    seen.add(id);
    return { criterion, colors, icons, error:error ? "第"+(index+1)+"级 · "+error : "" };
  });
  const problem = issue(body) || paint.error || (paint.loading ? "正在读取条件格式…" : rules.find(r=>r.error)?.error);
  const hidden = filtered(body);
  const columns = Array.from({length:area.endColumn-area.startColumn+1},(_,i)=>area.startColumn+i);
  const used = new Set(keys.map(k=>k.column));
  const next = columns.find(c=>!used.has(c)) ?? (hasColor || keys.some(k=>k.mode==="icon") ? keys[keys.length-1]?.column : undefined);
  const label = (c:number) => {
    const text = header && scope.labels.get(c);
    return columnToLetters(c) + " 列" + (text ? " · " + text : "");
  };
  const move = (index:number, delta:number) => {
    const updated = keys.slice();
    updated.splice(index+delta,0,...updated.splice(index,1));
    setKeys(updated);
  };
  const update = (index:number, value:Partial<Level>) =>
    setKeys(keys.map((k,i)=>i===index ? {...k,...value} : k));
  useLayoutEffect(()=>{
    const dialog = ref.current!;
    dialog.showModal();
    return ()=>dialog.close();
  },[]);
  return <dialog className="ss-split ss-sort" ref={ref} aria-label={title}
    onCancel={e=>{e.preventDefault(); if (!locked) close();}} onKeyDown={e=>e.stopPropagation()}>
    <form onChange={()=>notify("")} onSubmit={async e=>{
      e.preventDefault();
      if (locked || problem || (hidden && !confirmed)) return;
      post(true);
      try {
        if (await submit(body,keys.map(({column,direction})=>({column,direction})),rules.map(r=>r.criterion))) close();
        else notify("未更改顺序。请核对排序条件、公式结果及工作表版本。");
      } finally { post(false); }
    }}>
      <header><strong>{title}</strong>
        <button type="button" aria-label="关闭" disabled={locked} onClick={close}>×</button>
      </header>
      <fieldset disabled={locked}>
        {scope.original && <div className="ss-split__row">
          <label><input type="radio" name="extent" checked={expand} onChange={()=>{setExpand(true); confirm(false);}}/>
            扩展到相邻列 {rangeRef(scope.area)}</label>
          <label><input type="radio" name="extent" checked={!expand} onChange={()=>{
            setExpand(false); confirm(false);
            setKeys([keys.find(k=>k.column===scope.key.column) ?? initial(scope.key)]);
          }}/>仅排序选区 {rangeRef(scope.original)}</label>
        </div>}
        {!expand && <div className="ss-split__warning">其他列不移动，原来同一行的数据可能不再对应。</div>}
        <div className="ss-split__row">
          <label><input type="checkbox" checked={header} disabled={scope.fixedHeader}
            onChange={e=>{setHeader(e.target.checked); confirm(false);}}/>首行是标题</label>
          <small>{scope.fixedHeader ? "保留筛选表头" : "范围 " + rangeRef(area)}</small>
          {body.startRow <= body.endRow && <span className="ss-sort__body">排序范围 {rangeRef(body)}</span>}
        </div>
        {personal && <small>只有你会看到这个顺序。筛掉的行不参与排序，行号和公式引用保持不变。</small>}
        <div className="ss-sort__keys">
          {keys.map((key,i)=>{
            const level = i===0 ? "主要关键字" : "次要关键字 " + i;
            const prefix="第"+(i+1)+"级";
            const {criterion,colors,icons}=rules[i];
            const nextIcon = icons.find(item=>!seen.has(key.column+":icon:"+iconKey(item.icon)));
            const priority = "color" in criterion || criterion.type==="icon";
            const colored="color" in criterion;
            const another = colored ? [...colors,""].find(color=>!seen.has(key.column+":"+key.mode+":"+color)) : undefined;
            return <div key={i} className="ss-sort__key">
              <span>{level}</span>
              <select aria-label={level} value={key.column} onChange={e=>update(i,{column:Number(e.target.value),icon:undefined,color:undefined})}>
                {columns.map(c=><option key={c} value={c}>{label(c)}</option>)}
              </select>
              <select aria-label={prefix+"排序依据"} value={key.mode}
                onChange={e=>update(i,{mode:e.target.value as Level["mode"],icon:undefined,color:undefined})}>
                <option value="values">单元格值</option>
                <option value="pinyin">中文拼音</option>
                <option value="fillColor">填充颜色</option>
                <option value="fontColor">字体颜色</option>
                <option value="icon">单元格图标</option>
                <option value="custom">自定义序列</option>
              </select>
              <select aria-label={prefix+"顺序"} value={key.direction}
                onChange={e=>update(i,{direction:e.target.value as SortDirection})}>
                <option value="ascending">{priority?"置顶":"升序"}</option>
                <option value="descending">{priority?"置底":"降序"}</option>
              </select>
              <div>
                <button type="button" aria-label={"上移"+level} disabled={i===0} onClick={()=>move(i,-1)}>↑</button>
                <button type="button" aria-label={"下移"+level} disabled={i===keys.length-1} onClick={()=>move(i,1)}>↓</button>
                <button type="button" aria-label={"删除"+level} disabled={keys.length===1}
                  onClick={()=>setKeys(keys.filter((_,j)=>i!==j))}>删除</button>
              </div>
              {key.mode==="pinyin" && <small>汉字按单字拼音比较，不区分声调。同音项继续比较下一级。</small>}
              {colored && (colors.length>0 || (personal && key.color==="")) && <div className="ss-sort__colors">
                <select aria-label={prefix+"颜色"} value={criterion.color} onChange={e=>update(i,{color:e.target.value})}>
                  {colors.map(color=><option key={color} value={color}>{color}</option>)}
                  <option value="">{key.mode==="fillColor"?"无填充":"自动字体色"}</option>
                </select>
                {colors.slice(0,10).map(color=><button type="button" key={color} title={color}
                  aria-label={prefix+"选择 "+color} aria-pressed={criterion.color===color} onClick={()=>update(i,{color})}>
                  <span style={{backgroundColor:color}}/>
                </button>)}
                {another!==undefined && keys.length<64 && <button type="button" className="ss-sort__more-color"
                  aria-label={prefix+"追加同列颜色"} onClick={()=>{
                    const next=[...keys];
                    next.splice(i+1,0,{...key,color:another});
                    setKeys(next);
                  }}>＋ 同列颜色</button>}
                <small>按排序前的颜色比较，包含条件格式。</small>
              </div>}
              {criterion.type==="icon" && (icons.some(item=>item.icon) || (personal && key.icon===null)) && <div className="ss-sort__colors">
                {icons.map(({icon})=><button type="button" key={iconKey(icon)} title={iconLabel(icon)}
                  aria-label={prefix+"选择 "+iconLabel(icon)} aria-pressed={iconKey(criterion.icon)===iconKey(icon)}
                  onClick={()=>update(i,{icon})}>
                  {icon ? <FormatIcon {...icon} size={18}/> : "无图标"}
                </button>)}
                {nextIcon && keys.length<64 && <button type="button" className="ss-sort__more-color"
                  aria-label={prefix+"追加同列图标"} onClick={()=>{
                    const next=[...keys];
                    next.splice(i+1,0,{...key,icon:nextIcon.icon});
                    setKeys(next);
                  }}>＋ 同列图标</button>}
                <small>{iconLabel(criterion.icon)}</small>
              </div>}
              {key.mode==="custom" && <div className="ss-sort__list">
                <textarea aria-label={prefix+"自定义序列"} rows={4} value={key.list} maxLength={66560}
                  placeholder="每行输入一项" onChange={e=>update(i,{list:e.target.value})}/>
                <div>
                  {sortPresets.map(p=><button key={p.name} type="button" aria-pressed={p.text===key.list}
                    onClick={()=>update(i,{list:p.text})}>{p.name}</button>)}
                  <small>每行一项，最多 256 项。未列出的值排在序列之后。</small>
                </div>
              </div>}
            </div>;
          })}
        </div>
        <div className="ss-split__row">
          <button type="button" disabled={next==null || keys.length>=64} onClick={()=>{
            if (next!=null) setKeys([...keys,initial({column:next,direction:"ascending"})]);
          }}>＋ 添加条件</button>
          <small>从上到下依次比较，条件相同的行保留原顺序。</small>
        </div>
        {hidden && <label className="ss-split__warning"><input type="checkbox" checked={confirmed}
          onChange={e=>confirm(e.target.checked)}/>将筛选隐藏的行一起排序，所有协作者都会看到新顺序</label>}
        {(problem || message) && <div role="alert">{problem || message}</div>}
      </fieldset>
      <footer>
        <button type="button" className="ss-btn" disabled={locked} onClick={close}>取消</button>
        <button type="submit" className="ss-btn ss-btn--primary" disabled={locked || !!problem || (hidden && !confirmed)}>确定排序</button>
      </footer>
    </form>
  </dialog>;
}
