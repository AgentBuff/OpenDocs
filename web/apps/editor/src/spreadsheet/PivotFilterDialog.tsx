import { useEffect, useMemo, useRef, useState } from "react";

const PAGE_SIZE = 80;
export const pivotFilterCaption = (value: string) => value === "（空白）" ? "“（空白）”（文本）" : value || "（空白）";

export function PivotFilterDialog({ choices, selected, onApply, onCancel }: {
  choices: string[];
  selected: string[];
  onApply(values: string[]): void;
  onCancel(): void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [query, setQuery] = useState("");
  const [page, setPage] = useState(0);
  const [checked, setChecked] = useState(() => new Set(selected.length ? selected : choices));
  const available = useMemo(() => new Set(choices), [choices]);
  const all = useMemo(() => [...selected.filter(value => !available.has(value)), ...choices], [available, choices, selected]);
  const matches = useMemo(() => {
    const term = query.trim().toLocaleLowerCase();
    return term ? all.filter(value => pivotFilterCaption(value).toLocaleLowerCase().includes(term)) : all;
  }, [all, query]);
  const pages = Math.ceil(matches.length / PAGE_SIZE);
  useEffect(() => {
    const node = dialog.current!;
    node.showModal();
    node.querySelector("input")?.focus();
    return () => node.close();
  }, []);
  return <dialog ref={dialog} className="ss-modal ss-pivot-filter" aria-label="多选筛选值"
    onCancel={e => { e.preventDefault(); e.stopPropagation(); onCancel(); }}>
    <header className="ss-modal__header"><div>
      <h2>多选筛选值</h2>
      <p>保留任意一个勾选值。要包含以后新增的值，请在筛选取值中选择“全部”。</p>
    </div></header>
    <div className="ss-pivot-filter__body">
      <input aria-label="搜索筛选值" type="search" placeholder="搜索取值，包括空白" value={query}
        onChange={e => { setQuery(e.target.value); setPage(0); }} />
      <div className="ss-pivot__subtitle">
        <button type="button" disabled={!matches.length} onClick={() => setChecked(new Set([...checked, ...matches]))}>勾选搜索结果</button>
        <button type="button" disabled={!checked.size} onClick={() => setChecked(new Set())}>清空勾选</button>
        <span role="status">已选 {checked.size} 项</span>
      </div>
      <div className="ss-pivot-filter__options" role="group" aria-label="可选取值" key={page + "/" + query}>
        {!matches.length && <p>没有匹配的取值</p>}
        {matches.slice(page * PAGE_SIZE, (page + 1) * PAGE_SIZE).map(value => (
          <label key={value}>
            <input type="checkbox" aria-label={"选择取值 " + pivotFilterCaption(value)} checked={checked.has(value)}
              onChange={() => {
                const next = new Set(checked);
                if (next.has(value)) next.delete(value); else next.add(value);
                setChecked(next);
              }} />
            <span>{pivotFilterCaption(value)}</span>
            {!available.has(value) && <small>来源中已不存在</small>}
          </label>
        ))}
      </div>
      {pages > 1 && <div className="ss-pivot__subtitle">
        <button type="button" disabled={!page} onClick={() => setPage(page - 1)}>上一页</button>
        <span>{page + 1} / {pages}</span>
        <button type="button" disabled={page + 1 === pages} onClick={() => setPage(page + 1)}>下一页</button>
      </div>}
    </div>
    <footer className="ss-modal__footer">
      <button className="ss-btn" type="button" onClick={onCancel}>取消多选</button>
      <button className="ss-btn ss-btn--primary" type="button" disabled={!checked.size} onClick={() => onApply([...checked])}>应用筛选</button>
    </footer>
  </dialog>;
}
