import type { SmartField, SmartView } from "@open-office/schema/artifact";

import { referenceOptions } from "./SmartReference.js";

type Props = { rows: { values: unknown[] }[]; view: SmartView; fields: SmartField[]; update: (patch: Partial<SmartView>) => void };
export function SmartViewRules({ rows, view, fields, update }: Props) {
  const { thenBy = [], conditions = [], subgroups = [] } = view;
  const columns = fields.map((_, i) => i).filter(i => fields[i].kind !== "image");
  const sortColumns = columns.filter(c => c !== view.sort && !thenBy.some(s => s.column === c));
  const groupColumns = columns.filter(c => c !== view.group && !subgroups.includes(c));
  const canGroup = view.kind === "grid" || view.kind === "gallery" || view.kind === "board";
  function select(name: string, value: number, available: number[], change: (column: number) => void) {
    return <select aria-label={name} value={value} onChange={e => change(Number(e.target.value))}>
      {columns.filter(i => i === value || available.includes(i)).map(i => <option key={i} value={i}>{fields[i].name}</option>)}
    </select>;
  }
  function remove(name: string, run: () => void) {
    return <button type="button" aria-label={"移除" + name} onClick={run}>移除</button>;
  }
  if (!columns.length) return null;
  return <div className="st-rules">
    {subgroups.map((c, i) => <div key={i}>
      <span>分组 {i + 2}</span>
      {select("分组列 " + (i + 2), c, groupColumns, col => update({ subgroups: subgroups.map((v, j) => j === i ? col : v) }))}
      {remove("分组 " + (i + 2), () => update({ subgroups: subgroups.filter((_, j) => j !== i) }))}
    </div>)}
    {canGroup && view.group != null && subgroups.length < 2 && groupColumns.length > 0 &&
      <button type="button" onClick={() => update({ subgroups: [...subgroups, groupColumns[0]] })}>添加子分组</button>}
    {thenBy.map((s, i) => {
      const patch = (value: Partial<typeof s>) => update({ thenBy: thenBy.map((old, j) => i === j ? { ...old, ...value } : old) });
      return <div key={i}>
        {select("排序列 " + (i + 2), s.column, sortColumns, column => patch({ column }))}
        <select aria-label={"顺序 " + (i + 2)} value={s.descending ? "desc" : "asc"} onChange={e => patch({ descending: e.target.value === "desc" })}>
          <option value="asc">升序</option><option value="desc">降序</option>
        </select>
        {remove("排序 " + (i + 2), () => update({ thenBy: thenBy.filter((_, j) => j !== i) }))}
      </div>;
    })}
    {view.sort != null && thenBy.length < 15 && sortColumns.length > 0 &&
      <button type="button" onClick={() => update({ thenBy: [...thenBy, { column: sortColumns[0], descending: false }] })}>添加次要排序</button>}
    {conditions.map((c, i) => {
      const patch = (value: Partial<typeof c>) => update({ conditions: conditions.map((old, j) => i === j ? { ...old, ...value } : old) });
      const field = fields[c.column];
      const props = { "aria-label": "筛选值 " + (i + 2), value: c.query, required: true };
      return <div key={i}>
        {select("筛选列 " + (i + 2), c.column, columns, column => patch({ column, query: "" }))}
        {["select","multiSelect","member","relation"].includes(field.kind) ? <select {...props} onChange={e => patch({ query: e.target.value })}>
          <option value="">请选择</option>{referenceOptions(fields, rows, c.column, c.query)}
        </select> : <input {...props} maxLength={200} placeholder="包含文字" onChange={e => patch({ query: e.target.value })} />}
        {remove("筛选 " + (i + 2), () => update({ conditions: conditions.filter((_, j) => j !== i) }))}
      </div>;
    })}
    {conditions.length < 15 && <button type="button" onClick={() => update({ conditions: [...conditions, { column: columns[0], query: "" }] })}>添加筛选条件</button>}
    {!!conditions.length && <small>同时满足所有条件才显示</small>}
  </div>;
}
