import { useState } from "react";
import type { PivotBase, PivotFields, PivotShowAs } from "@open-office/schema/artifact";

export const displays = {
  normal: ["原值", ""],
  percentOfGrandTotal: ["总计占比", "当前值 ÷ 全部记录的汇总值"],
  percentOfRow: ["行占比", "当前值 ÷ 所在行总计"],
  percentOfColumn: ["列占比", "当前值 ÷ 所在列总计"],
  percentOfParentRow: ["父行占比", "按上一级行分组计算，隐藏小计仍有效。最外层按列总计计算。"],
  percentOfParentColumn: ["父列占比", "按上一级列分组计算，隐藏小计仍有效。最外层按行总计计算。"],
  index: ["指数", "当前值 × 总计 ÷（行总计 × 列总计）"],
  runningTotal: ["累计值", "按当前顺序逐项累加，进入下一组时重新起算。"],
  percentRunningTotal: ["累计占比", "累计值 ÷ 同组内各项汇总值之和"],
  rankAscending: ["升序排名", "最小值排第 1，并列后跳过相应名次。"],
  rankDescending: ["降序排名", "最大值排第 1，并列后跳过相应名次。"],
  differenceFrom: ["差异", "当前值 − 基准项的值"],
  percentDifferenceFrom: ["差异百分比", "（当前值 − 基准项的值）÷ 基准项的值"],
  percentOfBase: ["基准项占比", "当前值 ÷ 基准项的值"],
} satisfies Record<PivotShowAs, [string, string]>;
export const displayKeys = Object.keys(displays) as PivotShowAs[];

function groups(fields: PivotFields) {
  const rows = [fields.rowField, ...fields.rowLevels?.map(l => l.field) ?? []];
  const columns = fields.columnField == null ? [] : [fields.columnField, ...fields.columnLevels?.map(l => l.field) ?? []];
  return [...rows.map(field => ({ axis: "row", field } as const)),
    ...columns.map(field => ({ axis: "column", field } as const))];
}

export function missingBase(fields: PivotFields) {
  const available = groups(fields);
  return [fields, ...fields.additionalValues ?? []].some(({ base }) =>
    base && !available.some(g => g.axis === base.axis && g.field === base.field));
}

export function swapBase(base?: PivotBase): PivotBase | undefined {
  return base && { ...base, axis: base.axis === "row" ? "column" : "row" };
}

export function baseFor(show: PivotShowAs, fields: PivotFields, existing?: PivotBase): PivotBase | undefined {
  const item = ["differenceFrom", "percentDifferenceFrom", "percentOfBase"].includes(show);
  if (!item && !["runningTotal", "percentRunningTotal", "rankAscending", "rankDescending"].includes(show)) return;
  const { axis, field } = existing ?? { axis: "row", field: fields.rowLevels?.at(-1)?.field ?? fields.rowField };
  return { axis, field, ...(item ? { item: existing?.item ?? "previous" } : {}) };
}

const key = (b: PivotBase) => b.axis + ":" + b.field;
const caption = (raw: string) => raw === "" ? "（空白）" : "「" + raw + "」";

export function PivotDisplay({ name, value = "normal", fields, headers, offset, base, baseItems, onChange }: {
  name: string; value?: PivotShowAs; fields: PivotFields; headers: string[]; offset: number;
  base?: PivotBase; baseItems?: Record<number, string[]>; onChange: (next: PivotShowAs, base?: PivotBase) => void;
}) {
  const options = groups(fields);
  const selected = base && options.some(g => key(g) === key(base)) ? key(base) : "";
  const items = base && baseItems?.[base.field] || [];
  const item = base?.item;
  const [search, setSearch] = useState({ group: "", query: "" });
  const query = search.group === selected && items.length > 200 ? search.query : "";
  const matches = query ? items.filter(v => v.toLowerCase().includes(query.toLowerCase())) : items;
  const visible = matches.slice(0, 200);
  // Keep an existing selection reachable when filtering or paging the options.
  const missing = typeof item === "object" && !items.includes(item.value);
  if (typeof item === "object" && !missing && !visible.includes(item.value)) visible.unshift(item.value);
  if (query && matches.includes(query) && !visible.includes(query)) visible.unshift(query);
  return <>
    <label className="ss-pivot__display">
      <span>值显示方式</span>
      <select aria-label={name} value={value} onChange={event => {
        const next = event.target.value as PivotShowAs;
        onChange(next, baseFor(next, fields, base));
      }}>
        {displayKeys.map(k => <option key={k} value={k}>{displays[k][0]}</option>)}
      </select>
      {displays[value][1] && <small>{displays[value][1]}</small>}
    </label>
    {base && <label className="ss-pivot__display">
      <span>基准字段</span>
      <select aria-label={name.replace("值显示方式", "基准字段")} value={selected} onChange={event => {
        const group = options.find(g => key(g) === event.target.value);
        if (group) onChange(value, baseFor(value, fields, group));
      }}>
        {!selected && <option disabled value="">请重新选择</option>}
        {options.map((g, i) => <option key={i} value={key(g)}>{g.axis === "row" ? "行" : "列"} · {headers[g.field - offset]}</option>)}
      </select>
    </label>}
    {item && selected && items.length > 200 && <label className="ss-pivot__display">
      <span>查找基准项</span>
      <input type="search" aria-label={name.replace("值显示方式", "查找基准项")} value={query}
        placeholder="输入名称筛选" onChange={e => setSearch({ group: selected, query: e.target.value })} />
      <small>{matches.length > 200 ? "匹配 " + matches.length + " 项，显示前 200 项，可输入完整名称定位。" : "匹配 " + matches.length + " 项"}</small>
    </label>}
    {base && item && selected && <label className="ss-pivot__display">
      <span>基准项</span>
      <select aria-label={name.replace("值显示方式", "基准项")} value={typeof item === "string" ? item : ":" + item.value}
        onChange={e => {
          const v = e.target.value;
          onChange(value, { ...base, item: v === "previous" || v === "next" ? v : { value: v.slice(1) } });
        }}>
        <option value="previous">上一项</option>
        <option value="next">下一项</option>
        {missing && <option disabled value={":" + item.value}>{caption(item.value)}（不在当前结果）</option>}
        {visible.map(v => <option key={v} value={":" + v}>{caption(v)}</option>)}
      </select>
      {missing && <small>当前分组中没有此项，比较结果将留空。</small>}
    </label>}
  </>;
}
