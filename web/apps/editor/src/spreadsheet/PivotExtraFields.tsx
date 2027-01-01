import { PivotDisplay, displays, displayKeys, baseFor } from "./PivotDisplay.js";
import type { PivotAggregation, PivotFields, PivotLevel, PivotMeasure } from "@open-office/schema/artifact";

export const modes = { sum: "求和", count: "计数", average: "平均值", max: "最大值", min: "最小值" } as const;
const axes = { rowField: "行分组", columnField: "列分组", valueField: "汇总指标" } as const;
type Axis = keyof typeof axes;
type Item = PivotLevel | PivotMeasure;

function itemsOf(f: PivotFields, axis: Axis): Item[] {
  if (axis === "valueField") return [{ field: f.valueField, aggregation: f.aggregation, showAs: f.showAs, base: f.base, label: f.valueLabel }, ...f.additionalValues ?? []];
  if (axis === "rowField") return [{ field: f.rowField, sort: f.rowSort, label: f.rowLabel }, ...f.rowLevels ?? []];
  return f.columnField == null ? [] : [{ field: f.columnField, sort: f.columnSort, label: f.columnLabel }, ...f.columnLevels ?? []];
}

type GroupAxis = Exclude<Axis, "valueField">;

function visibleParents(f: PivotFields, axis: GroupAxis): boolean[] {
  const row = axis === "rowField";
  const enabled = row ? f.rowSubtotals : f.columnSubtotals;
  const hidden = row ? f.hiddenRowSubtotals : f.hiddenColumnSubtotals;
  return itemsOf(f, axis).slice(0, -1).map((_, depth) => !!enabled && !hidden?.includes(depth));
}

function withSubtotals(f: PivotFields, axis: GroupAxis, visible: boolean[]): PivotFields {
  const enabled = visible.some(Boolean);
  const hidden = enabled ? visible.flatMap((show, depth) => show ? [] : [depth]) : [];
  return axis === "rowField"
    ? { ...f, rowSubtotals: enabled, hiddenRowSubtotals: hidden }
    : { ...f, columnSubtotals: enabled, hiddenColumnSubtotals: hidden };
}

function withItems(f: PivotFields, axis: Axis, items: Item[]): PivotFields {
  if (axis === "valueField") {
    const [first, ...additionalValues] = items as PivotMeasure[];
    return { ...f, valueField: first.field, valueLabel: first.label, aggregation: first.aggregation, showAs: first.showAs, base: first.base, additionalValues };
  }
  const [first, ...rest] = items as PivotLevel[];
  const previous = itemsOf(f, axis);
  const visible = visibleParents(f, axis);
  // A moved parent keeps its checkbox. A new parent inherits the axis switch.
  const next = items.slice(0, -1).map((item, depth) => {
    const old = previous.findIndex(p => p.field === item.field);
    return visible[old < 0 ? depth : old] ?? visible.some(Boolean);
  });
  return withSubtotals(axis === "rowField"
    ? { ...f, rowField: first.field, rowLabel: first.label, rowSort: first.sort, rowLevels: rest }
    : { ...f, columnField: first.field, columnLabel: first.label, columnSort: first.sort, columnLevels: rest },
    axis, next);
}

function nextItem(fields: PivotFields, axis: Axis, items: Item[], columns: number[]): Item | undefined {
  if (items.length >= 8) return;
  if (axis === "valueField") {
    const measures = items as PivotMeasure[];
    for (const field of new Set([fields.valueField, ...columns])) {
      for (const aggregation of Object.keys(modes) as PivotAggregation[]) {
        if (!measures.some(m => m.field === field && m.aggregation === aggregation && (m.showAs ?? "normal") === "normal")) return { field, aggregation, label: null };
      }
    }
    return;
  }
  const available = columns.filter(c => !items.some(item => item.field === c));
  const used = new Set(Object.keys(axes).flatMap(k => itemsOf(fields, k as Axis).map(v => v.field)));
  const field = available.find(c => !used.has(c)) ?? available.find(c => c !== fields.valueField) ?? available[0];
  if (field !== undefined) return { field, sort: null, label: null };
}

export function PivotExtraFields({ fields, axis, headers, offset, baseItems, onChange }: {
  fields: PivotFields; axis: Axis; headers: string[]; offset: number; baseItems?: Record<number, string[]>; onChange: (next: PivotFields) => void;
}) {
  const items = itemsOf(fields, axis);
  const next = nextItem(fields, axis, items, headers.map((_, i) => i + offset));
  // A comparison reuses the primary field and aggregation. Keep the existing
  // Add action for another measure, e.g. count next to sum.
  const compare = axis === "valueField" && items.length < 8
    ? displayKeys.find(mode => !(items as PivotMeasure[]).some(item => item.field === fields.valueField &&
        item.aggregation === fields.aggregation && (item.showAs ?? "normal") === mode))
    : undefined;
  const update = (list: Item[]) => onChange(withItems(fields, axis, list));
  const parents = axis === "valueField" ? [] : visibleParents(fields, axis);
  const title = axis === "rowField" ? "行小计" : "列小计";
  return <>
    {axis !== "valueField" && parents.length > 0 && <div>
      <label className="ss-pivot__subtotal">
        <input type="checkbox" aria-label={"显示" + title} checked={parents.every(Boolean)}
          ref={node => { if (node) node.indeterminate = parents.some(Boolean) && !parents.every(Boolean); }}
          onChange={e => onChange(withSubtotals(fields, axis, parents.map(() => e.target.checked)))} />
        显示{title}
      </label>
      {parents.length > 1 && <div className="ss-pivot__subtotal-levels">
        {parents.map((checked, i) => {
          const name = items[i].label || headers[items[i].field - offset];
          return <label key={i} className="ss-pivot__subtotal">
            <input type="checkbox" aria-label={title + " " + (i + 1) + " " + name} checked={checked}
              onChange={e => onChange(withSubtotals(fields, axis, parents.map((v, j) => i === j ? e.target.checked : v)))} />
            <span>{name}</span>
          </label>;
        })}
      </div>}
    </div>}
    {items.map((item, index) => {
      if (!index) return null;
      const name = axes[axis] + " " + (index + 1);
      const set = (patch: Partial<Item>) => update(items.map((old, i) => i === index ? { ...old, ...patch } : old));
      const select = (field: number) => {
        if (headers[field - offset] != null) set({ field });
      };
      return <div className="ss-pivot__extra" role="group" aria-label={name} key={index}
        onDragOver={e => { if (e.dataTransfer.types.includes("application/x-pivot-field")) e.preventDefault(); }}
        onDrop={e => {
          const value = e.dataTransfer.getData("application/x-pivot-field");
          if (value) { e.preventDefault(); select(Number(value)); }
        }}>
        <div className="ss-pivot__extra-title">
          <span>{name}</span>
          <button type="button" aria-label={"上移" + name} onClick={() => {
            const moved = [...items];
            [moved[index - 1], moved[index]] = [item, moved[index - 1]];
            update(moved);
          }}>上移</button>
          <button type="button" aria-label={"移除" + name} onClick={() => update(items.filter((_, i) => i !== index))}>移除</button>
        </div>
        <select aria-label={name + "字段"} value={item.field} onChange={e => select(Number(e.target.value))}>
          {headers.map((h, i) => <option key={i} value={i + offset}>{h}</option>)}
        </select>
        {"aggregation" in item ?
          <select aria-label={name + "方式"} value={item.aggregation} onChange={e => set({ aggregation: e.target.value as PivotAggregation })}>
            {Object.entries(modes).map(([key, label]) => <option key={key} value={key}>{label}</option>)}
          </select> :
          <select aria-label={name + "排序"} value={item.sort ?? ""} onChange={e => set({ sort: (e.target.value || null) as PivotLevel["sort"] })}>
            <option value="">源顺序</option><option value="ascending">升序</option><option value="descending">降序</option>
          </select>}
        {"aggregation" in item && <PivotDisplay name={name + "值显示方式"} value={item.showAs}
          fields={fields} headers={headers} offset={offset} base={item.base} baseItems={baseItems}
          onChange={(showAs, base) => set({ showAs, base })} />}
        <input aria-label={name + "名称"} placeholder="自定义名称（可选）" maxLength={128} value={item.label ?? ""}
          onChange={e => set({ label: e.target.value.trim() ? e.target.value : null })}/>
      </div>;
    })}
    <div className="ss-pivot__add-actions">
      <button type="button" className="ss-pivot__add" aria-label={"添加" + axes[axis]} disabled={!next}
        onClick={() => next && update([...items, next])}>
        <span aria-hidden="true">＋</span> 添加{axes[axis]}
      </button>
      {compare && <button type="button" className="ss-pivot__add" aria-label={"并排显示" + displays[compare][0]}
        onClick={() => update([...items, { ...(items[0] as PivotMeasure), showAs: compare, base: baseFor(compare, fields) }])}>
        <span aria-hidden="true">＋</span> 并排显示{displays[compare][0]}
      </button>}
    </div>
  </>;
}
