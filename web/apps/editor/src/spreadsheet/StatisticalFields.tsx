import type { ConditionalPredicate } from "@open-office/schema/artifact";

export type StatisticalPredicate = Extract<ConditionalPredicate, { type: "top10" | "aboveAverage" }>;

export function validStatistic(rule: StatisticalPredicate) {
  return rule.type !== "top10" || (Number.isInteger(rule.value.rank) && rule.value.rank > 0 &&
    rule.value.rank <= (rule.value.percent ? 100 : 1000));
}

export function StatisticalFields({ predicate, change }: {
  predicate: StatisticalPredicate; change: (value: StatisticalPredicate) => void;
}) {
  if (predicate.type === "top10") {
    const value = predicate.value;
    const update = (patch: Partial<typeof value>) => change({ type: "top10", value: { ...value, ...patch } });
    return <>
      <div className="ss-cf-line">
        <select aria-label="排名方向" value={value.bottom ? "bottom" : "top"} onChange={e => update({ bottom: e.target.value === "bottom" })}>
          <option value="top">前</option><option value="bottom">后</option>
        </select>
        <input aria-label="排名数值" type="number" min={1} max={value.percent ? 100 : 1000} step={1}
          value={value.rank || ""} onChange={e => update({ rank: Number(e.target.value) })} />
        <select aria-label="排名单位" value={value.percent ? "percent" : "items"} onChange={e => update({ percent: e.target.value === "percent" })}>
          <option value="items">项</option><option value="percent">%</option>
        </select>
      </div>
      {!validStatistic(predicate) && <div role="alert">请输入 1 到 {value.percent ? 100 : 1000} 的整数。</div>}
    </>;
  }
  const value = predicate.value;
  const update = (patch: Partial<typeof value>) => change({ type: "aboveAverage", value: { ...value, ...patch } });
  return <>
    <div className="ss-cf-line">
      <select aria-label="平均值方向" value={value.above ? "above" : "below"} onChange={e => update({ above: e.target.value === "above" })}>
        <option value="above">高于平均值</option><option value="below">低于平均值</option>
      </select>
      <select aria-label="标准差倍数" value={value.deviations} onChange={e => update({ deviations: Number(e.target.value) })}>
        <option value={0}>不偏移</option>
        {[1, 2, 3].map(n => <option key={n} value={n}>{n} 个标准差</option>)}
      </select>
    </div>
    <label><input type="checkbox" checked={value.equal} onChange={e => update({ equal: e.target.checked })} />包含等于临界值的数字</label>
  </>;
}
