import { useState } from "react";
import type { SmartChart } from "@open-office/schema/artifact";
import { InsightEditor, type Editing, type InsightProps } from "./SmartInsightEditor.js";
import { display, type RecordRow } from "./smartTable.js";

const kinds = { bar: "条形图", column: "柱状图", line: "折线图", donut: "环形图", metric: "指标卡" };
const measures = { count: "记录数", sum: "求和", average: "平均值" };
const format = new Intl.NumberFormat("zh-CN", { maximumFractionDigits: 4 });
const color = (i: number) => ["#14856d", "#527adc", "#dd9942", "#9269cc", "#ca607a", "#1d9bb0"][i % 6];
type Choice = { column: number; key: string };
const category = (row: RecordRow, i: number) => display(row.values[i]);
export function summarize(rows: RecordRow[], c: SmartChart) {
  const groups = new Map<string, { count: number; total: number; nums: number }>();
  for (const row of rows) {
    const key = c.group == null ? "" : category(row, c.group);
    const g = groups.get(key) ?? { count: 0, total: 0, nums: 0 };
    const v = c.value == null ? undefined : row.values[c.value];
    g.count++;
    if (typeof v === "number") {
      g.nums++;
      g.total += v;
    }
    groups.set(key, g);
  }
  return Array.from(groups, ([key, g]) => ({
    key,
    label: key || "（空白）",
    value:
      c.aggregation === "count" ? g.count : !g.nums ? null : c.aggregation === "sum" ? g.total : g.total / g.nums,
  }));
}
type Point = ReturnType<typeof summarize>[number];
const num = (v: number | null) => (v == null || !Number.isFinite(v) ? "—" : format.format(v));
// Two arcs also describe an entire circle when only one group has a positive value.
function arc(start: number, end: number) {
  const point = (percent: number) => {
    const angle = (percent * Math.PI) / 50;
    return 52 + 40 * Math.sin(angle) + " " + (52 - 40 * Math.cos(angle));
  };
  return "M " + point(start) + " A 40 40 0 0 1 " + point((start + end) / 2) + " A 40 40 0 0 1 " + point(end);
}
function Plot({
  chart: c,
  rows,
  choice,
  pick,
}: {
  chart: SmartChart;
  rows: RecordRow[];
  choice?: Choice;
  pick: (key: string) => void;
}) {
  const data = summarize(rows, c);
  if (c.kind === "metric")
    return <output>{data.length ? num(data[0].value) : c.aggregation === "count" ? "0" : "—"}</output>;
  if (!data.length) return <p>没有匹配的数据</p>;
  const points = data.slice(0, 80);
  const values = points.map((p) => p.value ?? 0);
  const hi = Math.max(...values, 0),
    lo = Math.min(...values, 0);
  if (values.some((v) => !Number.isFinite(v)) || !Number.isFinite(hi - lo))
    return <p>数值超出可显示范围，请缩小筛选范围。</p>;
  const span = hi - lo || 1;
  const y = (v: number) => 12 + (106 * (hi - v)) / span;
  const x = (i: number) => ((i + 0.5) * 380) / points.length;
  const selected = (p: Point) => choice?.column === c.group && choice?.key === p.key;
  let sum = values.reduce((a, b) => a + b, 0),
    offset = 0;
  const donut = c.kind === "donut" && lo >= 0 && sum > 0 && Number.isFinite(sum);
  return (
    <>
      {data.length > 80 && <small>共 {data.length} 组，图中显示前 80 组。可搜索缩小范围。</small>}
      {c.kind === "donut" && !donut && <small>包含负值或总量为零，仅显示明细。</small>}
      {(c.kind === "line" || c.kind === "column") && (
        <svg role="img" aria-label={kinds[c.kind]} viewBox="0 0 380 128">
          <line x1={0} y1={y(0)} x2={380} y2={y(0)} stroke="currentColor" opacity=".3" />
          {points.map((p, i) =>
            p.value == null ? null : (
              <g
                key={p.key}
                fill={color(i)}
                onClick={() => pick(p.key)}
                opacity={choice && choice.column === c.group && !selected(p) ? 0.45 : 1}
              >
                <title>{p.label + " · " + num(p.value)}</title>
                {c.kind === "line" ? (
                  <>
                    {i > 0 && points[i - 1].value != null && (
                      <line
                        x1={x(i - 1)}
                        x2={x(i)}
                        y1={y(values[i - 1])}
                        y2={y(p.value)}
                        stroke="#14856d"
                        strokeWidth="2"
                      />
                    )}
                    <circle cx={x(i)} cy={y(p.value)} r={4} />
                  </>
                ) : (
                  <rect
                    x={x(i) - Math.min(28, 124 / points.length)}
                    width={Math.min(56, 248 / points.length)}
                    y={y(Math.max(0, p.value))}
                    height={Math.max(1, Math.abs(y(p.value) - y(0)))}
                    rx="2"
                  />
                )}
              </g>
            ),
          )}
        </svg>
      )}
      <div className={donut ? "st-ring" : ""}>
        {donut && (
          <svg viewBox="0 0 104 104" role="img" aria-label="环形图">
            {points.map((p, i) => {
              const start = offset;
              const part = (values[i] / sum) * 100;
              offset += part;
              return (
                part > 0 && (
                  <path
                    d={arc(start, offset)}
                    key={p.key}
                    onClick={() => pick(p.key)}
                    fill="none"
                    stroke={color(i)}
                    strokeWidth={selected(p) ? 21 : 16}
                  >
                    <title>{p.label + " · " + num(p.value)}</title>
                  </path>
                )
              );
            })}
          </svg>
        )}
        <div className="st-key">
          {points.map((p, i) => (
            <button key={p.key} aria-pressed={selected(p)} onClick={() => pick(p.key)}>
              <i style={{ background: color(i) }} />
              <span>{p.label}</span>
              {c.kind === "bar" && (
                <b>
                  <i
                    style={{
                      background: color(i),
                      left: (100 * (Math.min(0, values[i]) - lo)) / span + "%",
                      width: (100 * Math.abs(values[i])) / span + "%",
                    }}
                  />
                </b>
              )}
              <strong>{num(p.value)}</strong>
            </button>
          ))}
        </div>
      </div>
    </>
  );
}

export function SmartDashboard(
  props: InsightProps<SmartChart> & {
    rows: RecordRow[];
    view: string;
    manage: boolean;
    open: (row: RecordRow) => void;
  },
) {
  const {
    table: { fields, dashboard: items = [] },
    revision,
    busy,
    manage,
    save,
    rows,
    view,
    open,
  } = props;
  const [draft, edit] = useState<Editing<SmartChart>>();
  const [choice, choose] = useState<Choice>();
  const [detail, show] = useState(false);
  const [limit, more] = useState(50);
  const group = fields.findIndex((f) => f.kind === "select");
  const first = group >= 0 ? group : fields.findIndex((f) => f.kind !== "image");
  const numeric = fields.findIndex((f) => f.kind === "number");
  const c = draft?.item;
  const patch = (change: Partial<SmartChart>) => {
    if (draft) edit({ ...draft, item: { ...draft.item, ...change } });
  };
  const filtered = choice ? rows.filter((r) => category(r, choice.column) === choice.key) : rows;
  function move(i: number, delta: number) {
    const next = items.slice();
    next.splice(i + delta, 0, ...next.splice(i, 1));
    save(next, revision);
  }
  const label = fields.findIndex((f) => f.kind !== "image");
  return (
    <section className="st-dashboard">
      <div className="st-insight-head">
        <div>
          <h2>仪表盘</h2>
          <small>
            {view} · {filtered.length} 条记录 · 点击分类联动筛选
          </small>
        </div>
        {choice && (
          <button onClick={() => choose(undefined)} aria-label="清除联动筛选">
            {fields[choice.column]?.name} · {choice.key || "（空白）"} ×
          </button>
        )}
        <button aria-pressed={detail} onClick={() => show(!detail)}>
          查看明细
        </button>
        {manage && (
          <button
            className="st-primary"
            disabled={items.length >= 32 || busy}
            onClick={() =>
              edit({
                index: items.length,
                revision,
                item: {
                  title: "记录分布",
                  kind: first < 0 ? "metric" : "bar",
                  aggregation: "count",
                  group: first < 0 ? undefined : first,
                  wide: false,
                },
              })
            }
          >
            添加图表
          </button>
        )}
      </div>
      {detail && (
        <div className="st-detail">
          {filtered.slice(0, limit).map((r) => (
            <button key={r.row} onClick={() => open(r)}>
              第 {r.row + 1} 行 · {display(r.values[label]) || "未命名"}
            </button>
          ))}
          {filtered.length > limit && <button onClick={() => more(limit + 50)}>更多明细</button>}
        </div>
      )}
      {!items.length && <p>还没有图表。{manage && "添加图表后会按当前视图和搜索结果实时汇总。"}</p>}
      <div className="st-charts">
        {items.map((chart, i) => (
          <article className={chart.wide ? "st-wide" : ""} key={i}>
            <div>
              <h3>{chart.title}</h3>
              <small>
                {[
                  chart.group != null && fields[chart.group].name,
                  chart.value != null && fields[chart.value].name,
                  measures[chart.aggregation],
                ]
                  .filter(Boolean)
                  .join(" · ")}
              </small>
            </div>
            <Plot
              rows={choice && choice.column === chart.group ? rows : filtered}
              chart={chart}
              choice={choice}
              pick={(key) =>
                choose(
                  choice?.column === chart.group && choice?.key === key
                    ? undefined
                    : { column: chart.group!, key },
                )
              }
            />
            {manage && (
              <div className="st-chart-actions">
                <button disabled={busy || i === 0} aria-label="前移图表" onClick={() => move(i, -1)}>
                  ←
                </button>
                <button disabled={busy || i === items.length - 1} aria-label="后移图表" onClick={() => move(i, 1)}>
                  →
                </button>
                <button
                  disabled={busy}
                  onClick={() =>
                    save(
                      items.map((v, j) => (i === j ? { ...v, wide: !v.wide } : v)),
                      revision,
                    )
                  }
                >
                  {chart.wide ? "半宽" : "全宽"}
                </button>
                <button disabled={busy} onClick={() => edit({ index: i, item: chart, revision })}>
                  编辑图表
                </button>
                <button disabled={busy} onClick={() => edit({ index: i, item: chart, revision, remove: true })}>
                  删除图表
                </button>
              </div>
            )}
          </article>
        ))}
      </div>
      {draft && c && (
        <InsightEditor config={props} editing={draft} items={items} entity="图表" close={() => edit(undefined)}>
          {draft.remove ? (
            <p>删除「{c.title}」？原始记录将保留。</p>
          ) : (
            <>
              <label>
                图表标题
                <input
                  aria-label="图表标题"
                  required
                  maxLength={80}
                  pattern=".*\S.*"
                  value={c.title}
                  onChange={(e) => patch({ title: e.target.value })}
                  onBlur={() => patch({ title: c.title.trim() })}
                />
              </label>
              <label>
                图表类型
                <select
                  aria-label="图表类型"
                  value={c.kind}
                  onChange={(e) =>
                    patch({
                      kind: e.target.value as SmartChart["kind"],
                      group: e.target.value === "metric" ? undefined : (c.group ?? first),
                    })
                  }
                >
                  {Object.entries(kinds).map(([k, v]) => (
                    <option key={k} value={k} disabled={first < 0 && k !== "metric"}>
                      {v}
                    </option>
                  ))}
                </select>
              </label>
              {c.kind !== "metric" && (
                <label>
                  分类字段
                  <select
                    aria-label="分类字段"
                    value={c.group}
                    onChange={(e) => patch({ group: Number(e.target.value) })}
                  >
                    {fields.map(
                      (f, i) =>
                        f.kind !== "image" && (
                          <option key={i} value={i}>
                            {f.name}
                          </option>
                        ),
                    )}
                  </select>
                </label>
              )}
              <label>
                汇总方式
                <select
                  aria-label="汇总方式"
                  value={c.aggregation}
                  onChange={(e) =>
                    patch({
                      aggregation: e.target.value as SmartChart["aggregation"],
                      value: e.target.value === "count" ? undefined : (c.value ?? numeric),
                    })
                  }
                >
                  {Object.entries(measures).map(([k, v]) => (
                    <option key={k} value={k} disabled={numeric < 0 && k !== "count"}>
                      {v}
                    </option>
                  ))}
                </select>
              </label>
              {c.aggregation !== "count" && (
                <label>
                  数值字段
                  <select
                    aria-label="数值字段"
                    value={c.value}
                    onChange={(e) => patch({ value: Number(e.target.value) })}
                  >
                    {fields.map(
                      (f, i) =>
                        f.kind === "number" && (
                          <option key={i} value={i}>
                            {f.name}
                          </option>
                        ),
                    )}
                  </select>
                </label>
              )}
            </>
          )}
        </InsightEditor>
      )}
    </section>
  );
}
