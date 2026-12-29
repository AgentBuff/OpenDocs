import { relationLabel } from "./SmartReference.js";
import { useSmartGrid, type SmartGridEdit } from "./SmartGrid.js";
import { useState } from "react";
import type { SmartField, SmartView } from "@open-office/schema/artifact";
import { display, kinds, type RecordRow } from "./smartTable.js";

type RowProps = { fields: SmartField[]; rows: RecordRow[]; view: SmartView; open: (r: RecordRow) => void };
function Value({ field, value }: { field: SmartField; value: unknown }) {
  if (value == null) return <span className="st-dim">—</span>;
  if (field.kind === "relation") return <span className="st-tag">{relationLabel(value)}</span>;
  if (field.kind === "member") return <span className="st-tag">@{display(value)}</span>;
  if (field.kind === "image") return <img alt={field.name} src={String(value)} />;
  if (field.kind === "multiSelect") return <>{display(value).split(",").map(v =>
    <span key={v} className="st-tag" data-tone={field.options.indexOf(v) % 4}>{v}</span>)}</>;
  if (field.kind === "select")
    return (
      <span className="st-tag" data-tone={field.options.indexOf(String(value)) % 4}>
        {display(value)}
      </span>
    );
  if (field.kind === "checkbox") return <span aria-label={display(value)}>{value ? "☑ 是" : "☐ 否"}</span>;
  return <>{display(value)}</>;
}
function title(row: RecordRow, fields: SmartField[]) {
  const i = fields.findIndex((f, i) => f.kind !== "image" && row.values[i] != null);
  return i < 0 ? "记录 " + row.row : display(row.values[i]);
}
function groups({ fields, view, rows }: RowProps) {
  const column = view.group;
  const buckets = new Map<string, RecordRow[]>();
  if (column != null && fields[column].kind === "select")
    for (const option of fields[column].options) buckets.set(option, []);
  for (const row of rows) {
    const key = column == null ? "" : display(row.values[column]);
    if (!buckets.has(key)) buckets.set(key, []);
    buckets.get(key)!.push(row);
  }
  if (!buckets.size) buckets.set("", []);
  return Array.from(buckets);
}
type Props = RowProps & {
  column: (index: number) => void;
  add: (defaults?: unknown[]) => void;
  move: (row: RecordRow, changes: Map<number, unknown>, expected: number) => void;
  manage: boolean;
  editable: boolean;
  gridEdit?: SmartGridEdit;
};
export function SmartRows(props: Props) {
  const { fields, rows, view, open, column, move, add, manage, editable } = props;
  const [drag, dragRow] = useState<{record: RecordRow; revision: number; view: string}>();
  const [limit, expand] = useState(200);
  const visible = { ...props, rows: rows.slice(0, limit) };
  const more = rows.length > limit && <button onClick={() => expand(limit + 200)}>显示更多记录</button>;
  // Preserve group boundaries even when two values contain the display separator.
  const sections = groups(visible).map(([key, items]) => ({ path: [key], items }));
  let grouped = sections;
  for (const column of view.subgroups ?? []) {
    grouped = grouped.flatMap(({ path, items }) => {
      const bins = new Map<string, RecordRow[]>();
      for (const row of items) {
        const key = display(row.values[column]);
        if (!bins.has(key)) bins.set(key, []);
        bins.get(key)!.push(row);
      }
      return bins.size ? Array.from(bins, ([key, items]) => ({ path: [...path, key], items })) : [{ path, items }];
    });
  }
  const { cell, quickEditor, append } = useSmartGrid(
    view.kind === "grid" ? props.gridEdit : undefined,
    grouped.flatMap(({ items }) => items), fields, rows.length <= limit,
  );
  const grid = (items: RecordRow[]) => (
    <table>
      <thead>
        <tr>
          <th>#</th>
          {fields.map((f, i) => (
            <th key={i}>
              <button
                disabled={!manage}
                aria-label={"设置列类型 " + f.name}
                onClick={() => column(i)}
                onContextMenu={(e) => {
                  e.preventDefault();
                  if (manage) column(i);
                }}
              >
                <span>{kinds[f.kind]}</span> {f.name} ⌄
              </button>
            </th>
          ))}
          {manage && (
            <th>
              <button disabled={fields.length >= 128} onClick={() => column(fields.length)}>
                ＋ 添加列
              </button>
            </th>
          )}
        </tr>
      </thead>
      <tbody>
        {items.map((row) => (
          <tr key={row.row} onClick={() => open(row)}>
            <td>
              <button
                aria-label={"打开记录 " + row.row}
                onClick={(e) => {
                  e.stopPropagation();
                  open(row);
                }}
              >
                {row.row}
              </button>
            </td>
            {fields.map((f, i) => (
              <td key={i} {...cell(row, i)}>
                <Value field={f} value={row.values[i]} />
              </td>
            ))}
            {manage && <td />}
          </tr>
        ))}
      </tbody>
      {append && <tfoot>
        <tr>
          <td>＋</td>
          {fields.map((f, i) => (
            <td key={i} {...cell(append, i)}>{i === 0 ? "点击录入新记录" : f.name}</td>
          ))}
          {manage && <td />}
        </tr>
      </tfoot>}
    </table>
  );
  const canMove = editable && view.group != null && props.gridEdit && !props.gridEdit.busy;
  const boardKey = JSON.stringify([view.name,view.group,view.subgroups]);
  const groupColumns = [view.group!, ...(view.subgroups ?? [])];
  // A displayed value is not a cell value. Keep the original number, checkbox,
  // date or list. An empty primary lane has no subgroups to overwrite.
  const laneValues = ({path,items}:typeof grouped[number]) => {
    const changes = new Map<number,unknown>();
    path.forEach((label,i) => {
      const column = groupColumns[i];
      changes.set(column, items.length ? items[0].values[column] : label || undefined);
    });
    return changes;
  };
  const cards = (items: RecordRow[], board: boolean) => (
    <div className={board ? "st-stack" : "st-gallery"}>
      {items.map((r) => (
        <button
          className="st-card"
          key={r.row}
          onClick={() => open(r)}
          draggable={!!(board && canMove)}
          aria-keyshortcuts={board && canMove ? "Alt+ArrowLeft Alt+ArrowRight" : undefined}
          title={board && canMove ? "拖动或按 Alt + 左右方向键移动到其他分组" : undefined}
          onKeyDown={e => {
            if (!board || !canMove || !e.altKey || !["ArrowLeft","ArrowRight"].includes(e.key)) return;
            e.preventDefault();
            e.stopPropagation();
            const at = grouped.findIndex(g => g.items.includes(r));
            const target = grouped[at + (e.key === "ArrowRight" ? 1 : -1)];
            if (target) move(r,laneValues(target),props.gridEdit!.revision);
          }}
          onDragStart={(e) => {
            if (!board || !canMove) { e.preventDefault(); return; }
            dragRow({record:r, revision:props.gridEdit!.revision, view:boardKey});
            e.dataTransfer.setData("text/plain", String(r.row));
          }}
          onDragEnd={() => dragRow(undefined)}
        >
          {fields.map(
            (f, i) => f.kind === "image" && r.values[i] != null && <Value key={i} field={f} value={r.values[i]} />,
          )}
          <strong>{title(r, fields)}</strong>
          {fields.map(
            (f, i) =>
              f.kind !== "image" &&
              i !== view.group &&
              (i !== 0 || fields[0].kind !== "text") &&
              r.values[i] != null && (
                <span className="st-detail" key={i}>
                  <small>{f.name}</small>
                  <Value field={f} value={r.values[i]} />
                </span>
              ),
          )}
        </button>
      ))}
    </div>
  );
  if (view.kind === "calendar") return <Calendar {...props} />;
  if (view.kind === "gantt") return <Gantt {...props} />;
  if (view.kind === "board")
    return (
      <>
        <div className="st-board">
          {grouped.map(({path, items}) => (
            <section
              key={JSON.stringify(path)}
              aria-label={path.map(key => key || "未分组").join(" / ")}
              onDragOver={(e) => {
                if (drag && canMove) e.preventDefault();
              }}
              onDrop={(e) => {
                if (!drag || !canMove) return;
                e.preventDefault();
                if (drag.view === boardKey) move(drag.record, laneValues({path,items}), drag.revision);
                dragRow(undefined);
              }}
            >
              <h3>
                {path.map(key => key || "未分组").join(" / ")} <small>{items.length}</small>
              </h3>
              {cards(items, true)}
              {editable && (
                <button
                  onClick={() => {
                    const defaults: unknown[] = [];
                    for (const [column,value] of laneValues({path,items})) defaults[column] = value;
                    add(defaults);
                  }}
                >
                  ＋ 添加记录
                </button>
              )}
            </section>
          ))}
        </div>
        {more}
      </>
    );
  return (
    <>
      {quickEditor}
      {grouped.map(({ path, items }) => (
        <section key={JSON.stringify(path)}>
          {view.group != null && (
            <h3>
              {path.map(key => key || "未分组").join(" / ")} · {items.length}
            </h3>
          )}
          {view.kind === "gallery" ? cards(items, false) : grid(items)}
        </section>
      ))}
      {more}
    </>
  );
}

const pad = (n: number) => String(n).padStart(2, "0");
function Calendar({ fields, rows, view, open, editable, add }: Props) {
  const col = view.start!;
  const today = new Date();
  const current = today.getFullYear() + "-" + pad(today.getMonth() + 1);
  const [month, set] = useState(() => String(rows.find((r) => r.values[col])?.values[col] ?? current).slice(0, 7));
  const [year, m] = month.split("-").map(Number);
  const first = new Date(month + "-01T00:00:00Z");
  const offset = (first.getUTCDay() + 6) % 7;
  const step = (delta: number) => {
    const date = new Date(first);
    date.setUTCMonth(date.getUTCMonth() + delta);
    if (date.getUTCFullYear() > 0 && date.getUTCFullYear() <= 9999) set(date.toISOString().slice(0, 7));
  };
  const end = new Date(first);
  end.setUTCMonth(end.getUTCMonth() + 1, 0);
  const entries = new Map<string, RecordRow[]>();
  for (const r of rows) {
    const key = display(r.values[col]);
    if (!entries.has(key)) entries.set(key, []);
    entries.get(key)!.push(r);
  }
  const list = (key: string) =>
    entries.get(key)?.map((r) => (
      <button key={r.row} onClick={() => open(r)}>
        {title(r, fields)}
      </button>
    ));
  return (
    <section className="st-calendar">
      <div className="st-actions">
        <button aria-label="上月" onClick={() => step(-1)}>
          ‹
        </button>
        <strong>
          {year} 年 {m} 月
        </strong>
        <button aria-label="下月" onClick={() => step(1)}>
          ›
        </button>
        <button onClick={() => set(current)}>本月</button>
      </div>
      <div className="st-month">
        {[..."一二三四五六日"].map((d) => (
          <small key={d}>周{d}</small>
        ))}
        {Array.from({ length: Math.ceil((end.getUTCDate() + offset) / 7) * 7 }, (_, i) => {
          const n = i - offset + 1,
            day = month + "-" + pad(n);
          if (n < 1 || n > end.getUTCDate()) return <div key={i} className="st-out" />;
          return (
            <div key={i}>
              <button
                aria-label={"新建于 " + day}
                disabled={!editable}
                onClick={() => {
                  const a: unknown[] = [];
                  a[col] = day;
                  add(a);
                }}
              >
                {n}
              </button>
              {list(day)}
            </div>
          );
        })}
      </div>
      {entries.has("") && <div className="st-actions">未排期 {list("")}</div>}
    </section>
  );
}
function Gantt({ rows, fields, view, open }: RowProps) {
  const bars = rows.map((r) => {
    const start = display(r.values[view.start!]),
      end = display(r.values[view.end!]) || start;
    return { r, start, end, from: Date.parse(start), to: Date.parse(end) };
  });
  const day = 86400000;
  let min = Infinity,
    max = -Infinity;
  for (const { from, to } of bars)
    if (from <= to) {
      min = Math.min(min, from);
      max = Math.max(max, to);
    }
  const scale = 100 / (max - min + day);
  return (
    <div className="st-gantt">
      {min <= max && (
        <div>
          <strong>事项</strong>
          <span>
            {new Date(min).toISOString().slice(0, 10)} — {new Date(max).toISOString().slice(0, 10)}
          </span>
        </div>
      )}
      {bars.map(({ r, start, end, from, to }) => (
        <button key={r.row} onClick={() => open(r)}>
          <strong>
            {title(r, fields)}
            <small>{!start ? "未排期" : from > to ? "截止早于开始" : start + " 至 " + end}</small>
          </strong>
          <span>
            {from <= to && (
              <i style={{ left: (from - min) * scale + "%", width: (to - from + day) * scale + "%" }} />
            )}
          </span>
        </button>
      ))}
    </div>
  );
}

export function Summary({ fields, rows }: Pick<RowProps, "fields" | "rows">) {
  return (
    <section className="st-summary">
      {fields.map((f, i) => {
        const values = rows.map((r) => r.values[i]).filter((v) => v != null);
        const total = f.kind === "number" ? values.reduce<number>((a, n) => a + Number(n), 0) : 0;
        const choices = f.kind === "checkbox" ? ["是", "否"] : f.options;
        return (
          <section key={i}>
            <h3>{f.name}</h3>
            <strong>{values.length} 条有值</strong>
            {f.kind === "number" && !!values.length && (
              <p>
                合计 {total.toLocaleString("zh-CN")} · 平均 {(total / values.length).toLocaleString("zh-CN")}
              </p>
            )}
            {choices.map((s) => {
              const n = values.filter((v) => display(v) === s).length;
              return (
                <div key={s}>
                  {s} · {n}
                  <meter value={n} max={rows.length || 1} />
                </div>
              );
            })}
          </section>
        );
      })}
    </section>
  );
}
