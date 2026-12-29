import { api } from "../api.js";
import { createContext, useContext, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { SheetModel, SmartView, SmartField, SmartTable } from "@open-office/schema/artifact";
import type { SemanticCommandInput } from "@open-office/sdk";
import { setSheetMetadataCommand } from "@open-office/spreadsheet-ui";
import { SmartSource, referenceOptions, relationLabel } from "./SmartReference.js";
import { RecordFields } from "./SmartFieldInput.js";
import {
  changeColumn,
  field,
  kinds,
  newView,
  projectedRows,
  recordCommands,
  records,
  views,
  type RecordRow,
} from "./smartTable.js";
import { SmartViewRules } from "./SmartViewRules.js";
import { SmartRows, Summary } from "./SmartTableViews.js";
import "./smart-table.css";
import { SmartDashboard } from "./SmartDashboard.js";
import { SmartAutomations } from "./SmartAutomations.js";
import "./smart-insights.css";

// Native dialogs live above the shared viewer's normal watermark layer.
export const SmartViewerLayer = createContext<React.ReactNode>(null);

type Props = {
  bookId: string;
  sheet: SheetModel;
  revision: number;
  saving: boolean;
  error: string | null;
  editable: boolean;
  ownerBook?: string;
  manage: boolean;
  submit: (commands: SemanticCommandInput[]) => Promise<boolean>;
  close: () => void;
};
type Deleted = NonNullable<SmartTable["deletedRecords"]>[number];
type Draft =
  | { kind: "row"; record: RecordRow; values: unknown[]; create: boolean; remove?: boolean; restore?: Deleted }
  | { kind: "field"; index: number; field: SmartField; choices: string }
  | { kind: "view"; index: number; view: SmartView; remove?: boolean }
  | { kind: "announcement"; text: string };
function dialogRef(el: HTMLDialogElement | null) {
  if (el && !el.open) el.showModal();
}
const entries = <T extends object>(obj: T) => Object.entries(obj) as [keyof T, string][];

export function SmartTableDesk({
  bookId,
  sheet,
  revision,
  saving,
  error,
  submit,
  close,
  manage,
  editable,
  ownerBook,
}: Props) {
  const layer = useContext(SmartViewerLayer);
  const table = sheet.metadata.smartTable!;
  const { fields, views: tabs } = table;
  const [index, select] = useState(0);
  const active = Math.min(index, tabs.length - 1),
    view = tabs[active];
  const [search, find] = useState(""),
    [message, report] = useState("");
  const [menu, showMenu] = useState(false),
    [pending, setPending] = useState(false);
  const [draft, update] = useState<Draft>();
  const [panel, setPanel] = useState<"stats" | "charts" | "rules" | "trash">();
  const stats = panel === "stats";
  function toggle(next: typeof panel) {
    showMenu(false);
    report("");
    setPanel(panel === next ? undefined : next);
  }
  const base = useRef(revision);
  const rows = useMemo(() => records(sheet), [sheet]);
  const shown = useMemo(() => projectedRows(rows, view, fields, search), [rows, view, fields, search]);
  const [formSeed, advance] = useState(0);
  const [submitted, showReceipt] = useState(false);
  const form = useRef<HTMLFormElement>(null);
  const busy = pending || saving;
  const nextRow = () => ({ row: (rows.at(-1)?.row ?? 0) + 1, values: [] });
  const begin = (d: Draft) => {
    base.current = revision;
    showMenu(false);
    report("");
    update(d);
  };
  function changeView(i: number) {
    select(i);
    setPanel(undefined);
    showMenu(false);
    find("");
    report("");
    showReceipt(false);
  }
  function setting(t: SmartTable) {
    return JSON.stringify(t) === JSON.stringify(table)
      ? []
      : [setSheetMetadataCommand(sheet.id, { ...sheet.metadata, smartTable: t })];
  }
  async function write(make: () => SemanticCommandInput[], expected: number, success?: () => void, allowQueued = false) {
    // A new cell edit can follow an optimistic local commit while it is syncing.
    // The session serializes submissions and rechecks the rendered snapshot.
    if (pending || (saving && !allowQueued)) return;
    if (revision !== expected) {
      report("内容已更新，请重新打开核对。未覆盖其他人的改动。");
      return;
    }
    setPending(true);
    report("");
    try {
      const commands = make();
      if (commands.length && !(await submit(commands))) {
        report("保存失败，请检查列类型、权限和当前版本。");
        return;
      }
      update(undefined);
      success?.();
    } catch (e) {
      report(e instanceof Error ? e.message : "操作失败");
    } finally {
      setPending(false);
    }
  }
  const deleted = table.deletedRecords ?? [];
  const canRecycle = !!ownerBook && manage && editable;
  const latest = useRef(revision);
  useLayoutEffect(() => { latest.current = revision; }, [revision]);
  async function previewDeleted(entry: Deleted) {
    if (!ownerBook || !canRecycle || busy) return;
    setPending(true);
    report("");
    try {
      const { artifact } = await api.getSnapshot(ownerBook, entry.revision);
      if (latest.current !== revision) return report("内容已更新，请重新选择记录。");
      const original = artifact.payload.kind === "spreadsheet"
        ? artifact.payload.data.sheets.find(s => s.id === sheet.id) : undefined;
      const old = original?.metadata.smartTable;
      if (!original || !old || old.fields.some((f, i) => fields[i]?.name !== f.name || fields[i]?.kind !== f.kind))
        return report("列名或类型已变化，请在历史版本中核对原记录。");
      const record = records(original).find(r => r.row === entry.row);
      if (!record) return report("历史版本中没有这条记录。");
      const target = rows.some(r => r.row === entry.row) ? nextRow() : { row: entry.row, values: [] };
      begin({ kind: "row", create: true, record: target, values: record.values.slice(), restore: entry });
    } catch {
      report("无法访问此历史版本，请检查权限或网络后重试。");
    } finally {
      setPending(false);
    }
  }
  const save = () => {
    if (!draft) return;
    if (!editable || (draft.kind !== "row" && !manage)) return;
    const d = draft;
    if (d.kind === "row") {
      void write(() => {
        const commands = recordCommands(sheet, d.record, d.values, d.remove);
        if (d.restore) {
          if (!canRecycle || !deleted.some(r => r.row === d.restore!.row && r.revision === d.restore!.revision))
            throw new Error("记录已恢复或权限已变化。");
          commands.push(...setting({ ...table, deletedRecords: deleted.filter(r =>
            r.row !== d.restore!.row || r.revision !== d.restore!.revision) }));
        } else if (d.remove && canRecycle) {
          const deletedRecords = [{ row: d.record.row, revision }, ...deleted].slice(0, 1000);
          commands.push(...setting({ ...table, deletedRecords }));
        }
        return commands;
      }, base.current, d.restore ? () => changeView(active) : undefined);
    } else if (d.kind === "announcement") {
      void write(() => setting({ ...table, announcement: d.text.trim() }), base.current);
    } else if (d.kind === "field") {
      const f = {
        ...d.field,
        name: d.field.name.trim(),
        options:
          (d.field.kind === "select" || d.field.kind === "multiSelect")
            ? d.choices
                .split(/[，,\n]/)
                .map((s) => s.trim())
                .filter(Boolean)
            : [],
      };
      void write(() => changeColumn(sheet, rows, d.index, f), base.current);
    } else {
      const v = { ...d.view, name: d.view.name.trim() };
      const next = tabs.slice();
      if (d.remove) next.splice(d.index, 1);
      else {
        if (!v.name || tabs.some((t, i) => t.name === v.name && i !== d.index)) {
          report("请填写不重复的视图名称");
          return;
        }
        if (v.kind === "board" && v.group == null) {
          report("请先添加可分组的列");
          return;
        }
        if (
          ((v.kind === "calendar" || v.kind === "gantt") && v.start == null) ||
          (v.kind === "gantt" && v.end == null)
        ) {
          report("请先在表格视图添加日期列");
          return;
        }
        if (v.conditions?.some(c => !c.query.trim())) {
          report("请填写附加筛选值或移除空条件");
          return;
        }
        next[d.index] = v;
      }
      void write(
        () => setting({ ...table, views: next }),
        base.current,
        () => changeView(d.remove ? 0 : d.index),
      );
    }
  };
  const setView = (patch: Partial<SmartView>) => {
    if (draft?.kind === "view") update({ ...draft, view: { ...draft.view, ...patch } });
  };
  function pick(
    v: SmartView,
    key: "group" | "start" | "end" | "filter" | "sort",
    label: string,
    required = false,
  ) {
    return (
      <label>
        {label}
        <select
          aria-label={label}
          value={v[key] ?? ""}
          onChange={(e) =>
            setView({
              [key]: e.target.value === "" ? undefined : Number(e.target.value),
              ...(key === "filter" ? { query: "" } : {}),
              ...(key === "sort" ? { thenBy: !e.target.value ? undefined : v.thenBy?.filter(s => s.column !== Number(e.target.value)) } : {}),
              ...(key === "group" ? { subgroups: !e.target.value ? undefined : v.subgroups?.filter(c => c !== Number(e.target.value)) } : {}),
            })
          }
        >
          {(!required || v[key] == null) && <option value="">{required ? "请选择" : "无"}</option>}
          {fields.map(
            (f, i) =>
              (key === "start" || key === "end" ? f.kind === "date" : f.kind !== "image") && (
                <option key={i} value={i}>
                  {f.name}
                </option>
              ),
          )}
        </select>
      </label>
    );
  }
  const open = (record: RecordRow) => begin({ kind: "row", create: false, record, values: record.values.slice() });
  const add = (a: unknown[] = []) => begin({ kind: "row", create: true, record: nextRow(), values: a });
  const column = (i: number) =>
    begin({
      kind: "field",
      index: i,
      field: fields[i] ?? field(""),
      choices: fields[i]?.options.join("\n") ?? "",
    });
  const inputs = (values: unknown[], set: (v: unknown[]) => void) => (
    <RecordFields {...{ fields, values, set, report, setPending }} readonly={!editable || busy} />
  );
  const rules = table.automations ?? [];
  const ownerNotice = rules.some((r) => r.enabled && r.trigger === "created" && !r.recipient && r.filter == null);
  function startOwnerNotice() {
    if (ownerNotice) {
      toggle("rules");
      return;
    }
    void write(
      () =>
        setting({
          ...table,
          automations: [
            ...rules,
            {
              id: crypto.randomUUID(),
              name: "新增记录提醒",
              enabled: true,
              trigger: "created",
              equals: "",
              recipient: "",
            },
          ],
        }),
      revision,
    );
  }
  const warning = message || error;
  useLayoutEffect(() => {
    form.current?.scrollTo(0, 0);
  }, [draft?.kind]);
  return (
    <SmartSource.Provider value={{ id: bookId, owner: ownerBook === bookId }}>
    <dialog
      className="st"
      aria-label="智能表"
      ref={dialogRef}
      onKeyDown={(e) => e.stopPropagation()}
      onCancel={(e) => {
        e.preventDefault();
        if (!busy) {
          if (menu) showMenu(false);
          else close();
        }
      }}
    >
      {!draft && layer}
      <header>
        <span className="st-mark">▦</span>
        <strong>{sheet.name}</strong>
        <small>智能表</small>
        <span className="st-spacer" />
        <small>{saving ? "正在保存…" : rows.length + " 条记录"}</small>
        <button onClick={close} disabled={busy}>
          返回工作表
        </button>
      </header>
      {table.announcement && <aside>{table.announcement}</aside>}
      <nav aria-label="智能表视图">
        {tabs.map((t, i) => (
          <button key={i} aria-pressed={i === active && !panel} onClick={() => changeView(i)}>
            {t.name}
          </button>
        ))}
        {manage && (
          <button
            aria-label="新建视图"
            aria-expanded={menu}
            disabled={tabs.length >= 32 || busy}
            onClick={() => showMenu(!menu)}
          >
            ＋ 新建视图
          </button>
        )}
      </nav>
      {menu && (
        <div className="st-choices">
          {entries(views).map(([kind, name]) => (
            <button
              key={kind}
              onClick={() => begin({ kind: "view", index: tabs.length, view: newView(kind, fields, tabs) })}
            >
              {name}视图
            </button>
          ))}
        </div>
      )}
      <div className="st-tools">
        {editable && (
          <button className="st-primary" disabled={busy} onClick={() => add()}>
            ＋ 新增记录
          </button>
        )}
        {manage && (
          <button disabled={busy} onClick={() => begin({ kind: "view", index: active, view })}>
            视图设置
          </button>
        )}
        {manage && (
          <button disabled={busy} onClick={() => begin({ kind: "announcement", text: table.announcement })}>
            表格公告
          </button>
        )}
        {canRecycle && <button aria-pressed={panel === "trash"} disabled={busy} onClick={() => toggle("trash")}>
          {panel === "trash" ? "关闭回收站" : "记录回收站"}
        </button>}
        <button aria-pressed={stats} onClick={() => toggle("stats")}>
          {stats ? "返回视图" : "数据统计"}
        </button>
        <button aria-pressed={panel === "charts"} onClick={() => toggle("charts")}>
          仪表盘
        </button>
        {manage && ownerBook && (
          <button aria-pressed={panel === "rules"} onClick={() => toggle("rules")}>
            自动化流程
          </button>
        )}
        <span className="st-spacer" />
        {panel !== "rules" && panel !== "trash" && (panel || view.kind !== "form") && (
          <input
            type="search"
            placeholder="搜索记录"
            aria-label="搜索记录"
            value={search}
            onChange={(e) => find(e.target.value)}
          />
        )}
      </div>
      {warning && !draft && <p role="alert">{warning}</p>}
      {submitted && !draft && <aside role="status">已提交到智能表</aside>}
      <main className="st-body" key={active} onClick={() => showMenu(false)}>
        {panel === "trash" && canRecycle ? (
          <section className="st-trash">
            <h2>记录回收站</h2>
            <p>保留最近 1,000 条删除记录的位置。恢复需要原版本访问权限，原行已占用时追加到末尾。</p>
            {!deleted.length && <p>暂无已删除的记录</p>}
            {deleted.map(entry => <div key={entry.revision + "/" + entry.row}>
              <span>记录 {entry.row} · 删除前版本 {entry.revision}</span>
              <button disabled={busy} onClick={() => void previewDeleted(entry)}>查看并恢复</button>
            </div>)}
          </section>
        ) : panel === "charts" ? (
          <SmartDashboard
            {...{ table, manage, busy, revision, layer, warning, open }}
            rows={shown}
            view={view.name}
            save={(dashboard, expected, done) => write(() => setting({ ...table, dashboard }), expected, done)}
          />
        ) : panel === "rules" && manage && ownerBook ? (
          <SmartAutomations
            {...{ table, busy, revision, layer, warning }}
            book={ownerBook}
            save={(automations, expected, done) => write(() => setting({ ...table, automations }), expected, done)}
          />
        ) : stats ? (
          <Summary fields={fields} rows={shown} />
        ) : view.kind === "form" ? (
          <FormEntry
            reminder={
              manage && ownerBook
                ? { enabled: ownerNotice, full: rules.length >= 16, activate: startOwnerNotice }
                : undefined
            }
            key={formSeed}
            title={view.name}
            busy={busy}
            revision={revision}
            render={inputs}
            editable={editable}
            submit={(values, expected) =>
              void write(
                () => recordCommands(sheet, nextRow(), values),
                expected,
                () => {
                  advance((n) => n + 1);
                  showReceipt(true);
                },
              )
            }
          />
        ) : (
          <SmartRows
            {...{ fields, rows: shown, view, open, column, add, editable, manage }}
            gridEdit={editable ? {
              sheet, revision, busy: pending, warning, report, layer,
              write: (make, expected, done) => write(make, expected, done, true),
              append: !search.trim() && !view.query.trim() && !view.conditions?.length && view.group == null && view.sort == null
                ? nextRow().row : undefined,
            } : undefined}
            move={(r, changes, expected) => {
              const values = r.values.slice();
              for (const [column, value] of changes) values[column] = value;
              void write(() => recordCommands(sheet, r, values), expected);
            }}
          />
        )}
        {!shown.length && view.kind !== "form" && !panel && (
          <p className="st-empty">{rows.length ? "没有匹配的记录" : "尚无记录，可通过「新增记录」开始填写。"}</p>
        )}
      </main>
      <footer>
        {panel === "trash" ? deleted.length + " 条已删除记录" : panel === "rules" ? (
          "整张智能表 · " + rows.length + " 条记录"
        ) : (
          <>
            {views[view.kind]}视图 · {shown.length} / {rows.length} 条记录
            {view.group != null && "　分组 · " + fields[view.group].name}
            {view.subgroups?.map(c => " / " + fields[c].name)}
            {view.query && "　筛选 · " + (view.filter != null && fields[view.filter].kind === "relation" ? relationLabel(view.query) : view.query)}
            {view.conditions?.map(c => "　" + fields[c.column].name + " · " + c.query)}
            {view.sort != null && "　" + fields[view.sort].name + (view.descending ? "降序" : "升序")}
            {view.thenBy?.map(s => " → " + fields[s.column].name + (s.descending ? "降序" : "升序"))}
          </>
        )}
      </footer>
      {draft && (
        <dialog
          ref={dialogRef}
          className="st-edit"
          aria-label="智能表编辑"
          onCancel={(e) => {
            e.preventDefault();
            e.stopPropagation();
            if (!busy) {
              update(undefined);
              report("");
            }
          }}
        >
          {layer}
          <form
            ref={form}
            onSubmit={(e) => {
              e.preventDefault();
              save();
            }}
          >
            <h2>
              {draft.kind === "row"
                ? draft.restore ? "恢复记录到第 " + draft.record.row + " 条" : draft.create
                  ? "新增记录"
                  : "记录详情"
                : draft.kind === "field"
                  ? draft.index === fields.length
                    ? "添加列"
                    : "设置列类型"
                  : draft.kind === "view"
                    ? views[draft.view.kind] + "视图设置"
                    : "表格公告"}
            </h2>
            <fieldset disabled={busy}>
              {draft.kind === "row" ? (
                draft.remove ? (
                  <p>确认删除这条记录？所有视图将同步移除。{canRecycle ? "可从记录回收站恢复。" : "受限工作表不保留回收站索引。"}</p>
                ) : (
                  inputs(draft.values, (values) => update({ ...draft, values }))
                )
              ) : draft.kind === "announcement" ? (
                <label>
                  公告内容
                  <textarea
                    autoFocus
                    maxLength={2000}
                    rows={6}
                    value={draft.text}
                    onChange={(e) => update({ ...draft, text: e.target.value })}
                  />
                </label>
              ) : draft.kind === "field" ? (
                <>
                  <label>
                    列名
                    <input
                      autoFocus
                      required
                      maxLength={80}
                      value={draft.field.name}
                      onChange={(e) => update({ ...draft, field: { ...draft.field, name: e.target.value } })}
                    />
                  </label>
                  <label>
                    列类型
                    <select
                      aria-label="列类型"
                      value={draft.field.kind}
                      onChange={(e) =>
                        update({ ...draft, field: { ...draft.field, kind: e.target.value as SmartField["kind"] } })
                      }
                    >
                      {entries(kinds).map(([k, n]) => (
                        <option key={k} value={k}>
                          {n}
                        </option>
                      ))}
                    </select>
                  </label>
                  {(draft.field.kind === "select" || draft.field.kind === "multiSelect") && (
                    <label>
                      选项
                      <textarea
                        placeholder="每行一个选项"
                        rows={5}
                        value={draft.choices}
                        onChange={(e) => update({ ...draft, choices: e.target.value })}
                      />
                    </label>
                  )}
                </>
              ) : draft.remove ? (
                <p>只删除此视图，保留全部记录。</p>
              ) : (
                <>
                  <label>
                    视图名称
                    <input
                      autoFocus
                      required
                      maxLength={80}
                      value={draft.view.name}
                      onChange={(e) => setView({ name: e.target.value })}
                    />
                  </label>
                  {["board", "gallery", "grid"].includes(draft.view.kind) &&
                    pick(draft.view, "group", "分组依据", draft.view.kind === "board")}
                  {["gantt", "calendar"].includes(draft.view.kind) && pick(draft.view, "start", "日期字段", true)}
                  {draft.view.kind === "gantt" && pick(draft.view, "end", "结束字段", true)}
                  {draft.view.kind !== "form" && (
                    <>
                      <div className="st-pair">
                        {pick(draft.view, "sort", "排序列")}
                        <label>
                          顺序
                          <select
                            aria-label="顺序"
                            value={draft.view.descending ? "desc" : "asc"}
                            onChange={(e) => setView({ descending: e.target.value === "desc" })}
                          >
                            <option value="asc">升序</option>
                            <option value="desc">降序</option>
                          </select>
                        </label>
                      </div>
                      <div className="st-pair">
                        {pick(draft.view, "filter", "筛选列")}
                        <label>
                          筛选值
                          {draft.view.filter != null && ["select","multiSelect","member","relation"].includes(fields[draft.view.filter].kind) ? (
                            <select
                              aria-label="筛选值"
                              value={draft.view.query}
                              onChange={(e) => setView({ query: e.target.value })}
                            >
                              <option value="">全部</option>
                              {referenceOptions(fields, rows, draft.view.filter, draft.view.query)}
                            </select>
                          ) : (
                            <input
                              aria-label="筛选值"
                              maxLength={200}
                              placeholder="包含文字"
                              value={draft.view.query}
                              onChange={(e) => setView({ query: e.target.value })}
                            />
                          )}
                        </label>
                      </div>
                      <SmartViewRules rows={rows} view={draft.view} fields={fields} update={setView} />
                    </>
                  )}
                </>
              )}
            </fieldset>
            {warning && <p role="alert">{warning}</p>}
            <div className="st-actions">
              {draft.kind === "row" && editable && !draft.create && !draft.remove && (
                <button
                  type="button"
                  className="st-danger"
                  disabled={busy}
                  onClick={() => update({ ...draft, remove: true })}
                >
                  删除记录
                </button>
              )}
              {draft.kind === "view" && draft.index < tabs.length && tabs.length > 1 && !draft.remove && (
                <button
                  type="button"
                  className="st-danger"
                  disabled={busy}
                  onClick={() => update({ ...draft, remove: true })}
                >
                  删除视图
                </button>
              )}
              <span className="st-spacer" />
              <button
                type="button"
                disabled={busy}
                onClick={() => {
                  update(undefined);
                  report("");
                }}
              >
                取消
              </button>
              {editable && (
                <button className="st-primary" type="submit" disabled={busy}>
                  {"remove" in draft && draft.remove ? "确认删除" : draft.kind === "row" && draft.restore ? "确认恢复" : "保存"}
                </button>
              )}
            </div>
          </form>
        </dialog>
      )}
    </dialog>
    </SmartSource.Provider>
  );
}

function FormEntry({
  reminder,
  title,
  busy,
  revision,
  render,
  submit,
  editable,
}: {
  title: string;
  busy: boolean;
  revision: number;
  editable: boolean;
  reminder?: { enabled: boolean; full: boolean; activate: () => void };
  render: (values: unknown[], set: (next: unknown[]) => void) => React.ReactNode;
  submit: (values: unknown[], revision: number) => void;
}) {
  const [values, set] = useState<unknown[]>([]);
  const [base, setBase] = useState<number>();
  return (
    <form
      className="st-form"
      onSubmit={(e) => {
        e.preventDefault();
        submit(values, base ?? revision);
      }}
    >
      <h2>{title}</h2>
      {reminder && (
        <div className="st-notice">
          <button
            type="button"
            disabled={busy || base != null || (!reminder.enabled && reminder.full)}
            onClick={reminder.activate}
          >
            {reminder.enabled ? "管理新增提醒" : "开启新增提醒"}
          </button>
          <small>
            {base != null
              ? "请先提交当前填写内容。"
              : !reminder.enabled && reminder.full
                ? "流程数量已达上限。"
                : "表单提交和其他新增记录均会通知文件所有者。"}
          </small>
        </div>
      )}
      <fieldset disabled={busy}>
        {render(values, (next) => {
          setBase(base ?? revision);
          set(next);
        })}
      </fieldset>
      {editable && (
        <button className="st-primary" disabled={busy}>
          提交记录
        </button>
      )}
    </form>
  );
}
