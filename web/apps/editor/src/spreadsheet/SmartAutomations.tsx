import { useState, useEffect } from "react";
import type { SmartRule } from "@open-office/schema/artifact";
import { api } from "../api.js";
import { InsightEditor, type Editing, type InsightProps } from "./SmartInsightEditor.js";
const triggers = { created: "新增记录", updated: "记录修改", due: "到期" };
const types = Object.keys(triggers) as SmartRule["trigger"][];
export function SmartAutomations(props: InsightProps<SmartRule> & { book: string }) {
  const {
    table: { fields, automations: items = [] },
    revision,
    save,
    busy,
    book,
  } = props;
  const [draft, edit] = useState<Editing<SmartRule>>();
  const [members, setMembers] = useState<string[]>();
  const [failed, fail] = useState(false);
  useEffect(() => {
    let active = true;
    api.documentCollaborators(book).then(
      (users) => {
        if (active) setMembers(users.map((u) => u.userId));
      },
      () => {
        if (active) fail(true);
      },
    );
    return () => {
      active = false;
    };
  }, [book]);
  const date = fields.findIndex((f) => f.kind === "date");
  function start(type?: SmartRule["trigger"]) {
    edit({
      index: items.length,
      revision,
      item: {
        id: crypto.randomUUID(),
        name: type ? triggers[type] + "提醒" : "",
        trigger: type ?? "created",
        column: type === "due" ? date : undefined,
        recipient: "",
        enabled: true,
        equals: "",
      },
    });
  }
  const r = draft?.item;
  const patch = (change: Partial<SmartRule>) => {
    if (draft) edit({ ...draft, item: { ...draft.item, ...change } });
  };
  const condition = r?.filter == null ? null : fields[r.filter];
  return (
    <section className="st-flows">
      <div className="st-insight-head">
        <div>
          <h2>自动化流程</h2>
          <small>按整张智能表运行，触发后发送站内通知。每次提交按流程合并提醒。</small>
        </div>
        <button className="st-primary" disabled={busy || items.length >= 16} onClick={() => start()}>
          新建空白流程
        </button>
      </div>
      <h3>从模板开始</h3>
      <div className="st-templates">
        {types.map((t) => (
          <button
            key={t}
            disabled={busy || items.length >= 16 || (t === "due" && date < 0)}
            onClick={() => start(t)}
          >
            {triggers[t]}提醒
          </button>
        ))}
      </div>
      <h3>已创建的流程 · {items.length}/16</h3>
      {!items.length && <p>选择一个模板，设置触发条件和接收人。</p>}
      {items.map((rule, i) => (
        <article key={rule.id} className="st-rule">
          <div>
            <strong>{rule.name}</strong>
            <small>
              {triggers[rule.trigger]}
              {rule.column != null && " · " + fields[rule.column].name}
              {rule.filter != null && " · " + fields[rule.filter].name + " = " + rule.equals} →{" "}
              {rule.recipient || "文件所有者"}
            </small>
          </div>
          <button
            disabled={busy}
            aria-pressed={rule.enabled}
            onClick={() =>
              save(
                items.map((v, j) => (i === j ? { ...v, enabled: !v.enabled } : v)),
                revision,
              )
            }
          >
            {rule.enabled ? "停用流程" : "启用流程"}
          </button>
          <button disabled={busy} onClick={() => edit({ index: i, item: rule, revision })}>
            编辑流程
          </button>
          <button disabled={busy} onClick={() => edit({ index: i, item: rule, revision, remove: true })}>
            删除流程
          </button>
        </article>
      ))}
      {draft && r && (
        <InsightEditor config={props} editing={draft} items={items} entity="流程" close={() => edit(undefined)}>
          {draft.remove ? (
            <p>删除「{r.name}」并取消后续提醒？</p>
          ) : (
            <>
              <label>
                流程名称
                <input
                  aria-label="流程名称"
                  required
                  pattern=".*\S.*"
                  maxLength={80}
                  value={r.name}
                  onChange={(e) => patch({ name: e.target.value })}
                  onBlur={() => patch({ name: r.name.trim() })}
                />
              </label>
              <label>
                触发方式
                <select
                  aria-label="触发方式"
                  value={r.trigger}
                  onChange={(e) =>
                    patch({
                      trigger: e.target.value as SmartRule["trigger"],
                      column: e.target.value === "due" ? date : undefined,
                    })
                  }
                >
                  {types.map((t) => (
                    <option key={t} value={t} disabled={t === "due" && date < 0}>
                      {triggers[t]}
                    </option>
                  ))}
                </select>
              </label>
              {r.trigger !== "created" && (
                <label>
                  触发字段
                  <select
                    aria-label="触发字段"
                    value={r.column ?? ""}
                    onChange={(e) => patch({ column: e.target.value === "" ? undefined : Number(e.target.value) })}
                  >
                    {r.trigger === "updated" && <option value="">任意字段</option>}
                    {fields.map(
                      (f, i) =>
                        (r.trigger !== "due" || f.kind === "date") && (
                          <option key={i} value={i}>
                            {f.name}
                          </option>
                        ),
                    )}
                  </select>
                </label>
              )}
              {r.trigger === "due" && (
                <p>北京时间当天 09:00 提醒。当天稍后设置也会补发，同一流程每位接收人每天至多一次。</p>
              )}
              <label>
                筛选条件
                <select
                  aria-label="筛选条件"
                  value={r.filter ?? ""}
                  onChange={(e) =>
                    patch({ filter: e.target.value === "" ? undefined : Number(e.target.value), equals: "" })
                  }
                >
                  <option value="">全部记录</option>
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
              {condition && (
                <label>
                  等于
                  {condition.kind === "select" || condition.kind === "checkbox" ? (
                    <select
                      aria-label="等于"
                      required
                      value={r.equals}
                      onChange={(e) => patch({ equals: e.target.value })}
                    >
                      <option value="">请选择</option>
                      {condition.kind === "checkbox" ? (
                        <>
                          <option value="true">是</option>
                          <option value="false">否</option>
                        </>
                      ) : (
                        condition.options.map((o) => <option key={o}>{o}</option>)
                      )}
                    </select>
                  ) : (
                    <input
                      aria-label="等于"
                      required
                      type={["number", "date"].includes(condition.kind) ? condition.kind : "text"}
                      step="any"
                      maxLength={200}
                      value={r.equals}
                      onChange={(e) => patch({ equals: e.target.value })}
                    />
                  )}
                </label>
              )}
              <label>
                接收人
                <select
                  aria-label="接收人"
                  value={r.recipient}
                  onChange={(e) => patch({ recipient: e.target.value })}
                >
                  <option value="">文件所有者</option>
                  {r.recipient && !members?.includes(r.recipient) && (
                    <option value={r.recipient} disabled>
                      {r.recipient}（待核对权限）
                    </option>
                  )}
                  {members?.map((m) => (
                    <option key={m}>{m}</option>
                  ))}
                </select>
              </label>
              <small>{failed ? "暂时无法读取协作者名单。" : ""}如启用了区域保护或隐私列，仅向所有者投递。</small>
              <label>
                保存后启用
                <input
                  type="checkbox"
                  aria-label="保存后启用"
                  checked={r.enabled}
                  onChange={(e) => patch({ enabled: e.target.checked })}
                />
              </label>
            </>
          )}
        </InsightEditor>
      )}
    </section>
  );
}
