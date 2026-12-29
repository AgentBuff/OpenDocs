import { useEffect, useRef, useState } from "react";
import { QRCodeSVG } from "qrcode.react";
import { ApiRequestError } from "../api.js";
import { OnlineDocumentDialog } from "../OnlineDocumentDialog.js";
import { PhotoField, LinkField } from "./Media.js";
import { Questionnaire } from "./Respond.js";
import { terms, conditionOf, type Term, periods, blank, questionBank, mediaProblem, initial, kinds, manage, templates, type Access, type Action, type Bound, type Form, type Kind, type Management, type Question } from "./model.js";
import "./collection.css";

const panels = ["出题", "填写设置", "预览", "发布与统计"] as const;
interface Props {
  id: string; headers: string[]; title: string;
  close(): void; refresh(sheetId: string, newTitle?: string): void; showResults(sheetId: string): void;
}
const localTime = (iso: string | null) => {
  if (!iso) return "";
  const date = new Date(iso);
  return new Date(date.getTime() - date.getTimezoneOffset() * 60000).toISOString().slice(0, 16);
};

function QuestionEditor({ form, index, change, remove, pick, wait, report }: {
  form: Form; index: number; change(q: Question): void; remove(): void; pick(): void; wait(busy: boolean): void; report(error: string): void;
}) {
  const q = form.questions[index];
  const patch = (fields: Partial<Question>) => change({ ...q, ...fields });
  const choice = q.kind === "single" || q.kind === "multiple" || q.kind === "dropdown";
  const targets = form.questions.flatMap((item,i) => item.pageStart && i > index
    ? [{index:i, label:"第 " + (1 + form.questions.slice(0,i+1).filter(x => x.pageStart).length) + " 页 · " + item.title}] : []);
  const prev = form.questions.slice(0, index).map((item, i) => ({ item, i })).filter(p => p.item.options.length);
  const rules = q.condition ? terms(q.condition) : [];
  const setRules = (items: Term[]) => patch({ condition: conditionOf(items, q.condition?.matchAny) });
  const rule = (item: Term | undefined, position: number) => {
    const replace = (next: Term) => setRules([...rules.slice(0,position),next,...rules.slice(position+1)]);
    return <div className="collect-row" key={position}>
      <label>{position ? "条件 " + (position+1) : "显示条件"}<select value={item?.index ?? -1} onChange={e => {
        const pos = Number(e.target.value);
        if (pos === -1) setRules([]);
        else replace({ index: pos, value: form.questions[pos].options[0] });
      }}>{!position && <option value={-1}>始终显示</option>}
        {prev.map(({ i }) => <option key={i} value={i}>第 {i + 1} 题选择</option>)}
      </select></label>
      {item && <label>{position ? "选项 " + (position+1) : "指定选项"}
        <select value={item.value} onChange={e => replace({ index: item.index, value: e.target.value })}>
          {form.questions[item.index].options.map((opt, i) => <option key={i}>{opt}</option>)}
        </select>
      </label>}
      {rules.length > 1 && <button type="button" aria-label={"删除条件 " + (position+1)}
        onClick={() => setRules(rules.filter((_,i) => i !== position))}>删除</button>}
    </div>;
  };
  return <section className="collect-editor">
    <div className="collect-row"><b>第 {index + 1} 题</b>
      <select aria-label="题型" value={q.kind} onChange={e => {
        const next = blank(q.title, e.target.value as Kind, choice ? q.options : undefined);
        patch({ ...next, required: q.required, condition: q.condition });
      }}>{Object.entries(kinds).map(([key, name]) => <option key={key} value={key}>{name}</option>)}</select>
      <label className="collect-check"><input type="checkbox" checked={q.required} onChange={e => patch({ required: e.target.checked })} />必填</label>
      <button className="collect-remove" disabled={form.questions.length === 1} onClick={remove}>删除题目</button>
    </div>
    {index > 0 && <label className="collect-check"><input type="checkbox" checked={!!q.pageStart}
      onChange={e => patch({pageStart:e.target.checked || undefined})}/>从本题开始新页</label>}
    <label>题目标题<input maxLength={200} value={q.title} placeholder="输入题目" onChange={e => patch({ title: e.target.value })} /></label>
    <div className="collect-row collect-media">
      <PhotoField name="题目图片" picture={q.image} wait={wait} report={report} set={image => patch({ image })} />
      <LinkField name="题目链接" link={q.link} set={link => patch({ link })} />
      <button onClick={pick}>{q.document ? "更换在线文档" : "插入在线文档"}</button>
      {q.document && <><span>{q.document.label}</span><button onClick={() => patch({ document: undefined })}>移除在线文档</button></>}
    </div>
    {choice && <>
      <label>选项，每行一项<textarea rows={4} value={q.options.join("\n")} onChange={e => {
        const options = e.target.value.split("\n");
        patch({ options, max: q.kind === "multiple" && q.max === q.options.length ? options.length : Math.min(options.length, q.max) });
      }} /></label>
      {q.kind === "multiple" && <div className="collect-row">
        <label>至少选择<input type="number" min={1} max={q.max} value={q.min} onChange={e => patch({ min: Number(e.target.value) })} /></label>
        <label>最多选择<input type="number" min={q.min} max={q.options.length} value={q.max} onChange={e => patch({ max: Number(e.target.value) })} /></label>
      </div>}
    </>}
    {!!targets.length && !!q.options.length && <details className="collect-routing">
      <summary>按答案跳转{q.jumps?.length ? "（已设置 " + q.jumps.length + " 项）" : ""}</summary>
      <small>跳转后略过中间的题目，改答时清空跳过的答案。多选时按选项顺序使用首个匹配的跳转。</small>
      {q.options.map((value,i) => <label key={i}>{value || "选项 " + (i+1)}
        <select aria-label={"选择“" + value + "”后跳转"} disabled={!value.trim()}
          value={q.jumps?.find(t=>t.value===value)?.index ?? ""}
          onChange={e=>{
            const jumps = (q.jumps ?? []).filter(t=>t.value!==value);
            if (e.target.value) jumps.push({value,index:Number(e.target.value)});
            patch({jumps:jumps.length ? jumps : undefined});
          }}>
          <option value="">按顺序填写</option>
          {targets.map(target=><option key={target.index} value={target.index}>{target.label}</option>)}
        </select>
      </label>)}
    </details>}
    {!!prev.length && <>
      {rules.length ? rules.map(rule) : rule(undefined, 0)}
      {!!rules.length && <div className="collect-row">
        {rules.length > 1 && <label>条件组合<select value={q.condition?.matchAny ? "any" : "all"}
          onChange={e => patch({ condition: conditionOf(rules,e.target.value === "any") })}>
          <option value="all">满足全部条件时显示</option><option value="any">满足任一条件时显示</option>
        </select></label>}
        <button type="button" disabled={rules.length >= 16} onClick={() => {
          const next = prev.flatMap(({item,i}) => item.options.map(value => ({index:i,value})))
            .find(t => !rules.some(other => other.index === t.index && other.value === t.value));
          if (next) setRules([...rules,next]);
          else report("所有可用选项已添加");
        }}>添加条件</button>
      </div>}
    </>}
  </section>;
}

function Results({ current, show, reload }: { current: Bound; show(): void; reload(): void }) {
  const [note, report] = useState("");
  const link = new URL(location.pathname, location.origin);
  link.searchParams.set("fill", current.id);
  const open = current.access.published && (!current.access.deadline || Date.parse(current.access.deadline) > Date.now());
  return <div className="collect-results">
    <section className="collect-share">
      <QRCodeSVG value={link.href} size={114} marginSize={2} title="填写二维码" />
      <div><h3>{open ? "正在收集" : "暂未开放填写"} · {current.count} 份答卷</h3>
        <input aria-label="填写链接" readOnly value={link.href} onFocus={e => e.target.select()} />
        <div className="collect-row">
          <button onClick={async () => {
            try { await navigator.clipboard.writeText(link.href); report("已复制"); }
            catch { report("请选择上方链接手动复制"); }
          }}>复制填写链接</button>
          <a href={link.href} target="_blank" rel="noopener noreferrer">打开填写页 ↗</a>
          <span role="status">{note}</span>
        </div></div>
    </section>
    <div className="collect-row"><h3>答卷统计</h3><button onClick={reload}>刷新统计</button><button onClick={show}>查看结果工作表</button></div>
    {current.form.questions.map((q, i) => {
      const stat = current.statistics[i];
      return <section key={i} className="collect-stat">
        <div className="collect-row"><b>{i + 1}. {q.title}</b><span>{stat.answered} 人次作答</span></div>
        {q.kind === "rating" && stat.answered > 0 && <p>平均评分 {(stat.counts.reduce((sum, n, i) => sum + n * (i + 1), 0) / stat.answered).toFixed(1)} / 5</p>}
        {q.options.map((opt, j) => <div className="collect-meter" key={j}>
          <span>{opt}</span><meter max={stat.answered || 1} value={stat.counts[j]} /><b>{stat.counts[j]}</b>
        </div>)}
      </section>;
    })}
  </div>;
}

export function CollectionDialog({ id, headers, title, close, refresh, showResults }: Props) {
  const ref = useRef<HTMLDialogElement>(null);
  const [state, set] = useState<Management>();
  const [form, edit] = useState<Form>(() => initial(title));
  const [access, grant] = useState<Access>({ published: false, allowed: [], deadline: null, once: true });
  const [names, list] = useState("");
  const [tab, select] = useState<typeof panels[number]>("出题");
  const [index, focus] = useState(0);
  const [error, report] = useState(""), [notice, say] = useState("");
  const [busy, wait] = useState(false), [dirty, touch] = useState(false);
  const [bank, displayBank] = useState(false);
  const [picking, pick] = useState(false);
  const [source, choose] = useState("");
  const pending = useRef<{ key: string; tx: string } | null>(null);
  const current = state?.current;
  const existing = state?.sources.find(s => s.id === source);
  const locked = Boolean(current?.count);
  const adopt = (data: Management) => {
    set(data); displayBank(false); touch(false); choose(""); focus(0);
    if (data.current) {
      edit(data.current.form); grant(data.current.access); list(data.current.access.allowed.join("，"));
      select(data.current.access.published || data.current.count > 0 ? "发布与统计" : "出题");
    }
  };
  useEffect(() => {
    const dialog = ref.current!;
    let active = true;
    dialog.showModal();
    manage(id).then(data => { if (active) adopt(data); })
      .catch(e => { if (active) report(e.message); });
    return () => { active = false; dialog.close(); };
  }, [id]);
  const update = (data: Partial<Form>) => { edit({ ...form, ...data }); touch(true); say(""); };
  const dismiss = () => { if (!busy && (!dirty || confirm("放弃未保存的修改？"))) close(); };
  const write = async (action: Action) => {
    if (!state || busy) return;
    wait(true); report(""); say("");
    const key = JSON.stringify([state.revision, action]);
    if (pending.current?.key !== key) pending.current = { key, tx: crypto.randomUUID() };
    try {
      const data = await manage(id, { revision: state.revision, tx: pending.current.tx, action });
      pending.current = null;
      adopt(data);
      if (data.current) refresh(data.current.sheetId, !current && action.type === "save" ? data.current.form.title : undefined);
      say(action.type === "attach" ? "已关联，原填写链接继续有效" : action.access.published ? "已发布" : "已保存，暂未开放填写");
    } catch (e) {
      if (e instanceof ApiRequestError && e.status === 409) {
        const latest = await manage(id).catch(() => undefined);
        if (latest && latest.current?.id === current?.id && latest.current?.version === current?.version) {
          set(latest);
          report("工作簿或答卷已更新，请核对后重试。");
        } else report("其他窗口已更新收集表，请关闭后重新打开。");
      } else report(e instanceof Error ? e.message : "保存失败，请重试");
    } finally { wait(false); }
  };
  const save = (published: boolean) => {
    const issue = mediaProblem(form);
    if (issue) { report(issue); return; }
    const allowed = [...new Set(names.split(/[\s,，、]+/).filter(Boolean))];
    if (access.reminder) {
      if (!allowed.length) { report("请先指定接收提醒的填写人员"); return; }
      if (!access.reminder.at) { report("请设置首次提醒时间"); return; }
      if (access.deadline && Date.parse(access.deadline) <= Date.parse(access.reminder.at)) { report("提醒时间必须早于截止时间"); return; }
    }
    void write({ type: "save", version: current?.version ?? 0, form, access: { ...access, published, allowed } });
  };
  const settings = (patch: Partial<Access>) => { grant({ ...access, ...patch }); touch(true); say(""); report(""); };
  const reload = async () => {
    if (busy || dirty) { report("请先保存修改再刷新统计。"); return; }
    wait(true);
    try { adopt(await manage(id)); say("已刷新统计"); report(""); }
    catch (e) { report(e instanceof Error ? e.message : "刷新失败"); }
    finally { wait(false); }
  };
  const append = (question: Question) => {
    if (locked || form.questions.length >= 60) return;
    displayBank(false);
    focus(form.questions.length);
    update({ questions: [...form.questions, question] });
  };
  const changeQuestion = (q: Question | null) => {
    const questions = form.questions.flatMap((old, i) => {
      if (i === index) return q ? [q] : [];
      const c = old.condition;
      if (c) {
        const adjusted = terms(c).filter(t => t.index !== index || q?.options.includes(t.value))
          .map(t => !q && t.index > index ? { ...t, index: t.index - 1 } : t);
        return [{ ...old, condition: conditionOf(adjusted, c.matchAny) }];
      }
      return [old];
    });
    const adjusted = questions.map((item, position) => {
      const jumps = item.jumps?.filter(t => item.options.includes(t.value) && (t.index !== index || q?.pageStart))
        .map(t => !q && t.index > index ? {...t,index:t.index-1} : t);
      return { ...item, pageStart:position ? item.pageStart : undefined, jumps:jumps?.length ? jumps : undefined };
    });
    update({ questions:adjusted }); focus(Math.min(index, questions.length - 1));
  };
  return <><dialog ref={ref} className="collect-dialog" aria-label="收集表" onCancel={e => { e.preventDefault(); dismiss(); }}
    onKeyDown={e => e.stopPropagation()}>
    <header><h2>收集表</h2>
      <nav>{panels.map(p => <button key={p} aria-pressed={tab === p} disabled={!state || busy || (p === "发布与统计" && !current)}
        onClick={() => { select(p); report(""); say(""); }}>{p}</button>)}</nav>
      <button onClick={dismiss} disabled={busy} aria-label="关闭收集表">×</button>
    </header>
    <div className="collect-body" key={tab} ref={node => { node?.toggleAttribute("inert", busy); }}>
      {!state ? <p>{!error && "正在读取收集表…"}</p> : tab === "出题" ? <>
        {!current && <div className="collect-starters">
          <div className="collect-row">
            <b>快速出题</b>
            {templates().map(t => <button key={t.title} onClick={() => { focus(0); update(t); }}>{t.title}</button>)}
            <button disabled={!headers.length} onClick={() => { focus(0); update({ questions: headers.map(h => blank(h)) }); }}>从表头生成</button>
          </div>
          {state.sources.length > 0 && <div className="collect-row">
            <select aria-label="关联已有收集表" value={source} onChange={e => choose(e.target.value)}>
              <option value="">关联已有收集表</option>
              {state.sources.map(s => <option key={s.id} value={s.id}>{s.title} · {s.count} 份</option>)}
            </select>
            {existing && <button onClick={() => {
              if (confirm("将复制 " + existing.count + " 份答卷到当前工作簿，授权成员将可查看。旧表保留原记录，新答卷只写入当前工作簿。确定转关联？")) {
                void write({ type: "attach", id: existing.id, version: existing.version, count: existing.count });
              }
            }}>确认关联</button>}
          </div>}
        </div>}
        <fieldset disabled={busy} className="collect-layout">
          <aside><b>题目大纲 · {form.questions.length}</b>
            {form.questions.map((q, i) => <button key={i} aria-pressed={index === i} onClick={() => focus(i)}>
              {q.pageStart && <small>新页 · </small>}{i + 1}. {q.title || "新题目"}</button>)}
            <button disabled={locked || form.questions.length >= 60} aria-expanded={bank} onClick={() => displayBank(!bank)}>常用题库</button>
            {bank && !locked && <div className="collect-bank">
              {questionBank().map(item => <button key={item.title} aria-label={"插入" + item.title} onClick={() => append(item)}>{item.title}<small>{kinds[item.kind]}</small></button>)}
            </div>}
            <button disabled={locked || form.questions.length >= 60} onClick={() => append(blank())}>＋ 添加题目</button>
          </aside>
          <div><div className="collect-cover"><PhotoField name="封面" picture={form.cover} wait={wait} report={report} set={cover => update({ cover })} />
              {!form.cover && <small>JPG、PNG 或 WebP，建议使用横图</small>}</div>
            <label>收集表标题<input maxLength={120} value={form.title} onChange={e => update({ title: e.target.value })} /></label>
            <label>填写说明<textarea rows={2} maxLength={2000} placeholder="向填写者说明用途" value={form.description} onChange={e => update({ description: e.target.value })} /></label>
            {locked && <small>已收到答卷，题目结构已锁定。</small>}
            <fieldset disabled={locked}><QuestionEditor form={form} index={index} change={changeQuestion} wait={wait} report={report} pick={() => pick(true)} remove={() => changeQuestion(null)} /></fieldset>
          </div>
        </fieldset>
      </> : tab === "填写设置" ? <fieldset className="collect-settings" disabled={busy}>
        <h3>谁可以填写</h3>
        <label>填写人员名单<textarea rows={3} value={names} placeholder="留空允许所有持链接的登录账号填写。多个账号 ID 用逗号分隔。"
          onChange={e => { list(e.target.value); touch(true); }} /></label>
        <label className="collect-check"><input type="checkbox" checked={access.once} onChange={e => { grant({ ...access, once: e.target.checked }); touch(true); }} />每个账号限填一次</label>
        <label>截止时间<input type="datetime-local" value={localTime(access.deadline)} onChange={e => {
          grant({ ...access, deadline: e.target.value ? new Date(e.target.value).toISOString() : null }); touch(true);
        }} /></label>
        <label className="collect-check"><input type="checkbox" checked={!!access.allowEdit} onChange={e => settings({ allowEdit: e.target.checked })} />允许填写者提交后修改答卷</label>
        <h3>站内通知</h3>
        <label className="collect-check"><input type="checkbox" checked={!!access.notifyOwner} onChange={e => settings({ notifyOwner: e.target.checked })} />收到或修改答卷时通知我</label>
        <label className="collect-check"><input type="checkbox" checked={!!access.reminder} onChange={e => settings({ reminder: e.target.checked
          ? { at: new Date(Math.ceil((Date.now()+3600000)/60000)*60000).toISOString(), period:"once" } : null })} />提醒未填写人员</label>
        {access.reminder && <div className="collect-schedule">
          <div className="collect-row">
            <label>首次提醒时间<input type="datetime-local" value={localTime(access.reminder.at)} onChange={e =>
              settings({reminder:{...access.reminder!, at:e.target.value ? new Date(e.target.value).toISOString() : ""}})} /></label>
            <label>提醒周期<select aria-label="提醒周期" value={access.reminder.period} onChange={e =>
              settings({reminder:{...access.reminder!, period:e.target.value as keyof typeof periods}})}>
              {Object.entries(periods).map(([v,label]) => <option value={v} key={v}>{label}</option>)}
            </select></label>
          </div>
          <small>仅提醒名单中尚未提交的人。过去的时间会触发最近一期提醒。暂停或截止后停止提醒。</small>
        </div>}
        <h3>结束页</h3>
        <label>结束语<textarea rows={3} maxLength={500} value={form.closing} onChange={e => update({ closing: e.target.value })} /></label>
        <div className="collect-row collect-media">
          <PhotoField name="结束页图片" picture={form.closingImage} wait={wait} report={report} set={closingImage => update({ closingImage })} />
          <LinkField name="跳转链接" link={form.closingLink} set={closingLink => update({ closingLink })} />
        </div>
        <small>填写者可在提交成功后点击链接前往目标网页。</small>
      </fieldset> : tab === "预览" ? <Questionnaire form={form} deadline={access.deadline} />
        : current && <Results current={current} reload={() => void reload()} show={() => { if (!dirty || confirm("放弃修改并查看答卷？")) showResults(current.sheetId); }} />}
    </div>
    <footer>
      <span role={error ? "alert" : "status"}>{error || notice || (dirty ? "有未保存的修改" : "答卷将写入专用结果表，按工作簿权限共享。")}</span>
      {state && (current?.access.published ?
        <button disabled={busy} onClick={() => save(false)}>暂停收集</button>
        : <button disabled={busy} onClick={() => save(false)}>保存草稿</button>)}
      {state && <button className="collect-primary" disabled={busy || (current?.access.published && !dirty)}
        onClick={() => save(true)}>{current?.access.published ? "保存并更新" : "发布收集表"}</button>}
    </footer>
  </dialog>
  {picking && <OnlineDocumentDialog id={id} showFilters location={"第 " + (index + 1) + " 题"} close={() => pick(false)}
    insert={(address, text) => {
      changeQuestion({ ...form.questions[index], document: { href: new URL(address).search, label: text || "在线文档" } });
      return null;
    }} />}
  </>;
}
