import { useEffect, useRef, useState } from "react";
import { ApiRequestError } from "../api.js";
import { Photo, Destination, EndContent } from "./Media.js";
import { getForm, getResponse, revise, type Draft, problem, sendForm, visibleAnswers, type Form, type Link } from "./model.js";
import "./collection.css";

export function Respond({ formId }: { formId: string }) {
  const [link, setLink] = useState<Link>();
  const [error, setError] = useState("");
  const [editing, edit] = useState<{ id:string; draft:Draft }>();
  const [opening, wait] = useState(false);
  const [sending, sendPending] = useState(false);
  const [canRepeat, repeat] = useState(false);
  const [updated, note] = useState(false);
  const start = async (id: string) => {
    if (sending || opening) return;
    setError(""); wait(true);
    try { edit({id, draft: await getResponse(formId,id)}); window.scrollTo(0,0); }
    catch { setError("无法读取答卷，填写权限或收集状态可能已变化。请刷新后重试。"); }
    finally { wait(false); }
  };
  const finish = async (form: Form, modified: boolean, editable: boolean) => {
    const latest = await getForm(formId).catch(() => undefined);
    repeat(latest?.status === "open");
    setLink({ status:"submitted", closing:form.closing, closingImage:form.closingImage, closingLink:form.closingLink,
      mine: latest?.status !== "closed" ? latest?.mine : undefined });
    setError(editable && !latest ? "已保存。请刷新页面查看可修改的答卷。" : "");
    note(modified); edit(undefined); window.scrollTo(0,0);
  };
  useEffect(() => {
    let active = true;
    getForm(formId).then(data => { if (active) setLink(data); }).catch(reason => {
      if (active) setError(reason instanceof ApiRequestError && reason.status === 403
        ? "当前账号不在填写名单内" : "收集表暂时无法打开，请检查链接或稍后重试。");
    });
    return () => { active = false; };
  }, [formId]);
  const list = link && link.status !== "closed" && !!link.mine?.length && <section className="collect-card collect-mine">
    <h3>我的答卷</h3>
    {link.mine.map((receipt,i) => <div key={receipt.id}>
      <span>第 {link.mine!.length-i} 份 · {new Date(receipt.updatedAt).toLocaleString("zh-CN")}</span>
      <button disabled={opening || sending} onClick={() => void start(receipt.id)}>修改答卷</button>
    </div>)}
  </section>;
  return <main className="collect-page">
    <div className="collect-brand">AgentBuff Office <span>收集表</span></div>
    {error && link && <p className="collect-warning" role="alert">{error}</p>}
    {editing && <Questionnaire key={editing.id} form={editing.draft.form} deadline={editing.draft.deadline}
      existing={editing.draft.answers} cancel={() => edit(undefined)}
      submit={async (tx,answers) => {
        await revise(formId, editing.id, editing.draft, tx, answers);
        await finish(editing.draft.form, true, true);
      }} />}
    {opening && <section className="collect-card collect-message" role="status">正在读取你的答卷…</section>}
    <div hidden={!!editing || opening}>
    {link?.status === "open" ? <>
        {list}
        <Questionnaire form={link.form} submit={async (tx, answers) => {
          sendPending(true);
          try {
            await sendForm(formId, link.version, tx, answers);
            await finish(link.form, false, !!link.mine);
          } finally { sendPending(false); }
        }} deadline={link.deadline} />
      </> : <>
        <section className="collect-card collect-message" role="status">
          <h1>{!link && error || (link?.status === "closed" ? "暂未开放填写" : link?.status === "submitted" ? updated ? "已更新答卷" : "已提交" : "正在打开收集表…")}</h1>
          {link?.status === "submitted" ? <EndContent ending={link} /> : link?.status === "closed" && <p>收集表尚未发布、已暂停或已过截止时间。</p>}
          {link?.status === "submitted" && canRepeat && <button className="collect-primary" onClick={() => location.reload()}>再填一份</button>}
          {link?.status !== "submitted" && <button onClick={() => location.reload()}>重新加载</button>}
        </section>
        {list}
      </>}
    </div>
  </main>;
}

export function Questionnaire({ form, deadline, submit, existing, cancel }: {
  existing?: string[][]; cancel?: () => void;
  form: Form; deadline: string | null; submit?: (tx: string, value: string[][]) => Promise<void>;
}) {
  const [input, set] = useState<string[][]>(() => existing ?? form.questions.map(() => []));
  const [error, report] = useState(""), [busy, wait] = useState(false);
  const [preview, finish] = useState(false);
  const attempt = useRef<{ body: string; tx: string } | null>(null);
  const { answers, visible } = visibleAnswers(form, input);
  const [position, move] = useState(0);
  const pages = form.questions.flatMap((q,i) => i === 0 || q.pageStart ? [i] : []);
  const activePages = pages.filter((start,j) => visible.slice(start,pages[j+1]).some(Boolean));
  const current = activePages.includes(position) ? position : activePages[0] ?? 0;
  const stop = pages[pages.indexOf(current)+1] ?? form.questions.length;
  const previous = activePages[activePages.indexOf(current)-1];
  const nextPage = activePages[activePages.indexOf(current)+1];
  const formRef = useRef<HTMLFormElement>(null);
  function navigate(page:number) {
    report("");
    move(page);
    formRef.current?.scrollIntoView({block:"start"});
  }
  const change = (i: number, value: string[]) => {
    const next = input.map((v, index) => i === index ? value : v);
    const active = visibleAnswers(form, next).visible;
    set(next.map((v, index) => active[index] ? v : []));
    report("");
  };
  const send = async () => {
    if (busy) return;
    const issue = problem(form, input, nextPage === undefined ? form.questions.length : stop);
    if (issue) { report(issue); return; }
    if (nextPage !== undefined) { navigate(nextPage); return; }
    if (!submit) { finish(true); return; }
    const body = JSON.stringify(answers);
    if (attempt.current?.body !== body) attempt.current = { body, tx: crypto.randomUUID() };
    wait(true); report("");
    try { await submit(attempt.current.tx, answers); }
    catch (reason) {
      report(reason instanceof ApiRequestError && [403, 409].includes(reason.status)
        ? existing ? "此答卷或填写权限已变化，请刷新后核对，未覆盖已有答案。" : "收集状态已变化或您已提交，请刷新查看。" : reason instanceof ApiRequestError ? reason.message : "网络异常，可重试本次提交。");
    } finally { wait(false); }
  };
  if (preview) return <div className="collect-message"><h2>结束页预览</h2><EndContent ending={form} />
    <button onClick={() => finish(false)}>返回填写预览</button></div>;
  return <form ref={formRef} className="collect-questions" onSubmit={e => { e.preventDefault(); void send(); }}>
    <header className="collect-card">
      {existing && <p className="collect-editing">修改已提交的答卷，保存后会更新原记录和时间。</p>}
      {form.cover && <Photo picture={form.cover} name="封面" />}
      <h1>{form.title || "未命名收集表"}</h1>
      {pages.length > 1 && <p role="status">第 {pages.indexOf(current)+1} 页，共 {pages.length} 页</p>}
      {form.description && <p>{form.description}</p>}
      {deadline && <small>截止时间 {new Date(deadline).toLocaleString()}</small>}
      <small>{submit ? "提交时将记录当前账号和提交时间，结果工作簿的授权成员可查看答卷。" : "预览模式，不会提交数据。"}</small>
    </header>
    {form.questions.map((q, i) => {
      if (!visible[i] || i < current || i >= stop) return null;
      const label = q.title || "未命名题目", values = input[i] ?? [];
      return <section className="collect-card" key={i} role="group" aria-label={label}>
        <h3>{i + 1}. {label}{q.required && <em> *</em>}</h3>
        {q.image && <Photo picture={q.image} name="题目图片" />}
        {q.link && <Destination link={q.link} />}
        {q.document && <Destination link={q.document} internal />}
        {q.kind === "multiple" && <small>可选 {q.min} 至 {q.max} 项</small>}
        {q.kind === "dropdown" ? <select aria-label={label} disabled={busy} value={values[0] ?? ""} onChange={e => change(i,[e.target.value])}>
          <option value="">请选择</option>{q.options.map((o,j) => <option key={j} value={o}>{o}</option>)}
        </select> : q.kind === "rating" ? <div className="collect-rating">
          {q.options.map(score => <label key={score} data-selected={Number(score) <= Number(values[0])}>
            <input type="radio" aria-label={score + " 分"} name={"q"+i} checked={values[0] === score} disabled={busy} onChange={() => change(i,[score])} />
            <span aria-hidden="true">★</span>{score}
          </label>)}
          {!q.required && !!values.length && <button type="button" disabled={busy} onClick={() => change(i,[])}>清除</button>}
        </div> : q.kind === "single" || q.kind === "multiple" ? q.options.map((o, j) => {
          const checked = values.includes(o);
          return <label className="collect-option" key={j}>
            <input type={q.kind === "single" ? "radio" : "checkbox"} name={"q" + i}
              checked={checked} disabled={busy || (q.kind === "multiple" && !checked && values.length >= q.max)}
              onChange={() => change(i, q.kind === "single" ? [o] : checked ? values.filter(v => v !== o) : [...values, o])} /> {o}
          </label>;
        }) : q.kind === "longText"
          ? <textarea aria-label={label} rows={4} disabled={busy} maxLength={4000} value={values[0] ?? ""} onChange={e => change(i, [e.target.value])} />
          : <input aria-label={label} type={q.kind === "phone" ? "tel" : q.kind} step={q.kind === "number" ? "any" : undefined} disabled={busy} maxLength={500}
              placeholder={q.kind === "email" ? "name@example.com" : q.kind === "phone" ? "请输入联系电话" : "请填写"} value={values[0] ?? ""} onChange={e => change(i, [e.target.value])} />}
      </section>;
    })}
    <footer>{error && <p role="alert">{error}</p>}
      {cancel && <button type="button" disabled={busy} onClick={cancel}>取消修改</button>}
      {previous !== undefined && <button type="button" disabled={busy} onClick={() => navigate(previous)}>上一页</button>}
      <button className="collect-primary" disabled={busy}>{busy ? "提交中…" : nextPage !== undefined ? "下一页" : existing ? "保存修改" : submit ? "提交答卷" : "预览结束页"}</button>
    </footer>
  </form>;
}
