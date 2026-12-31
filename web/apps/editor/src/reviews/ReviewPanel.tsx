import { extractMentions } from "./mentions.js";
import { useCallback, useEffect, useRef, useState } from "react";
import { ArtifactApiError, type CommentPage, type CommentThread, type CreateComment } from "@open-office/schema/api";
import { api, randomId } from "../api.js";
import "./reviews.css";

type View<P> = { kind: "list" } | { kind: "thread"; id: string } | { kind: "new"; point: P };

type Anchor<P> = P & { version: 1; revision: number };

interface ReviewSource<P> {
  title: string;
  // Grid anchors can move while the discussion panel is closed.
  followMoves?: boolean;
  list(id: string): Promise<CommentPage<Anchor<P>>>;
  create(id: string, review: CreateComment<Anchor<P>>): Promise<CommentPage<Anchor<P>>>;
}

// Discussion metadata never enters the artifact history or offline command queue.
export function useReviews<P extends object>(source: ReviewSource<P>, id: string, writable: boolean, onAccessChange?: () => void, mayResolve = true, revisionHint?: number) {
  const [page, setPage] = useState<CommentPage<Anchor<P>> | null>(null);
  const [view, setView] = useState<View<P> | null>(() => {
    const thread = new URLSearchParams(location.search).get("reviewThread");
    return thread ? { kind: "thread", id: thread } : null;
  });
  const [problem, setProblem] = useState("");
  const [readProblem, setReadProblem] = useState("");
  const [busy, setBusy] = useState(false);
  const [drafts, setDrafts] = useState(new Map<string, string>());
  const sequence = useRef(0);
  const writing = useRef(false);
  const reading = useRef(false);
  const pending = useRef(new Map<string, { threadId: string; messageId: string; body: string; revision: number }>());
  const key = view?.kind === "thread" ? view.id : "";
  const draftKey = view?.kind === "new" ? "new:" + JSON.stringify(view.point) : "reply:" + key;
  const draft = drafts.get(draftKey) ?? "";
  const edit = (text: string) => setDrafts(previous => {
    const next = new Map(previous);
    if (text) next.set(draftKey, text); else next.delete(draftKey);
    return next;
  });
  const thread = page?.threads.find(item => item.threadId === key);

  const report = useCallback((error: unknown, reading = false) => {
    if (error instanceof ArtifactApiError && [401, 403, 404].includes(error.status)) {
      setPage(null);
      setReadProblem(`当前账号无法访问${source.title}。`);
      onAccessChange?.();
    } else if (error instanceof ArtifactApiError && error.status === 409) {
      setProblem("文件或讨论状态已更新，请核对后重试。");
    } else {
      const message = error instanceof Error && !(error instanceof TypeError) ? error.message : "评论同步失败，请重试。";
      if (reading) setReadProblem(message); else setProblem(message);
    }
  }, [onAccessChange, source]);

  const refresh = useCallback(async (force = false) => {
    if (writing.current || (reading.current && !force)) return;
    const token = ++sequence.current;
    reading.current = true;
    try {
      const latest = await source.list(id);
      if (token !== sequence.current) return;
      setReadProblem("");
      setPage(latest);
      if (latest.viewer.canComment !== writable) onAccessChange?.();
    } catch (error) {
      if (token === sequence.current) report(error, true);
    } finally {
      if (token===sequence.current) reading.current = false;
    }
  }, [id, report, writable, onAccessChange, source]);

  const open = !!view;
  useEffect(() => {
    void refresh();
    const poll = () => { if (!document.hidden) void refresh(); };
    const timer = window.setInterval(poll, open ? 4000 : 15000);
    document.addEventListener("visibilitychange", poll);
    window.addEventListener("online", poll);
    window.addEventListener("focus", poll);
    return () => {
      clearInterval(timer);
      document.removeEventListener("visibilitychange", poll);
      window.removeEventListener("online", poll);
      window.removeEventListener("focus", poll);
    };
  }, [refresh, open]);

  // Coalesce rapid local edits. Opening the panel still refreshes immediately.
  const followMoves = !!source.followMoves && !!page?.threads.length;
  useEffect(() => {
    if (revisionHint === undefined || page?.revision === revisionHint || !(open || followMoves)) return;
    const timer = window.setTimeout(() => void refresh(followMoves), followMoves ? 150 : 300);
    return () => clearTimeout(timer);
  }, [refresh, open, followMoves, revisionHint, page?.revision]);

  const show = (next: View<P> | null) => {
    if (writing.current) return;
    setProblem("");
    setView(next);
  };

  const submit = async (action: "send" | "resolve" | "reopen", revision: number) => {
    if (action !== "send" && !mayResolve) return;
    if (!writable || !page?.viewer.canComment || writing.current || !view || view.kind === "list") return;
    if (view.kind === "thread" && !thread) return;
    const body = draft.trim();
    if (action === "send" && !body) return;
    writing.current = true;
    ++sequence.current;
    setBusy(true);
    setProblem("");
    try {
      if (action !== "send" && thread) {
        await api.updateReview(id, thread.threadId, action === "resolve" ? "resolved" : "open", thread.stateVersion);
      } else if (action === "send") {
        // A lost acknowledgement must reuse the same ids and the original base revision.
        let attempt = pending.current.get(draftKey);
        if (!attempt || attempt.body !== body) {
          attempt = { threadId: key || randomId(), messageId: randomId(), body, revision };
          pending.current.set(draftKey, attempt);
        }
        const { threadId, messageId, revision: base } = attempt;
        const message = { messageId, body, mentions: extractMentions(body) };
        if (view.kind === "new") {
          const latest = await source.create(id, {
            ...message, threadId, anchor: { ...view.point, version: 1, revision: base },
          });
          setPage(latest);
          setView({ kind: "thread", id: threadId });
        } else {
          await api.replyReview(id, threadId, message);
        }
        pending.current.delete(draftKey);
        edit("");
      }
    } catch (error) {
      if (error instanceof ArtifactApiError && error.status === 409) pending.current.delete(draftKey);
      report(error);
    } finally {
      writing.current = false;
      setBusy(false);
      void refresh(true);
    }
  };
  return { id, title: source.title, refreshAfterWrite: () => refresh(true), page, view, thread, show, draft, edit, busy, submit, writable, mayResolve, problem: readProblem || problem, retry: () => { setProblem(""); void refresh(); } };
}

export function ReviewPanel<P extends object>({ reviews, revision, locate, start, synced, address, editable, locationLabel, searchLabel, reload, renderComposer }: {
  renderComposer?: (props:{target:P; creating:boolean; draft:string; busy:boolean; edit(value:string):void}) => React.ReactNode;
  reload?: () => void;
  reviews: ReturnType<typeof useReviews<P>>;
  revision: number;
  locate: (point: P) => void;
  start?: () => void;
  synced: boolean;
  address?: (point: P) => string;
  locationLabel?: string;
  searchLabel?: string;
  editable?: (point: P) => boolean;
}) {
  const noun = address && !locationLabel ? "批注" : "评论";
  const { page, view, thread, draft, edit, busy, problem, show, submit } = reviews;
  const [resolved, setResolved] = useState(false);
  const [query, setQuery] = useState("");
  const messages = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const list = messages.current;
    if (list) list.scrollTop = list.scrollHeight;
  }, [thread?.threadId, thread?.messages.length]);
  const threads = page?.threads ?? [];
  const active = threads.filter(t => t.state === "open");
  const visible = threads.filter(t => (t.state === "resolved") === resolved && t.messages.some(m =>
    ((address?.(t.anchor) ?? "") + " " + m.authorId + " " + m.body).toLowerCase().includes(query.trim().toLowerCase()))).reverse();
  const select = (item: CommentThread<Anchor<P>>) => {
    if (busy) return;
    show({ kind: "thread", id: item.threadId });
    locate(item.anchor);
  };
  if (!view) return null;
  const creating = view.kind === "new";
  const target = creating ? view.point : thread?.anchor;
  const canWrite = reviews.writable && page?.viewer.canComment && (!target || !editable || editable(target));
  return <aside className="artifact-reviews" aria-label={reviews.title} onPointerDown={e => e.stopPropagation()}
      onWheel={e => e.stopPropagation()} onKeyDown={e => {
        if (e.key === "Escape" && !e.nativeEvent.isComposing) show(null);
        e.stopPropagation();
      }}>
      <header>
        {view.kind !== "list" && <button type="button" disabled={busy} onClick={() => show({ kind: "list" })}>‹ 全部{noun}</button>}
        <strong>{view.kind === "list" ? `${noun} · ${active.length} 条未解决` : creating ? `新${noun}` : "讨论"}</strong>
        <button type="button" aria-label={`关闭${noun}`} disabled={busy} onClick={() => show(null)}>×</button>
      </header>
      {problem && <div role="alert">{problem} <button type="button" onClick={reviews.retry}>刷新{noun}</button></div>}
      {reload && <p role="status">文件已更新，刷新后可继续评论。<button onClick={reload}>刷新文件</button></p>}
      {page && !canWrite && <p>当前仅可查看{noun}</p>}
      {view.kind === "list" ? <>
        <div className="artifact-reviews__filter">
          <button aria-pressed={!resolved} onClick={() => setResolved(false)}>未解决</button>
          <button aria-pressed={resolved} onClick={() => setResolved(true)}>已解决</button>
          {canWrite && start && <button className="is-primary" onClick={start}>添加{noun}</button>}
        </div>
        <input aria-label={`搜索${reviews.title}`} placeholder={searchLabel ?? (address ? "搜索单元格、内容或作者" : "搜索评论内容或作者")} value={query} onChange={e => setQuery(e.target.value)} />
        <div className="artifact-reviews__scroll">
          {visible.map(item => <button key={item.threadId} type="button" className="artifact-reviews__row" onClick={() => select(item)}>
            {address && <b>{address(item.anchor)}</b>}
            <strong>{item.authorId}</strong><span>{item.messages.length - 1} 条回复</span>
            <p>{item.messages[0]?.body}</p>
          </button>)}
          {!visible.length && <p>{!page ? `正在获取${noun}…` : query ? `没有匹配的${noun}` : resolved ? `还没有已解决的${noun}` : `暂无待处理${noun}`}</p>}
        </div>
      </> : <>
        {target && address && <strong>{address(target)}</strong>}
        {!creating && !thread && page && <p>这条讨论已不可用</p>}
        {thread && <>
          <div className="artifact-reviews__filter">
            <button onClick={() => locate(thread.anchor)}>{locationLabel ?? (address ? "定位单元格" : "定位到画布")}</button>
            {canWrite && reviews.mayResolve && <button disabled={busy} onClick={() => void submit(thread.state === "open" ? "resolve" : "reopen", revision)}>
              {thread.state === "open" ? `解决${noun}` : "重新打开"}
            </button>}
          </div>
          <div className="artifact-reviews__scroll" ref={messages} aria-live="polite">
            {thread.messages.map(message => <article key={message.messageId}>
              <strong>{message.authorId}</strong>
              <time dateTime={message.createdAt}>{new Date(message.createdAt).toLocaleString("zh-CN", { month: "numeric", day: "numeric", hour: "2-digit", minute: "2-digit" })}</time>
              <p>{message.body}</p>
            </article>)}
          </div>
          {thread.state === "resolved" && <p>这条{noun}已解决</p>}
        </>}
        {canWrite && (creating || thread?.state === "open") && <form onSubmit={e => {
          e.preventDefault();
          if (!creating || synced) void submit("send", revision);
        }}>
          {renderComposer && target ? renderComposer({target,creating,draft,busy,edit}) :
          <textarea key={thread?.threadId ?? "new"} autoFocus rows={3} disabled={busy} value={draft}
            aria-label={creating ? `${noun}内容` : "回复内容"} placeholder={creating ? `添加${noun}，可 @用户ID` : `回复这条${noun}，可 @用户ID`}
            onChange={e => edit(e.target.value)} onKeyDown={e => {
              if (!e.nativeEvent.isComposing && e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
                e.preventDefault();
                e.currentTarget.form?.requestSubmit();
              }
            }} />}
          <footer><span>{creating && !synced ? "等待文件同步后发送" : "⌘ / Ctrl + Enter 发送"}</span>
            <button type="submit" className="is-primary" disabled={busy || !draft.trim() || (creating && !synced)}>{creating ? `发送${noun}` : "发送回复"}</button>
          </footer>
        </form>}
      </>}
  </aside>;
}
