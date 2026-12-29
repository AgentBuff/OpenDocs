import { useEffect, useLayoutEffect, useRef, useState } from "react";
import type { InboxItem, InboxPage } from "@open-office/schema/api";
import { api } from "./api.js";
import { ArtifactIcon, CloseIcon, RefreshIcon } from "./icons/index.js";
import "./styles/workspace-inbox.css";

const activity = { smartCreated: "新增了智能表记录", smartUpdated: "修改了智能表记录", smartDue: "智能表记录已到期", collectionAnswer: "提交了答卷", collectionEdit: "修改了答卷", collectionReminder: "提醒你填写收集表", ownership: "将文件所有权转交给了你", share: "更新了你的访问权限", mention: "提到了你", reply: "回复了讨论", comment: "发起了讨论" };
const permission = { respondent: "前往填写", owner: "所有者", editor: "可编辑", viewer: "可查看" };
const formatTime = new Intl.DateTimeFormat("zh-CN", { dateStyle: "medium", timeStyle: "short" });

function destination(item: InboxItem) {
  if (item.event === "collectionReminder") return "?" + new URLSearchParams({ fill: item.formId });
  const params = new URLSearchParams({ doc: item.artifactId });
  if (item.event === "collectionAnswer" || item.event === "collectionEdit") params.set("collect", item.artifactId);
  if (item.smartSheet) params.set("smartSheet",item.smartSheet);
  if (item.role !== "owner") params.set("shared","1");
  if (item.threadId) params.set("reviewThread", item.threadId);
  return "?" + params;
}

export function WorkspaceInbox() {
  const [open, setOpen] = useState(false);
  const [unread, setUnread] = useState(false);
  // Opt-in is deliberately scoped to this mounted workspace. Keep document
  // identifiers and excerpts out of the OS notification history.
  const [desktop, setDesktop] = useState(false);
  const [permissionError, setPermissionError] = useState("");
  const [asking, setAsking] = useState(false);
  const latest = useRef(0);
  const toggleDesktop = async () => {
    setPermissionError("");
    if (desktop) { setDesktop(false); return; }
    setAsking(true);
    try {
      if (await Notification.requestPermission() !== "granted") {
        setPermissionError("未获桌面通知权限，可在浏览器网站设置中允许。");
        return;
      }
      const baseline = await api.inbox(false, undefined, 1);
      latest.current = baseline.items[0]?.id ?? 0;
      setDesktop(true);
    } catch {
      setPermissionError("无法开启桌面通知，请检查网络和浏览器设置。");
    } finally { setAsking(false); }
  };
  useEffect(() => {
    if (open) return;
    let notice: Notification | undefined;
    const dismiss = () => { notice?.close(); notice = undefined; };
    let sequence = 0;
    const check = async () => {
      if (document.hidden && !desktop) return;
      const token = ++sequence;
      try {
        const next = await api.inbox(true, undefined, 1);
        if (sequence !== token) return;
        const item = next.items[0];
        setUnread(!!item);
        if (!desktop) return;
        if (Notification.permission !== "granted") { setDesktop(false); return; }
        if (!item || !document.hidden && document.hasFocus()) dismiss();
        if (!item || item.id <= latest.current) return;
        latest.current = item.id;
        if (!document.hidden && document.hasFocus()) return;
        dismiss();
        try {
          notice = new Notification("AgentBuff Office", { body: "有新的协作通知，点击查看。", silent: true });
          notice.onclick = () => {
            window.focus();
            dismiss();
            // Re-fetch the inbox under the current grants, never follow a cached target.
            setOpen(true);
          };
        } catch {
          setPermissionError("此浏览器无法显示桌面通知。");
          setDesktop(false);
        }
      } catch {
        if (sequence === token) { dismiss(); setUnread(false); }
      }
    };
    void check();
    const interval = setInterval(check, 30000);
    window.addEventListener("focus", check);
    window.addEventListener("online", check);
    document.addEventListener("visibilitychange", check);
    return () => {
      ++sequence; clearInterval(interval); dismiss();
      window.removeEventListener("focus", check);
      window.removeEventListener("online", check);
      document.removeEventListener("visibilitychange", check);
    };
  }, [open, desktop]);
  return <>
    <button type="button" className="tool-pod-btn workspace-bell" title={unread ? "有未读通知" : "协作通知"}
      aria-label="协作通知" aria-haspopup="dialog" aria-expanded={open} onClick={() => setOpen(true)}>
      <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
        <path d="M5 10a7 7 0 0 1 14 0c0 5 2 5 2 7H3c0-2 2-2 2-7ZM10 20q2 3 4 0M12 2v1" />
      </svg>
      {unread && <span className="workspace-bell-dot" aria-label="有未读通知" />}
    </button>
    {open && <InboxDialog onClose={() => setOpen(false)} desktop={desktop} asking={asking}
      toggleDesktop={toggleDesktop} permissionError={permissionError} />}
  </>;
}

function InboxDialog({ onClose, desktop, asking, toggleDesktop, permissionError }: {
  onClose(): void;
  desktop: boolean;
  asking: boolean;
  toggleDesktop(): void;
  permissionError: string;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [page, setPage] = useState<InboxPage>();
  const [unread, setUnread] = useState(false);
  const [history, setHistory] = useState<number[]>([]);
  const [revision, setRevision] = useState(0);
  const [busy, setBusy] = useState(false);
  const [writeError, setWriteError] = useState("");
  const [problem, setProblem] = useState("");
  useLayoutEffect(() => {
    const element = dialog.current!;
    element.showModal();
    return () => element.close();
  }, []);
  useEffect(() => {
    if (busy) return;
    let sequence = 0;
    const read = async () => {
      if (document.hidden) return;
      const token = ++sequence;
      try {
        const next = await api.inbox(unread, history.at(-1), 10);
        if (sequence === token) { setPage(next); setProblem(""); }
      } catch {
        if (sequence === token) { setPage(undefined); setProblem("暂时无法读取通知，请检查网络后刷新。"); }
      }
    };
    setPage(undefined);
    void read();
    const interval = setInterval(read, 15000);
    window.addEventListener("focus", read);
    window.addEventListener("online", read);
    document.addEventListener("visibilitychange", read);
    return () => {
      ++sequence; clearInterval(interval);
      window.removeEventListener("focus", read);
      window.removeEventListener("online", read);
      document.removeEventListener("visibilitychange", read);
    };
  }, [busy, history, revision, unread]);
  const pending = page?.items.filter(item => !item.seen).map(item => item.id) ?? [];
  const mark = async (ids: number[], target?: string) => {
    if (busy) return;
    setBusy(true); setWriteError("");
    try {
      if (ids.length) await api.markNotificationsSeen(ids);
      if (!dialog.current?.open) return;
      if (target) { window.location.assign(target); return; }
      if (unread) setHistory([]);
    } catch {
      setWriteError("标记已读失败，请重试。");
    } finally { setBusy(false); }
  };
  return <dialog className="workspace-inbox" ref={dialog} aria-label="协作通知" onCancel={onClose}>
    <header><h2>协作通知</h2>
      <button aria-label="刷新通知" disabled={busy} onClick={() => { setHistory([]); setRevision(value => value+1); }}><RefreshIcon /></button>
      <button aria-label="关闭通知" onClick={onClose}><CloseIcon /></button>
    </header>
    {typeof Notification !== "undefined" && window.isSecureContext && <div className="workspace-inbox__desktop">
      <button type="button" aria-pressed={desktop} onClick={toggleDesktop} disabled={asking}>桌面通知</button>
      <span>{desktop ? "已开启，仅当此工作台在后台时提醒" : "仅本次工作台有效，隐藏文件名和内容"}</span>
    </div>}
    {permissionError && <p role="alert">{permissionError}</p>}
    <nav aria-label="通知筛选">
      <button aria-pressed={!unread} disabled={busy} onClick={() => {setHistory([]); setUnread(false);}}>全部通知</button>
      <button aria-pressed={unread} disabled={busy} onClick={() => {setHistory([]); setUnread(true);}}>未读通知</button>
      <button disabled={busy || !pending.length} onClick={() => void mark(pending)}>本页全部已读</button>
    </nav>
    {(problem || writeError) && <p role="alert">{problem || writeError}</p>}
    {!page && !problem && <p role="status">正在读取通知…</p>}
    {page?.items.length === 0 && <p role="status">{unread ? "暂无未读通知" : "暂无协作通知"}</p>}
    <ul>
      {page?.items.map(item => <li key={item.id} className={item.seen ? "is-seen" : "is-new"}>
        <a href={destination(item)} onClick={event => {
          if (event.ctrlKey || event.metaKey || event.altKey || event.shiftKey) return;
          event.preventDefault();
          void mark(item.seen ? [] : [item.id], destination(item));
        }}>
          <ArtifactIcon kind={item.kind} />
          <div>
            <strong>{item.title}</strong>
            <span>{(item.event === "smartDue" ? "" : item.actor + " ") + activity[item.event]} · {permission[item.role]}</span>
            {item.preview && <blockquote>{item.preview}</blockquote>}
            <time dateTime={item.createdAt}>{formatTime.format(new Date(item.createdAt))}</time>
          </div>
        </a>
        {!item.seen && <button disabled={busy} onClick={() => void mark([item.id])}>标记已读</button>}
      </li>)}
    </ul>
    {(history.length > 0 || page?.nextBefore) && <footer>
      <button disabled={busy || !history.length} onClick={() => setHistory(old => old.slice(0,-1))}>上一页通知</button>
      <span>第 {history.length+1} 页</span>
      <button disabled={busy || !page?.nextBefore} onClick={() => {
        const before = page?.nextBefore;
        if (before) setHistory(old => [...old,before]);
      }}>下一页通知</button>
    </footer>}
  </dialog>;
}
