import { useCallback, useEffect, useRef, useState, type RefObject } from "react";
import { createPortal } from "react-dom";
import type { DocumentReviewAnchor, DocumentReviewPage, DocumentReviewRange } from "@open-office/schema/api";
import { api, randomId } from "../api.js";
import { richTextScalarLength } from "../blocks/richText.js";
import { scalarOffsetWithin } from "../utils/blockSelection.js";
import { extractMentions } from "./mentions.js";
import "./reader-comments.css";

function selectedText(root: HTMLElement, revision: number) {
  const selection = window.getSelection();
  if (!selection?.rangeCount || selection.isCollapsed) return;
  const range = selection.getRangeAt(0);
  if (!root.contains(range.commonAncestorContainer)) return;
  const ranges: DocumentReviewRange[] = [];
  for (const span of root.querySelectorAll<HTMLElement>("[data-review-block]")) {
    if (!range.intersectsNode(span)) continue;
    const start = span.contains(range.startContainer) ? scalarOffsetWithin(span, range.startContainer, range.startOffset) : 0;
    const end = span.contains(range.endContainer) ? scalarOffsetWithin(span, range.endContainer, range.endOffset) : richTextScalarLength(span);
    if (end <= start) continue;
    const { reviewBlock: blockId, reviewRow: rowId, reviewCell: cellId } = span.dataset;
    if (blockId) ranges.push({ blockId, rowId, cellId, start, end });
  }
  if (ranges.length) return { anchor: { version: 2, revision, ranges } satisfies DocumentReviewAnchor, quote: selection.toString() };
}

export function ReaderComments({ id, revision, root }: { id: string; revision: number; root: RefObject<HTMLElement> }) {
  const initial = new URLSearchParams(location.search).get("reviewThread");
  const [open, setOpen] = useState(!!initial);
  const [target, setTarget] = useState(initial);
  const [selection, setSelection] = useState<ReturnType<typeof selectedText>>();
  const [page, setPage] = useState<DocumentReviewPage>();
  const [draft, setDraft] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [readError, setReadError] = useState(false);
  const sequence = useRef(0);
  const retry = useRef<{ key: string; threadId: string; messageId: string }>();
  const thread = page?.threads.find(t => t.threadId === target);
  const read = useCallback(async () => {
    const token = ++sequence.current;
    try {
      const latest = await api.documentReviews(id);
      if (sequence.current === token) { setPage(latest); setReadError(false); }
    } catch {
      if (sequence.current === token) { setPage(undefined); setReadError(true); }
    }
  }, [id]);
  useEffect(() => {
    if (!open) return;
    void read();
    const timer = setInterval(() => { if (!document.hidden) void read(); }, 8000);
    window.addEventListener("focus", read);
    return () => { ++sequence.current; clearInterval(timer); window.removeEventListener("focus", read); };
  }, [open, read, revision]);

  const show = () => {
    if (busy) return;
    const current = root.current && selectedText(root.current, revision);
    if (current && !draft) {
      setSelection(current); setTarget(null); setError("");
    }
    setOpen(true);
  };
  const send = async () => {
    const body = draft.trim();
    if (busy || !body || !(thread || selection)) return;
    const key = JSON.stringify([body, target, selection?.anchor]);
    const ids = retry.current?.key === key ? retry.current : { key, messageId: randomId(), threadId: target ?? randomId() };
    retry.current = ids;
    setBusy(true); setError("");
    const message = { messageId: ids.messageId, body, mentions: extractMentions(body) };
    try {
      if (selection) {
        const result = await api.createDocumentReview(id, { ...message, threadId: ids.threadId, anchor: selection.anchor });
        ++sequence.current;
        setPage(result); setReadError(false);
      } else {
        await api.replyDocumentReview(id, ids.threadId, message);
        await read();
      }
      retry.current = undefined;
      setSelection(undefined); setTarget(ids.threadId); setDraft("");
    } catch {
      setError("未能确认发送结果，请检查权限、选区和网络后重试。");
    } finally { setBusy(false); }
  };
  const stale = !!selection && selection.anchor.revision !== revision;
  const back = () => { setTarget(null); setSelection(undefined); setDraft(""); setError(""); };
  return <>
    <button type="button" className="document-reader__back" onMouseDown={e => e.preventDefault()}
      aria-expanded={open} onClick={show}>评论</button>
    {open && createPortal(<aside className="reader-comments" aria-label="文档评论"
      onKeyDown={e => { if (e.key === "Escape" && !busy && !e.nativeEvent.isComposing) setOpen(false); }}>
      <div className="reader-comments__bar">
        {target || selection ? <button type="button" disabled={busy} onClick={back}>{draft ? "放弃草稿并返回" : "全部评论"}</button> : <b>全部评论</b>}
        <button type="button" disabled={busy} onClick={() => setOpen(false)}>关闭评论</button>
      </div>
      {readError && <p role="alert">无法读取评论 <button onClick={() => void read()}>重试</button></p>}
      {selection && <blockquote>{selection.quote}</blockquote>}
      {stale && <p role="alert">正文已更新，请重新选择文字。</p>}
      {thread && <>
        <blockquote>{thread.quotedText || "关联内容"}{thread.anchorState !== "current" && "（原文已更改）"}</blockquote>
        {thread.messages.map(m => <p key={m.messageId}><b>{m.authorId}</b> {m.body}</p>)}
      </>}
      {target && !thread && page && <p>这条讨论已不可用</p>}
      {!target && !selection && <>
        <p>选中正文或单元格中的文字，再点击顶栏的「评论」。</p>
        {page?.threads.map(t => <button key={t.threadId} className="reader-comments__item" onClick={() => setTarget(t.threadId)}>
          <b>{t.authorId}</b> · {t.state === "open" ? "讨论中" : "已结束"}<br />{t.messages[0]?.body}
        </button>)}
      </>}
      {(selection || thread?.state === "open") && <>
        <textarea aria-label="评论内容" value={draft} onChange={e => setDraft(e.target.value)} disabled={busy}
          placeholder={selection ? "写下评论" : "回复讨论"} />
        <button type="button" disabled={busy || stale || !draft.trim()} onClick={() => void send()}>
          {busy ? "发送中…" : selection ? "发送评论" : "发送回复"}</button>
      </>}
      {error && <p role="alert">{error}</p>}
    </aside>, document.body)}
  </>;
}

