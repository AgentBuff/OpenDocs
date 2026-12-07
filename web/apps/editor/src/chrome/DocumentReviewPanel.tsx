import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { flushSync } from "react-dom";
import { parseDocumentReviewPage, type DocumentPresenceParticipant, type DocumentReviewAnchor, type DocumentReviewPage, type DocumentReviewThread } from "@open-office/schema/api";
import { api } from "../api.js";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { useReviewOutboxRetry } from "../hooks/useReviewOutboxRetry.js";
import { reviewAnchorContext, reviewQuotedText } from "../interaction/documentReviewAnchor.js";
import { BrowserDraftLease } from "../runtime/browserDraftLease.js";
import { claimReviewDraft, emptyReviewDraft, loadReviewDraft, replyDraftFor, saveReviewCache, saveReviewDraft, type ReviewDraft, type ReviewAction } from "../interaction/reviewDraftStore.js";
import { clearReviewHighlight, paintReviewHighlight, reviewRangeElement } from "./documentReviewHighlight.js";
import { applyDomTextSelection } from "../interaction/domSelection.js";
import "./document-review.css";

interface Props { open: boolean; onRecover: () => void; artifactId: string; session: BlockSessionApi; selectionAnchor: DocumentReviewAnchor | null; onClose: () => void; }

export function DocumentReviewPanel({ open, onRecover, artifactId, session, selectionAnchor, onClose }: Props) {
  const [page, setPage] = useState<DocumentReviewPage>(() => {
    try {
      const raw = window.localStorage.getItem(`open-office:review-cache:v2:${encodeURIComponent(artifactId)}`);
      const cached = raw ? parseDocumentReviewPage(JSON.parse(raw)) : null;
      if (cached?.artifactId === artifactId) return cached;
    } catch { /* Invalid optional cache is never treated as authoritative. */ }
    return { artifactId, revision: 0, threads: [] };
  });
  const [remote, setRemote] = useState<DocumentPresenceParticipant[]>([]);
  const [draft, setDraft] = useState<ReviewDraft>(emptyReviewDraft);
  const lease = useMemo(() => new BrowserDraftLease(() => claimReviewDraft(artifactId)), [artifactId]);
  const draftOwner = useRef<string | undefined>(undefined);
  const [ready, setReady] = useState(false);
  const draftRef = useRef(draft);
  const [storageError, setStorageError] = useState<string | null>(null);
  const storageUsable = useRef(true);
  const [sendError, setSendError] = useState<string | null>(null);
  const actionFlight = useRef(false);
  const [busy, setBusy] = useState(false);
  const busyRef = useRef(false);
  const alive = useRef(true);
  const readGeneration = useRef(0);
  const [highlighted, setHighlighted] = useState<string | null>(null);
  const presenceSessionId = useRef(`document-${randomId()}`.replace(/[^A-Za-z0-9_-]/g, "_"));
  useEffect(() => {
    let active = true;
    alive.current = true;
    void lease.acquire().then(({ ownerId }) => {
      if (!active) return;
      draftOwner.current = ownerId;
      const saved = loadReviewDraft(artifactId, ownerId);
      if (saved) {
        draftRef.current = saved;
        setDraft(saved);
        onRecover();
      }
    }).catch(() => {
      if (!active) return;
      storageUsable.current = false;
      setStorageError("本地批注草稿无法读取，原数据已保留；请保持此页打开。");
      onRecover();
    }).finally(() => { if (active) setReady(true); });
    return () => { active = false; alive.current = false; lease.release(); };
  }, [artifactId, lease, onRecover]);

  const persist = useCallback((next: ReviewDraft) => {
    if (!alive.current) return;
    if (JSON.stringify(next) === JSON.stringify(draftRef.current)) return;
    if (storageUsable.current) try { saveReviewDraft(artifactId, next, draftOwner.current); setStorageError(null); }
    catch { if (alive.current) setStorageError("无法保存本地批注草稿，请保持此页打开并重试发送。"); }
    draftRef.current = next;
    if (alive.current) setDraft(next);
  }, [artifactId]);

  const captureSelection = useCallback(() => {
    const anchor = selectionAnchor;
    const model = session.readDocumentModel();
    const context = anchor && model ? reviewAnchorContext(model, anchor) : null;
    if (!anchor || !context) { setSendError("请选择连续文字或表格中的单元格。"); return; }
    persist({ ...draftRef.current, anchor, context, pending: null, needsConfirmation: false });
    setSendError(null);
  }, [persist, selectionAnchor, session]);

  useEffect(() => {
    if (ready && open && selectionAnchor && !draftRef.current.body && !draftRef.current.replacement && !draftRef.current.pending) captureSelection();
  }, [ready, open, selectionAnchor, captureSelection]);

  const refresh = useCallback(async () => {
    const generation = ++readGeneration.current;
    const reviews = await api.documentReviews(artifactId);
    if (!alive.current || generation !== readGeneration.current) return;
    saveReviewCache(reviews);
    if (alive.current) setPage(reviews);
    if (!open || typeof EventSource !== "undefined") return;
    const presence = await api.documentPresence(artifactId);
    if (alive.current && generation === readGeneration.current) setRemote(presence.participants.filter(participant => participant.sessionId !== presenceSessionId.current));
  }, [artifactId, open]);
  useEffect(() => {
    if (!open) return;
    const read = () => { if (navigator.onLine) void refresh().catch(() => undefined); };
    read(); const timer = window.setInterval(read, 2_000);
    return () => window.clearInterval(timer);
  }, [open, refresh]);
  useEffect(() => { if (session.state.offline) setRemote([]); }, [session.state.offline]);

  const sendPending = useCallback(async () => {
    let pending = draftRef.current.pending;
    if (!pending || busyRef.current || draftRef.current.needsConfirmation || session.state.loading) return;
    if (!navigator.onLine) { setSendError("批注已保存在此浏览器，重连后自动发送。"); return; }
    busyRef.current = true; setBusy(true);
    try {
      if (!pending.attempted) {
        const model = session.readDocumentModel();
        const context = model ? reviewAnchorContext(model, pending.request.anchor) : null;
        if (!context || JSON.stringify(context) !== JSON.stringify(draftRef.current.context)) {
          persist({ ...draftRef.current, pending: null, needsConfirmation: true });
          setSendError("引用内容已变化，评论草稿已保留。请重新选择引用并确认。"); return;
        }
        if (!await session.save()) { setSendError("正文尚未保存，批注草稿已保留；保存恢复后自动发送。"); return; }
        if (!alive.current) return;
        const afterSave = session.readDocumentModel();
        if (!afterSave || JSON.stringify(reviewAnchorContext(afterSave, pending.request.anchor)) !== JSON.stringify(context)) {
          persist({ ...draftRef.current, pending: null, needsConfirmation: true });
          setSendError("保存期间引用内容已变化，请重新确认引用。"); return;
        }
        pending = { attempted: true, request: { ...pending.request, anchor: { ...pending.request.anchor, revision: session.projection.getStructureSnapshot().revision } } };
        persist({ ...draftRef.current, pending });
      }
      if (!alive.current) return;
      const { suggestion } = pending.request;
      const result = suggestion
        ? await api.createDocumentSuggestion(artifactId, { ...pending.request, suggestion })
        : await api.createDocumentReview(artifactId, pending.request);
      if (!alive.current) return;
      readGeneration.current += 1;
      saveReviewCache(result);
      const latest = draftRef.current;
      if (latest.pending?.request.threadId === pending.request.threadId) persist({
        ...latest, pending: null, needsConfirmation: false,
        body: latest.body.trim() === pending.request.body ? "" : latest.body,
        replacement: suggestion && latest.replacement === suggestion.replacement ? "" : latest.replacement,
      });
      if (alive.current) { setPage(result); setSendError(null); }
    } catch (error) {
      if (!alive.current) return;
      const status = error && typeof error === "object" && "status" in error ? Number(error.status) : 0;
      if (isFinalReviewError(status)) {
        persist({ ...draftRef.current, pending: null, needsConfirmation: true });
        setSendError(status === 409 ? "文档版本已变化，评论草稿已保留。请重新选择并确认引用后发送。" : `批注未提交，草稿已保留：${error instanceof Error ? error.message : "请重试"}`);
      } else setSendError("批注发送失败，草稿已保留，将在连接恢复后重试。");
    } finally { busyRef.current = false; if (alive.current) setBusy(false); }
  }, [artifactId, persist, session]);
  const sendActions = async () => {
    if (actionFlight.current || !navigator.onLine || session.state.loading) return;
    actionFlight.current = true;
    try {
      while (alive.current && navigator.onLine) {
        const blocked = new Set(draftRef.current.actions.filter(item => item.error).map(item => item.threadId));
        const next = draftRef.current.actions.find(item => !blocked.has(item.threadId));
        if (!next) break;
        try {
          if (next.kind === "reply") {
            await api.replyDocumentReview(artifactId, next.threadId, { messageId: next.id, body: next.body, mentions: next.mentions });
          } else {
            if (next.state === "accepted" && !await session.save()) break;
            if (!alive.current) break;
            await api.updateDocumentReview(artifactId, next.threadId, next.state, next.expectedStateVersion);
            if (alive.current && next.state === "accepted") await session.reload();
          }
        } catch (error) {
          if (!alive.current) break;
          const status = error && typeof error === "object" && "status" in error ? Number(error.status) : 0;
          if (!isFinalReviewError(status)) break;
          const message = status === 409 ? "引用或审阅状态已变化，请核对最新内容。" : error instanceof Error ? error.message : "审阅操作未提交";
          persist({ ...draftRef.current, actions: draftRef.current.actions.map(item => item.id === next.id ? { ...item, error: message } : item) });
          void refresh().catch(() => undefined);
          continue;
        }
        if (!alive.current) break;
        persist({ ...draftRef.current, actions: draftRef.current.actions.filter(item => item.id !== next.id) });
        await refresh().catch(() => undefined);
      }
    } finally { actionFlight.current = false; }
  };

  useReviewOutboxRetry(() => {
    if (draftRef.current.pending && !draftRef.current.needsConfirmation) void sendPending();
    if (draftRef.current.actions.length) void sendActions();
  });

  const create = async (kind: "comment" | "suggestion") => {
    const current = draftRef.current;
    if (current.pending || !current.anchor || !current.body.trim() || current.needsConfirmation) return;
    if (kind === "suggestion" && !validSuggestion(current)) return;
    const request = {
      threadId: randomId(), messageId: randomId(), anchor: current.anchor,
      body: current.body.trim(), mentions: extractMentions(current.body),
      ...(kind === "suggestion" ? { suggestion: { originalText: reviewQuotedText(current.anchor, current.context), replacement: current.replacement } } : {}),
    };
    persist({ ...current, pending: { attempted: false, request } });
    await sendPending();
  };

  const liveState = useRef({ selectionAnchor, state: session.state });
  liveState.current = { selectionAnchor, state: session.state };
  useEffect(() => {
    if (!session.presence || session.presence.artifactId !== artifactId) return;
    setRemote(session.presence.participants.filter(participant => participant.sessionId !== presenceSessionId.current));
  }, [artifactId, session.presence]);

  const publishPresence = useCallback(() => {
    const { selectionAnchor: anchor, state } = liveState.current;
    if (state.loading || state.offline || !navigator.onLine || state.dirty || state.saving) return;
    const first = anchor?.revision === state.revision ? anchor.ranges[0] : undefined;
    const last = first ? anchor?.ranges.at(-1) : undefined;
    const blockId = first?.blockId ?? state.activeBlockId;
    void api.updateDocumentPresence(artifactId, presenceSessionId.current, {
      revision: state.revision, selectedNodeIds: [], ...(blockId ? { blockId } : {}),
      ...(first && last && !first.rowId && !last.rowId ? { selection: { anchor: { blockId: first.blockId, offset: first.start }, focus: { blockId: last.blockId, offset: last.end } } } : {}),
    }).catch(() => undefined);
  }, [artifactId]);
  useEffect(() => {
    const timer = window.setInterval(publishPresence, 10_000);
    return () => window.clearInterval(timer);
  }, [publishPresence]);
  useEffect(() => {
    const timer = window.setTimeout(publishPresence, 500);
    return () => window.clearTimeout(timer);
  }, [publishPresence, selectionAnchor, session.state.activeBlockId, session.state.loading, session.state.offline, session.state.revision, session.state.dirty, session.state.saving]);
  useEffect(() => {
    const marked = new Set<string>();
    for (const participant of remote) {
      const blockId = participant.selection?.focus.blockId ?? participant.blockId;
      if (!blockId) continue;
      const row = document.querySelector<HTMLElement>(`[data-block-id="${CSS.escape(blockId)}"]`);
      if (row) { marked.add(blockId); row.dataset.remotePresence = participant.displayName; }
    }
    return () => { for (const id of marked) document.querySelector(`[data-block-id="${CSS.escape(id)}"]`)?.removeAttribute("data-remote-presence"); };
  }, [remote]);

  const visibleAnchor = open && !session.state.dirty && page.revision === session.state.revision ? page.threads.find(thread => thread.threadId === highlighted)?.anchor : undefined;
  useEffect(() => {
    clearReviewHighlight();
    if (!visibleAnchor) return;
    const paint = () => paintReviewHighlight(visibleAnchor);
    paint(); const root = document.querySelector('.block-editor__stage');
    const observer = new MutationObserver(paint);
    if (root) observer.observe(root, { childList: true, subtree: true });
    return () => { observer.disconnect(); clearReviewHighlight(); };
  }, [visibleAnchor]);
  const locate = (thread: DocumentReviewThread) => {
    if (!thread.anchor || session.state.dirty || page.revision !== session.state.revision) { setSendError("正文有新变化，请保存并刷新审阅后定位引用。"); return; }
    const first = thread.anchor.ranges[0];
    flushSync(() => { session.setActiveBlock(first.blockId); setHighlighted(thread.threadId); });
    const target = reviewRangeElement(first);
    target?.scrollIntoView({ block: "center", behavior: "smooth" }); target?.focus({ preventScroll: true });
    if (target) applyDomTextSelection(target, { start: first.start, end: first.end });
  };
  const queue = (action: ReviewAction) => {
    const current = draftRef.current;
    if (action.kind === "state" && current.actions.some(item => item.kind === "state" && item.threadId === action.threadId)) return;
    const replies = { ...current.replies };
    if (action.kind === "reply") delete replies[action.threadId];
    persist({ ...current, replies, actions: [...current.actions, action] });
    void sendActions();
  };
  const updateState = (thread: DocumentReviewThread, state: DocumentReviewThread["state"]) =>
    queue({ id: randomId(), kind: "state", threadId: thread.threadId, state, expectedStateVersion: thread.stateVersion });
  const reply = (thread: DocumentReviewThread) => {
    const body = replyDraftFor(draftRef.current, thread.threadId).trim();
    if (body) queue({ id: randomId(), kind: "reply", threadId: thread.threadId, body, mentions: extractMentions(body) });
  };
  const restoreAction = (action: ReviewAction) => {
    const current = draftRef.current;
    const replies = { ...current.replies };
    if (action.kind === "reply") replies[action.threadId] = [action.body, replyDraftFor(current, action.threadId)].filter(Boolean).join("\n");
    persist({ ...current, replies, actions: current.actions.filter(item => item.id !== action.id) });
  };
  if (!open || !ready) return null;
  const selectedText = draft.anchor ? reviewQuotedText(draft.anchor, draft.context) : "";
  return <aside className="document-review" aria-label="文档审阅">
    <div className="document-review__head"><strong>审阅</strong><button className="btn btn--ghost btn--sm" type="button" onClick={onClose}>关闭</button></div>
    {remote.length > 0 && <p className="document-review__presence" aria-live="polite">在线：{remote.map(participant => participant.displayName).join("、")}</p>}
    <div className="document-review__composer">
      <small>{draft.anchor ? `已选择${draft.anchor.ranges.length}段${selectedText ? `“${selectedText}”` : "（空段落）"}` : "请先选择正文范围或单元格文字"}</small>
      <button type="button" className="btn btn--ghost btn--sm" disabled={busy || Boolean(draft.pending) || !selectionAnchor} onClick={captureSelection}>使用当前选区</button>
      <textarea disabled={Boolean(draft.pending)} value={draft.body} onChange={event => persist({ ...draftRef.current, body: event.target.value })} placeholder="评论内容，可使用 @用户ID" />
      <textarea rows={draft.anchor && draft.anchor.ranges.length > 1 ? 3 : 1} disabled={Boolean(draft.pending)} value={draft.replacement} onChange={event => persist({ ...draftRef.current, replacement: event.target.value })} placeholder="建议替换为…" />
      {draft.anchor?.ranges.length === 1 && selectedText && !draft.replacement && <small>替换文字留空会建议删除选中文字。</small>}
      {draft.anchor && draft.anchor.ranges.length > 1 && <small>每个选中段落或单元格对应一行替换文字。保留空行可删除该段选中的文字。</small>}
      <div><button className="btn btn--secondary btn--sm" disabled={busy || !draft.body.trim() || !draft.anchor || draft.needsConfirmation || Boolean(draft.pending)} onClick={() => void create("comment")}>添加评论</button>
      <button className="btn btn--primary btn--sm" disabled={busy || !draft.body.trim() || !validSuggestion(draft) || draft.needsConfirmation || Boolean(draft.pending)} onClick={() => void create("suggestion")}>提出建议</button></div>
      {draft.pending && <div className="document-review__draft-status" role="status">待发送批注已保留<button type="button" disabled={busy} onClick={() => void sendPending()}>重试发送批注</button></div>}
      {sendError && <p className="document-review__draft-status" role="status">{sendError}</p>}
      {storageError && <p role="alert">{storageError}</p>}
    </div>
    {draft.actions.length > 0 && <section aria-label="待同步审阅操作">
      {draft.actions.map(action => <div key={action.id} className="document-review__draft-status">
        <span>{action.kind === "reply" ? `回复：${action.body}` : stateLabel[action.state]} · {action.error ?? "等待同步"}</span>
        {action.error && <button type="button" onClick={() => restoreAction(action)}>{action.kind === "reply" ? "移回草稿" : "移除操作"}</button>}
      </div>)}
    </section>}
    <ol className="document-review__threads">{page.threads.map(thread => <li key={thread.threadId} data-review-thread-id={thread.threadId}>
      <div className="document-review__thread-title"><strong>{thread.kind === "suggestion" ? "建议" : "评论"}</strong><span>{thread.anchorState === "detached" ? "引用已失效" : thread.anchorState === "stale" ? "引用文字已变化" : "引用有效"}</span></div>
      {thread.quotedText && <blockquote className="document-review__quote">{thread.quotedText}</blockquote>}
      {thread.anchor && <button type="button" className="btn btn--ghost btn--sm" disabled={session.state.dirty || page.revision !== session.state.revision} onClick={() => locate(thread)}>定位引用</button>}
      {thread.messages.map(message => <p key={message.messageId}>{message.body}</p>)}
      {thread.suggestion && <p className="document-review__diff"><del>{thread.suggestion.originalText}</del> → <ins>{thread.suggestion.replacement}</ins></p>}
      <div className="document-review__reply"><input aria-label={`回复 ${thread.threadId}`} value={replyDraftFor(draft, thread.threadId)} onChange={event => persist({ ...draftRef.current, replies: { ...draftRef.current.replies, [thread.threadId]: event.target.value } })} placeholder="回复，可 @用户ID" /><button className="btn btn--ghost btn--sm" disabled={!replyDraftFor(draft, thread.threadId).trim()} onClick={() => void reply(thread)}>回复</button></div>
      <fieldset className="document-review__actions" disabled={draft.actions.some(item => item.threadId === thread.threadId && item.kind === "state")}>
      {thread.state === "open" && <>{thread.kind === "comment" ? <button className="btn btn--ghost btn--sm" onClick={() => void updateState(thread, "resolved")}>解决</button> : <><button className="btn btn--primary btn--sm" disabled={!thread.anchor} onClick={() => void updateState(thread, "accepted")}>接受</button><button className="btn btn--ghost btn--sm" onClick={() => void updateState(thread, "rejected")}>拒绝</button></>}</>}
      {thread.state === "resolved" && <button type="button" className="btn btn--ghost btn--sm" onClick={() => updateState(thread, "open")}>重新打开</button>}
      </fieldset>
      {thread.state !== "open" && <small>状态：{reviewStatus[thread.state]}</small>}
    </li>)}{page.threads.length === 0 && <li className="document-review__empty">暂无评论或建议</li>}</ol>
  </aside>;
}
function extractMentions(value: string): string[] { return [...new Set([...value.matchAll(/@([A-Za-z0-9_.-]{1,128})/g)].map(match => match[1]))].slice(0, 32); }
function randomId(): string { return globalThis.crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(16).slice(2)}`; }

const reviewStatus = { resolved: "已解决", accepted: "已接受", rejected: "已拒绝" };
const stateLabel = { open: "重新打开", resolved: "解决", accepted: "接受建议", rejected: "拒绝建议" };
function isFinalReviewError(status: number) { return status >= 400 && status < 500 && ![408, 425, 429].includes(status); }


function validSuggestion(draft: ReviewDraft): boolean {
  if (!draft.anchor || draft.replacement === reviewQuotedText(draft.anchor, draft.context)) return false;
  return draft.anchor.ranges.length === 1 || draft.replacement.split("\n").length === draft.anchor.ranges.length;
}
