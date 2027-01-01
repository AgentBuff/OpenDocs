import { accountStorage } from "../auth/accountStorage.js";
import { BodyMentions } from "../reviews/BodyMentions.js";
import { ReviewCommentInput, mentionCandidates } from "../reviews/ReviewCommentInput.js";
import { extractMentions } from "../reviews/mentions.js";
import { useLayoutEffect, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { flushSync } from "react-dom";
import { hasPresentation, sameAlignment, parseDocumentReviewPage, type DocumentPresenceParticipant, type DocumentReviewAnchor, type DocumentReviewPage, type DocumentReviewThread } from "@open-office/schema/api";
import { api } from "../api.js";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { useReviewCardPosition } from "../hooks/useReviewCardPosition.js";
import { useReviewOutboxRetry } from "../hooks/useReviewOutboxRetry.js";
import { canJoinParagraphs, reviewAnchorContext, reviewQuotedText } from "../interaction/documentReviewAnchor.js";
import { BrowserDraftLease } from "../runtime/browserDraftLease.js";
import { claimReviewDraft, emptyReviewDraft, loadReviewDraft, replyDraftFor, saveReviewCache, saveReviewDraft, type ReviewDraft, type ReviewAction } from "../interaction/reviewDraftStore.js";
import { clearReviewHighlight, paintReviewHighlight, reviewRangeElement } from "./documentReviewHighlight.js";
import { applyDomTextSelection } from "../interaction/domSelection.js";
import { nominalGapPx } from "../blocks/paragraphLayout.js";
import { shiftedListLevel } from "@open-office/schema/artifact";
import type { ReviewLayoutChange } from "@open-office/schema/api";
import { shiftListIndent, shiftParagraphIndent } from "../toolbar/paragraphCommands.js";
import { reviewLayout, type FormatReviewActions, formatAttributes, formatLabels, formatDescription, clearFormat, paragraphStyles, selectedAlignments, selectedRuns, toggleFormat, valueFormat, reviewContents } from "../interaction/reviewFormat.js";
import { selectionStylesState, type ToolbarSelectionState } from "../toolbar/selectionState.js";
import type { ReviewFormatChange } from "@open-office/schema/api";
import type { InlineReview } from "../blocks/useTextSurface.js";
import { reviewProjection, reviewTextRenderer, type ReviewMode } from "../interaction/reviewProjection.js";
import { directSuggestion, type DirectReview } from "../interaction/directReview.js";
import type { DirectReviewRouter } from "../interaction/directReviewRouter.js";
import { DirectReviewInput } from "./DirectReviewInput.js";
import { DocumentReviewPreview } from "./DocumentReviewPreview.js";
import "./document-review.css";

interface Props {
  open: boolean;
  previewMode?: ReviewMode | null;
  onPreviewMode?: (mode: ReviewMode | null) => void;
  suggesting?: boolean;
  directoryOwner?: boolean;
  bodyMentions?: boolean;
  commentsOnly?: boolean;
  decisionsLocked?: boolean;
  onInlineReview?: (review: InlineReview | null) => void;
  directRouter?: {current:DirectReviewRouter | null};
  formatActions?: { current: FormatReviewActions | null };
  onFormatAvailable?: (available: ToolbarSelectionState | null) => void;
  onDirectSelection?: (anchor: DocumentReviewAnchor) => void;
  captureDirectSelection?: () => DocumentReviewAnchor | null;
  onRecover: () => void;
  artifactId: string;
  session: BlockSessionApi;
  selectionAnchor: DocumentReviewAnchor | null;
  onClose: () => void;
  watchNavigation?: boolean;
  onNavigationTarget?: (id: string | null) => void;
  navigateRequest?: { seq: number; direction: -1 | 1; threadId?: string } | null;
  onNavigateNotice?: (message: string) => void;
}

export function DocumentReviewPanel({ directoryOwner, bodyMentions, commentsOnly, decisionsLocked, open, previewMode, onPreviewMode, suggesting, onInlineReview, directRouter, captureDirectSelection, onDirectSelection, formatActions, onFormatAvailable, onRecover, artifactId, session, selectionAnchor, onClose, watchNavigation, onNavigationTarget, navigateRequest, onNavigateNotice }: Props) {
  const [page, setPage] = useState<DocumentReviewPage>(() => {
    try {
      const raw = accountStorage().getItem(`open-office:review-cache:v2:${encodeURIComponent(artifactId)}`);
      const cached = raw ? parseDocumentReviewPage(JSON.parse(raw)) : null;
      if (cached?.artifactId === artifactId) return cached;
    } catch { /* Invalid optional cache is never treated as authoritative. */ }
    return { artifactId, revision: 0, threads: [] };
  });
  const previewing = !!previewMode;
  const [previewSync, setPreviewSync] = useState<"loading" | "fresh" | "error">("loading");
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
  const [directEditing, setDirectEditing] = useState(false);
  useEffect(() => { if (!suggesting || previewing) setDirectEditing(false); }, [suggesting, previewing]);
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
    if (ready && (open || suggesting) && selectionAnchor && !draftRef.current.body && !draftRef.current.replacement && !draftRef.current.pending) captureSelection();
  }, [ready, open, suggesting, selectionAnchor, captureSelection]);

  const reviewing = open || !!suggesting;
  const refresh = useCallback(async () => {
    const generation = ++readGeneration.current;
    const reviews = await api.documentReviews(artifactId);
    if (!alive.current || generation !== readGeneration.current) return;
    saveReviewCache(reviews);
    setPage(current => JSON.stringify(current) === JSON.stringify(reviews) ? current : reviews);
    setPreviewSync("fresh");
    if (!reviewing || typeof EventSource !== "undefined") return;
    const presence = await api.documentPresence(artifactId);
    if (alive.current && generation === readGeneration.current) setRemote(presence.participants.filter(participant => participant.sessionId !== presenceSessionId.current));
  }, [artifactId, reviewing]);
  const readReviews = reviewing || previewing || !!watchNavigation;
  useEffect(() => {
    setPreviewSync("loading");
    if (!readReviews) return;
    let pendingRead = false;
    const read = () => {
      if (!navigator.onLine || pendingRead) return;
      pendingRead = true;
      const request = refresh();
      const generation = readGeneration.current;
      void request.catch(() => {
        if (alive.current && generation === readGeneration.current) setPreviewSync("error");
      }).finally(() => { pendingRead = false; });
    };
    read(); const timer = window.setInterval(read, 2_000);
    return () => { window.clearInterval(timer); readGeneration.current++; };
  }, [readReviews, refresh]);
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
        const savedRevision = session.projection.getStructureSnapshot().revision;
        if (pending.request.suggestion?.structure && savedRevision !== pending.request.anchor.revision) {
          persist({ ...draftRef.current, pending: null, needsConfirmation: true });
          setSendError("文档版本已变化，请重新选择要合并的段落。"); return;
        }
        pending = { attempted: true, request: { ...pending.request, anchor: { ...pending.request.anchor, revision: savedRevision } } };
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
      if (alive.current) {
        setPage(result);
        setPreviewSync("fresh");
        setSendError(null);
        // Reveal the submitted card without moving focus or the text selection.
        if (suggestion?.format) setHighlighted(pending.request.threadId);
      }
    } catch (error) {
      if (!alive.current) return;
      const status = error && typeof error === "object" && "status" in error ? Number(error.status) : 0;
      if (isFinalReviewError(status)) {
        if (pending.request.suggestion?.format) {
          persist({ ...draftRef.current, pending: null, needsConfirmation: true });
          setSendError(status === 409 ? "引用文字或格式已变化，请重新选择并提出格式建议。" : "格式建议未提交，请核对选区后重试。");
          return;
        }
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

  const create = async (kind: "comment" | "suggestion" | "joinParagraphs") => {
    const current = draftRef.current;
    const join = kind === "joinParagraphs";
    if (current.pending || !current.anchor || (!join && !current.body.trim()) || current.needsConfirmation) return;
    if (join && (!joinable || /[\n\r\u2028\u2029]/u.test(current.replacement) || current.anchor.revision !== revision)) return;
    if (kind === "suggestion" && !validSuggestion(current)) return;
    const request = {
      threadId: randomId(), messageId: randomId(), anchor: current.anchor,
      body: current.body.trim() || "建议合并段落", mentions: extractMentions(current.body),
      ...(kind !== "comment" ? { suggestion: {
        originalText: reviewQuotedText(current.anchor, current.context), replacement: current.replacement,
        ...(join ? { structure: "joinParagraphs" as const } : {}),
      } } : {}),
    };
    persist({ ...current, pending: { attempted: false, request } });
    await sendPending();
  };

  const [checkingMention, setCheckingMention] = useState(false);
  const mentionIds = extractMentions(draft.body);
  const mentionLabel = mentionIds.map(id => "@" + id).join(" ");
  const canInsertMention = bodyMentions && !commentsOnly && !suggesting && mentionIds.length > 0
    && draft.anchor?.ranges.length === 1 && !draft.anchor.ranges[0].rowId
    && !draft.pending && !draft.needsConfirmation && reviewQuotedText(draft.anchor,draft.context) !== mentionLabel;
  const insertMention = async () => {
    const original = draftRef.current;
    const range = original.anchor?.ranges[0];
    if (!canInsertMention || !range || busyRef.current || checkingMention || session.state.editingLocked) return;
    setCheckingMention(true);
    setSendError(null);
    try {
      const recipients = await mentionCandidates(artifactId,!!directoryOwner);
      if (!alive.current || draftRef.current !== original || !original.anchor) return;
      if (!mentionIds.every(id => recipients.some(candidate => candidate.id === id))) {
        setSendError("有成员无法访问当前文件，请重新选择提及对象。");
        return;
      }
      const before = session.readDocumentModel();
      if (!before || original.anchor.revision !== session.projection.getStructureSnapshot().revision
        || JSON.stringify(reviewAnchorContext(before,original.anchor)) !== JSON.stringify(original.context)) {
        setSendError("正文已变化，请重新选择插入位置。");
        return;
      }
      // Insert at the end of the quote, never replace the selected text.
      // Persist the resulting anchor before sending. Outbox retries only send
      // the comment and can never execute the insertion a second time.
      const at = {blockId:range.blockId,offset:range.end};
      const prefix = at.offset ? " " : "";
      const end = session.replaceTextSelection([{text:prefix+mentionLabel+" ",runs:[]}],{start:at,end:at});
      if (!end) { setSendError("无法在此处插入提及，请选择可编辑的正文。"); return; }
      const anchor:DocumentReviewAnchor = {version:2,revision:session.projection.getStructureSnapshot().revision,
        ranges:[{blockId:end.blockId,start:range.end+prefix.length,end:end.offset-1}]};
      const after = session.readDocumentModel();
      const context = after && reviewAnchorContext(after,anchor);
      if (!context || reviewQuotedText(anchor,context) !== mentionLabel) {
        persist({...original,needsConfirmation:true});
        setSendError("已写入正文，请重新选择提及文字再发送评论。");
        return;
      }
      persist({...original,anchor,context});
      await create("comment");
    } catch {
      if (alive.current) setSendError("无法核对协作者，请刷新文件权限后重试。");
    } finally { if (alive.current) setCheckingMention(false); }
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
  const locate = useCallback((thread: DocumentReviewThread) => {
    if (!thread.anchor || session.state.dirty || page.revision !== session.state.revision) { setSendError("正文有新变化，请保存并刷新审阅后定位引用。"); return; }
    const first = thread.anchor.ranges[0];
    flushSync(() => { session.setActiveBlock(first.blockId); setHighlighted(thread.threadId); });
    const target = reviewRangeElement(first);
    target?.scrollIntoView({ block: "center", behavior: "smooth" }); target?.focus({ preventScroll: true });
    if (target) applyDomTextSelection(target, { start: first.start, end: first.end });
  }, [page.revision, session]);
  // Keep the closed ribbon in sync with the existing collaboration feed.
  // A cached page can help restore drafts, but cannot authorize navigation.
  const pendingThreads = useMemo(() => page.threads.filter(t => t.state === "open"), [page.threads]);
  const canNavigate = ready && previewSync === "fresh" && !session.state.offline &&
    page.artifactId === artifactId && pendingThreads.length > 0;
  useLayoutEffect(() => {
    onNavigationTarget?.(canNavigate ? artifactId : null);
  }, [artifactId, canNavigate, onNavigationTarget]);
  const lastHandledNavSeq = useRef(0);
  const activeThread = useRef<HTMLLIElement>(null);

  useEffect(() => {
    if (!navigateRequest || navigateRequest.seq === lastHandledNavSeq.current || !open) return;
    // An initially empty list is provisional until the first read completes.
    if (!ready || (!page.revision && !session.state.offline)) return;
    lastHandledNavSeq.current = navigateRequest.seq;
    // An explicit deep link can still point to a resolved discussion.
    const targets = navigateRequest.threadId ? page.threads : pendingThreads;
    if (targets.length === 0) {
      onNavigateNotice?.("当前文档暂无批注或修订");
      return;
    }
    const currentIdx = highlighted ? targets.findIndex(item => item.threadId === highlighted) : -1;
    const nextIdx = currentIdx < 0
      ? (navigateRequest.direction > 0 ? 0 : targets.length - 1)
      : (currentIdx + navigateRequest.direction + targets.length) % targets.length;
    const index = navigateRequest.threadId
      ? targets.findIndex(item => item.threadId === navigateRequest.threadId)
      : nextIdx;
    const thread = targets[index];
    if (!thread) return;
    setHighlighted(thread.threadId);
    if (thread.anchor && !session.state.dirty && page.revision === session.state.revision) {
      queueMicrotask(() => {
        if (alive.current) locate(thread);
      });
    } else {
      const firstBlockId = thread.anchor?.ranges[0]?.blockId;
      if (firstBlockId) {
        session.setActiveBlock(firstBlockId);
        document.querySelector(`[data-block-id="${CSS.escape(firstBlockId)}"]`)?.scrollIntoView({ block: "center", behavior: "smooth" });
      }
    }
    onNavigateNotice?.(`已定位至第 ${index + 1}/${targets.length} 条${thread.kind === "suggestion" ? "修订建议" : "批注"}`);
  }, [highlighted, locate, navigateRequest, onNavigateNotice, open, page.revision, page.threads, pendingThreads, ready, session]);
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
  const [showText, setShowText] = useState(true);
  const [showFormat, setShowFormat] = useState(true);
  const { readDocumentModel, state: { revision, dirty, loading, offline } } = session;
  const synced = previewSync === "fresh" && !offline && !loading && !dirty && page.revision === revision
    && (!suggesting || session.readCommittedRevision() === revision);
  // Tracking locks direct typing. An explicit decision still passes through
  // save(), the server permission and protection checks, and the anchored transaction.
  const acceptLocked = decisionsLocked || (suggesting
    ? !synced || !!session.state.conflicts || session.state.saving || busy || !!draft.pending || directEditing
    : session.state.editingLocked);
  const projection = useMemo(() => {
    if (!ready || !suggesting || previewing || !synced || page.artifactId !== artifactId
      || !page.threads.some(t => t.kind === "suggestion" && t.state === "open")) return null;
    const model = readDocumentModel();
    return model && reviewProjection(model, page.threads);
  }, [ready, suggesting, previewing, synced, artifactId, page, readDocumentModel]);
  const inlineReview = useMemo(() => {
    if (!projection || (!showText && !showFormat)) return null;
    // Resolve conflicts across all suggestions before applying display filters.
    const parts = new Map([...projection.parts].map(([address, group]) =>
      [address, group.filter(part => part.format ? showFormat : showText)] as const));
    const plan = { ...projection, parts };
    return { artifactId, revision, plan, render: reviewTextRenderer(plan, "inline") };
  }, [projection, showText, showFormat, artifactId, revision]);
  useLayoutEffect(() => { onInlineReview?.(inlineReview); }, [onInlineReview, inlineReview]);
  useReviewCardPosition(activeThread, highlighted, open && !previewing, !!inlineReview);
  const joinable = useMemo(() => (open || directEditing) && !commentsOnly && !!draft.anchor && draft.anchor.ranges.length > 1
    && canJoinParagraphs(readDocumentModel(), draft.anchor), [open, directEditing, commentsOnly, draft.anchor, readDocumentModel, revision]);
  const selection = useMemo(() => {
    if (!ready || !suggesting || !draft.anchor || directEditing || draft.pending || draft.needsConfirmation
      || draft.body || draft.replacement || busy || previewMode || session.state.loading) return null;
    const model = session.readDocumentModel();
    if (!model || JSON.stringify(reviewAnchorContext(model, draft.anchor)) !== JSON.stringify(draft.context)) return null;
    // As in normal paragraph formatting, an end at the next paragraph's
    // first offset excludes that paragraph. Keep intermediate empty blocks.
    const { ranges } = draft.anchor;
    const paragraphs = ranges.length > 1 && ranges.at(-1)?.end === 0
      ? { ...draft.anchor, ranges: ranges.slice(0, -1) } : draft.anchor;
    return {
      runs: selectedRuns(reviewContents(model), draft.anchor),
      alignments: selectedAlignments(paragraphStyles(model), paragraphs),
      paragraphs,
    };
  }, [draft, session, directEditing, ready, suggesting, busy, previewMode]);
  const runs = selection?.runs ?? [];
  const alignments = selection?.alignments;
  const reviewAlignment = alignments?.length
    ? alignments.every(old => sameAlignment(old, alignments[0])) ? alignments[0] : null
    : undefined;
  const canClear = runs.some(run => hasPresentation(run.style));
  const formats = formatAttributes.map(attribute => toggleFormat(runs,attribute));
  const suggestFormat = (format: ReviewFormatChange) => {
    if ("enabled" in format && format.attribute === "underline" && !format.enabled) {
      // Removing an underline also clears its style. Guard both values.
      format = valueFormat(runs, { underlineStyle: null }) ?? format;
    }
    const current = draftRef.current;
    if (current !== draft || !current.anchor || !format.original || busyRef.current) return;
    if (!open) onRecover();
    const anchor = (format.attribute === "paragraphAlignment" || format.attribute === "paragraphLayout") && selection ? selection.paragraphs : current.anchor;
    const context = current.context.slice(0, anchor.ranges.length);
    const quote = reviewQuotedText(anchor, context);
    const request = {
      threadId: randomId(), messageId: randomId(), anchor, mentions: [],
      body: "建议" + formatDescription(format),
      suggestion: { originalText: quote, replacement: quote, format },
    };
    persist({ ...current, anchor, context, pending: { attempted: false, request } });
    void sendPending();
  };
  const canSuggestFormat = runs.length > 0;
  useLayoutEffect(() => {
    onFormatAvailable?.(canSuggestFormat ? { ...selectionStylesState(runs.map(run=>run.style)), canSuggestClear: canClear, reviewAlignment } : null);
  }, [runs, canSuggestFormat, canClear, reviewAlignment, onFormatAvailable]);
  useLayoutEffect(() => {
    if (!formatActions || !canSuggestFormat) return;
    formatActions.current = { suggest(attribute) {
      if (typeof attribute === "object") {
        if ("field" in attribute) {
          if (!alignments || !selection) return;
          const {field,amount} = attribute;
          const original: ReviewLayoutChange["original"] = [], value: number[] = [];
          let listStep: ReviewLayoutChange["listStep"];
          let listChanged = false;
          for (const range of selection.paragraphs.ranges) {
            const block = session.projection.getBlock(range.blockId);
            if (!block?.content) return;
            const style = reviewLayout(block.presentation);
            const list = block.presentation.list;
            if (field === "indentStart" && list) {
              if (amount !== -1 && amount !== 1) return;
              listStep = amount;
              const delta = shiftedListLevel(list, amount) - list.level;
              original.push({...style,list});
              value.push(shiftListIndent(style.indentStart,delta));
              listChanged ||= delta !== 0;
              continue;
            }
            original.push(style);
            value.push(field === "indentStart" ? shiftParagraphIndent(block, amount) :
              field === "lineHeight" ? amount : Math.min(1000, nominalGapPx(style[field]) + amount));
          }
          if (listChanged || original.some((old,i) => old[field] !== value[i]))
            suggestFormat({attribute:"paragraphLayout",field,original,value,...(listStep ? {listStep} : {})});
          return;
        }
        if (alignments?.some(old => !sameAlignment(old, attribute))) {
          suggestFormat({ attribute: "paragraphAlignment", value: attribute, original: alignments });
        }
        return;
      }
      const format = attribute === "clearFormat" ? clearFormat(runs) : formats.find(item => item.attribute === attribute);
      if (format) suggestFormat(format);
    }, apply(attrs) {
      const format = valueFormat(runs,attrs);
      if (format) suggestFormat(format);
      else {
        if (!open) onRecover();
        setSendError("选区格式没有变化，未生成建议。");
      }
    } };
    return () => { formatActions.current = null; };
  });
  if (previewMode && onPreviewMode) return <DocumentReviewPreview session={session} page={page} sync={ready ? previewSync : "loading"}
    mode={previewMode} acceptLocked={acceptLocked} rejectLocked={decisionsLocked} onMode={onPreviewMode} actions={draft.actions} onDecision={updateState} />;
  if (!ready) return null;
  const directChange = (edit: DirectReview | null) => {
    const current = draftRef.current;
    if (current.pending) return;
    setDirectEditing(Boolean(edit));
    if (edit) {
      const { body, anchor, context, replacement } = directSuggestion(edit);
      persist({ ...current, body, anchor, context, replacement });
    } else {
      persist({ ...current, body: "", replacement: "" });
    }
  };
  const directInput = suggesting && directRouter && captureDirectSelection && (
    <DirectReviewInput router={directRouter} session={session} capture={captureDirectSelection} onSelection={onDirectSelection}
      canStart={() => {
        const current = draftRef.current;
        return !busyRef.current && !current.pending && !current.body && !current.replacement && !current.needsConfirmation;
      }}
      change={directChange}
      notice={message => { setDirectEditing(false); onRecover(); setSendError(message); }}
      submitJoin={joinable && synced && draft.anchor?.revision === revision && !busy && !draft.pending && !draft.needsConfirmation
        ? replacement => {
          setDirectEditing(false);
          if (!open) onRecover();
          persist({ ...draftRef.current, body: "建议合并段落", replacement });
          void create("joinParagraphs");
        } : undefined}
      submit={() => { setDirectEditing(false); if (!open) onRecover(); void create("suggestion"); }}
    />
  );
  const openSuggestions = page.threads.filter(thread => thread.kind === "suggestion" && thread.state === "open");
  const navigateSuggestion = (thread: DocumentReviewThread, step: -1 | 1) => {
    const index = openSuggestions.indexOf(thread);
    if (index < 0 || openSuggestions.length < 2) return;
    const next = openSuggestions[(index + step + openSuggestions.length) % openSuggestions.length];
    if (next.anchor && !session.state.dirty && page.revision === session.state.revision) locate(next);
    else setHighlighted(next.threadId);
    requestAnimationFrame(() => activeThread.current?.querySelector<HTMLButtonElement>(
      step === 1 ? '[aria-label="下一条修订"]' : '[aria-label="上一条修订"]'
    )?.focus({preventScroll:true}));
  };
  const singleLine = !/[\r\n\u2028\u2029]/u.test(draft.replacement);
  const pendingFormat = draft.pending?.request.suggestion?.format;
  const selectedText = draft.anchor ? reviewQuotedText(draft.anchor, draft.context) : "";
  const picker = bodyMentions && !suggesting && !commentsOnly && !session.state.editingLocked
    && !busy && !draft.pending && !draft.body && !draft.replacement && !draft.needsConfirmation && (
    <BodyMentions id={artifactId} owner={!!directoryOwner} session={session} compose={(anchor, label) => {
      const model = session.readDocumentModel();
      const context = model && reviewAnchorContext(model, anchor);
      if (!context || reviewQuotedText(anchor, context) !== label) {
        setSendError("请选择正文中的提及文字再添加评论。");
      } else {
        persist({ ...draftRef.current, anchor, context, body: label + " " });
        setSendError(null);
        onDirectSelection?.(anchor);
        requestAnimationFrame(() => document.querySelector<HTMLTextAreaElement>(
          '.document-review textarea[aria-label="评论内容"]')?.focus());
      }
      onRecover();
    }} />
  );
  return <>{directInput}{picker}{open && <aside className="document-review" aria-label="文档审阅">
    <div className="document-review__head"><strong>审阅</strong>
      <span role="status" className="document-review__count">待处理修订（{openSuggestions.length}）</span>
      <button className="btn btn--ghost btn--sm" type="button" onClick={onClose}>关闭</button></div>
    {suggesting && <p className="document-review__draft-status">在正文中输入、粘贴或删除即可提出修订。回车或移开焦点提交，Esc 取消。选中文字可建议修改格式。点击行内标记可查看并处理建议。</p>}
    {suggesting && <fieldset className="document-review__inline" aria-label="行内标记">
      <legend>行内标记</legend>
      <label><input type="checkbox" aria-label="显示文字修订" checked={showText} onChange={e => setShowText(e.target.checked)} />文字修订</label>
      <label><input type="checkbox" aria-label="显示格式修订" checked={showFormat} onChange={e => setShowFormat(e.target.checked)} />格式修订</label>
    </fieldset>}
    {suggesting && (offline || previewSync === "error") && <p role="status">暂时无法同步修订，已隐藏行内标记。</p>}
    {!!projection?.skipped.size && <p role="status">有 {projection.skipped.size} 条修订无法在正文标记，请逐条核对。</p>}
    {remote.length > 0 && <p className="document-review__presence" aria-live="polite">在线：{remote.map(participant => participant.displayName).join("、")}</p>}
    <fieldset className="document-review__composer" disabled={directEditing}>
      <small>{draft.anchor ? `已选择${draft.anchor.ranges.length}段${selectedText ? `“${selectedText}”` : "（空段落）"}` : "请先选择正文范围或单元格文字"}</small>
      <button type="button" className="btn btn--ghost btn--sm" disabled={busy || Boolean(draft.pending) || !selectionAnchor} onClick={captureSelection}>使用当前选区</button>
      {suggesting && <div className="document-review__formats" role="group" aria-label="格式修订">
        {formatAttributes.map((attribute, i) => {
          const format = formats[i];
          const label = formatLabels[attribute];
          return <button type="button" key={attribute} className="btn btn--ghost btn--sm"
            aria-label={"建议" + label} aria-pressed={!!format?.original && !format.enabled}
            title={format?.original ? "建议" + formatDescription(format) : "请先选中文字并完成当前草稿"}
            disabled={!format?.original} onClick={() => suggestFormat(format)}>{label}</button>;
        })}
        <button type="button" className="btn btn--ghost btn--sm" aria-label="建议清除格式"
          title={canClear ? "建议清除字符格式，保留链接" : "请先选择带格式的文字"}
          disabled={!canClear} onClick={() => { const change = clearFormat(runs); if (change) suggestFormat(change); }}>清除格式</button>
      </div>}
      <ReviewCommentInput id={artifactId} owner={!!directoryOwner} disabled={Boolean(draft.pending)} value={draft.body} change={body => persist({ ...draftRef.current, body })} />
      <textarea rows={draft.anchor && draft.anchor.ranges.length > 1 ? 3 : 1} disabled={commentsOnly || Boolean(draft.pending)} aria-label="建议替换为" value={draft.replacement} onChange={event => persist({ ...draftRef.current, replacement: event.target.value })} placeholder="建议替换为…" />
      {!pendingFormat && draft.anchor?.ranges.length === 1 && selectedText && !draft.replacement && <small>替换文字留空会建议删除选中文字。</small>}
      {!pendingFormat && draft.anchor && draft.anchor.ranges.length > 1 && <small>每个选中段落或单元格对应一行替换文字。保留空行可删除该段选中的文字。</small>}
      {joinable && <>
        <small>{draft.anchor?.revision !== revision ? "文档版本已变化，请重新选择段落。" :
          "合并段落会移除段落间的换行，沿用首段版式。替换文字可填一行，留空则删除选中文字。"}</small>
        <button type="button" className="btn btn--secondary btn--sm"
          disabled={!singleLine || !synced || draft.anchor?.revision !== revision || busy || draft.needsConfirmation || !!draft.pending}
          onClick={() => void create("joinParagraphs")}>建议合并段落</button>
      </>}
      {canInsertMention && <button type="button" className="btn btn--secondary btn--sm"
        title={"在引用末尾插入 " + mentionLabel + "，并发送此评论"}
        disabled={busy || checkingMention || session.state.editingLocked}
        onClick={() => void insertMention()}>{checkingMention ? "正在核对访问权限…" : "插入正文提及并评论"}</button>}
      <div><button className="btn btn--secondary btn--sm" disabled={busy || checkingMention || !draft.body.trim() || !draft.anchor || draft.needsConfirmation || Boolean(draft.pending)} onClick={() => void create("comment")}>添加评论</button>
      <button className="btn btn--primary btn--sm" disabled={commentsOnly || busy || !draft.body.trim() || !validSuggestion(draft) || draft.needsConfirmation || Boolean(draft.pending)} onClick={() => void create("suggestion")}>提出建议</button></div>
      {draft.pending && <div className="document-review__draft-status" role="status">{pendingFormat ? "待发送格式建议 · " + formatDescription(pendingFormat) : "待发送批注已保留"}<button type="button" disabled={busy} onClick={() => void sendPending()}>重试发送批注</button></div>}
      {sendError && <p className="document-review__draft-status" role="status">{sendError}</p>}
      {storageError && <p role="alert">{storageError}</p>}
    </fieldset>
    {draft.actions.length > 0 && <section aria-label="待同步审阅操作">
      {draft.actions.map(action => <div key={action.id} className="document-review__draft-status">
        <span>{action.kind === "reply" ? `回复：${action.body}` : stateLabel[action.state]} · {action.error ?? "等待同步"}</span>
        {action.error && <button type="button" onClick={() => restoreAction(action)}>{action.kind === "reply" ? "移回草稿" : "移除操作"}</button>}
      </div>)}
    </section>}
    <ol className="document-review__threads">{page.threads.map(thread => <li key={thread.threadId} data-review-thread-id={thread.threadId}
      ref={highlighted === thread.threadId ? activeThread : undefined}
      aria-current={highlighted === thread.threadId ? "location" : undefined}>
      {thread.kind === "suggestion" && thread.state === "open" && (
        <fieldset className="document-review__actions document-review__decisions" aria-label="修订操作"
          disabled={draft.actions.some(item => item.threadId === thread.threadId && item.kind === "state")}>
          <button type="button" className="btn btn--ghost btn--sm" aria-label="上一条修订" title="上一条修订"
            disabled={openSuggestions.length < 2} onClick={() => navigateSuggestion(thread, -1)}>↑</button>
          <button type="button" className="btn btn--ghost btn--sm" aria-label="下一条修订" title="下一条修订"
            disabled={openSuggestions.length < 2} onClick={() => navigateSuggestion(thread, 1)}>↓</button>
          <button type="button" className="btn btn--primary btn--sm" disabled={!thread.anchor || thread.anchorState !== "current" || acceptLocked}
            onClick={() => void updateState(thread, "accepted")}>接受</button>
          <button type="button" className="btn btn--ghost btn--sm" disabled={decisionsLocked} onClick={() => void updateState(thread, "rejected")}>拒绝</button>
        </fieldset>
      )}
      <div className="document-review__thread-title"><strong>{reviewKindLabel(thread)}</strong><bdi>{thread.authorId}</bdi><span>{thread.anchorState === "detached" ? "引用已失效" : thread.anchorState === "stale" ? (thread.suggestion?.structure ? "文档版本已变化" : thread.suggestion?.format ? "引用文字或格式已变化" : "引用文字已变化") : "引用有效"}</span></div>
      <time className="document-review__time" dateTime={thread.createdAt} title={thread.createdAt}>{reviewTime(thread.createdAt)}</time>
      {projection?.skipped.has(thread.threadId) && <p className="document-review__skipped">{projection.skipped.get(thread.threadId)}</p>}
      {thread.quotedText && <blockquote className="document-review__quote">{thread.quotedText}</blockquote>}
      {thread.anchor && <button type="button" className="btn btn--ghost btn--sm" disabled={session.state.dirty || page.revision !== session.state.revision} onClick={() => locate(thread)}>定位引用</button>}
      {thread.messages.map(message => <p key={message.messageId}>{message.body}</p>)}
      {thread.suggestion?.format ? <p className="document-review__diff">格式修订 · {formatDescription(thread.suggestion.format)}</p> : thread.suggestion && <p className="document-review__diff"><del>{thread.suggestion.originalText}</del> → <ins>{thread.suggestion.replacement}</ins></p>}
      <div className="document-review__reply"><input aria-label={thread.kind === "suggestion" ? "回复修订" : `回复 ${thread.threadId}`} value={replyDraftFor(draft, thread.threadId)} onChange={event => persist({ ...draftRef.current, replies: { ...draftRef.current.replies, [thread.threadId]: event.target.value } })} placeholder="回复，可 @用户ID" /><button className="btn btn--ghost btn--sm" disabled={!replyDraftFor(draft, thread.threadId).trim()} onClick={() => void reply(thread)}>回复</button></div>
      {thread.kind === "comment" && <fieldset className="document-review__actions" disabled={draft.actions.some(item => item.threadId === thread.threadId && item.kind === "state")}>
        {thread.state === "open" && <button className="btn btn--ghost btn--sm" onClick={() => void updateState(thread, "resolved")}>解决</button>}
        {thread.state === "resolved" && <button type="button" className="btn btn--ghost btn--sm" onClick={() => updateState(thread, "open")}>重新打开</button>}
      </fieldset>}
      {thread.state !== "open" && <small>状态：{reviewStatus[thread.state]}</small>}
    </li>)}{page.threads.length === 0 && <li className="document-review__empty">暂无评论或建议</li>}</ol>
  </aside>}</>;
}
function reviewTime(value: string) {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return value;
  return date.toLocaleString("zh-CN", { year:"numeric", month:"2-digit", day:"2-digit", hour:"2-digit", minute:"2-digit", hour12:false });
}
function reviewKindLabel(thread: DocumentReviewThread) {
  if (!thread.suggestion) return "评论";
  if (thread.suggestion.structure) return "合并段落";
  if (thread.suggestion.format) return "格式";
  if (!thread.suggestion.originalText) return "插入";
  if (!thread.suggestion.replacement) return "删除";
  return "替换";
}
function randomId(): string { return globalThis.crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(16).slice(2)}`; }

const reviewStatus = { resolved: "已解决", accepted: "已接受", rejected: "已拒绝" };
const stateLabel = { open: "重新打开", resolved: "解决", accepted: "接受建议", rejected: "拒绝建议" };
function isFinalReviewError(status: number) { return status >= 400 && status < 500 && ![408, 425, 429].includes(status); }


function validSuggestion(draft: ReviewDraft): boolean {
  if (!draft.anchor || draft.replacement === reviewQuotedText(draft.anchor, draft.context)) return false;
  return draft.anchor.ranges.length === 1 || draft.replacement.split("\n").length === draft.anchor.ranges.length;
}
