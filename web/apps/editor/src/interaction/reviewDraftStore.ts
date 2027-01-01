import { accountStorage } from "../auth/accountStorage.js";
import { claimStoredDraftOwner } from "../runtime/browserDraftLease.js";
import { parseDocumentSuggestion, parseDocumentReviewAnchor, type CreateDocumentReview, type DocumentReviewAnchor, type DocumentSuggestion, type DocumentReviewThread } from "@open-office/schema/api";

type QueuedAction = { id: string; threadId: string; error?: string };

export type ReviewAction = QueuedAction & (
  | { kind: "reply"; body: string; mentions: string[] }
  | { kind: "state"; state: DocumentReviewThread["state"]; expectedStateVersion: number }
);

function parseAction(value: unknown): ReviewAction {
  const action = value as ReviewAction;
  if (action && typeof action.id === "string" && action.id.length > 0 && typeof action.threadId === "string" && action.threadId.length > 0
    && (action.error === undefined || typeof action.error === "string")) {
    if (action.kind === "reply" && typeof action.body === "string" && Array.isArray(action.mentions)
      && action.mentions.every(mention => typeof mention === "string")) return action;
    if (action.kind === "state" && ["open", "resolved", "accepted", "rejected"].includes(action.state)
      && Number.isSafeInteger(action.expectedStateVersion) && action.expectedStateVersion >= 0) return action;
  }
  throw new Error("本地待发送的审阅操作无效");
}

export interface ReviewDraft {
  version: 1;
  body: string;
  replacement: string;
  anchor: DocumentReviewAnchor | null;
  context: string[];
  pending: { request: CreateDocumentReview & { suggestion?: DocumentSuggestion }; attempted: boolean } | null;
  needsConfirmation: boolean;
  replies: Record<string, string>;
  actions: ReviewAction[];
}

export function replyDraftFor(draft: ReviewDraft, threadId: string): string {
  return Object.hasOwn(draft.replies, threadId) ? draft.replies[threadId] : "";
}

const ownerKey = "open-office:review-owner:v1";
let fallbackOwner: string | undefined;
function owner(): string {
  try {
    let value = window.sessionStorage.getItem(ownerKey);
    if (!value) { value = crypto.randomUUID(); window.sessionStorage.setItem(ownerKey, value); }
    return value;
  } catch { return fallbackOwner ??= crypto.randomUUID(); }
}

const reviewPrefix = (id: string) => `open-office:review-draft:v1:${encodeURIComponent(id)}:`;

export function reviewDraftKey(artifactId: string, ownerId = owner()): string {
  return reviewPrefix(artifactId) + encodeURIComponent(ownerId);
}

export function emptyReviewDraft(): ReviewDraft {
  return { version: 1, body: "", replacement: "", anchor: null, context: [], pending: null, needsConfirmation: false, replies: {}, actions: [] };
}

export function parseReviewDraft(value: unknown): ReviewDraft {
  if (!value || typeof value !== "object") throw new Error("批注草稿数据无效");
  const row = value as Record<string, unknown>;
  if (row.version !== 1 || typeof row.body !== "string" || typeof row.replacement !== "string"
    || !Array.isArray(row.context) || row.context.some(text => typeof text !== "string")
    || typeof row.needsConfirmation !== "boolean") throw new Error("批注草稿格式无效，原数据已保留");
  const anchor = row.anchor === null ? null : parseDocumentReviewAnchor(row.anchor);
  if (anchor && anchor.ranges.length !== row.context.length) throw new Error("批注草稿引用不完整");
  let pending: ReviewDraft["pending"] = null;
  if (row.pending !== null) {
    const item = row.pending as ReviewDraft["pending"];
    if (!item || typeof item.attempted !== "boolean" || !item.request || typeof item.request.threadId !== "string"
      || typeof item.request.messageId !== "string" || typeof item.request.body !== "string"
      || !Array.isArray(item.request.mentions) || item.request.mentions.some(mention => typeof mention !== "string")) throw new Error("待发送批注无效");
    const suggestion = item.request.suggestion;
    const requestAnchor = parseDocumentReviewAnchor(item.request.anchor);
    if (suggestion !== undefined) parseDocumentSuggestion(suggestion, requestAnchor);
    pending = { attempted: item.attempted, request: { ...item.request, anchor: requestAnchor } };
  }
  // Drafts saved before thread actions were supported have neither field.
  const replies = row.replies === undefined ? {} : row.replies;
  if (!replies || typeof replies !== "object" || Array.isArray(replies)
    || Object.values(replies).some(value => typeof value !== "string")) throw new Error("本地回复草稿无效");
  if (row.actions !== undefined && !Array.isArray(row.actions)) throw new Error("本地审阅队列无效");
  const actions = (row.actions ?? []).map(parseAction);
  if (new Set(actions.map(action => action.id)).size !== actions.length) throw new Error("本地审阅操作编号重复");
  return { version: 1, replies: replies as Record<string, string>, actions, body: row.body, replacement: row.replacement, anchor, context: row.context as string[], pending, needsConfirmation: row.needsConfirmation };
}

export function loadReviewDraft(artifactId: string, ownerId = owner()): ReviewDraft | null {
  const raw = accountStorage().getItem(reviewDraftKey(artifactId, ownerId));
  return raw ? parseReviewDraft(JSON.parse(raw)) : null;
}

export function saveReviewDraft(artifactId: string, draft: ReviewDraft, ownerId = owner()): void {
  const key = reviewDraftKey(artifactId, ownerId);
  if (!draft.body && !draft.replacement && !draft.pending && !draft.actions.length && !Object.values(draft.replies).some(Boolean)) accountStorage().removeItem(key);
  else accountStorage().setItem(key, JSON.stringify(draft));
}

export async function claimReviewDraft(artifactId: string) {
  const prefix = reviewPrefix(artifactId);
  const lease = await claimStoredDraftOwner(accountStorage(), prefix, prefix, owner(), raw => Boolean(parseReviewDraft(JSON.parse(raw))));
  try { window.sessionStorage.setItem(ownerKey, lease.ownerId); } catch { fallbackOwner = lease.ownerId; }
  return lease;
}

// Read-only collaboration metadata cache; presence is deliberately excluded.
export function saveReviewCache(page: import("@open-office/schema/api").DocumentReviewPage): void {
  try { accountStorage().setItem(`open-office:review-cache:v2:${encodeURIComponent(page.artifactId)}`, JSON.stringify(page)); } catch { /* Online reads remain usable when cache storage is unavailable. */ }
}
