import { offlineMarker, revokeOfflineOwner } from "./auth/offlineOwner.js";
import { isDirectoryExpiry } from "./runtime/directoryAccess.js";
import { accountStorage } from "./auth/accountStorage.js";
import { authFetch, getCurrentActorId } from "./auth/index.js";
/** 后端 API 的客户端封装。 */

import { parseCommitResult, parseSnapshot, parseFilter, parseConditionalIcon, type FilterSpec, type SortKey } from "@open-office/schema/artifact";
import { DOCUMENT_HISTORY_TYPE_ID, MINDMAP_HISTORY_TYPE_ID } from "@open-office/schema/artifact";
import { parseTransferRequest, parseFileSecurity, type FileSecurity, parseOwnershipPreview, type OwnershipPreview, parseSharingDirectory, type ScopeUpdate, parseInboxPage, parseSpaceId, parseSpaceDirectory, type SpaceAction, parseWorkspaceDirectory, parseWorkspaceFolder, ArtifactApiClient, parseArtifactMeta, parseCapabilityCatalog } from "@open-office/schema/api";
import type { CloudSelection, ArtifactSearchQuery, EventRequest, ProjectionRequest } from "@open-office/schema/api";
import type { ArtifactMeta as SharedArtifactMeta } from "@open-office/schema/api";
import type {
  ArtifactCommandEnvelope,
  CommitResult,
  DocumentHistoryAction,
} from "@open-office/schema/artifact";

export type ArtifactKind = SharedArtifactMeta["kind"];

export type DocumentMeta = SharedArtifactMeta;

export type ArtifactMeta = DocumentMeta;

import { cacheRead, cachedRead, forgetCachedRead } from "./runtime/offlineReadCache.js";
const typedArtifactApi = new ArtifactApiClient({ fetcher: authFetch });
function rememberMeta(storage = accountStorage()) {
  return (value: unknown): ArtifactMeta => {
    const meta = parseArtifactMeta(value, "artifact meta");
    if (storage === accountStorage()) cacheRead(`meta:${meta.id}`, meta, storage);
    return meta;
  };
}

/** 一批可重放的编辑变更，按服务端 revision 严格排序。 */
export interface DocumentCommitResult extends CommitResult {
  document: DocumentMeta;
  canUndo: boolean;
  canRedo: boolean;
}

export interface ArtifactViewLog {
  version: number;
  enabled: boolean;
  total: number;
  viewers: number;
  entries: { id: number; viewerId: string; viewedAt: string }[];
  nextCursor: number | null;
}

export interface DocumentHistoryState {
  canUndo: boolean;
  canRedo: boolean;
}

const revisionActions = ["create", "edit", "undo", "redo", "restore", "unknown"] as const;
export type RevisionAction = (typeof revisionActions)[number];

export interface DocumentSnapshotMeta {
  authorId: string | null;
  action: RevisionAction;
  restoredFrom: number | null;
  version: number;
  createdAt: string;
  current: boolean;
  name: string | null;
  labelVersion: number;
  canRestore: boolean;
  canCopy: boolean;
}

interface ErrorBody {
  error?: string;
  code?: string;
  requestId?: string;
  retryable?: boolean;
  details?: Record<string, unknown>;
}

/** HTTP boundary error with a stable status for retry/conflict policy. */
export class ApiRequestError extends Error {
  readonly status: number;
  readonly code: string | null;
  readonly requestId: string | null;
  readonly retryable: boolean;
  readonly details: Record<string, unknown> | null;

  constructor(
    status: number,
    message: string,
    code: string | null = null,
    requestId: string | null = null,
    retryable = false,
    details: Record<string, unknown> | null = null,
  ) {
    super(message);
    this.name = "ApiRequestError";
    this.status = status;
    this.code = code;
    this.requestId = requestId;
    this.retryable = retryable;
    this.details = details;
  }
}

async function checkResponse(response: Response, fallback = "请求失败") {
  if (!response.ok) {
    let message = `${fallback}（HTTP ${response.status}）`;
    let code: string | null = null;
    let requestId: string | null = response.headers.get("x-request-id");
    let retryable = false;
    let details: Record<string, unknown> | null = null;
    try {
      const body = (await response.json()) as ErrorBody;
      if (typeof body.error === "string" && body.error) message = body.error;
      if (body.code) code = body.code;
      if (body.requestId) requestId = body.requestId;
      if (typeof body.retryable === "boolean") retryable = body.retryable;
      if (body.details) details = body.details;
    } catch {
      // 响应不是 JSON 时保留默认文案。
    }
    throw new ApiRequestError(response.status, message, code, requestId, retryable, details);
  }
}

/** 带上后端返回的可读错误信息，而不是只抛一个状态码。 */
export async function request<T>(input: string, init?: RequestInit): Promise<T> {
  const response = await authFetch(input, init);
  await checkResponse(response);
  if (response.status === 204) return undefined as T;
  return (await response.json()) as T;
}

export type DocumentProtectionMode = "off" | "readOnly" | "controlsOnly" | "commentsOnly" | "suggestionsOnly";
export interface DocumentProtection {
  editableBlocks?: string[];
  mode: DocumentProtectionMode;
  version: number;
}
export type DocumentProtectionUpdate = {
  grants?: { userId: string; blockId: string }[];
  expectedVersion: number;
  expectedRevision: number;
  mode: DocumentProtectionMode;
  password: string;
};

import type { SortCriterion } from "@open-office/spreadsheet-ui";

export type PersonalSort = SortKey & { thenBy?: SortKey[]; criteria?: SortCriterion[] };
export type PersonalSpec = FilterSpec & { sort?: PersonalSort };

function parsePersonalSort(raw: unknown, {range}: FilterSpec): PersonalSort {
  const invalid = () => new Error("个人排序条件无效");
  function level(input: unknown): SortKey {
    const {column,direction}=asRecord(input,"个人排序");
    if (typeof column!=="number" || !Number.isSafeInteger(column) || column<range.startColumn ||
        column>range.endColumn || (direction!=="ascending" && direction!=="descending")) throw invalid();
    return {column,direction};
  }
  const sort: PersonalSort = level(raw);
  const {thenBy,criteria}=asRecord(raw,"个人排序");
  if (thenBy!==undefined) {
    if (!Array.isArray(thenBy) || thenBy.length>=64) throw invalid();
    sort.thenBy=thenBy.map(level);
  }
  if (criteria!==undefined) {
    if (!Array.isArray(criteria) || criteria.length!==1+(sort.thenBy?.length??0)) throw invalid();
    sort.criteria=criteria.map((item):SortCriterion=>{
      const {type,color,values,icon}=asRecord(item,"个人排序依据");
      if (type==="icon") return {type,icon:icon===null?null:parseConditionalIcon(icon)};
      if (type==="pinyin" || type==="values") return {type};
      if ((type==="fillColor" || type==="fontColor") && typeof color==="string" &&
          new TextEncoder().encode(color).length<=96 && !/\p{Cc}/u.test(color)) return {type,color};
      if (type==="custom" && Array.isArray(values) && values.length>0 && values.length<=256 &&
          values.every(v=>typeof v==="string" && v.trim() && Array.from(v.trim()).length<=128 && !/[\r\n]/.test(v.trim())) &&
          new Set(values.map(v=>v.trim())).size===values.length) return {type,values};
      throw invalid();
    });
  }
  const used = new Set<string>();
  [sort,...sort.thenBy??[]].forEach(({column},i)=>{
    const criterion=sort.criteria?.[i];
    let id=column+":value";
    if(criterion?.type==="icon") id=column+":icon:"+JSON.stringify(criterion.icon);
    if (criterion && "color" in criterion) {
      const raw=criterion.color.trim().toLowerCase();
      const hex=/^#[a-f0-9]{3,4}$/.test(raw)?"#"+raw.slice(1).split("").map(d=>d+d).join(""):raw;
      id=column+":"+criterion.type+":"+hex;
    }
    if (used.has(id)) throw invalid();
    used.add(id);
  });
  return sort;
}
export type SavedFilterView = { name: string; version: string; spec: PersonalSpec | null };
export type FilterViewChange =
  | { type:"create"; name:string; spec:PersonalSpec }
  | { type:"replace"; name:string; version:string; spec:PersonalSpec }
  | { type:"rename"; name:string; version:string; to:string }
  | { type:"remove"; name:string; version:string };

export function parseFilterViews(value:unknown) {
  const data=asRecord(value,"个人筛选视图");
  if (!Array.isArray(data.views) || data.views.length>20 || typeof data.revision!=="number" ||
      !Number.isSafeInteger(data.revision) || data.revision<1) throw Error("筛选视图版本无效");
  const names=new Set<string>();
  const views:SavedFilterView[]=data.views.map(item=>{
    const view=asRecord(item,"个人筛选视图");
    if (typeof view.name!=="string" || !view.name.trim() || names.has(view.name) ||
        typeof view.version!=="string" || !view.version) throw Error("筛选视图名称或版本无效");
    names.add(view.name);
    const spec:PersonalSpec|null=view.spec===null ? null : parseFilter(view.spec,"个人筛选视图");
    if (spec) {
      const raw=asRecord(view.spec,"个人筛选视图").sort;
      if (raw!==undefined) spec.sort=parsePersonalSort(raw,spec);
      const scalar=(value:unknown)=>value===null || typeof value==="string" || typeof value==="boolean" || Number.isFinite(value);
      if (spec.range.endRow>=1048576 || spec.range.endColumn>=16384 || spec.range.startRow>=spec.range.endRow ||
          (!spec.columns.length && !spec.sort) || new Set(spec.columns.map(c=>c.column)).size!==spec.columns.length ||
          spec.columns.some(({predicate:p,column})=>{
            if (column<spec.range.startColumn || column>spec.range.endColumn) return true;
            switch (p.type) {
              case "values": return !p.value.length || !p.value.every(scalar);
              case "isBlank": case "isNotBlank": case "between": return false;
              case "contains": case "notContains": case "startsWith": case "endsWith": return !p.value.trim();
              case "fillColor": case "fontColor": case "icon": return false;
              default: return !scalar(p.value);
            }
          })) {
        throw Error("筛选视图条件无效");
      }
    }
    return {name:view.name,version:view.version,spec};
  });
  return {revision:data.revision,views};
}

export const api = {
  filterViews: async (id:string,sheetId:string, change?:{expectedRevision:number; action:FilterViewChange}, signal?:AbortSignal)=>{
    const url="/api/artifacts/"+encodeURIComponent(id)+"/spreadsheet-filter-views?"+new URLSearchParams({sheetId});
    const response=await request<unknown>(url,{cache:"no-store",signal,...(change && {
      method:"POST",headers:{"content-type":"application/json"},body:JSON.stringify(change),
    })});
    return parseFilterViews(response);
  },
  recordView: (id: string, visitId: string) =>
    request<void>(`/api/artifacts/${encodeURIComponent(id)}/views`, {
      method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ visitId }),
    }),
  setViewRecording: (id: string, enabled: boolean, expectedVersion: number) =>
    request<void>(`/api/artifacts/${encodeURIComponent(id)}/views`, {
      method: "PUT", headers: { "content-type": "application/json" }, body: JSON.stringify({ enabled, expectedVersion }),
    }),
  clearViews: (id: string) => request<void>(`/api/artifacts/${encodeURIComponent(id)}/views`, { method: "DELETE" }),
  listViews: async (id: string, before?: number): Promise<ArtifactViewLog> => {
    const result = asRecord(await request<unknown>(
      `/api/artifacts/${encodeURIComponent(id)}/views${before === undefined ? "" : "?before=" + before}`,
      { cache: "no-store" }), "views");
    if (!Array.isArray(result.entries)) throw new Error("浏览记录无效");
    return {
      version: asNonNegativeInteger(result.version, "views.version"),
      enabled: asBoolean(result.enabled, "views.enabled"),
      total: asNonNegativeInteger(result.total, "views.total"),
      viewers: asNonNegativeInteger(result.viewers, "views.viewers"),
      nextCursor: result.nextCursor === null ? null : asNonNegativeInteger(result.nextCursor, "views.nextCursor"),
      entries: result.entries.map(value => {
        const entry = asRecord(value, "view");
        return { id: asNonNegativeInteger(entry.id, "view.id"), viewerId: asNonEmptyString(entry.viewerId, "view.viewerId"),
          viewedAt: asNonEmptyString(entry.viewedAt, "view.viewedAt") };
      }),
    };
  },
  documentProtection: async (id: string, update?: DocumentProtectionUpdate, signal?: AbortSignal): Promise<DocumentProtection> => {
    const data = await request<DocumentProtection>(`/api/artifacts/${encodeURIComponent(id)}/document-protection`, {
      signal, cache: "no-store",
      ...(update ? { method: "PUT", headers: { "content-type": "application/json" }, body: JSON.stringify(update) } : {}),
    });
    if (!Number.isSafeInteger(data?.version) || data.version < 0 || !["off", "readOnly", "controlsOnly", "commentsOnly", "suggestionsOnly"].includes(data.mode)) {
      throw new Error("文档保护配置无效");
    }
    if (data.editableBlocks !== undefined && (data.mode !== "readOnly" || !Array.isArray(data.editableBlocks)
      || data.editableBlocks.length > 500 || !data.editableBlocks.every(id => typeof id === "string" && id.length > 0))) {
      throw new Error("文档段落授权无效");
    }
    return { mode: data.mode, version: data.version, editableBlocks: data.editableBlocks };
  },
  /** Read-only projections use the framework-free schema client boundary. */
  capabilities: () => cachedRead("capabilities", () => typedArtifactApi.capabilities(), parseCapabilityCatalog),
  outline: (id: string, options?: ProjectionRequest) => typedArtifactApi.outline(id, options),
  listBlocks: (id: string, options?: ProjectionRequest) => typedArtifactApi.blocks(id, options),
  block: (id: string, blockId: string, options?: ProjectionRequest) => typedArtifactApi.block(id, blockId, options),
  presentation: (id: string) => typedArtifactApi.presentation(id),
  mindmap: (id: string, theme?: "light" | "dark" | "highContrast") => typedArtifactApi.mindmap(id, theme),
  presence: (id: string) => typedArtifactApi.presentationPresence(id),
  updatePresence: (id: string, sessionId: string, update: Parameters<typeof typedArtifactApi.updatePresentationPresence>[2]) =>
    typedArtifactApi.updatePresentationPresence(id, sessionId, update),
  updateSpreadsheetPresence: (id: string, sessionId: string, update: Parameters<typeof typedArtifactApi.updateSpreadsheetPresence>[2]) =>
    typedArtifactApi.updateSpreadsheetPresence(id, sessionId, update),
  documentPresence: (id: string) => typedArtifactApi.documentPresence(id),
  updateDocumentPresence: (id: string, sessionId: string, update: Parameters<typeof typedArtifactApi.updateDocumentPresence>[2]) =>
    typedArtifactApi.updateDocumentPresence(id, sessionId, update),
  fileSecurity: async (id: string, policy?: FileSecurity) => {
    const url = "/api/artifacts/" + encodeURIComponent(id) + "/security";
    return parseFileSecurity(await request<unknown>(url, policy
      ? { method: "PUT", headers: { "content-type": "application/json" }, body: JSON.stringify(parseFileSecurity(policy)) }
      : { cache: "no-store" }));
  },
  documentAccess: async (id: string) => {
    const storage = accountStorage();
    const invalidate = () => {
      if (storage !== accountStorage() || !offlineMarker(id)) return;
      revokeOfflineOwner(id);
      forgetCachedRead(`meta:${id}`, storage);
      forgetCachedRead("artifact-list", storage);
    };
    const data = await request<{ artifactId: string; title: string; kind: string; security: unknown; watermark?: string; enforcedWatermark?: boolean; role: "owner" | "editor" | "viewer" }>(`/api/artifacts/${encodeURIComponent(id)}/access`, { cache: "no-store" }).catch(reason => {
      if (reason instanceof ApiRequestError && ([401, 403, 404].includes(reason.status) || isDirectoryExpiry(reason))) invalidate();
      throw reason;
    });
    if (data.enforcedWatermark || data.role !== "owner") invalidate();
    if (data.enforcedWatermark !== undefined && (typeof data.enforcedWatermark !== "boolean" || (data.enforcedWatermark && !data.watermark))) throw new Error("强制水印信息无效");
    if (data.artifactId !== id || (data.watermark !== undefined && typeof data.watermark !== "string") || typeof data.title !== "string" || !["owner","editor","viewer"].includes(data.role)) throw new Error("文档访问信息无效");
    return { ...data, kind: asArtifactKind(data.kind, "access.kind"), security: parseFileSecurity(data.security) };
  },
  spreadsheetProtections: async (id: string, update?: { expectedRevision: number; expectedVersion: number; rules: SpreadsheetRule[] }
    | { expectedRevision: number; expectedVersion: number; sheetId: string; column: number; enabled: boolean; wholeRow?: boolean; publicHeader?: boolean; assignments?: RowAssignment[]; inputPolicy?: RowInputPolicy; maskRules?: PrivacyMask[] }) => {
    const data = await request<SpreadsheetPolicy>(`/api/artifacts/${encodeURIComponent(id)}/spreadsheet-protections`,
      update ? { method: "rules" in update ? "PUT" : "PATCH", headers: { "content-type": "application/json" }, body: JSON.stringify(update) } : { cache: "no-store" });
    if (data?.storageEncrypted !== undefined && typeof data.storageEncrypted !== "boolean") throw new Error("存储加密状态无效");
    if (data?.collectionSheetId !== undefined && typeof data.collectionSheetId !== "string") throw new Error("收集结果表无效");
    if (data?.privateColumns !== undefined && (!Array.isArray(data.privateColumns) || !data.privateColumns.every(validPrivateColumn))) throw new Error("隐私列配置无效");
    if (!Number.isSafeInteger(data?.version) || data.version < 0 || !Array.isArray(data.rules) || !data.rules.every(validSpreadsheetRule)) throw new Error("表格保护配置无效");
    return data;
  },
  ownershipPreview: (id: string, userId: string) =>
    request<unknown>(`/api/artifacts/${encodeURIComponent(id)}/ownership?` + new URLSearchParams({ userId }),
      { cache: "no-store" }).then(value => parseOwnershipPreview(value, id, userId)),
  reviewTransfer: (id: string) => request<unknown>("/api/artifacts/" + encodeURIComponent(id) + "/ownership/approval", {
    cache: "no-store",
  }).then(parseTransferRequest),
  requestTransfer: (plan: OwnershipPreview) => request<void>("/api/artifacts/" + encodeURIComponent(plan.artifactId) + "/ownership/approval", {
    method: "POST", headers: {"content-type":"application/json"}, body: JSON.stringify(plan),
  }),
  decideTransfer: (id: string, requestId: string, approve: boolean) =>
    request<void>("/api/artifacts/" + encodeURIComponent(id) + "/ownership/approval", {
      method: "PUT", headers: {"content-type":"application/json"}, body: JSON.stringify({requestId,approve}),
    }),
  transferOwnership: async (plan: OwnershipPreview, transactionId: string) => {
    const storage = accountStorage();
    await request<void>(`/api/artifacts/${encodeURIComponent(plan.artifactId)}/ownership`, {
      method: "PUT", headers: { "content-type": "application/json", "x-transaction-id": transactionId,
        "If-Match": `"${plan.revision}"` }, body: JSON.stringify(plan),
    });
    revokeOfflineOwner(plan.artifactId);
    forgetCachedRead("artifact-list", storage);
    forgetCachedRead(`meta:${plan.artifactId}`, storage);
    try { storage.removeItem("open-office:offline-snapshot:v1:" + encodeURIComponent(plan.artifactId)); }
    catch { /* Private storage may be unavailable. */ }
  },
  sharingDirectory: (id: string) =>
    request<unknown>(`/api/artifacts/${encodeURIComponent(id)}/organization`, { cache: "no-store" }).then(parseSharingDirectory),
  setSharingScope: (id: string, change: ScopeUpdate) =>
    request<void>(`/api/artifacts/${encodeURIComponent(id)}/organization`, {
      method: "PUT", headers: { "content-type": "application/json" }, body: JSON.stringify(change),
    }),
  documentCollaborators: async (id: string) => {
    const data = await request<{ collaborators: { userId: string; role: "editor" | "viewer" }[] }>(`/api/artifacts/${encodeURIComponent(id)}/collaborators`, { cache: "no-store" });
    if (!Array.isArray(data.collaborators) || !data.collaborators.every(item => typeof item?.userId === "string" && ["viewer","editor"].includes(item.role))) throw new Error("协作者信息无效");
    return data.collaborators;
  },
  setDocumentCollaborator: (id: string, user: string, role: "editor" | "viewer" | null) =>
    request<void>(`/api/artifacts/${encodeURIComponent(id)}/collaborators/${encodeURIComponent(user)}`, role
      ? { method: "PUT", headers: { "content-type": "application/json" }, body: JSON.stringify({ role }) } : { method: "DELETE" }),
  spreadsheetMentionCandidates: async (id: string, target: {sheetId: string; row:number; column:number}) => {
    const people = await request<{ id: string; name: string; department: string | null }[]>(
      `/api/artifacts/${encodeURIComponent(id)}/spreadsheet-mention-candidates`, {
        method:"POST", cache:"no-store", headers:{"content-type":"application/json"}, body:JSON.stringify(target),
      });
    if (!Array.isArray(people) || !people.every(p => typeof p?.id === "string" && /^[A-Za-z0-9_.-]{1,128}$/.test(p.id)
        && typeof p.name === "string" && (p.department === null || typeof p.department === "string"))) throw new Error("成员信息无效");
    return people;
  },
  spreadsheetReviews: (id: string) => typedArtifactApi.spreadsheetReviews(id),
  createSpreadsheetReview: (...args: Parameters<typeof typedArtifactApi.createSpreadsheetReview>) =>
    typedArtifactApi.createSpreadsheetReview(...args),
  slideReviews: (id: string) => typedArtifactApi.slideReviews(id),
  createSlideReview: (...args: Parameters<typeof typedArtifactApi.createSlideReview>) =>
    typedArtifactApi.createSlideReview(...args),
  topicReviews: (id: string) => typedArtifactApi.topicReviews(id),
  createTopicReview: (...args: Parameters<typeof typedArtifactApi.createTopicReview>) =>
    typedArtifactApi.createTopicReview(...args),
  deletePdfReview: (id:string, threadId:string, expectedStateVersion:number, expectedMessages:number) =>
    request<void>(`/api/artifacts/${encodeURIComponent(id)}/reviews/${encodeURIComponent(threadId)}`,{
      method:"DELETE",headers:{"Content-Type":"application/json"},body:JSON.stringify({expectedStateVersion,expectedMessages})
    }),
  whiteboardReviews: (id: string) => typedArtifactApi.whiteboardReviews(id),
  createWhiteboardReview: (...args: Parameters<typeof typedArtifactApi.createWhiteboardReview>) =>
    typedArtifactApi.createWhiteboardReview(...args),
  replyReview: (id: string, threadId: string, message: Parameters<typeof typedArtifactApi.replyReview>[2]) =>
    typedArtifactApi.replyReview(id, threadId, message),
  updateReview: (id: string, threadId: string, state: "open" | "resolved", version: number) =>
    typedArtifactApi.updateReview(id, threadId, state, version),
  documentReviews: (id: string) => typedArtifactApi.documentReviews(id),
  createDocumentReview: (id: string, review: Parameters<typeof typedArtifactApi.createDocumentReview>[1]) =>
    typedArtifactApi.createDocumentReview(id, review),
  createDocumentSuggestion: (id: string, suggestion: Parameters<typeof typedArtifactApi.createDocumentSuggestion>[1]) =>
    typedArtifactApi.createDocumentSuggestion(id, suggestion),
  replyDocumentReview: (id: string, threadId: string, message: Parameters<typeof typedArtifactApi.replyDocumentReview>[2]) =>
    typedArtifactApi.replyDocumentReview(id, threadId, message),
  updateDocumentReview: (...args: Parameters<typeof typedArtifactApi.updateDocumentReview>) =>
    typedArtifactApi.updateDocumentReview(...args),
  presentationOutline: (id: string, options?: Parameters<typeof typedArtifactApi.presentationOutline>[1]) => typedArtifactApi.presentationOutline(id, options),
  presentationSlide: (id: string, slideId: string, options?: Parameters<typeof typedArtifactApi.presentationSlide>[2]) => typedArtifactApi.presentationSlide(id, slideId, options),
  events: (id: string, options?: EventRequest) => typedArtifactApi.events(id, options),
  cloudFiles: (id: string) => typedArtifactApi.cloudFiles(id),
  stageCloudFile: (id: string, selection: CloudSelection) => typedArtifactApi.stageCloudFile(id, selection),
  listAssets: (id: string) => typedArtifactApi.listAssets(id),
  uploadAsset: (id: string, file: Blob, fileName?: string) => typedArtifactApi.uploadAsset(id, file, fileName),
  deleteAsset: (id: string, assetId: string) => typedArtifactApi.deleteAsset(id, assetId),
  assetUrl: (id: string, assetId: string) => typedArtifactApi.assetUrl(id, assetId),

  linkTargets: () => typedArtifactApi.linkTargets(),
  linkTarget: (id: string) => typedArtifactApi.linkTarget(id),
  // Shared hits and excerpts must never enter the owner-only offline cache.
  searchArtifacts: (query: ArtifactSearchQuery, signal?: AbortSignal) => typedArtifactApi.searchArtifacts(query, signal),
  listArtifacts: () => cachedRead("artifact-list", async storage => (await typedArtifactApi.listArtifacts()).map(rememberMeta(storage)), value => {
    if (!Array.isArray(value)) throw new Error("文件列表缓存无效");
    return value.map(item => parseArtifactMeta(item, "cached artifact"));
  }),

  inbox: (unreadOnly = false, before?: number, limit = 30) => {
    const params = new URLSearchParams({ unreadOnly: String(unreadOnly), limit: String(limit) });
    if (before !== undefined) params.set("before", String(before));
    return request<unknown>("/api/artifacts/notifications?" + params, { cache: "no-store" }).then(parseInboxPage);
  },
  markNotificationsSeen: (ids: number[]) => request<void>("/api/artifacts/notifications", {
    method: "PATCH", headers: { "content-type": "application/json" }, body: JSON.stringify({ ids }),
  }),
  spaces: () => request<unknown>("/api/artifacts/spaces", { cache: "no-store" }).then(parseSpaceDirectory),
  createSpace: (name: string) => request<unknown>("/api/artifacts/spaces", {
    method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ name }),
  }).then(parseSpaceId),
  changeSpace: (id: string, version: number, action: SpaceAction) =>
    request<void>("/api/artifacts/spaces/" + encodeURIComponent(id), {
      method: "PATCH", headers: { "content-type": "application/json" }, body: JSON.stringify({ version, action }),
    }),
  directory: () => request<unknown>("/api/artifacts/folders", { cache: "no-store" }).then(parseWorkspaceDirectory),
  createFolder: (name: string, parentId: string | null) => request<unknown>("/api/artifacts/folders", {
    method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ name, parentId }),
  }).then(parseWorkspaceFolder),
  editFolder: (id: string, version: number, change: { op: "rename"; name: string } | { op: "move"; parentId: string | null }) =>
    request<void>(`/api/artifacts/folders/${encodeURIComponent(id)}`, {
      method: "PATCH", headers: { "content-type": "application/json" }, body: JSON.stringify({ ...change, version }),
    }),
  removeFolder: (id: string, version: number) =>
    request<void>(`/api/artifacts/folders/${encodeURIComponent(id)}?version=${version}`, { method: "DELETE" }),
  moveFile: (id: string, from: string | null, to: string | null) =>
    request<void>(`/api/artifacts/${encodeURIComponent(id)}/folder`, {
      method: "PUT", headers: { "content-type": "application/json" }, body: JSON.stringify({ from, to }),
    }),

  listDocuments: () =>
    api.listArtifacts().then((artifacts) => artifacts.filter((artifact) => artifact.kind === "document")),

  getMeta: (id: string) => cachedRead(`meta:${id}`, () => request<unknown>(`/api/artifacts/${id}`).then(value => parseArtifactMeta(value, "artifact meta")), value => {
    const meta = parseArtifactMeta(value, "cached artifact meta");
    if (meta.id !== id) throw new Error("文件信息缓存与当前文档不符");
    return meta;
  }),

  /** 创建指定类型的空白 Artifact；kind 是资源协议的一部分，不通过标题推断。 */
  create: (kind: ArtifactKind = "document", title?: string, template?: { templateId: string; transactionId: string }, folderId?: string, space?: { spaceId: string; spaceFolderId: string | null }) =>
    request<unknown>("/api/artifacts", {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ kind, title, template, folderId, ...space }),
    }).then(rememberMeta()),

  /** 重命名或收藏。 */
  patch: (id: string, changes: { title?: string; expectedTitle?: string; starred?: boolean }) =>
    request<unknown>(`/api/artifacts/${id}`, {
      method: "PATCH",
      headers: { "content-type": "application/json" },
      body: JSON.stringify(changes),
    }).then(rememberMeta()),

  /** 新的版本化 Artifact 快照入口；网络 JSON 先经过结构校验再交给业务层。 */
  getArtifact: async (id: string, protectionVersion?: number, reportCopy?: (allow: boolean) => void) => {
    const response = await authFetch(`/api/artifacts/${id}/snapshot`, {
      cache: "no-store",
      headers: protectionVersion === undefined ? undefined : { "x-spreadsheet-protection-version": String(protectionVersion) },
    });
    await checkResponse(response);
    const snapshot = parseSnapshot(await response.json());
    if (snapshot.artifact.kind === "spreadsheet") reportCopy?.(response.headers.get("x-office-offline-copy") === "owner");
    return snapshot;
  },

  getHistoryState: (id: string) =>
    request<DocumentHistoryState>(`/api/artifacts/${id}/history`),

  listSnapshots: async (id: string): Promise<DocumentSnapshotMeta[]> => {
    const list = await request<unknown>(`/api/artifacts/${id}/revisions`);
    if (!Array.isArray(list)) throw new Error("历史版本列表无效");
    return list.map(value => {
      const item = asRecord(value, "revision");
      const version = asNonNegativeInteger(item.version, "revision.version");
      const action = revisionActions.find(value => value === item.action);
      const restoredFrom = item.restoredFrom === null ? null : asNonNegativeInteger(item.restoredFrom, "revision.restoredFrom");
      if (!action || (action === "restore") !== (restoredFrom !== null) ||
          (restoredFrom !== null && (restoredFrom < 1 || restoredFrom >= version))) {
        throw new Error("历史版本操作信息无效");
      }
      return {
        version, action, restoredFrom,
        authorId: item.authorId === null ? null : asNonEmptyString(item.authorId, "revision.authorId"),
        createdAt: asNonEmptyString(item.createdAt, "revision.createdAt"),
        current: asBoolean(item.current, "revision.current"),
        name: item.name === null ? null : asNonEmptyString(item.name, "revision.name"),
        labelVersion: asNonNegativeInteger(item.labelVersion, "revision.labelVersion"),
        canRestore: asBoolean(item.canRestore, "revision.canRestore"),
        canCopy: asBoolean(item.canCopy, "revision.canCopy"),
      };
    });
  },

  setRevisionLabel: (id: string, version: number, expectedLabelVersion: number, name: string | null) =>
    request<void>(`/api/artifacts/${id}/revisions/${version}/label`, {
      method: "PUT",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ expectedLabelVersion, name }),
    }),

  exportRevision: async (id: string, version: number, kind: ArtifactKind) => {
    const format = { document: "docx", presentation: "pptx", spreadsheet: "xlsx", mindmap: "json", whiteboard: "json" }[kind];
    const response = await authFetch(`/api/artifacts/${id}/export/${format}?version=${version}`);
    await checkResponse(response, "下载版本失败");
    return { blob: await response.blob(), extension: format === "json" ? `${kind}.json` : format };
  },

  getSnapshot: async (id: string, version: number) =>
    parseSnapshot(await request<unknown>(`/api/artifacts/${id}/revisions/${version}`)),

  copyRevision: async (id: string, version: number, kind: ArtifactKind, transactionId = randomId()) => {
    const remember = rememberMeta();
    const data = await request<unknown>(`/api/artifacts/${id}/revisions/${version}/copy`, {
      method: "POST",
      headers: { "x-transaction-id": transactionId },
    });
    const copy = parseArtifactMeta(data, "revision copy");
    if (copy.kind !== kind || copy.id === id) throw new Error("返回的副本与所选文件不一致。");
    return remember(copy);
  },

  restoreSnapshot: (id: string, version: number, expectedVersion: number, transactionId = randomId()) =>
    request<unknown>(`/api/artifacts/${id}/revisions/${version}/restore`, {
      method: "POST",
      headers: {
        "if-match": `"${expectedVersion}"`,
        "x-transaction-id": transactionId,
      },
    }).then(parseDocumentCommitResult),

  /** 导出当前 canonical DocumentModel；原始上传文件仍由 original 端点提供。 */
  exportDocx: (id: string) => `/api/artifacts/${id}/export/docx`,
  exportDocument: (id: string, format: "docx" | "md" | "html" | "txt") => `/api/artifacts/${id}/export/${format}`,
  exportSpreadsheet: (id: string, format: "xlsx" | "xlsxValues" | "xlsxNotes" | "csv" | "tsv" | "html", sheetId?: string) =>
    format === "xlsxNotes" ? `/api/artifacts/${id}/export/xlsx?includeComments=true`
    : format === "xlsxValues" ? `/api/artifacts/${id}/export/xlsx?valuesOnly=true`
      : `/api/artifacts/${id}/export/${format}${sheetId ? `?sheetId=${encodeURIComponent(sheetId)}` : ""}`,
  exportPptx: (id: string) => `/api/artifacts/${id}/export/pptx`,
  exportPresentation: (id: string, format: "pptx" | "html" | "md") => `/api/artifacts/${id}/export/${format}`,
  exportMindmap: (id: string, format: "md" | "svg" | "html" | "json" | "pdf", pdfMode?: "fit" | "tile") =>
    format === "pdf"
      ? `/api/artifacts/${id}/export/pdf?paper=a4&orientation=landscape&mode=${pdfMode ?? "fit"}`
      : `/api/artifacts/${id}/export/${format}`,
  exportWhiteboard: (id: string, format: "originalOrSvg" | "json" | "svg" | "html" | "pdf") => `/api/artifacts/${id}/export/${format}`,

  submitTransaction: (id: string, transaction: ArtifactCommandEnvelope, mentions?: readonly string[]) =>
    request<unknown>(`/api/artifacts/${id}/${mentions?.length ? "spreadsheet-mentions" : "transactions"}`, {
      method: "POST",
      headers: {
        "content-type": "application/json",
        "if-match": `"${transaction.baseRevision}"`,
        "x-transaction-id": transaction.transactionId,
      },
      body: JSON.stringify(mentions?.length ? { transaction, mentions } : transaction),
    }).then(parseDocumentCommitResult),

  /** Submit a server-authoritative undo/redo intent; no inverse document operation crosses HTTP. */
  submitHistory: (id: string, action: DocumentHistoryAction, baseRevision: number, transactionId = randomId()) =>
    request<unknown>(`/api/artifacts/${id}/transactions`, {
      method: "POST",
      headers: {
        "content-type": "application/json",
        "if-match": `"${baseRevision}"`,
        "x-transaction-id": transactionId,
      },
      body: JSON.stringify({
        protocolVersion: 1,
        transactionId,
        intentId: randomId(),
        artifactId: id,
        actorId: getCurrentActorId(),
        baseRevision,
        origin: action,
        commands: [{
          commandId: randomId(),
          typeId: DOCUMENT_HISTORY_TYPE_ID,
          payload: { action },
        }],
      } satisfies ArtifactCommandEnvelope),
    }).then(parseDocumentCommitResult),

  /** Mindmap history is also resolved on the server from durable semantic commands. */
  submitMindmapHistory: (id: string, action: DocumentHistoryAction, baseRevision: number, transactionId = randomId()) =>
    request<unknown>(`/api/artifacts/${id}/transactions`, {
      method: "POST",
      headers: {
        "content-type": "application/json",
        "if-match": `"${baseRevision}"`,
        "x-transaction-id": transactionId,
      },
      body: JSON.stringify({
        protocolVersion: 1,
        transactionId,
        intentId: randomId(),
        artifactId: id,
        actorId: getCurrentActorId(),
        baseRevision,
        origin: action,
        commands: [{ commandId: randomId(), typeId: MINDMAP_HISTORY_TYPE_ID, payload: { action } }],
      } satisfies ArtifactCommandEnvelope),
    }).then(parseDocumentCommitResult),

  upload: (file: File, mode: "audit" | "strict" = "audit", folderId?: string, space?: { spaceId: string; spaceFolderId: string | null }) => {
    const form = new FormData();
    form.append("file", file);
    form.append("mode", mode);
    if (space) form.append("spaceId", space.spaceId);
    if (space?.spaceFolderId) form.append("spaceFolderId", space.spaceFolderId);
    if (folderId) form.append("folderId", folderId);
    return request<unknown>("/api/artifacts/import", { method: "POST", body: form }).then(parseImportResult);
  },

  remove: async (id: string) => {
    const storage = accountStorage();
    await request<void>(`/api/artifacts/${id}`, { method: "DELETE" });
    revokeOfflineOwner(id);
    forgetCachedRead(`meta:${id}`, storage);
    forgetCachedRead("artifact-list", storage);
  },
};

export interface ImportResult {
  artifact: ArtifactMeta;
  warnings: string[];
}

function parseImportResult(value: unknown): ImportResult {
  const record = asRecord(value, "imported artifact");
  if (!Array.isArray(record.warnings) || record.warnings.some((warning) => typeof warning !== "string")) {
    throw new Error("imported artifact.warnings 必须是字符串数组");
  }
  return {
    artifact: parseArtifactMeta(value, "imported artifact"),
    warnings: record.warnings as string[],
  };
}

export function randomId(): string {
  return globalThis.crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(16).slice(2)}`;
}

function parseDocumentCommitResult(value: unknown): DocumentCommitResult {
  const commit = parseCommitResult(value);
  const record = asRecord(value, "document commit result");
  return {
    ...commit,
    document: parseDocumentMeta(record.document),
    canUndo: asBoolean(record.canUndo, "document commit result.canUndo"),
    canRedo: asBoolean(record.canRedo, "document commit result.canRedo"),
  };
}

function parseDocumentMeta(value: unknown): DocumentMeta {
  const record = asRecord(value, "document commit result.document");
  return {
    id: asNonEmptyString(record.id, "document.id"),
    kind: asArtifactKind(record.kind, "document.kind"),
    title: asString(record.title, "document.title"),
    ownerId: asNonEmptyString(record.ownerId, "document.ownerId"),
    size: asNonNegativeInteger(record.size, "document.size"),
    version: asNonNegativeInteger(record.version, "document.version"),
    starred: asBoolean(record.starred, "document.starred"),
    createdAt: asString(record.createdAt, "document.createdAt"),
    updatedAt: asString(record.updatedAt, "document.updatedAt"),
  };
}

function asArtifactKind(value: unknown, name: string): ArtifactKind {
  if (value === "document" || value === "spreadsheet" || value === "presentation" || value === "mindmap" || value === "whiteboard") {
    return value;
  }
  throw new Error(`${name} 类型无效`);
}

function asRecord(value: unknown, name: string): Record<string, unknown> {
  if (typeof value !== "object" || value === null || Array.isArray(value)) {
    throw new Error(`${name} 必须是对象`);
  }
  return value as Record<string, unknown>;
}

function asString(value: unknown, name: string): string {
  if (typeof value !== "string") throw new Error(`${name} 必须是字符串`);
  return value;
}

function asNonEmptyString(value: unknown, name: string): string {
  const string = asString(value, name);
  if (!string.trim()) throw new Error(`${name} 不能为空`);
  return string;
}

function asNonNegativeInteger(value: unknown, name: string): number {
  if (typeof value !== "number" || !Number.isSafeInteger(value) || value < 0) {
    throw new Error(`${name} 必须是非负整数`);
  }
  return value;
}

function asBoolean(value: unknown, name: string): boolean {
  if (typeof value !== "boolean") throw new Error(`${name} 必须是布尔值`);
  return value;
}

export type SpreadsheetAccess = "hidden" | "view" | "edit";
export interface SpreadsheetRule {
  sheetId: string;
  range: import("@open-office/schema/artifact").GridRange | null;
  defaultAccess: SpreadsheetAccess;
  members: Record<string, "view" | "edit">;
}
export interface RowAssignment { row: number; userId: string }
export interface PrivacyMask { column: number; kind: "mobile" | "identity" }
export interface RowInputPolicy { allColumns: boolean; columns: number[]; paused: boolean }
export interface PrivateColumn {
  inputPolicy?: RowInputPolicy;
  maskRules?: PrivacyMask[];
  columnMoves?: Array<{at: number; count: number; insert: boolean}>;
  axisRevision?: number; sheetId: string; column: number; wholeRow?: boolean; publicHeader?: boolean; hiddenRows: number[]; assignedRows?: number[]; assignments?: RowAssignment[] }
export interface SpreadsheetPolicy { version: number; cellWriteMode?: "ss-cell-v1"; storageEncrypted?: boolean; rules: SpreadsheetRule[]; privateColumns?: PrivateColumn[]; collectionSheetId?: string }
function validPrivateColumn(c: PrivateColumn) {
  return c && typeof c.sheetId === "string" && !!c.sheetId && Number.isSafeInteger(c.column) && c.column >= 0 && c.column < 16384
    && (c.inputPolicy === undefined || (c.wholeRow && c.inputPolicy && typeof c.inputPolicy.paused === "boolean"
      && Array.isArray(c.inputPolicy.columns) && c.inputPolicy.allColumns === (c.inputPolicy.columns.length === 0)
      && c.inputPolicy.columns.length <= 16384 && c.inputPolicy.columns.every((n, i, cols) =>
        Number.isInteger(n) && n >= 0 && n < 16384 && (!i || n > cols[i-1]))))
    && (c.maskRules === undefined || (Array.isArray(c.maskRules) && c.maskRules.length > 0 && c.maskRules.length <= 16 &&
      c.maskRules.every((m, i, rules) => m && (m.kind === "mobile" || m.kind === "identity") &&
        Number.isSafeInteger(m.column) && m.column >= 0 && m.column < 16384 && (!i || m.column > rules[i-1].column) &&
        (c.wholeRow || m.column === c.column))))
    && (c.columnMoves === undefined || (c.axisRevision !== undefined && c.assignedRows !== undefined &&
      Array.isArray(c.columnMoves) && c.columnMoves.length <= 32 && c.columnMoves.every(m => m &&
        Number.isSafeInteger(m.at) && m.at >= 0 && m.at < 16384 && Number.isSafeInteger(m.count) &&
        m.count > 0 && m.count <= 16384 && typeof m.insert === "boolean")))
    && (c.axisRevision === undefined || (Number.isSafeInteger(c.axisRevision) && c.axisRevision > 0))
    && (c.wholeRow === undefined || typeof c.wholeRow === "boolean")
    && (c.publicHeader === undefined || (c.wholeRow && typeof c.publicHeader === "boolean"))
    && (c.assignedRows === undefined || (c.wholeRow && c.assignments === undefined && Array.isArray(c.assignedRows)
      && c.assignedRows.every((r, i, rows) => Number.isSafeInteger(r) && r >= (c.publicHeader ? 1 : 0) && r < 1048576 && (!i || r > rows[i - 1]))))
    && (c.assignments === undefined || (c.wholeRow && Array.isArray(c.assignments)
      && c.assignments.every((a, i, rows) => Number.isSafeInteger(a?.row) && a.row >= (c.publicHeader ? 1 : 0) && a.row < 1048576
        && (!i || a.row > rows[i - 1].row) && typeof a.userId === "string" && !!a.userId)))
    && Array.isArray(c.hiddenRows) && c.hiddenRows.every((r, i) => Number.isSafeInteger(r) && r >= 0 && r <= 0xffffffff && (!i || r > c.hiddenRows[i - 1]));
}
function validSpreadsheetRule(rule: SpreadsheetRule) {
  const r = rule?.range;
  return typeof rule?.sheetId === "string" && ["edit", "view", "hidden"].includes(rule.defaultAccess)
    && rule.members && typeof rule.members === "object" && !Array.isArray(rule.members)
    && Object.values(rule.members).every(value => value === "view" || value === "edit")
    && (r === null || r && [r.startRow, r.startColumn, r.endRow, r.endColumn].every(n => Number.isSafeInteger(n) && n >= 0)
      && r.startRow <= r.endRow && r.startColumn <= r.endColumn);
}
