import {
  isStrictColor, isUnderlineStyle, parseInlineStyle, type InlineStyle, type BlockAlignment,
  parseCellStyle, parseConditionalIcon, type ConditionalIcon,
  parseParagraphSpacing, parseIndent, parseLineHeight, type BlockPresentation,
  parseListPresentation, shiftedListLevel, type ListPresentation,
  parsePageAppearance, parseSectionBreak, type SectionBreak, type DocumentPageAppearance,
  parseCellAttributes,
  parseCommitResult,
  parseSpreadsheetModel, parseGridRange, type GridRange,
  type ArtifactCommandEnvelope,
  type ArtifactKind,
  type ArtifactPageSetup,
  type CellStyle,
  type CellModel,
  type CommitResult,
  type DocumentBlock,
  type DocumentHeaderFooter,
  type DocumentNote,
  type DocumentPageNumbering,
  type SnapshotEnvelope,
  type SpreadsheetModel,
} from "./artifact.js";
import {
  parsePresentationV5ProjectedNode,
  parsePresentationV5Layout,
  parsePresentationV5Master,
  type PresentationV5Layout,
  type PresentationV5Master,
  type PresentationV5Node,
  type PresentationV5Slide,
  type PresentationV5SlideTransition,
  type PresentationV5TimelineEntry,
} from "./presentation-v5.js";

export type CapabilityStatus = "stable" | "preview" | "planned" | "unsupported";
export type ProjectionKind = "outline" | "tableOfContents" | "documentPrint" | "block" | "presentation" | "presentationOutline" | "presentationSlide" | "presentationNode" | "mindmap" | "whiteboard" | "spreadsheet";

export interface DocumentPrintProjection {
  revision: number;
  sections: Array<{
    appearance?: DocumentPageAppearance;
    breakType?: SectionBreak;
    sectionId: string | null;
    rootBlockIds: string[];
    pageSetup: ArtifactPageSetup | null;
    header: DocumentHeaderFooter | null;
    footer: DocumentHeaderFooter | null;
    pageNumbering: DocumentPageNumbering | null;
  }>;
  footnotes: DocumentNote[];
  endnotes: DocumentNote[];
  generatedReferences: Array<{ referenceId: string; blockId: string; targetBlockId: string | null; text: string; placement: "before" | "after"; valid: boolean }>;
}

export interface ArtifactLinkTarget {
  starred?: boolean;
  lastViewedAt?: string;
  artifactId: string;
  title: string;
  kind: ArtifactKind;
  role: "owner" | "editor" | "viewer";
}

function parseLinkTarget(value: unknown): ArtifactLinkTarget {
  const record = asRecord(value, "link target");
  const { role, starred, lastViewedAt } = record;
  if ((starred !== undefined && (role !== "owner" || typeof starred !== "boolean"))
      || (lastViewedAt !== undefined && (typeof lastViewedAt !== "string" || !Number.isFinite(Date.parse(lastViewedAt))))) {
    throw new Error("文件筛选信息无效");
  }
  if (role !== "owner" && role !== "viewer" && role !== "editor") throw new Error("文件权限无效");
  return {
    ...(starred ? { starred } : {}),
    ...(lastViewedAt ? { lastViewedAt } : {}),
    artifactId: asNonEmptyString(record.artifactId, "link target.artifactId"),
    title: asString(record.title, "link target.title"),
    kind: asArtifactKind(record.kind, "link target.kind"),
    role,
  };
}

type Notice = {
  id: number;
  title: string;
  actor: string;
  threadId: string | null;
  preview: string | null;
  createdAt: string;
  seen: boolean;
};
export type InboxItem = Notice & ({
  artifactId: string;
  kind: ArtifactKind;
  role: ArtifactLinkTarget["role"];
  smartSheet?: string;
  event: "smartCreated" | "smartUpdated" | "smartDue" | "ownership" | "share" | "comment" | "reply" | "mention" | "collectionAnswer" | "collectionEdit";
} | {
  formId: string;
  role: "respondent";
  kind: "spreadsheet";
  event: "collectionReminder";
});
export interface InboxPage {
  items: InboxItem[];
  nextBefore: number | null;
}
export function parseInboxPage(value: unknown): InboxPage {
  const data = asRecord(value, "inbox");
  let previous = Infinity;
  const items = asArray(data.items, "inbox.items").map((item): InboxItem => {
    const row = asRecord(item, "notification");
    const id = asPositiveInteger(row.id, "notification.id");
    if (id >= previous) throw new Error("通知顺序无效");
    previous = id;
    const { event } = row;
    const collection = event === "collectionAnswer" || event === "collectionEdit";
    const smart = event === "smartCreated" || event === "smartUpdated" || event === "smartDue";
    if (!smart && !collection && event !== "collectionReminder" && event !== "ownership" && event !== "share" && event !== "comment" && event !== "reply" && event !== "mention")
      throw new Error("通知类型无效");
    const threadId = row.threadId === null ? null : asNonEmptyString(row.threadId, "threadId");
    const preview = row.preview === null ? null : asString(row.preview, "preview");
    const createdAt = asNonEmptyString(row.createdAt, "notification.createdAt");
    const accessNotice = event === "share" || event === "ownership" || collection || event === "collectionReminder";
    if ((event === "ownership" && row.role !== "owner") || (smart || accessNotice) !== (threadId === null) || accessNotice !== (preview === null)
        || !Number.isFinite(Date.parse(createdAt))) throw new Error("通知来源无效");
    const notice = { id, threadId, preview, createdAt, actor: asNonEmptyString(row.actor, "actor"), seen: asBoolean(row.seen, "seen") };
    if (smart !== ("smartSheet" in row) || (smart && (row.kind !== "spreadsheet" || !preview))) throw new Error("智能表提醒来源无效");
    if (event === "collectionReminder") {
      if (row.role !== "respondent" || row.kind !== "spreadsheet" || "artifactId" in row) throw new Error("提醒目标无效");
      return { ...notice, event, role: row.role, kind: row.kind, formId: asNonEmptyString(row.formId, "formId"), title: asString(row.title, "title") };
    }
    if ("formId" in row || (collection && (row.role !== "owner" || row.kind !== "spreadsheet"))) throw new Error("收集通知来源无效");
    return { ...parseLinkTarget(row), ...notice, event, ...(smart ? {smartSheet:asNonEmptyString(row.smartSheet,"smartSheet")} : {}) };
  });
  const nextBefore = data.nextBefore === null ? null : asPositiveInteger(data.nextBefore, "nextBefore");
  if (items.length > 50 || (nextBefore !== null && nextBefore !== previous)) throw new Error("通知分页无效");
  return { items, nextBefore };
}

export type SpaceRole = ArtifactLinkTarget["role"];
export interface SharedSpace {
  id: string;
  ownerId: string;
  name: string;
  role: SpaceRole;
  version: number;
  watermark: boolean;
}
export interface SpaceDirectory {
  userId: string;
  spaces: SharedSpace[];
  members: { spaceId: string; userId: string; role: "editor" | "viewer" }[];
  folders: { spaceId: string; id: string; parentId: string | null; name: string; readOnly: boolean; locked: boolean }[];
  files: { spaceId: string; id: string; folderId: string | null; role: SpaceRole; title: string; kind: ArtifactKind; ownerId: string; updatedAt: string }[];
}
export type SpaceAction =
  | { op: "rename"; name: string }
  | { op: "setMember"; userId: string; role: "viewer" | "editor" }
  | { op: "removeMember" | "transfer"; userId: string }
  | { op: "leave" | "dissolve" }
  | { op: "setWatermark"; enabled: boolean }
  | { op: "createFolder"; name: string; parentId: string | null }
  | { op: "renameFolder"; name: string; folderId: string }
  | { op: "setReadOnly"; readOnly: boolean; folderId: string }
  | { op: "removeFolder"; folderId: string }
  | { op: "addFile" | "moveFile"; artifactId: string; folderId: string | null }
  | { op: "removeFile"; artifactId: string };

export function parseSpaceId(value: unknown): string {
  return asNonEmptyString(asRecord(value, "space").id, "space.id");
}
export function parseSpaceDirectory(value: unknown): SpaceDirectory {
  const data = asRecord(value, "spaces");
  const userId = asNonEmptyString(data.userId, "userId");
  const byId = new Map<string, SharedSpace>();
  const spaces = asArray(data.spaces, "spaces").map(item => {
    const row = asRecord(item, "space");
    const id = parseSpaceId(row);
    const ownerId = asNonEmptyString(row.ownerId, "ownerId");
    const { role } = row;
    if ((role !== "viewer" && role !== "editor" && role !== "owner") || (ownerId === userId) !== (role === "owner") || byId.has(id))
      throw new Error("空间或所有者信息无效");
    const space: SharedSpace = { id, role, ownerId, name: asNonEmptyString(row.name, "space.name"),
      version: asPositiveInteger(row.version, "space.version"), watermark: asBoolean(row.watermark, "watermark") };
    byId.set(id, space);
    return space;
  });
  const seen = new Set<string>();
  const key = (space: string, id: string) => JSON.stringify([space, id]);
  function scoped(row: Record<string, unknown>, kind: string, id: string) {
    const spaceId = asNonEmptyString(row.spaceId, "spaceId");
    const identity = kind + key(spaceId, id);
    if (!byId.has(spaceId) || seen.has(identity)) throw new Error("空间内容重复或归属无效");
    seen.add(identity);
    return spaceId;
  }
  const members = asArray(data.members, "members").map((item): SpaceDirectory["members"][number] => {
    const row = asRecord(item, "member");
    const id = asNonEmptyString(row.userId, "member.userId");
    const spaceId = scoped(row, "member", id);
    if (byId.get(spaceId)?.role !== "owner" || id === userId || (row.role !== "viewer" && row.role !== "editor"))
      throw new Error("成员信息无效");
    return { spaceId, userId: id, role: row.role };
  });
  const folderId = (value: unknown) => value === null ? null : asNonEmptyString(value, "folderId");
  const folders = asArray(data.folders, "folders").map(item => {
    const row = asRecord(item, "folder");
    const id = asNonEmptyString(row.id, "folder.id");
    return { id, spaceId: scoped(row, "folder", id), parentId: folderId(row.parentId),
      name: asNonEmptyString(row.name, "folder.name"), readOnly: asBoolean(row.readOnly, "readOnly"), locked: asBoolean(row.locked, "locked") };
  });
  const index = new Map(folders.map(folder => [key(folder.spaceId, folder.id), folder]));
  const checked = new Set<string>();
  for (const folder of folders) {
    const path = new Set<string>();
    let current: typeof folder | undefined = folder;
    while (current) {
      const identity = key(current.spaceId, current.id);
      if (checked.has(identity)) break;
      const parent: typeof folder | undefined = current.parentId === null ? undefined : index.get(key(current.spaceId, current.parentId));
      if (path.has(identity) || (current.parentId !== null && !parent) || current.locked !== (current.readOnly || !!parent?.locked))
        throw new Error("空间目录关系或只读权限无效");
      path.add(identity);
      current = parent;
    }
    path.forEach(id => checked.add(id));
  }
  const files = asArray(data.files, "files").map(item => {
    const row = asRecord(item, "file");
    const { artifactId: id, title, kind, role } = parseLinkTarget({ ...row, artifactId: row.id });
    const spaceId = scoped(row, "file", id);
    const folder = folderId(row.folderId);
    const ownerId = asNonEmptyString(row.ownerId, "file.ownerId");
    if ((folder !== null && !index.has(key(spaceId, folder))) || (ownerId === userId) !== (role === "owner"))
      throw new Error("空间文件归属无效");
    return { id, title, kind, role, spaceId, folderId: folder, ownerId, updatedAt: asNonEmptyString(row.updatedAt, "updatedAt") };
  });
  return { userId, spaces, members, folders, files };
}

export interface WorkspaceFolder {
  id: string;
  parentId: string | null;
  name: string;
  version: number;
}
export interface WorkspaceDirectory {
  artifacts: ArtifactMeta[];
  folders: WorkspaceFolder[];
  placements: { artifactId: string; folderId: string }[];
}

export function parseWorkspaceFolder(value: unknown): WorkspaceFolder {
  const folder = asRecord(value, "folder");
  const id = asNonEmptyString(folder.id, "folder.id");
  const parentId = folder.parentId === null ? null : asNonEmptyString(folder.parentId, "folder.parentId");
  const name = asNonEmptyString(folder.name, "folder.name");
  if (id === "root" || id === parentId || !name.trim()) throw new Error("文件夹信息无效");
  return { id, parentId, name, version: asPositiveInteger(folder.version, "folder.version") };
}

export function parseWorkspaceDirectory(value: unknown): WorkspaceDirectory {
  const item = asRecord(value, "directory");
  const artifacts = asArray(item.artifacts, "artifacts").map(value => parseArtifactMeta(value));
  const fileIds = new Set(artifacts.map(file => file.id));
  if (fileIds.size !== artifacts.length) throw new Error("目录文件重复");
  const folders = asArray(item.folders, "folders").map(parseWorkspaceFolder);
  const byId = new Map(folders.map(folder => [folder.id, folder]));
  if (byId.size !== folders.length) throw new Error("文件夹重复");
  const checked = new Set<string>();
  for (const folder of folders) {
    const path = new Set<string>();
    let id: string | null = folder.id;
    while (id !== null && !checked.has(id)) {
      const node = byId.get(id);
      if (!node || path.has(id)) throw new Error("文件夹关系无效");
      path.add(id);
      id = node.parentId;
    }
    for (const key of path) checked.add(key);
  }
  const seen = new Set<string>();
  const placements = asArray(item.placements, "placements").map(value => {
    const placement = asRecord(value, "placement");
    const artifactId = asNonEmptyString(placement.artifactId, "placement.artifactId");
    const folderId = asNonEmptyString(placement.folderId, "placement.folderId");
    if (!fileIds.has(artifactId) || seen.has(artifactId) || !byId.has(folderId)) throw new Error("文件位置无效");
    seen.add(artifactId);
    return { artifactId, folderId };
  });
  return { artifacts, folders, placements };
}

export interface ArtifactSearchQuery {
  q: string;
  field?: "all" | "title" | "body";
  access?: "owned" | "shared" | "all";
  ownerId?: string;
  origin?: "imported" | "native";
  templateId?: string;
  kind?: ArtifactKind;
  modifiedFrom?: number;
  modifiedBefore?: number;
  offset?: number;
  limit?: number;
}

export interface ArtifactSearchMatch {
  id: string;
  kind: ArtifactKind;
  role: ArtifactLinkTarget["role"];
  title: string;
  ownerId: string;
  origin: "imported" | "native" | null;
  updatedAt: string;
  snippet: string | null;
}

export interface ArtifactSearchPage {
  matches: ArtifactSearchMatch[];
  nextOffset: number | null;
}

export function parseArtifactSearchPage(value: unknown, offset = 0): ArtifactSearchPage {
  const record = asRecord(value, "search");
  const ids = new Set<string>();
  const matches = asArray(record.matches, "search.matches").map((item): ArtifactSearchMatch => {
    const result = asRecord(item, "search match");
    const { origin, role, snippet } = result;
    const id = asNonEmptyString(result.id, "search.id");
    if (ids.has(id)) throw new Error("搜索结果包含重复文件");
    ids.add(id);
    if (origin !== null && origin !== "imported" && origin !== "native") throw new Error("文件来源无效");
    if (role !== "owner" && role !== "viewer" && role !== "editor") throw new Error("文件权限无效");
    const updatedAt = asNonEmptyString(result.updatedAt, "search.updatedAt");
    if (!Number.isFinite(Date.parse(updatedAt))) throw new Error("文件时间无效");
    return {
      id, origin, role, updatedAt,
      title: asString(result.title, "search.title"),
      kind: asArtifactKind(result.kind, "search.kind"),
      ownerId: asNonEmptyString(result.ownerId, "search.ownerId"),
      snippet: snippet === null ? null : asString(snippet, "search.snippet"),
    };
  });
  const nextOffset = record.nextOffset === null ? null : asNonNegativeInteger(record.nextOffset, "search.nextOffset");
  if (matches.length > 100 || (nextOffset !== null && (!matches.length || nextOffset !== offset + matches.length))) {
    throw new Error("搜索分页无效");
  }
  return { matches, nextOffset };
}

export interface ArtifactMeta {
  id: string;
  kind: ArtifactKind;
  title: string;
  ownerId: string;
  size: number;
  version: number;
  starred: boolean;
  createdAt: string;
  updatedAt: string;
}

/** Immutable renderer projection for a Mindmap graph. Coordinates and routes
 * are derived by the canonical engine and are deliberately not snapshot state. */
export interface MindmapProjection {
  theme: "light" | "dark" | "highContrast";
  layout: {
    nodes: Array<{ id: string; depth: number; x: number; y: number; width: number; height: number }>;
    width: number;
    height: number;
  };
  edges: {
    routes: Array<{ edgeId: string | null; parentId: string; childId: string; points: Array<{ x: number; y: number }> }>;
  };
  advanced: {
    summaries: Array<{ summaryId: string; nodeIds: string[]; points: Array<{ x: number; y: number }>; labelAnchor: { x: number; y: number } }>;
    boundaries: Array<{ boundaryId: string; nodeIds: string[]; rect: { x: number; y: number; width: number; height: number }; labelAnchor: { x: number; y: number } }>;
    formulas: Array<{ formulaId: string; nodeId: string; anchor: { x: number; y: number } }>;
  };
}

/** Binary assets are stored beside an Artifact; snapshots retain only assetId. */
export interface CloudFile {
  key: string;
  fileName: string;
  size: number | null;
}
export interface CloudFileList {
  artifactId: string;
  version: number;
  files: CloudFile[];
}
export type CloudSelection = Pick<CloudFile, "key" | "fileName"> & { sourceId: string; version: number };

export interface ArtifactAsset {
  artifactId: string;
  assetId: string;
  objectKey: string;
  contentType: string;
  fileName: string;
  checksum: string;
  size: number;
  refCount: number;
  createdAt: string;
  updatedAt: string;
}

export interface ArtifactTransportCapability {
  snapshotEndpoint: string;
  transactionEndpoint: string;
  revisionHeader: string;
  idempotencyHeader: string;
}

export interface ArtifactCommandCapability {
  typeId: string;
  scope: string;
  requiresRevision: boolean;
  supportsIdempotency: boolean;
}

export interface ArtifactCapability {
  kind: ArtifactKind;
  namespace: string;
  features: ArtifactFeatureCapabilities;
  commands: ArtifactCommandCapability[];
}

export interface ArtifactFeatureCapabilities {
  edit: CapabilityStatus;
  history: CapabilityStatus;
  projection: CapabilityStatus;
  import: CapabilityStatus;
  export: CapabilityStatus;
  assets: CapabilityStatus;
  presence: CapabilityStatus;
}

export interface CapabilityCatalog {
  protocolVersion: number;
  contractVersion: number;
  transport: ArtifactTransportCapability;
  artifacts: ArtifactCapability[];
}

export interface ProjectionItem {
  blockId: string;
  kind: string;
  parentId: string | null;
  order: number;
  children: Array<{ blockId: string; kind: string }>;
  content?: unknown;
  headingPath?: string[];
  outlineLevel?: number;
  sourceRef?: { artifactId: string; blockId: string };
}

export interface DocumentTocItem {
  blockId: string;
  level: number;
  text: string;
}

export interface BlockProjectionItem extends ProjectionItem {
  payload?: unknown;
  refs?: CitationRef[];
}

export interface CitationRef {
  artifactId: string;
  blockId: string;
  revision: number;
  textRange: { start: number; end: number };
  headingPath: string[];
  sourceUrl?: string;
}

/** Compact, renderer-neutral facts for a v5 Presentation Deck. */
export interface PresentationDeckProjection {
  pageSpec: { width: number; height: number; unit: "emu" | "point"; safeArea?: unknown };
  themeId: string;
  themeName: string;
  slideCount: number;
  masterCount: number;
  layoutCount: number;
  assetCount: number;
  /** Read-only master metadata used to group executable slide layouts. */
  masters: PresentationMasterProjection[];
  /** Read-only layout metadata. Placeholder bodies remain in the canonical snapshot. */
  layouts: PresentationLayoutProjection[];
}

export interface PresentationMasterProjection {
  id: string;
  name: string;
  placeholderCount: number;
  /** Schema-complete read model, used only to construct typed entity commands. */
  master: PresentationV5Master;
}

export interface PresentationLayoutProjection {
  id: string;
  masterId: string;
  name: string;
  placeholderCount: number;
  /** Schema-complete read model, used only to construct typed entity commands. */
  layout: PresentationV5Layout;
}

export interface PresentationSlideOutlineItem {
  slideId: string;
  orderKey: string;
  name: string;
  layoutId: string | null;
  nodeCount: number;
  timelineEntryCount: number;
  hasNotes: boolean;
}

export interface PresentationSlideProjection {
  slideId: string;
  orderKey: string;
  name: string;
  layoutId: string | null;
  background: unknown;
  transition?: PresentationV5SlideTransition | null;
  notes?: string | null;
  nodes?: PresentationV5Node[];
  /** Present exactly when nodes are included, for strict local validation. */
  assetIds?: string[];
  timeline?: PresentationV5Slide["timeline"];
}

export interface PresentationNodeProjection {
  slideId: string;
  node: PresentationV5Node;
  childNodeIds: string[];
  assetIds: string[];
  slideNodeIds: string[];
}

export interface ProjectionEnvelope<T = unknown> {
  protocolVersion: number;
  contractVersion: number;
  artifactId: string;
  revision: number;
  projection: ProjectionKind;
  data: T;
  cursor?: string;
  nextCursor?: string;
  truncated: boolean;
}

export interface EventRecord {
  eventId: string;
  artifactId: string;
  transactionId: string;
  revision: number;
  typeId: string;
  payload: unknown;
}

export interface EventPage {
  artifactId: string;
  revision: number;
  events: EventRecord[];
  nextCursor?: string;
}

/**
 * Read-only undo/redo availability. Mutations still flow exclusively through
 * the `presentation.history` semantic command.
 */
export interface ArtifactTransactionHistoryState {
  canUndo: boolean;
  canRedo: boolean;
}

/** Short-lived collaboration projection. It is never part of a Deck snapshot. */
export interface PresentationPresenceCursor { x: number; y: number; }
export interface PresentationPresenceParticipant {
  sessionId: string;
  actorId: string;
  displayName: string;
  slideId?: string;
  selectedNodeIds: string[];
  cursor?: PresentationPresenceCursor;
}
export interface PresentationSlideLock {
  slideId: string;
  actorId: string;
  displayName: string;
  mine: boolean;
}
export interface PresentationPresencePage {
  slideLocks: PresentationSlideLock[];
  artifactId: string;
  participants: PresentationPresenceParticipant[];
  ttlMs: number;
}
export interface PresentationPresenceUpdate {
  slideId?: string;
  selectedNodeIds: string[];
  cursor?: PresentationPresenceCursor;
}

export interface SpreadsheetPresenceGrid extends GridRange {
  sheetId: string;
  editing: boolean;
}
export interface SpreadsheetPresenceUpdate {
  revision: number;
  grid?: SpreadsheetPresenceGrid;
}
export interface SpreadsheetParticipant extends SpreadsheetPresenceUpdate {
  sessionId: string;
  actorId: string;
  displayName: string;
}
export interface SpreadsheetPresencePage {
  artifactId: string;
  ttlMs: number;
  participants: SpreadsheetParticipant[];
}

export interface DocumentPresencePoint {
  blockId: string;
  rowId?: string;
  cellId?: string;
  offset: number;
}
export interface DocumentPresenceSelection {
  anchor: DocumentPresencePoint;
  focus: DocumentPresencePoint;
}
export interface DocumentPresenceParticipant {
  sessionId: string;
  actorId: string;
  displayName: string;
  revision: number;
  blockId?: string;
  selection?: DocumentPresenceSelection;
}
export interface DocumentPresencePage {
  artifactId: string;
  participants: DocumentPresenceParticipant[];
  ttlMs: number;
}
export interface DocumentPresenceUpdate {
  revision: number;
  blockId?: string;
  selectedNodeIds: [];
  selection?: DocumentPresenceSelection;
}

export interface DocumentReviewRange {
  blockId: string;
  rowId?: string;
  cellId?: string;
  start: number;
  end: number;
}
export interface DocumentReviewAnchor {
  version: 2;
  revision: number;
  ranges: DocumentReviewRange[];
}
export interface ReviewToggleChange {
  attribute: "bold" | "italic" | "underline" | "strikethrough";
  enabled: boolean;
  /** One bit per selected Unicode scalar, without inter-range separators. */
  original: string;
}
export const reviewValueAttributes = ["fontFamily", "fontSize", "fontSizeStep", "color", "highlight", "shading",
  "letterSpacing", "charScale", "verticalAlign", "underlineStyle"] as const;
export type ReviewValueAttribute = typeof reviewValueAttributes[number];
export type ReviewScalar = string | number | null;
export interface ReviewValueChange {
  attribute: ReviewValueAttribute;
  value: ReviewScalar;
  /** Adjacent scalars with the same value share a span, even across block boundaries. */
  original: { count: number; value: ReviewScalar }[];
}
export interface ReviewClearChange {
  attribute: "clearFormat";
  /** One span per distinct presentation. Links are outside the change. */
  original: { count: number; style: InlineStyle }[];
}
export interface ReviewAlignment {
  align: BlockAlignment;
  wordBreak: boolean;
}
export interface ReviewAlignmentChange {
  attribute: "paragraphAlignment";
  value: ReviewAlignment;
  /** One original alignment per paragraph, including empty intermediate paragraphs. */
  original: ReviewAlignment[];
}
export type ReviewInlineChange = ReviewToggleChange | ReviewValueChange | ReviewClearChange;
export type ReviewLayout = Pick<BlockPresentation,"lineHeight"|"indentStart"|"spacingBefore"|"spacingAfter">;
export interface ReviewLayoutChange {
  attribute: "paragraphLayout";
  field: keyof ReviewLayout;
  original: (ReviewLayout & { list?: ListPresentation })[];
  listStep?: -1 | 1;
  value: number[];
}
export type ReviewFormatChange = ReviewInlineChange | ReviewAlignmentChange | ReviewLayoutChange;

function parseReviewAlignment(input: unknown): ReviewAlignment {
  const record = asRecord(input, "suggestion.format.alignment");
  const { align, wordBreak } = record;
  if (Object.keys(record).length !== 2 || typeof wordBreak !== "boolean"
    || (align !== "left" && align !== "center" && align !== "right" && align !== "justify")) throw new Error("对齐方式无效");
  return { align, wordBreak };
}

export function sameAlignment(a: ReviewAlignment, b: ReviewAlignment) {
  return a.align === b.align && a.wordBreak === b.wordBreak;
}

export function hasPresentation(style: InlineStyle): boolean {
  return Object.entries(style).some(([key, value]) => key !== "link" && value != null && value !== false);
}

function parseClearChange(record: Record<string, unknown>, length?: number): ReviewClearChange {
  if (Object.keys(record).length !== 2 || !Array.isArray(record.original)) throw new Error("清除格式修订无效");
  let total = 0;
  const original: ReviewClearChange["original"] = [];
  for (const item of record.original) {
    const span = asRecord(item, "suggestion.format.original");
    const count = asNonNegativeInteger(span.count, "suggestion.format.count");
    const style = parseInlineStyle(asRecord(span.style, "suggestion.format.style"));
    total += count;
    if (!count || !Number.isSafeInteger(total) || Object.keys(span).length !== 2 || style.link
      || JSON.stringify(original.at(-1)?.style) === JSON.stringify(style)) throw new Error("清除格式原值无效");
    original.push({ count, style });
  }
  if ((length !== undefined && total !== length) || !original.some(span => hasPresentation(span.style))) {
    throw new Error("清除格式范围或目标无效");
  }
  return { attribute: "clearFormat", original };
}

export function validReviewValue(key: ReviewValueAttribute, value: unknown): value is ReviewScalar {
  if (key === "fontSizeStep") return value === 1 || value === -1;
  if (value === null) return true;
  if (key === "underlineStyle") return isUnderlineStyle(value);
  if (key === "fontFamily") return typeof value === "string" && !!value.trim();
  if (key === "verticalAlign") return value === "baseline" || value === "superscript" || value === "subscript";
  if (key === "color" || key === "highlight" || key === "shading") return typeof value === "string" && isStrictColor(value);
  if (typeof value !== "number" || !Number.isFinite(value)) return false;
  if (key === "fontSize") return value > 0 && value <= 512;
  if (key === "letterSpacing") return value >= -128 && value <= 128;
  return Number.isInteger(value) && value >= 1 && value <= 600;
}

export function reviewChangesValue({ attribute, value, original }: ReviewValueChange): boolean {
  return original.some(span => attribute === "fontSizeStep" && typeof span.value === "number"
    ? value === 1 ? span.value < 512 : span.value > 1
    : span.value !== value);
}

function parseValueChange(record: Record<string, unknown>, length?: number): ReviewValueChange {
  const attribute = reviewValueAttributes.find(key => key === record.attribute);
  const value = record.value;
  if (!attribute || !validReviewValue(attribute, value) || !Array.isArray(record.original)
    || Object.keys(record).some(key => !["attribute", "value", "original"].includes(key))) throw new Error("格式修订值无效");
  const source = attribute === "fontSizeStep" ? "fontSize" : attribute;
  const original: ReviewValueChange["original"] = [];
  let total = 0;
  for (const item of record.original) {
    const span = asRecord(item, "suggestion.format.original");
    const count = asNonNegativeInteger(span.count, "suggestion.format.count");
    if (!count || !Number.isSafeInteger(count) || Object.keys(span).length !== 2
      || !validReviewValue(source, span.value) || original.at(-1)?.value === span.value) throw new Error("格式修订原值无效");
    total += count;
    original.push({ count, value: span.value });
  }
  const change = { attribute, value, original };
  if ((length !== undefined && total !== length) || !reviewChangesValue(change)) throw new Error("格式修订范围或目标无效");
  return change;
}

export interface DocumentSuggestion { originalText: string; replacement: string; format?: ReviewFormatChange; structure?: "joinParagraphs"; }

export function parseDocumentSuggestion(value: unknown, anchor?: DocumentReviewAnchor): DocumentSuggestion {
  const item = asRecord(value, "suggestion");
  const originalText = asString(item.originalText, "suggestion.originalText");
  const replacement = asString(item.replacement, "suggestion.replacement");
  if (item.structure !== undefined) {
    const ranges = anchor?.ranges;
    if (item.structure !== "joinParagraphs" || item.format !== undefined || /[\n\r\u2028\u2029]/u.test(replacement)
      || !originalText.includes("\n")
      || (ranges && (ranges.length < 2 || new Set(ranges.map(r => r.blockId)).size !== ranges.length
        || ranges.some((r, i) => r.rowId != null || r.cellId != null || (i > 0 && r.start !== 0))
        || Array.from(originalText).length !== ranges.reduce((n, r) => n + r.end - r.start, ranges.length - 1)))) {
      throw new Error("段落合并修订无效");
    }
    return { originalText, replacement, structure: item.structure };
  }
  if (item.format === undefined) return { originalText, replacement };
  const format = asRecord(item.format, "suggestion.format");
  const { attribute, enabled, original } = format;
  const length = anchor?.ranges.reduce((sum, range) => sum + range.end - range.start, 0);
  if (originalText !== replacement || (anchor && Array.from(originalText).length !== length! + anchor.ranges.length - 1)) {
    throw new Error("格式修订范围无效");
  }
  if (attribute === "paragraphLayout") {
    const field = format.field;
    const listStep = format.listStep;
    if (listStep !== undefined && (field !== "indentStart" || (listStep !== -1 && listStep !== 1)))
      throw new Error("列表层级修订无效");
    if ((field !== "lineHeight" && field !== "indentStart" && field !== "spacingBefore" && field !== "spacingAfter")
      || Object.keys(format).length !== (listStep === undefined ? 4 : 5) || !Array.isArray(original) || !Array.isArray(format.value)
      || original.length !== format.value.length || !original.length
      || (anchor && (anchor.ranges.length !== original.length || anchor.ranges.some(r => r.rowId != null || r.cellId != null)))) {
      throw new Error("段落排版修订范围无效");
    }
    const layouts = original.map(o => {
      const prior = asRecord(o,"paragraphLayout.original");
      const list = prior.list === undefined ? undefined : parseListPresentation(prior.list,"paragraphLayout.list");
      if (Object.keys(prior).length !== (list ? 5 : 4)) throw new Error("段落排版原始值无效");
      return { ...(list ? {list} : {}), lineHeight:parseLineHeight(prior.lineHeight), indentStart:parseIndent(prior.indentStart,"indentStart"),
        spacingBefore:parseParagraphSpacing(prior.spacingBefore), spacingAfter:parseParagraphSpacing(prior.spacingAfter) };
    });
    const value = format.value.map(n => {
      if (typeof n !== "number" || !Number.isFinite(n)) throw new Error("段落排版值无效");
      if (field === "lineHeight") parseLineHeight(n);
      else if (field === "indentStart") parseIndent(n,field);
      else parseParagraphSpacing(n);
      return n;
    });
    if (layouts.some(o => !!o.list) !== (listStep !== undefined)) throw new Error("列表层级快照不完整");
    let changed = false;
    for (const [i, old] of layouts.entries()) {
      if (old.list && listStep) {
        const delta = shiftedListLevel(old.list,listStep) - old.list.level;
        if (Math.abs(Math.max(-20, Math.min(20,old.indentStart + delta)) - value[i]) > 0.00001)
          throw new Error("列表缩进与层级不匹配");
        changed ||= delta !== 0;
      } else changed ||= old[field] !== value[i];
    }
    if (!changed) throw new Error("段落排版没有变化");
    return { originalText, replacement, format:{attribute,field,original:layouts,value,...(listStep ? {listStep} : {})} };
  }
  if (attribute === "paragraphAlignment") {
    const value = parseReviewAlignment(format.value);
    if (Object.keys(format).length !== 3 || !Array.isArray(original) || (value.wordBreak && value.align !== "justify")
      || (anchor && (anchor.ranges.length !== original.length || anchor.ranges.some(r => r.rowId != null || r.cellId != null)))) {
      throw new Error("段落对齐修订范围或目标无效");
    }
    const paragraphs = original.map(parseReviewAlignment);
    if (paragraphs.every(old => sameAlignment(old, value))) throw new Error("段落对齐方式没有变化");
    return { originalText, replacement, format: { attribute, value, original: paragraphs } };
  }
  if (attribute === "clearFormat") return { originalText, replacement, format: parseClearChange(format, length) };
  if (Array.isArray(original)) return { originalText, replacement, format: parseValueChange(format, length) };
  if ((attribute !== "bold" && attribute !== "italic" && attribute !== "underline" && attribute !== "strikethrough")
    || typeof enabled !== "boolean" || typeof original !== "string" || /[^01]/.test(original)
    || !original.includes(enabled ? "0" : "1")
    || Object.keys(format).some(key => !["attribute", "enabled", "original"].includes(key))) {
    throw new Error("格式修订无效");
  }
  if (anchor && original.length !== length) {
    throw new Error("格式修订范围无效");
  }
  return { originalText, replacement, format: { attribute, enabled, original } };
}
export interface DocumentReviewMessage {
  messageId: string;
  authorId: string;
  body: string;
  mentions: string[];
  createdAt: string;
}
export interface DocumentReviewThread {
  threadId: string;
  artifactId: string;
  kind: "comment" | "suggestion";
  state: "open" | "resolved" | "accepted" | "rejected";
  stateVersion: number;
  authorId: string;
  anchor?: DocumentReviewAnchor;
  anchorState: "current" | "stale" | "detached";
  baseRevision: number;
  quotedText: string;
  suggestion?: DocumentSuggestion;
  messages: DocumentReviewMessage[];
  createdAt: string;
  updatedAt: string;
}
export interface DocumentReviewPage {
  artifactId: string;
  revision: number;
  threads: DocumentReviewThread[];
}
export interface CreateDocumentReview {
  threadId: string;
  messageId: string;
  anchor: DocumentReviewAnchor;
  body: string;
  mentions: string[];
}
export type PdfRect=[number,number,number,number];
export interface PdfSelection {
  page:number;
  style:"highlight"|"underline"|"strikeout"|"note";
  color:"yellow"|"red"|"green"|"blue";
  quote:string;
  rects:PdfRect[];
}
export interface WhiteboardReviewAnchor {
  pdf?: PdfSelection;
  version: 1;
  revision: number;
  x: number;
  y: number;
}
export interface SpreadsheetReviewAnchor {
  version: 1;
  revision: number;
  sheetId: string;
  row: number;
  column: number;
}
export interface SlideReviewAnchor {
  version: 1;
  revision: number;
  slideId: string;
  objectId?: string;
}
export interface TopicReviewAnchor {
  version: 1;
  revision: number;
  topicId: string;
}
export interface CommentThread<A> extends Omit<DocumentReviewThread, "anchor" | "suggestion"> {
  kind: "comment";
  state: "open" | "resolved";
  anchor: A;
  anchorState: "current";
}
export interface CommentPage<A> {
  artifactId: string;
  revision: number;
  viewer: { userId: string; canComment: boolean };
  threads: CommentThread<A>[];
}
export interface CreateComment<A> extends Omit<CreateDocumentReview, "anchor"> {
  anchor: A;
}
export type WhiteboardReviewThread = CommentThread<WhiteboardReviewAnchor>;
export type WhiteboardReviewPage = CommentPage<WhiteboardReviewAnchor>;
export type CreateWhiteboardReview = CreateComment<WhiteboardReviewAnchor>;
export type SpreadsheetReviewThread = CommentThread<SpreadsheetReviewAnchor>;
export type SpreadsheetReviewPage = CommentPage<SpreadsheetReviewAnchor>;
export type CreateSpreadsheetReview = CreateComment<SpreadsheetReviewAnchor>;

export interface CreateDocumentSuggestion extends CreateDocumentReview {
  suggestion: DocumentSuggestion;
}

/** Transport response of an accepted transaction, including history availability. */
export interface ArtifactTransactionResult extends CommitResult, ArtifactTransactionHistoryState {}

export interface ApiErrorEnvelope {
  error: string;
  code: string;
  requestId: string;
  retryable: boolean;
  details?: Record<string, unknown>;
}

export class ArtifactApiError extends Error {
  readonly status: number;
  readonly envelope: ApiErrorEnvelope | null;

  constructor(status: number, message: string, envelope: ApiErrorEnvelope | null) {
    super(message);
    this.name = "ArtifactApiError";
    this.status = status;
    this.envelope = envelope;
  }
}

export interface ArtifactApiClientOptions {
  baseUrl?: string;
  fetcher?: typeof fetch;
}

export interface ArtifactImportResult {
  artifact: ArtifactMeta;
  warnings: string[];
}

export interface ArtifactExportOptions {
  paper?: "a4" | "a3";
  orientation?: "portrait" | "landscape";
  mode?: "fit" | "tile";
  margin?: number;
}

/**
 * Framework-free REST boundary shared by the editor, SDKs and future MCP
 * adapters. It only parses transport DTOs; domain commands remain owned by
 * the corresponding engine and are never mutated here.
 */
export class ArtifactApiClient {
  private readonly baseUrl: string;
  private readonly fetcher: typeof fetch;

  constructor(options: ArtifactApiClientOptions = {}) {
    this.baseUrl = options.baseUrl ?? "";
    this.fetcher = options.fetcher ?? globalThis.fetch.bind(globalThis);
  }

  async capabilities(): Promise<CapabilityCatalog> {
    return parseCapabilityCatalog(await this.get("/api/capabilities"));
  }

  async linkTargets(): Promise<ArtifactLinkTarget[]> {
    const value = asRecord(await this.get("/api/artifacts?scope=linkable"), "link targets");
    return asArray(value.targets, "link targets.targets").map(parseLinkTarget);
  }

  async linkTarget(id: string): Promise<ArtifactLinkTarget> {
    const target = parseLinkTarget(await this.get(`/api/artifacts/${encodeURIComponent(id)}/access`));
    if (target.artifactId !== id) throw new Error("文件标识不匹配");
    return target;
  }

  async searchArtifacts(query: ArtifactSearchQuery, signal?: AbortSignal): Promise<ArtifactSearchPage> {
    const params = new URLSearchParams({ scope: "search" });
    for (const key of ["q", "field", "kind", "access", "origin", "ownerId", "templateId", "modifiedFrom", "modifiedBefore", "offset", "limit"] as const) {
      const value = query[key];
      if (value !== undefined) params.set(key, String(value));
    }
    const page = await this.request("/api/artifacts?" + params, { method: "GET", cache: "no-store", signal });
    return parseArtifactSearchPage(page, query.offset);
  }

  async listArtifacts(): Promise<ArtifactMeta[]> {
    const record = asRecord(await this.get("/api/artifacts"), "artifacts response");
    return asArray(record.artifacts, "artifacts response.artifacts").map((item, index) =>
      parseArtifactMeta(item, `artifacts[${index}]`),
    );
  }

  async importArtifact(file: Blob, fileName: string, mode: "audit" | "strict" = "audit"): Promise<ArtifactImportResult> {
    const form = new FormData();
    form.append("file", file, fileName);
    form.append("mode", mode);
    const value = asRecord(await this.request("/api/artifacts/import", { method: "POST", body: form }), "imported artifact");
    const warnings = asArray(value.warnings, "imported artifact.warnings").map((warning, index) => asString(warning, `imported artifact.warnings[${index}]`));
    return { artifact: parseArtifactMeta(value, "imported artifact"), warnings };
  }

  async exportArtifact(artifactId: string, format: "json" | "md" | "svg" | "pdf", options: ArtifactExportOptions = {}): Promise<Blob> {
    const query = new URLSearchParams();
    if (options.paper) query.set("paper", options.paper);
    if (options.orientation) query.set("orientation", options.orientation);
    if (options.mode) query.set("mode", options.mode);
    if (options.margin !== undefined) query.set("margin", String(options.margin));
    const suffix = query.size ? `?${query}` : "";
    const response = await this.fetcher(`${this.baseUrl}/api/artifacts/${encodeURIComponent(artifactId)}/export/${format}${suffix}`, { method: "GET", cache: "no-store" });
    if (!response.ok) await throwApiError(response);
    return response.blob();
  }

  async outline(
    artifactId: string,
    options: ProjectionRequest = {},
  ): Promise<ProjectionEnvelope<{ items: ProjectionItem[] }>> {
    const envelope = parseProjectionEnvelope(await this.getProjection(artifactId, "outline", options), "outline");
    return { ...envelope, data: parseProjectionItems(envelope.data, "outline.data") };
  }

  async tableOfContents(
    artifactId: string,
    options: ProjectionRequest = {},
  ): Promise<ProjectionEnvelope<{ items: DocumentTocItem[] }>> {
    const envelope = parseProjectionEnvelope(
      await this.getProjection(artifactId, "toc", options),
      "tableOfContents",
    );
    const data = asRecord(envelope.data, "toc.data");
    const items = asArray(data.items, "toc.data.items").map((value, index) => {
      const item = asRecord(value, `toc.data.items[${index}]`);
      const level = asNonNegativeInteger(item.level, `toc.data.items[${index}].level`);
      if (level < 1 || level > 9) throw new Error(`toc.data.items[${index}].level 无效`);
      return {
        blockId: asNonEmptyString(item.blockId, `toc.data.items[${index}].blockId`),
        level,
        text: asString(item.text, `toc.data.items[${index}].text`),
      };
    });
    return { ...envelope, data: { items } };
  }

  async documentPrint(artifactId: string): Promise<ProjectionEnvelope<DocumentPrintProjection>> {
    const envelope = parseProjectionEnvelope(
      await this.getProjection(artifactId, "projection/documentPrint", {}),
      "documentPrint",
    );
    return { ...envelope, data: parseDocumentPrintProjection(envelope.data) };
  }

  async blocks(
    artifactId: string,
    options: ProjectionRequest = {},
  ): Promise<ProjectionEnvelope<{ items: BlockProjectionItem[] }>> {
    const envelope = parseProjectionEnvelope(await this.getProjection(artifactId, "blocks", options), "block");
    return { ...envelope, data: parseBlockProjectionItems(envelope.data, "blocks.data") };
  }

  async block(artifactId: string, blockId: string, options: ProjectionRequest = {}): Promise<ProjectionEnvelope<BlockProjectionItem>> {
    const envelope = parseProjectionEnvelope(await this.getProjection(artifactId, `blocks/${encodeURIComponent(blockId)}`, options), "block");
    return { ...envelope, data: parseProjectionItem(envelope.data, "block.data") };
  }

  /** Read compact Deck facts only; this never enables Presentation writes. */
  async presentation(artifactId: string): Promise<ProjectionEnvelope<PresentationDeckProjection>> {
    const envelope = parseProjectionEnvelope(await this.getProjection(artifactId, "projection/presentation", {}), "presentation");
    return { ...envelope, data: parsePresentationDeckProjection(envelope.data) };
  }

  /** Read a renderer-only Mindmap layout. Writes remain semantic transactions. */
  async mindmap(artifactId: string, theme: MindmapProjection["theme"] = "light"): Promise<ProjectionEnvelope<MindmapProjection>> {
    const envelope = parseProjectionEnvelope(
      await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/projection/mindmap?theme=${encodeURIComponent(theme)}`),
      "mindmap",
    );
    return { ...envelope, data: parseMindmapProjection(envelope.data) };
  }

  /** Cursor- and budget-bounded slide outline for agents, indexers and navigators. */
  async presentationOutline(
    artifactId: string,
    options: PresentationOutlineRequest = {},
  ): Promise<ProjectionEnvelope<{ items: PresentationSlideOutlineItem[] }>> {
    const envelope = parseProjectionEnvelope(await this.getPresentationProjection(artifactId, "outline", options), "presentationOutline");
    return { ...envelope, data: parsePresentationOutline(envelope.data) };
  }

  /** Read one slide; large sections require an explicit include list. */
  async presentationSlide(
    artifactId: string,
    slideId: string,
    options: PresentationSlideRequest = {},
  ): Promise<ProjectionEnvelope<PresentationSlideProjection>> {
    const envelope = parseProjectionEnvelope(
      await this.getPresentationProjection(artifactId, `slides/${encodeURIComponent(slideId)}`, options),
      "presentationSlide",
    );
    return { ...envelope, data: parsePresentationSlideProjection(envelope.data) };
  }

  /** Read one slide-scoped node; bare node ids are intentionally unsupported. */
  async presentationNode(
    artifactId: string,
    slideId: string,
    nodeId: string,
    options: PresentationNodeRequest = {},
  ): Promise<ProjectionEnvelope<PresentationNodeProjection>> {
    const envelope = parseProjectionEnvelope(
      await this.getPresentationProjection(
        artifactId,
        `slides/${encodeURIComponent(slideId)}/nodes/${encodeURIComponent(nodeId)}`,
        options,
      ),
      "presentationNode",
    );
    return { ...envelope, data: parsePresentationNodeProjection(envelope.data) };
  }

  /** Read a bounded, read-only spreadsheet grid window. This never enables
   * spreadsheet writes; edits must use the advertised semantic commands. */
  async spreadsheet(
    artifactId: string,
    options: SpreadsheetProjectionRequest,
  ): Promise<ProjectionEnvelope<SpreadsheetGridProjection>> {
    const query = new URLSearchParams();
    query.set("sheetId", options.sheetId);
    query.set("startRow", String(options.startRow));
    query.set("endRow", String(options.endRow));
    query.set("startColumn", String(options.startColumn));
    query.set("endColumn", String(options.endColumn));
    if (options.maxBytes !== undefined) query.set("maxBytes", String(options.maxBytes));
    const suffix = query.toString() ? `?${query}` : "";
    const envelope = parseProjectionEnvelope(
      await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/projection/spreadsheet${suffix}`),
      "spreadsheet",
    );
    return { ...envelope, data: parseSpreadsheetGridProjection(envelope.data) };
  }

  async spreadsheetStructure(
    artifactId: string,
  ): Promise<ProjectionEnvelope<SpreadsheetStructureProjection>> {
    const envelope = parseProjectionEnvelope(
      await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/projection/spreadsheet`),
      "spreadsheet",
    );
    const data = parseSpreadsheetStructureProjection(envelope.data);
    return { ...envelope, data };
  }

  /** Read compact undo/redo availability without exposing an editable log. */
  async history(artifactId: string): Promise<ArtifactTransactionHistoryState> {
    return parseArtifactTransactionHistoryState(
      await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/history`),
    );
  }

  /**
   * Read live scene/graph collaborators. Presence is intentionally separate
   * from events and transactions: readers must never use it for recovery.
   */
  async presentationPresence(artifactId: string): Promise<PresentationPresencePage> {
    return parsePresentationPresencePage(
      await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/presence`),
    );
  }

  async setPresentationSlideLock(artifactId: string, sessionId: string, slideId: string | null): Promise<void> {
    assertPresenceSessionId(sessionId);
    const path = `/api/artifacts/${encodeURIComponent(artifactId)}/presence/${encodeURIComponent(sessionId)}/slide-lock`;
    await this.request(path, slideId === null ? { method: "DELETE", keepalive: true } : {
      method: "PUT", headers: { "content-type": "application/json" },
      body: JSON.stringify({ slideId: asNonEmptyString(slideId, "slideId") }),
    });
  }

  /** Refresh this browser session's ephemeral view projection. */
  async updatePresentationPresence(
    artifactId: string,
    sessionId: string,
    update: PresentationPresenceUpdate,
  ): Promise<void> {
    assertPresenceSessionId(sessionId);
    await this.request(`/api/artifacts/${encodeURIComponent(artifactId)}/presence/${encodeURIComponent(sessionId)}`, {
      method: "PUT",
      headers: { "content-type": "application/json" },
      body: JSON.stringify(update),
    });
  }

  async spreadsheetPresence(artifactId: string): Promise<SpreadsheetPresencePage> {
    return parseSpreadsheetPresencePage(await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/presence`));
  }

  async updateSpreadsheetPresence(artifactId: string, sessionId: string, update: SpreadsheetPresenceUpdate | null): Promise<void> {
    assertPresenceSessionId(sessionId);
    await this.request(`/api/artifacts/${encodeURIComponent(artifactId)}/presence/${sessionId}`, update === null
      ? { method: "DELETE", keepalive: true }
      : { method: "PUT", headers: { "content-type": "application/json" },
          body: JSON.stringify(parseSpreadsheetPosition(update)), signal: AbortSignal.timeout(8000) });
  }

  async documentPresence(artifactId: string): Promise<DocumentPresencePage> {
    return parseDocumentPresencePage(
      await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/presence`),
    );
  }

  async updateDocumentPresence(
    artifactId: string,
    sessionId: string,
    update: DocumentPresenceUpdate,
  ): Promise<void> {
    assertPresenceSessionId(sessionId);
    await this.request(`/api/artifacts/${encodeURIComponent(artifactId)}/presence/${encodeURIComponent(sessionId)}`, {
      method: "PUT",
      headers: { "content-type": "application/json" },
      body: JSON.stringify(update),
    });
  }

  async spreadsheetReviews(artifactId: string): Promise<SpreadsheetReviewPage> {
    return parseSpreadsheetReviewPage(await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/reviews`), artifactId);
  }

  async createSpreadsheetReview(artifactId: string, review: CreateSpreadsheetReview): Promise<SpreadsheetReviewPage> {
    return parseSpreadsheetReviewPage(await this.request(`/api/artifacts/${encodeURIComponent(artifactId)}/reviews`, {
      method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(review),
    }), artifactId);
  }

  async slideReviews(artifactId: string): Promise<CommentPage<SlideReviewAnchor>> {
    return parseSlideReviewPage(await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/reviews`), artifactId);
  }

  async createSlideReview(artifactId: string, review: CreateComment<SlideReviewAnchor>): Promise<CommentPage<SlideReviewAnchor>> {
    return parseSlideReviewPage(await this.request(`/api/artifacts/${encodeURIComponent(artifactId)}/reviews`, {
      method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(review),
    }), artifactId);
  }

  async topicReviews(artifactId: string): Promise<CommentPage<TopicReviewAnchor>> {
    return parseTopicReviewPage(await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/reviews`), artifactId);
  }

  async createTopicReview(artifactId: string, review: CreateComment<TopicReviewAnchor>): Promise<CommentPage<TopicReviewAnchor>> {
    return parseTopicReviewPage(await this.request(`/api/artifacts/${encodeURIComponent(artifactId)}/reviews`, {
      method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(review),
    }), artifactId);
  }

  async whiteboardReviews(artifactId: string): Promise<WhiteboardReviewPage> {
    return parseWhiteboardReviewPage(await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/reviews`), artifactId);
  }

  async createWhiteboardReview(artifactId: string, review: CreateWhiteboardReview): Promise<WhiteboardReviewPage> {
    return parseWhiteboardReviewPage(await this.request(`/api/artifacts/${encodeURIComponent(artifactId)}/reviews`, {
      method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(review),
    }), artifactId);
  }

  async documentReviews(artifactId: string): Promise<DocumentReviewPage> {
    return parseDocumentReviewPage(
      await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/reviews`),
    );
  }

  async createDocumentReview(artifactId: string, review: CreateDocumentReview): Promise<DocumentReviewPage> {
    return parseDocumentReviewPage(await this.request(`/api/artifacts/${encodeURIComponent(artifactId)}/reviews`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify(review),
    }));
  }

  async createDocumentSuggestion(artifactId: string, suggestion: CreateDocumentSuggestion): Promise<DocumentReviewPage> {
    return parseDocumentReviewPage(await this.request(`/api/artifacts/${encodeURIComponent(artifactId)}/suggestions`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify(suggestion),
    }));
  }

  async replyDocumentReview(...args: Parameters<ArtifactApiClient["replyReview"]>) {
    return this.replyReview(...args);
  }

  async replyReview(
    artifactId: string,
    threadId: string,
    message: { messageId: string; body: string; mentions: string[] },
  ): Promise<void> {
    const response = await this.fetcher(`${this.baseUrl}/api/artifacts/${encodeURIComponent(artifactId)}/reviews/${encodeURIComponent(threadId)}/messages`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify(message),
    });
    if (!response.ok) await throwApiError(response);
  }

  async updateDocumentReview(...args: Parameters<ArtifactApiClient["updateReview"]>) {
    return this.updateReview(...args);
  }

  async updateReview(
    artifactId: string,
    threadId: string,
    state: DocumentReviewThread["state"],
    expectedStateVersion?: number,
  ): Promise<void> {
    await this.request(`/api/artifacts/${encodeURIComponent(artifactId)}/reviews/${encodeURIComponent(threadId)}`, {
      method: "PATCH",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ state, expectedStateVersion }),
    });
  }

  async events(artifactId: string, options: EventRequest = {}): Promise<EventPage> {
    const query = new URLSearchParams();
    if (options.sinceRevision !== undefined) query.set("sinceRevision", String(options.sinceRevision));
    if (options.cursor) query.set("cursor", options.cursor);
    if (options.limit !== undefined) query.set("limit", String(options.limit));
    const suffix = query.toString() ? `?${query}` : "";
    return parseEventPage(await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/events${suffix}`));
  }

  async cloudFiles(id: string): Promise<CloudFileList> {
    const row = asRecord(await this.get(`/api/artifacts/${encodeURIComponent(id)}/cloud-files`), "cloud files");
    if (row.artifactId !== id) throw new Error("云文件来源不匹配");
    const keys = new Set<string>();
    const files = asArray(row.files, "cloud.files").map((item) => {
      const file = asRecord(item, "cloud file");
      const key = asNonEmptyString(file.key, "cloud.key");
      const fileName = asNonEmptyString(file.fileName, "cloud.fileName");
      if (keys.has(key) || !/^(current|original|asset:.+)$/.test(key) || /[\\/\p{Cc}]/u.test(fileName) ||
          !fileName.trim() || fileName === "." || fileName === ".." || Array.from(fileName).length > 255) {
        throw new Error("无效的云文件");
      }
      keys.add(key);
      const size = key === "current" && file.size === null ? null : asPositiveInteger(file.size, "cloud.size");
      return { key, fileName, size };
    });
    return { artifactId: id, version: asPositiveInteger(row.version, "cloud.version"), files };
  }

  async stageCloudFile(id: string, selection: CloudSelection): Promise<ArtifactAsset> {
    const asset = parseArtifactAsset(await this.request(`/api/artifacts/${encodeURIComponent(id)}/assets/from-cloud`, {
      method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(selection),
    }));
    if (asset.artifactId !== id || asset.fileName !== selection.fileName || asset.refCount !== 0 ||
        !asset.size || asset.size > 32 * 1024 * 1024) throw new Error("云文件副本信息不匹配");
    return asset;
  }

  async listAssets(artifactId: string): Promise<ArtifactAsset[]> {
    const data = asRecord(await this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/assets`), "artifact assets");
    return asArray(data.assets, "artifact assets.assets").map(parseArtifactAsset);
  }

  async uploadAsset(artifactId: string, file: Blob, fileName = "image.png"): Promise<ArtifactAsset> {
    const form = new FormData();
    form.append("file", file, fileName);
    return parseArtifactAsset(await this.request(`/api/artifacts/${encodeURIComponent(artifactId)}/assets`, {
      method: "POST",
      body: form,
    }));
  }

  async deleteAsset(artifactId: string, assetId: string): Promise<void> {
    await this.request(`/api/artifacts/${encodeURIComponent(artifactId)}/assets/${encodeURIComponent(assetId)}`, {
      method: "DELETE",
    });
  }

  assetUrl(artifactId: string, assetId: string): string {
    return `${this.baseUrl}/api/artifacts/${encodeURIComponent(artifactId)}/assets/${encodeURIComponent(assetId)}`;
  }

  async submitTransaction(
    transaction: ArtifactCommandEnvelope,
    options?: { cellProtectionVersion: number },
  ): Promise<ArtifactTransactionResult> {
    let validator = String(transaction.baseRevision);
    if (options) {
      const version = options.cellProtectionVersion;
      if (!Number.isSafeInteger(version) || version < 0 || transaction.origin !== "local" ||
          transaction.commands.length !== 1 || transaction.commands[0]?.typeId !== "spreadsheet.setCell") {
        throw new Error("单格提交条件无效");
      }
      validator = `ss-cell-v1:${version}:${transaction.baseRevision}`;
    }
    const value = await this.request(`/api/artifacts/${encodeURIComponent(transaction.artifactId)}/transactions`, {
      method: "POST",
      headers: {
        "content-type": "application/json",
        "if-match": `"${validator}"`,
        "x-transaction-id": transaction.transactionId,
      },
      body: JSON.stringify(transaction),
    });
    return parseArtifactTransactionResult(value);
  }

  private async getProjection(artifactId: string, path: string, options: ProjectionRequest): Promise<unknown> {
    const query = new URLSearchParams();
    if (options.include?.length) query.set("include", options.include.join(","));
    if (options.parentId) query.set("parentId", options.parentId);
    if (options.cursor) query.set("cursor", options.cursor);
    if (options.limit !== undefined) query.set("limit", String(options.limit));
    if (options.maxBytes !== undefined) query.set("maxBytes", String(options.maxBytes));
    const suffix = query.toString() ? `?${query}` : "";
    return this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/${path}${suffix}`);
  }

  private async getPresentationProjection(
    artifactId: string,
    path: string,
    options: PresentationProjectionRequest,
  ): Promise<unknown> {
    const query = new URLSearchParams();
    if (options.include?.length) query.set("include", options.include.join(","));
    if (options.cursor) query.set("cursor", options.cursor);
    if (options.limit !== undefined) query.set("limit", String(options.limit));
    if (options.maxBytes !== undefined) query.set("maxBytes", String(options.maxBytes));
    const suffix = query.toString() ? `?${query}` : "";
    return this.get(`/api/artifacts/${encodeURIComponent(artifactId)}/presentation/${path}${suffix}`);
  }

  private async get(path: string): Promise<unknown> {
    // Artifact projections are mutable while retaining stable URLs. Never let a
    // browser reuse a previous revision here: callers already receive ETag and
    // revision fields, and a stale deck can otherwise fail strict decoding after
    // a schema or projection upgrade.
    return this.request(path, { method: "GET", cache: "no-store" });
  }

  private async request(path: string, init: RequestInit): Promise<unknown> {
    const response = await this.fetcher(`${this.baseUrl}${path}`, init);
    if (response.ok) {
      if (response.status === 204) return undefined;
      return response.json() as Promise<unknown>;
    }
    return throwApiError(response);
  }
}

async function throwApiError(response: Response): Promise<never> {
  let envelope: ApiErrorEnvelope | null = null;
  try {
    envelope = parseApiError(await response.json());
  } catch {
    // Keep a transport error even if a proxy returned non-JSON content.
  }
  throw new ArtifactApiError(response.status, envelope?.error ?? `HTTP ${response.status}`, envelope);
}

export interface ProjectionRequest {
  include?: Array<"content" | "headingPath" | "refs">;
  parentId?: string;
  cursor?: string;
  limit?: number;
  maxBytes?: number;
}

export interface PresentationOutlineRequest {
  cursor?: string;
  limit?: number;
  maxBytes?: number;
}

export interface PresentationSlideRequest {
  include?: Array<"nodes" | "notes" | "timeline">;
  maxBytes?: number;
}

export interface PresentationNodeRequest {
  maxBytes?: number;
}

/** Bounded spreadsheet grid window. The window is a read-only request; only
 * materialized cells in the half-open range are returned, so a million-row sheet
 * never materializes a million render nodes in the browser. */
export interface SpreadsheetProjectionRequest {
  sheetId: string;
  /** Half-open viewport `[start, end)`, 1-based row/column are 0-based here. */
  startRow: number;
  endRow: number;
  startColumn: number;
  endColumn: number;
  maxBytes?: number;
}

/** One materialized cell inside a grid window. `value`/`formula`/`style` mirror
 * the canonical sparse snapshot; this is a read projection, never an editable model. */
export interface SpreadsheetGridCell {
  spillAnchor?: { row: number; column: number };
  address: { sheetId: string; row: number; column: number };
  value?: unknown;
  formula?: string;
  attrs: CellModel["attrs"];
  style?: CellStyle | null;
}

/** Derived formula value computed by the canonical Rust calculator. The browser
 * displays it; it never writes a result back into a persisted cell. */
export type SpreadsheetCalculatedValue =
  | { type: "blank" }
  | { type: "number"; value: number }
  | { type: "text"; value: string }
  | { type: "bool"; value: boolean }
  | { type: "error"; value: { code: string; message: string } };

export interface SpreadsheetGridProjection {
  sheetId: string;
  startRow: number;
  endRow: number;
  startColumn: number;
  endColumn: number;
  cells: SpreadsheetGridCell[];
  cellCount: number;
  sparse: boolean;
  /** keyed by `"row:column"` for addresses inside the window. */
  values: Record<string, SpreadsheetCalculatedValue>;
  /** 条件格式命中：`"row:column"` -> 命中的规则 id 列表（CellIs 服务端求值）。 */
  conditionalStyles: Record<string, string[]>;
  conditionalColors?: Record<string, {fillColor:string|null; fontColor:string|null; icon?:ConditionalIcon}>;
  conditionalScaleRatios?: Record<string, number>;
  conditionalBars?: Record<string, number>;
  conditionalIcons?: Record<string, number>;
  validationWarnings?: Record<string,string>;
  /** 被筛选谓词排除的行号（窗口内）。 */
  filteredOutRows: number[];
  /** Bounds of the current viewer's derived cells, independent of the viewport. */
  spillExtent?: {rows:number;columns:number};
}

/** Workbook/sheet structure without sparse cell payloads. */
export type SpreadsheetStructureProjection = SpreadsheetModel;

export function parseSpreadsheetStructureProjection(value: unknown): SpreadsheetStructureProjection {
  const data = parseSpreadsheetModel(value);
  if (data.sheets.some((sheet) => sheet.cells.length > 0)) {
    throw new Error("spreadsheet structure projection 不得包含 cell payload");
  }
  return data;
}

export function parsePresentationPresencePage(value: unknown): PresentationPresencePage {
  const record = asRecord(value, "presentation presence");
  const artifactId = asString(record.artifactId, "presence.artifactId");
  const ttlMs = asNonNegativeInteger(record.ttlMs, "presence.ttlMs");
  const participants = asArray(record.participants, "presence.participants").map((item, index) => {
    const participant = asRecord(item, `presence.participants[${index}]`);
    const selectedNodeIds = asArray(participant.selectedNodeIds, `presence.participants[${index}].selectedNodeIds`)
      .map((nodeId, nodeIndex) => asString(nodeId, `presence.participants[${index}].selectedNodeIds[${nodeIndex}]`));
    const cursorValue = participant.cursor;
    const cursor = cursorValue === undefined || cursorValue === null ? undefined : (() => {
      const cursorRecord = asRecord(cursorValue, `presence.participants[${index}].cursor`);
      return { x: asFiniteNumber(cursorRecord.x, `presence.participants[${index}].cursor.x`), y: asFiniteNumber(cursorRecord.y, `presence.participants[${index}].cursor.y`) };
    })();
    return {
      sessionId: asString(participant.sessionId, `presence.participants[${index}].sessionId`),
      actorId: asString(participant.actorId, `presence.participants[${index}].actorId`),
      displayName: asString(participant.displayName, `presence.participants[${index}].displayName`),
      ...(participant.slideId === undefined || participant.slideId === null ? {} : { slideId: asString(participant.slideId, `presence.participants[${index}].slideId`) }),
      selectedNodeIds,
      ...(cursor === undefined ? {} : { cursor }),
    };
  });
  const seen = new Set<string>();
  const slideLocks = asArray(record.slideLocks, "presence.slideLocks").map((raw, index) => {
    const lock = asRecord(raw, `presence.slideLocks[${index}]`);
    const slideId = asNonEmptyString(lock.slideId, "lock.slideId");
    if (seen.has(slideId)) throw new Error("同一页出现多个编辑锁");
    seen.add(slideId);
    return { slideId, actorId: asNonEmptyString(lock.actorId, "lock.actorId"),
      displayName: asString(lock.displayName, "lock.displayName"), mine: asBoolean(lock.mine, "lock.mine") };
  });
  return { artifactId, ttlMs, participants, slideLocks };
}

// Allowlist position fields in both directions. No draft values or formulas.
function parseSpreadsheetPosition(item: Record<string, unknown> | SpreadsheetPresenceUpdate): SpreadsheetPresenceUpdate {
  const revision = asNonNegativeInteger(item.revision, "presence.revision");
  if (item.grid === undefined) return { revision };
  const grid = asRecord(item.grid, "presence.grid");
  const range = parseGridRange(grid, "presence.grid");
  if (range.endRow >= 1048576 || range.endColumn >= 16384) throw new Error("协作选区超过工作表边界");
  return { revision, grid: { ...range, sheetId: asNonEmptyString(grid.sheetId, "presence.grid.sheetId"),
    editing: asBoolean(grid.editing, "presence.grid.editing") } };
}

export function parseSpreadsheetPresencePage(value: unknown): SpreadsheetPresencePage {
  const data = asRecord(value, "spreadsheet presence");
  const sessions = new Set<string>();
  const participants = asArray(data.participants, "presence.participants").map((raw, index) => {
    const item = asRecord(raw, `presence.participants[${index}]`);
    const sessionId = asNonEmptyString(item.sessionId, "presence.sessionId");
    assertPresenceSessionId(sessionId);
    if (sessions.has(sessionId)) throw new Error("重复的协作会话");
    sessions.add(sessionId);
    return { sessionId, actorId: asNonEmptyString(item.actorId, "presence.actorId"),
      displayName: asString(item.displayName, "presence.displayName"), ...parseSpreadsheetPosition(item) };
  });
  return { artifactId: asNonEmptyString(data.artifactId, "presence.artifactId"),
    ttlMs: asNonNegativeInteger(data.ttlMs, "presence.ttlMs"), participants };
}

export function parseDocumentPresencePage(value: unknown): DocumentPresencePage {
  const record = asRecord(value, "document presence");
  const participants = asArray(record.participants, "presence.participants").map((value, index) => {
    const item = asRecord(value, `presence.participants[${index}]`);
    const selection = item.selection === undefined || item.selection === null
      ? undefined
      : parseDocumentPresenceSelection(item.selection, `presence.participants[${index}].selection`);
    return {
      sessionId: asString(item.sessionId, `presence.participants[${index}].sessionId`),
      actorId: asString(item.actorId, `presence.participants[${index}].actorId`),
      displayName: asString(item.displayName, `presence.participants[${index}].displayName`),
      revision: asNonNegativeInteger(item.revision, `presence.participants[${index}].revision`),
      ...(item.blockId === undefined || item.blockId === null ? {} : { blockId: asString(item.blockId, `presence.participants[${index}].blockId`) }),
      ...(selection ? { selection } : {}),
    };
  });
  return {
    artifactId: asString(record.artifactId, "presence.artifactId"),
    ttlMs: asNonNegativeInteger(record.ttlMs, "presence.ttlMs"),
    participants,
  };
}

function parseDocumentPresenceSelection(value: unknown, label: string): DocumentPresenceSelection {
  const record = asRecord(value, label);
  return {
    anchor: parseDocumentPresencePoint(record.anchor, `${label}.anchor`),
    focus: parseDocumentPresencePoint(record.focus, `${label}.focus`),
  };
}

function parseDocumentPresencePoint(value: unknown, label: string): DocumentPresencePoint {
  const record = asRecord(value, label);
  return {
    blockId: asString(record.blockId, `${label}.blockId`),
    ...(record.rowId === undefined || record.rowId === null ? {} : { rowId: asString(record.rowId, `${label}.rowId`) }),
    ...(record.cellId === undefined || record.cellId === null ? {} : { cellId: asString(record.cellId, `${label}.cellId`) }),
    offset: asNonNegativeInteger(record.offset, `${label}.offset`),
  };
}

export function parseDocumentReviewPage(value: unknown): DocumentReviewPage {
  const record = asRecord(value, "document reviews");
  return {
    artifactId: asString(record.artifactId, "reviews.artifactId"),
    revision: asNonNegativeInteger(record.revision, "reviews.revision"),
    threads: asArray(record.threads, "reviews.threads").map(parseDocumentReviewThread),
  };
}

export function parseSpreadsheetReviewPage(value: unknown, expectedId: string): SpreadsheetReviewPage {
  return parseCommentPage<SpreadsheetReviewAnchor>(value, expectedId, (point, revision) => {
    const sheetId = asString(point.sheetId, "anchor.sheetId");
    const row = asNonNegativeInteger(point.row, "anchor.row");
    const column = asNonNegativeInteger(point.column, "anchor.column");
    if (Object.keys(point).length !== 5 || !sheetId.trim() || row >= 1048576 || column >= 16384) {
      throw new Error("表格批注地址无效");
    }
    return { version: 1, revision, sheetId, row, column };
  });
}

export function parseSlideReviewPage(value: unknown, expectedId: string): CommentPage<SlideReviewAnchor> {
  return parseCommentPage<SlideReviewAnchor>(value, expectedId, (point, revision) => {
    const slideId = asNonEmptyString(point.slideId, "anchor.slideId");
    const hasObject = "objectId" in point;
    if (Object.keys(point).length !== (hasObject ? 4 : 3)) throw new Error("幻灯片评论位置无效");
    return hasObject
      ? { version: 1, revision, slideId, objectId: asNonEmptyString(point.objectId, "anchor.objectId") }
      : { version: 1, revision, slideId };
  });
}

export function parseTopicReviewPage(value: unknown, expectedId: string): CommentPage<TopicReviewAnchor> {
  return parseCommentPage<TopicReviewAnchor>(value, expectedId, (point, revision) => {
    if (Object.keys(point).length !== 3) throw new Error("导图评论位置无效");
    return { version: 1, revision, topicId: asNonEmptyString(point.topicId, "anchor.topicId") };
  });
}

export function parseWhiteboardReviewPage(value: unknown, expectedId: string): WhiteboardReviewPage {
  return parseCommentPage<WhiteboardReviewAnchor>(value, expectedId, (point, revision) => {
    const x = asFiniteNumber(point.x, "anchor.x");
    const y = asFiniteNumber(point.y, "anchor.y");
    if(point.pdf!==undefined) {
      const pdf=asRecord(point.pdf,"anchor.pdf");
      const {page,style,color,quote}=pdf;
      const rects=asArray(pdf.rects,"anchor.pdf.rects").map((value):PdfRect=>{
        const rect=asArray(value,"pdf.rect").map(v=>asFiniteNumber(v,"pdf.coord"));
        const [left,top,width,height]=rect as PdfRect;
        if(rect.length!==4 || left<0 || top<0 || width<=0 || height<=0 || left+width>1.000001 || top+height>1.000001)throw new Error("PDF 位置无效");
        return [left,top,width,height];
      });
      if(Object.keys(point).length!==5||Object.keys(pdf).length!==5 || typeof page!=="number"||!Number.isInteger(page)||page<1||page>2000||
        (style!=="highlight"&&style!=="underline"&&style!=="strikeout"&&style!=="note")||
        (color!=="yellow"&&color!=="red"&&color!=="green"&&color!=="blue")||
        typeof quote!=="string"||[...quote].length>4096||(style!=="note"&&!quote.trim())||
        !rects.length||rects.length>128||rects[0]![0]!==x||rects[0]![1]!==y)throw new Error("PDF 批注无效");
      return {version:1,revision,x,y,pdf:{page,style,color,quote,rects}};
    }
    if (Object.keys(point).length !== 4 || Math.max(Math.abs(x), Math.abs(y)) > 10_000_000) {
      throw new Error("白板评论坐标无效");
    }
    return { version: 1, revision, x, y };
  });
}

function parseCommentPage<A>(value: unknown, expectedId: string, parse: (point: Record<string, unknown>, revision: number) => A): CommentPage<A> {
  const page = asRecord(value, "reviews");
  if (page.artifactId !== expectedId) throw new Error("评论与当前文件不匹配");
  const revision = asNonNegativeInteger(page.revision, "reviews.revision");
  const viewer = asRecord(page.viewer, "reviews.viewer");
  const ids = new Set<string>();
  const threads = asArray(page.threads, "reviews.threads").map((raw, i): CommentThread<A> => {
    const label = `reviews.threads[${i}]`;
    const record = asRecord(raw, label);
    const thread = parseReviewFields(record, label);
    const point = asRecord(record.anchor, `${label}.anchor`);
    if (thread.artifactId !== expectedId || thread.kind !== "comment" || thread.suggestion ||
        thread.anchorState !== "current" || (thread.state !== "open" && thread.state !== "resolved") ||
        !thread.threadId || ids.has(thread.threadId) || point.version !== 1 || point.revision !== revision ||
        !thread.messages.length || thread.messages.some(m => !m.messageId || !m.body.trim() || !m.authorId) || thread.baseRevision > revision) {
      throw new Error(`${label} 评论无效`);
    }
    ids.add(thread.threadId);
    return { ...thread, kind: "comment", state: thread.state, anchorState: "current", anchor: parse(point, revision) };
  });
  return {
    artifactId: expectedId, revision, threads,
    viewer: { userId: asString(viewer.userId, "viewer.userId"), canComment: asBoolean(viewer.canComment, "viewer.canComment") },
  };
}

function parseDocumentReviewThread(value: unknown, index: number): DocumentReviewThread {
  const label = `reviews.threads[${index}]`;
  const record = asRecord(value, label);
  const anchor = record.anchor === undefined || record.anchor === null ? undefined : parseDocumentReviewAnchor(record.anchor, `${label}.anchor`);
  return { ...parseReviewFields(record, label, anchor), ...(anchor ? { anchor } : {}) };
}

function parseReviewFields(record: Record<string, unknown>, label: string, anchor?: DocumentReviewAnchor): Omit<DocumentReviewThread, "anchor"> {
  const kind = asString(record.kind, `${label}.kind`);
  const state = asString(record.state, `${label}.state`);
  const anchorState = asString(record.anchorState, `${label}.anchorState`);
  if (kind !== "comment" && kind !== "suggestion") throw new Error(`${label}.kind 无效`);
  if (!["open", "resolved", "accepted", "rejected"].includes(state)) throw new Error(`${label}.state 无效`);
  if (!["current", "stale", "detached"].includes(anchorState)) throw new Error(`${label}.anchorState 无效`);
  const suggestion = record.suggestion === undefined || record.suggestion === null ? undefined : parseDocumentSuggestion(record.suggestion, anchor);
  return {
    threadId: asString(record.threadId, `${label}.threadId`),
    artifactId: asString(record.artifactId, `${label}.artifactId`),
    kind,
    state: state as DocumentReviewThread["state"],
    stateVersion: asNonNegativeInteger(record.stateVersion, `${label}.stateVersion`),
    authorId: asString(record.authorId, `${label}.authorId`),
    anchorState: anchorState as DocumentReviewThread["anchorState"],
    baseRevision: asNonNegativeInteger(record.baseRevision, `${label}.baseRevision`),
    quotedText: asString(record.quotedText, `${label}.quotedText`),
    ...(suggestion ? { suggestion } : {}),
    messages: asArray(record.messages, `${label}.messages`).map((message, messageIndex) => {
      const item = asRecord(message, `${label}.messages[${messageIndex}]`);
      return {
        messageId: asString(item.messageId, `${label}.messages[${messageIndex}].messageId`),
        authorId: asString(item.authorId, `${label}.messages[${messageIndex}].authorId`),
        body: asString(item.body, `${label}.messages[${messageIndex}].body`),
        mentions: asArray(item.mentions, `${label}.messages[${messageIndex}].mentions`).map((mention, mentionIndex) => asString(mention, `${label}.messages[${messageIndex}].mentions[${mentionIndex}]`)),
        createdAt: asString(item.createdAt, `${label}.messages[${messageIndex}].createdAt`),
      };
    }),
    createdAt: asString(record.createdAt, `${label}.createdAt`),
    updatedAt: asString(record.updatedAt, `${label}.updatedAt`),
  };
}

export function parseDocumentReviewAnchor(value: unknown, label = "review anchor"): DocumentReviewAnchor {
  const record = asRecord(value, label);
  if (record.version !== 2) throw new Error(`${label}.version 必须为2`);
  const ranges = asArray(record.ranges, `${label}.ranges`);
  if (!ranges.length || ranges.length > 10_000) throw new Error(`${label}.ranges 数量无效`);
  const ids = new Set<string>();
  return {
    version: 2,
    revision: asNonNegativeInteger(record.revision, `${label}.revision`),
    ranges: ranges.map((value, index) => {
      const range = asRecord(value, `${label}.ranges[${index}]`);
      const identifier = (value: unknown, field: string) => {
        const result = asString(value, `${label}.${field}`);
        if (!/^[A-Za-z0-9_.-]{1,128}$/.test(result)) throw new Error(`${label}.${field} 无效`);
        return result;
      };
      const blockId = identifier(range.blockId, "blockId");
      const rowId = range.rowId === undefined ? undefined : identifier(range.rowId, "rowId");
      const cellId = range.cellId === undefined ? undefined : identifier(range.cellId, "cellId");
      if ((rowId === undefined) !== (cellId === undefined)) throw new Error(`${label}.ranges 单元格范围无效`);
      const key = JSON.stringify([blockId, rowId, cellId]);
      if (ids.has(key)) throw new Error(`${label}.ranges 重复目标`);
      ids.add(key);
      const start = asNonNegativeInteger(range.start, `${label}.start`);
      const end = asNonNegativeInteger(range.end, `${label}.end`);
      if (start > end || (index > 0 && start !== 0)) throw new Error(`${label}.ranges 顺序无效`);
      return { blockId, ...(rowId ? { rowId, cellId } : {}), start, end };
    }),
  };
}

function assertPresenceSessionId(value: string): void {
  if (!/^[A-Za-z0-9_-]{1,128}$/.test(value)) throw new Error("presence sessionId 非法");
}

type PresentationProjectionRequest = {
  include?: Array<"nodes" | "notes" | "timeline">;
  cursor?: string;
  limit?: number;
  maxBytes?: number;
};

export interface EventRequest {
  sinceRevision?: number;
  cursor?: string;
  limit?: number;
}

export function parseArtifactAsset(value: unknown): ArtifactAsset {
  const record = asRecord(value, "artifact asset");
  return {
    artifactId: asNonEmptyString(record.artifactId, "artifact asset.artifactId"),
    assetId: asNonEmptyString(record.assetId, "artifact asset.assetId"),
    objectKey: asNonEmptyString(record.objectKey, "artifact asset.objectKey"),
    contentType: asNonEmptyString(record.contentType, "artifact asset.contentType"),
    fileName: asNonEmptyString(record.fileName, "artifact asset.fileName"),
    checksum: asNonEmptyString(record.checksum, "artifact asset.checksum"),
    size: asNonNegativeInteger(record.size, "artifact asset.size"),
    refCount: asNonNegativeInteger(record.refCount, "artifact asset.refCount"),
    createdAt: asNonEmptyString(record.createdAt, "artifact asset.createdAt"),
    updatedAt: asNonEmptyString(record.updatedAt, "artifact asset.updatedAt"),
  };
}

export function parseCapabilityCatalog(value: unknown): CapabilityCatalog {
  const record = asRecord(value, "capability catalog");
  const transport = asRecord(record.transport, "capability catalog.transport");
  const artifacts = asArray(record.artifacts, "capability catalog.artifacts").map((item, index) => {
    const artifact = asRecord(item, `capability catalog.artifacts[${index}]`);
    const features = asRecord(artifact.features, `capability catalog.artifacts[${index}].features`);
    return {
      kind: asArtifactKind(artifact.kind, "capability kind"),
      namespace: asNonEmptyString(artifact.namespace, "capability namespace"),
      features: {
        edit: asCapabilityStatus(features.edit, "capability features.edit"),
        history: asCapabilityStatus(features.history, "capability features.history"),
        projection: asCapabilityStatus(features.projection, "capability features.projection"),
        import: asCapabilityStatus(features.import, "capability features.import"),
        export: asCapabilityStatus(features.export, "capability features.export"),
        assets: asCapabilityStatus(features.assets, "capability features.assets"),
        presence: asCapabilityStatus(features.presence, "capability features.presence"),
      },
      commands: asArray(artifact.commands, "capability commands").map((command, commandIndex) => {
        const item = asRecord(command, `capability command[${commandIndex}]`);
        return {
          typeId: asNonEmptyString(item.typeId, "capability command.typeId"),
          scope: asNonEmptyString(item.scope, "capability command.scope"),
          requiresRevision: asBoolean(item.requiresRevision, "capability command.requiresRevision"),
          supportsIdempotency: asBoolean(item.supportsIdempotency, "capability command.supportsIdempotency"),
        };
      }),
    };
  });
  return {
    protocolVersion: asPositiveInteger(record.protocolVersion, "capability catalog.protocolVersion"),
    contractVersion: asPositiveInteger(record.contractVersion, "capability catalog.contractVersion"),
    transport: {
      snapshotEndpoint: asNonEmptyString(transport.snapshotEndpoint, "transport.snapshotEndpoint"),
      transactionEndpoint: asNonEmptyString(transport.transactionEndpoint, "transport.transactionEndpoint"),
      revisionHeader: asNonEmptyString(transport.revisionHeader, "transport.revisionHeader"),
      idempotencyHeader: asNonEmptyString(transport.idempotencyHeader, "transport.idempotencyHeader"),
    },
    artifacts,
  };
}

export function parseProjectionEnvelope<T = unknown>(value: unknown, expectedProjection?: ProjectionKind): ProjectionEnvelope<T> {
  const record = asRecord(value, "projection envelope");
  const projection = asProjectionKind(record.projection, "projection envelope.projection");
  if (expectedProjection && projection !== expectedProjection) throw new Error("projection 类型与请求不一致");
  return {
    protocolVersion: asPositiveInteger(record.protocolVersion, "projection.protocolVersion"),
    contractVersion: asPositiveInteger(record.contractVersion, "projection.contractVersion"),
    artifactId: asNonEmptyString(record.artifactId, "projection.artifactId"),
    revision: asNonNegativeInteger(record.revision, "projection.revision"),
    projection,
    data: asRecord(record.data, "projection.data") as T,
    ...(record.cursor === undefined ? {} : { cursor: asString(record.cursor, "projection.cursor") }),
    ...(record.nextCursor === undefined ? {} : { nextCursor: asString(record.nextCursor, "projection.nextCursor") }),
    truncated: asBoolean(record.truncated, "projection.truncated"),
  };
}

export function parseDocumentPrintProjection(value: unknown): DocumentPrintProjection {
  const record = asRecord(value, "documentPrint.data");
  const sections = asArray(record.sections, "documentPrint.data.sections").map((value, index) => {
    const section = asRecord(value, `documentPrint.data.sections[${index}]`);
    const sectionId = section.sectionId === null ? null : asNonEmptyString(section.sectionId, `documentPrint.data.sections[${index}].sectionId`);
    const rootBlockIds = asArray(section.rootBlockIds, `documentPrint.data.sections[${index}].rootBlockIds`).map((id, blockIndex) =>
      asNonEmptyString(id, `documentPrint.data.sections[${index}].rootBlockIds[${blockIndex}]`),
    );
    const nullableRecord = <T>(field: unknown, name: string): T | null => field === null ? null : asRecord(field, name) as T;
    return {
      sectionId,
      rootBlockIds,
      ...(section.breakType == null ? {} : {breakType:parseSectionBreak(section.breakType)}),
      ...(section.appearance == null ? {} : { appearance: parsePageAppearance(section.appearance) }),
      pageSetup: nullableRecord<ArtifactPageSetup>(section.pageSetup, `documentPrint.data.sections[${index}].pageSetup`),
      header: nullableRecord<DocumentHeaderFooter>(section.header, `documentPrint.data.sections[${index}].header`),
      footer: nullableRecord<DocumentHeaderFooter>(section.footer, `documentPrint.data.sections[${index}].footer`),
      pageNumbering: nullableRecord<DocumentPageNumbering>(section.pageNumbering, `documentPrint.data.sections[${index}].pageNumbering`),
    };
  });
  const parseNotes = (value: unknown, name: string): DocumentNote[] => asArray(value, name).map((item, index) => {
    const note = asRecord(item, `${name}[${index}]`);
    const anchor = asRecord(note.anchor, `${name}[${index}].anchor`);
    asNonEmptyString(note.id, `${name}[${index}].id`);
    asNonEmptyString(anchor.blockId, `${name}[${index}].anchor.blockId`);
    asNonNegativeInteger(anchor.start, `${name}[${index}].anchor.start`);
    asNonNegativeInteger(anchor.end, `${name}[${index}].anchor.end`);
    asArray(note.content, `${name}[${index}].content`);
    return item as DocumentNote;
  });
  return {
    revision: asNonNegativeInteger(record.revision, "documentPrint.data.revision"),
    sections,
    footnotes: parseNotes(record.footnotes, "documentPrint.data.footnotes"),
    endnotes: parseNotes(record.endnotes, "documentPrint.data.endnotes"),
    generatedReferences: asArray(record.generatedReferences, "documentPrint.data.generatedReferences").map((value, index) => {
      const name = `documentPrint.data.generatedReferences[${index}]`, item = asRecord(value, name);
      if (item.placement !== "before" && item.placement !== "after") throw new Error(`${name}.placement 无效`);
      if (typeof item.valid !== "boolean" || typeof item.text !== "string") throw new Error(`${name} 内容无效`);
      return { referenceId: asNonEmptyString(item.referenceId, `${name}.referenceId`), blockId: asNonEmptyString(item.blockId, `${name}.blockId`), targetBlockId: item.targetBlockId === null ? null : asNonEmptyString(item.targetBlockId, `${name}.targetBlockId`), text: item.text, placement: item.placement, valid: item.valid };
    }),
  };
}

export function parseMindmapProjection(value: unknown): MindmapProjection {
  const record = asRecord(value, "mindmap projection data");
  const theme = record.theme;
  if (theme !== "light" && theme !== "dark" && theme !== "highContrast") {
    throw new Error("mindmap projection theme 无效");
  }
  const layout = asRecord(record.layout, "mindmap projection layout");
  const edges = asRecord(record.edges, "mindmap projection edges");
  const advanced = asRecord(record.advanced, "mindmap projection advanced");
  const point = (value: unknown, name: string) => {
    const item = asRecord(value, name);
    return { x: asFiniteNumber(item.x, `${name}.x`), y: asFiniteNumber(item.y, `${name}.y`) };
  };
  return {
    theme,
    layout: {
      width: asFiniteNumber(layout.width, "mindmap layout.width"),
      height: asFiniteNumber(layout.height, "mindmap layout.height"),
      nodes: asArray(layout.nodes, "mindmap layout.nodes").map((raw, index) => {
        const node = asRecord(raw, `mindmap layout.nodes[${index}]`);
        return {
          id: asNonEmptyString(node.id, `mindmap layout.nodes[${index}].id`),
          depth: asNonNegativeInteger(node.depth, `mindmap layout.nodes[${index}].depth`),
          x: asFiniteNumber(node.x, `mindmap layout.nodes[${index}].x`),
          y: asFiniteNumber(node.y, `mindmap layout.nodes[${index}].y`),
          width: asFiniteNumber(node.width, `mindmap layout.nodes[${index}].width`),
          height: asFiniteNumber(node.height, `mindmap layout.nodes[${index}].height`),
        };
      }),
    },
    edges: {
      routes: asArray(edges.routes, "mindmap edges.routes").map((raw, index) => {
        const route = asRecord(raw, `mindmap edges.routes[${index}]`);
        const edgeId = route.edgeId;
        if (edgeId !== null && edgeId !== undefined && typeof edgeId !== "string") {
          throw new Error(`mindmap edges.routes[${index}].edgeId 无效`);
        }
        return {
          edgeId: edgeId ?? null,
          parentId: asNonEmptyString(route.parentId, `mindmap edges.routes[${index}].parentId`),
          childId: asNonEmptyString(route.childId, `mindmap edges.routes[${index}].childId`),
          points: asArray(route.points, `mindmap edges.routes[${index}].points`).map((point, pointIndex) => {
            const value = asRecord(point, `mindmap edges.routes[${index}].points[${pointIndex}]`);
            return { x: asFiniteNumber(value.x, "mindmap point.x"), y: asFiniteNumber(value.y, "mindmap point.y") };
          }),
        };
      }),
    },
    advanced: {
      summaries: asArray(advanced.summaries, "mindmap advanced.summaries").map((raw, index) => {
        const summary = asRecord(raw, `mindmap advanced.summaries[${index}]`);
        return {
          summaryId: asNonEmptyString(summary.summaryId, `mindmap advanced.summaries[${index}].summaryId`),
          nodeIds: asNonEmptyStringArray(summary.nodeIds, `mindmap advanced.summaries[${index}].nodeIds`),
          points: asArray(summary.points, `mindmap advanced.summaries[${index}].points`).map((item, pointIndex) => point(item, `mindmap advanced.summaries[${index}].points[${pointIndex}]`)),
          labelAnchor: point(summary.labelAnchor, `mindmap advanced.summaries[${index}].labelAnchor`),
        };
      }),
      boundaries: asArray(advanced.boundaries, "mindmap advanced.boundaries").map((raw, index) => {
        const boundary = asRecord(raw, `mindmap advanced.boundaries[${index}]`);
        const rect = asRecord(boundary.rect, `mindmap advanced.boundaries[${index}].rect`);
        return {
          boundaryId: asNonEmptyString(boundary.boundaryId, `mindmap advanced.boundaries[${index}].boundaryId`),
          nodeIds: asNonEmptyStringArray(boundary.nodeIds, `mindmap advanced.boundaries[${index}].nodeIds`),
          rect: { x: asFiniteNumber(rect.x, "mindmap boundary rect.x"), y: asFiniteNumber(rect.y, "mindmap boundary rect.y"), width: asFiniteNumber(rect.width, "mindmap boundary rect.width"), height: asFiniteNumber(rect.height, "mindmap boundary rect.height") },
          labelAnchor: point(boundary.labelAnchor, `mindmap advanced.boundaries[${index}].labelAnchor`),
        };
      }),
      formulas: asArray(advanced.formulas, "mindmap advanced.formulas").map((raw, index) => {
        const formula = asRecord(raw, `mindmap advanced.formulas[${index}]`);
        return { formulaId: asNonEmptyString(formula.formulaId, `mindmap advanced.formulas[${index}].formulaId`), nodeId: asNonEmptyString(formula.nodeId, `mindmap advanced.formulas[${index}].nodeId`), anchor: point(formula.anchor, `mindmap advanced.formulas[${index}].anchor`) };
      }),
    },
  };
}

export function parseSpreadsheetGridProjection(value: unknown): SpreadsheetGridProjection {
  const record = asRecord(value, "spreadsheet projection data");
  const sheetId = asNonEmptyString(record.sheetId, "spreadsheet data.sheetId");
  const startRow = asNonNegativeInteger(record.startRow, "spreadsheet data.startRow");
  const endRow = asNonNegativeInteger(record.endRow, "spreadsheet data.endRow");
  const startColumn = asNonNegativeInteger(record.startColumn, "spreadsheet data.startColumn");
  const endColumn = asNonNegativeInteger(record.endColumn, "spreadsheet data.endColumn");
  if (startRow >= endRow || startColumn >= endColumn) {
    throw new Error("spreadsheet data 窗口必须是半开区间 [start, end)");
  }
  const cells = asArray(record.cells, "spreadsheet data.cells").map((raw, index) => {
    const cell = asRecord(raw, `spreadsheet data.cells[${index}]`);
    const address = asRecord(cell.address, `spreadsheet data.cells[${index}].address`);
    const row = asNonNegativeInteger(address.row, `spreadsheet data.cells[${index}].address.row`);
    const column = asNonNegativeInteger(address.column, `spreadsheet data.cells[${index}].address.column`);
    if (address.sheetId !== sheetId) throw new Error(`spreadsheet data.cells[${index}] sheetId 不一致`);
    const anchor = cell.spillAnchor === undefined ? undefined : asRecord(cell.spillAnchor,"spreadsheet spillAnchor");
    const spillAnchor = anchor && { row: asNonNegativeInteger(anchor.row,"spillAnchor.row"), column: asNonNegativeInteger(anchor.column,"spillAnchor.column") };
    if (spillAnchor && (spillAnchor.row > row || spillAnchor.column > column ||
        (spillAnchor.row === row && spillAnchor.column === column))) {
      throw new Error("无效的展开区域起点");
    }
    return {
      address: { sheetId, row, column },
      ...(spillAnchor && { spillAnchor }),
      ...(cell.value === undefined || cell.value === null ? {} : { value: cell.value }),
      ...(cell.formula === undefined || cell.formula === null ? {} : { formula: asString(cell.formula, `spreadsheet data.cells[${index}].formula`) }),
      attrs: cell.attrs === undefined || cell.attrs === null ? {} : parseCellAttributes(cell.attrs, `spreadsheet data.cells[${index}].attrs`),
      ...(cell.style === undefined || cell.style === null ? {} : { style: parseCellStyle(cell.style, `spreadsheet data.cells[${index}].style`) }),
    };
  });
  if (cells.length !== record.cellCount) throw new Error("spreadsheet data.cellCount 与 cells 数量不一致");
  const sparse = asBoolean(record.sparse, "spreadsheet data.sparse");
  const valuesRecord = asRecord(record.values, "spreadsheet data.values");
  const values: Record<string, SpreadsheetCalculatedValue> = {};
  for (const [key, raw] of Object.entries(valuesRecord)) {
    values[key] = parseSpreadsheetCalculatedValue(raw, `spreadsheet data.values["${key}"]`);
  }
  const validationWarnings: Record<string,string> = {};
  if (record.validationWarnings !== undefined) {
    for (const [key, message] of Object.entries(asRecord(record.validationWarnings,"spreadsheet data.validationWarnings"))) {
      if (!/^\d+:\d+$/.test(key)) throw Error("validationWarnings 单元格位置无效");
      validationWarnings[key] = asString(message, "spreadsheet data.validationWarnings." + key);
    }
  }
  const conditionalColors: NonNullable<SpreadsheetGridProjection["conditionalColors"]> = {};
  for (const [key,raw] of Object.entries(asRecord(record.conditionalColors ?? {}, "conditionalColors"))) {
    const [r,c] = key.split(":").map(Number);
    if (!/^(0|[1-9]\d*):(0|[1-9]\d*)$/.test(key) || r<startRow || r>=endRow || c<startColumn || c>=endColumn)
      throw new Error("条件颜色超出投影窗口");
    const style = asRecord(raw, "conditionalColors." + key);
    const color = (v: unknown) => v === null ? null : asString(v,"conditionalColors." + key);
    conditionalColors[key] = { fillColor:color(style.fillColor), fontColor:color(style.fontColor),
      ...(style.icon===undefined?{}:{icon:parseConditionalIcon(style.icon)}) };
  }
  const conditionalStyles: Record<string, string[]> = {};
  const visual = (field: string, icons = false): Record<string, number> => {
    const entries = asRecord(record[field] ?? {}, field);
    return Object.fromEntries(Object.entries(entries).map(([key, raw]) => {
      const n = asFiniteNumber(raw, field + "." + key);
      if (n < 0 || (icons ? n > 4 || !Number.isInteger(n) : n > 1)) throw new Error(field + " 超出范围");
      return [key, n];
    }));
  };
  const conditionalScaleRatios = visual("conditionalScaleRatios");
  const conditionalBars = visual("conditionalBars");
  const conditionalIcons = visual("conditionalIcons", true);
  if (record.conditionalStyles !== undefined && record.conditionalStyles !== null) {
    const stylesRecord = asRecord(record.conditionalStyles, "spreadsheet data.conditionalStyles");
    for (const [key, raw] of Object.entries(stylesRecord)) {
      conditionalStyles[key] = asArray(raw, `spreadsheet data.conditionalStyles["${key}"]`).map(
        (entry, index) => asString(entry, `spreadsheet data.conditionalStyles["${key}"][${index}]`),
      );
    }
  }
  const filteredOutRows = record.filteredOutRows === undefined || record.filteredOutRows === null
    ? []
    : asArray(record.filteredOutRows, "spreadsheet data.filteredOutRows").map(
        (entry, index) => asNonNegativeInteger(entry, `spreadsheet data.filteredOutRows[${index}]`),
      );
  let spillExtent: SpreadsheetGridProjection["spillExtent"];
  if (record.spillExtent !== undefined) {
    const extent = asRecord(record.spillExtent, "spreadsheet data.spillExtent");
    const rows = asNonNegativeInteger(extent.rows, "spillExtent.rows");
    const columns = asNonNegativeInteger(extent.columns, "spillExtent.columns");
    if (!rows || rows > 1048576 || !columns || columns > 16384) throw new Error("跨文件引用区域越界");
    spillExtent = { rows, columns };
  }
  return { sheetId, startRow, endRow, startColumn, endColumn, cells, cellCount: record.cellCount, sparse, values, conditionalStyles, conditionalColors, conditionalScaleRatios, conditionalBars, conditionalIcons, validationWarnings, filteredOutRows,
    ...(spillExtent && { spillExtent }) };
}

function parseSpreadsheetCalculatedValue(value: unknown, name: string): SpreadsheetCalculatedValue {
  const record = asRecord(value, name);
  switch (record.type) {
    case "blank":
      return { type: "blank" };
    case "number":
      return { type: "number", value: asFiniteNumber(record.value, `${name}.value`) };
    case "text":
      return { type: "text", value: asString(record.value, `${name}.value`) };
    case "bool":
      return { type: "bool", value: asBoolean(record.value, `${name}.value`) };
    case "error": {
      const detail = asRecord(record.value, `${name}.value`);
      return { type: "error", value: { code: asString(detail.code, `${name}.value.code`), message: asString(detail.message, `${name}.value.message`) } };
    }
    default:
      throw new Error(`${name} 类型无效：${String(record.type)}`);
  }
}

export function parsePresentationDeckProjection(value: unknown): PresentationDeckProjection {
  const record = asRecord(value, "presentation.data");
  const pageSpec = asRecord(record.pageSpec, "presentation.data.pageSpec");
  const width = asFinitePositiveNumber(pageSpec.width, "presentation.data.pageSpec.width");
  const height = asFinitePositiveNumber(pageSpec.height, "presentation.data.pageSpec.height");
  const unit = pageSpec.unit;
  if (unit !== "emu" && unit !== "point") throw new Error("presentation.data.pageSpec.unit 无效");
  const masters = asArray(record.masters, "presentation.data.masters").map((value, index) => {
    const master = asRecord(value, `presentation.data.masters[${index}]`);
    const entity = parsePresentationV5Master(master.master);
    const id = asNonEmptyString(master.id, `presentation.data.masters[${index}].id`);
    if (entity.id !== id) throw new Error(`presentation.data.masters[${index}].master.id 不一致`);
    return {
      id,
      name: asString(master.name, `presentation.data.masters[${index}].name`),
      placeholderCount: asNonNegativeInteger(master.placeholderCount, `presentation.data.masters[${index}].placeholderCount`),
      master: entity,
    };
  });
  const masterIds = new Set(masters.map((master) => master.id));
  const layouts = asArray(record.layouts, "presentation.data.layouts").map((value, index) => {
    const layout = asRecord(value, `presentation.data.layouts[${index}]`);
    const masterId = asNonEmptyString(layout.masterId, `presentation.data.layouts[${index}].masterId`);
    if (!masterIds.has(masterId)) throw new Error(`presentation.data.layouts[${index}] 引用不存在 master`);
    const entity = parsePresentationV5Layout(layout.layout, masters.map((master) => master.master));
    const id = asNonEmptyString(layout.id, `presentation.data.layouts[${index}].id`);
    if (entity.id !== id || entity.masterId !== masterId) throw new Error(`presentation.data.layouts[${index}].layout 标识不一致`);
    return {
      id,
      masterId,
      name: asString(layout.name, `presentation.data.layouts[${index}].name`),
      placeholderCount: asNonNegativeInteger(layout.placeholderCount, `presentation.data.layouts[${index}].placeholderCount`),
      layout: entity,
    };
  });
  if (masters.length !== asNonNegativeInteger(record.masterCount, "presentation.data.masterCount")) {
    throw new Error("presentation.data.masterCount 与 masters 不一致");
  }
  if (layouts.length !== asNonNegativeInteger(record.layoutCount, "presentation.data.layoutCount")) {
    throw new Error("presentation.data.layoutCount 与 layouts 不一致");
  }
  return {
    pageSpec: { width, height, unit, ...(pageSpec.safeArea === undefined ? {} : { safeArea: pageSpec.safeArea }) },
    themeId: asNonEmptyString(record.themeId, "presentation.data.themeId"),
    themeName: asString(record.themeName, "presentation.data.themeName"),
    slideCount: asNonNegativeInteger(record.slideCount, "presentation.data.slideCount"),
    masterCount: masters.length,
    layoutCount: layouts.length,
    assetCount: asNonNegativeInteger(record.assetCount, "presentation.data.assetCount"),
    masters,
    layouts,
  };
}

export function parsePresentationOutline(value: unknown): { items: PresentationSlideOutlineItem[] } {
  const record = asRecord(value, "presentation outline.data");
  return {
    items: asArray(record.items, "presentation outline.data.items").map((item, index) => {
      const slide = asRecord(item, `presentation outline.data.items[${index}]`);
      return {
        slideId: asNonEmptyString(slide.slideId, "presentation slide.slideId"),
        orderKey: asNonEmptyString(slide.orderKey, "presentation slide.orderKey"),
        name: asString(slide.name, "presentation slide.name"),
        layoutId: nullableString(slide.layoutId, "presentation slide.layoutId"),
        nodeCount: asNonNegativeInteger(slide.nodeCount, "presentation slide.nodeCount"),
        timelineEntryCount: asNonNegativeInteger(slide.timelineEntryCount, "presentation slide.timelineEntryCount"),
        hasNotes: asBoolean(slide.hasNotes, "presentation slide.hasNotes"),
      };
    }),
  };
}

export function parsePresentationSlideProjection(value: unknown): PresentationSlideProjection {
  const record = asRecord(value, "presentation slide.data");
  const assetIds = record.assetIds === undefined ? undefined : asNonEmptyStringArray(record.assetIds, "presentation slide.assetIds");
  const rawNodes = record.nodes === undefined ? undefined : asArray(record.nodes, "presentation slide.nodes");
  if (rawNodes && !assetIds) throw new Error("presentation slide.nodes 必须同时提供 assetIds");
  const slideNodeIds = rawNodes?.map((node, index) => {
    const candidate = asRecord(node, `presentation slide.nodes[${index}]`);
    return asNonEmptyString(candidate.id, `presentation slide.nodes[${index}].id`);
  }) ?? [];
  const result: PresentationSlideProjection = {
    slideId: asNonEmptyString(record.slideId, "presentation slide.slideId"),
    orderKey: asNonEmptyString(record.orderKey, "presentation slide.orderKey"),
    name: asString(record.name, "presentation slide.name"),
    layoutId: nullableString(record.layoutId, "presentation slide.layoutId"),
    background: record.background,
  };
  if (record.transition !== undefined) result.transition = record.transition === null ? null : parsePresentationTransition(record.transition, "presentation slide.transition");
  if (record.notes !== undefined) result.notes = nullableString(record.notes, "presentation slide.notes");
  if (rawNodes && assetIds) {
    result.assetIds = assetIds;
    result.nodes = rawNodes.map((node) => parsePresentationV5ProjectedNode(node, { assetIds, slideNodeIds }));
  }
  if (record.timeline !== undefined) result.timeline = parsePresentationTimeline(record.timeline, "presentation slide.timeline", slideNodeIds);
  return result;
}

function parsePresentationTransition(value: unknown, name: string): PresentationV5SlideTransition {
  const record = asRecord(value, name);
  const kind = record.kind;
  if (kind !== "none" && kind !== "fade" && kind !== "push" && kind !== "wipe") throw new Error(`${name}.kind 无效`);
  return { kind, durationMs: asNonNegativeInteger(record.durationMs, `${name}.durationMs`) };
}

export function parsePresentationNodeProjection(value: unknown): PresentationNodeProjection {
  const record = asRecord(value, "presentation node.data");
  const assetIds = asNonEmptyStringArray(record.assetIds, "presentation node.assetIds");
  const slideNodeIds = asNonEmptyStringArray(record.slideNodeIds, "presentation node.slideNodeIds");
  const node = parsePresentationV5ProjectedNode(record.node, { assetIds, slideNodeIds });
  if (!slideNodeIds.includes(node.id)) throw new Error("presentation node.node 必须属于 slideNodeIds");
  const childNodeIds = asNonEmptyStringArray(record.childNodeIds, "presentation node.childNodeIds");
  if (childNodeIds.some((id) => !slideNodeIds.includes(id))) {
    throw new Error("presentation node.childNodeIds 引用不存在 slide node");
  }
  return {
    slideId: asNonEmptyString(record.slideId, "presentation node.slideId"),
    node,
    childNodeIds,
    assetIds,
    slideNodeIds,
  };
}

function parsePresentationTimeline(value: unknown, name: string, nodeIds: string[]): PresentationV5Slide["timeline"] {
  const timeline = asRecord(value, name);
  const entries = asArray(timeline.entries, `${name}.entries`).map((entry, index) => {
    const item = asRecord(entry, `${name}.entries[${index}]`);
    const targetNodeId = asNonEmptyString(item.targetNodeId, `${name}.entries[${index}].targetNodeId`);
    if (!nodeIds.includes(targetNodeId)) throw new Error(`${name}.entries[${index}] 引用不存在 node`);
    const trigger = item.trigger;
    if (trigger !== "onClick" && trigger !== "withPrevious" && trigger !== "afterPrevious") throw new Error(`${name}.entries[${index}].trigger 无效`);
    const preset = item.preset;
    if (preset !== "appear" && preset !== "fade" && preset !== "flyIn" && preset !== "wipe") throw new Error(`${name}.entries[${index}].preset 无效`);
    return {
      id: asNonEmptyString(item.id, `${name}.entries[${index}].id`),
      targetNodeId,
      trigger: trigger as PresentationV5TimelineEntry["trigger"],
      preset: preset as PresentationV5TimelineEntry["preset"],
      durationMs: asNonNegativeInteger(item.durationMs, `${name}.entries[${index}].durationMs`),
      delayMs: asNonNegativeInteger(item.delayMs, `${name}.entries[${index}].delayMs`),
      orderKey: asNonEmptyString(item.orderKey, `${name}.entries[${index}].orderKey`),
    };
  });
  return { entries };
}

/** Parse the stable list projection shared by outline and block-reference routes. */
export function parseProjectionItems(value: unknown, name = "projection.data"): { items: ProjectionItem[] } {
  const record = asRecord(value, name);
  return {
    items: asArray(record.items, `${name}.items`).map((item, index) => parseProjectionItem(item, `${name}.items[${index}]`)),
  };
}

/** Parse the block route with content/payload/citation fields preserved. */
export function parseBlockProjectionItems(value: unknown, name = "projection.data"): { items: BlockProjectionItem[] } {
  const record = asRecord(value, name);
  return {
    items: asArray(record.items, `${name}.items`).map((item, index) =>
      parseProjectionItem(item, `${name}.items[${index}]`),
    ),
  };
}

/** Parse one block projection without exposing a writable DocumentModel. */
export function parseProjectionItem(value: unknown, name = "projection.item"): BlockProjectionItem {
  const record = asRecord(value, name);
  const children = asArray(record.children, `${name}.children`).map((child, index) => {
    const childRecord = asRecord(child, `${name}.children[${index}]`);
    return {
      blockId: asNonEmptyString(childRecord.blockId, `${name}.children[${index}].blockId`),
      kind: asNonEmptyString(childRecord.kind, `${name}.children[${index}].kind`),
    };
  });
  const item: BlockProjectionItem = {
    blockId: asNonEmptyString(record.blockId, `${name}.blockId`),
    kind: asNonEmptyString(record.kind, `${name}.kind`),
    parentId: record.parentId === null ? null : asNonEmptyString(record.parentId, `${name}.parentId`),
    order: asNonNegativeInteger(record.order, `${name}.order`),
    children,
  };
  if (record.content !== undefined) item.content = record.content;
  if (record.payload !== undefined) item.payload = record.payload;
  if (record.outlineLevel !== undefined) {
    item.outlineLevel = asPositiveInteger(record.outlineLevel, name + ".outlineLevel");
    if (item.outlineLevel > 9) throw new Error(name + ".outlineLevel 无效");
  }
  if (record.headingPath !== undefined) item.headingPath = asStringArray(record.headingPath, `${name}.headingPath`);
  if (record.sourceRef !== undefined) item.sourceRef = parseSourceRef(record.sourceRef, `${name}.sourceRef`);
  if (record.refs !== undefined) {
    item.refs = asArray(record.refs, `${name}.refs`).map((ref, index) => parseCitationRef(ref, `${name}.refs[${index}]`));
  }
  return item;
}

function parseSourceRef(value: unknown, name: string): { artifactId: string; blockId: string } {
  const record = asRecord(value, name);
  return {
    artifactId: asNonEmptyString(record.artifactId, `${name}.artifactId`),
    blockId: asNonEmptyString(record.blockId, `${name}.blockId`),
  };
}

function parseCitationRef(value: unknown, name: string): CitationRef {
  const record = asRecord(value, name);
  const range = asRecord(record.textRange, `${name}.textRange`);
  const start = asNonNegativeInteger(range.start, `${name}.textRange.start`);
  const end = asNonNegativeInteger(range.end, `${name}.textRange.end`);
  if (end < start) throw new Error(`${name}.textRange.end 必须不小于 start`);
  return {
    artifactId: asNonEmptyString(record.artifactId, `${name}.artifactId`),
    blockId: asNonEmptyString(record.blockId, `${name}.blockId`),
    revision: asNonNegativeInteger(record.revision, `${name}.revision`),
    textRange: { start, end },
    headingPath: asStringArray(record.headingPath, `${name}.headingPath`),
    ...(record.sourceUrl === undefined ? {} : { sourceUrl: asString(record.sourceUrl, `${name}.sourceUrl`) }),
  };
}

export function parseEventPage(value: unknown): EventPage {
  const record = asRecord(value, "event page");
  const events = asArray(record.events, "event page.events").map((event, index) => {
    const item = asRecord(event, `event page.events[${index}]`);
    return {
      eventId: asNonEmptyString(item.eventId, "event.eventId"),
      artifactId: asNonEmptyString(item.artifactId, "event.artifactId"),
      transactionId: asNonEmptyString(item.transactionId, "event.transactionId"),
      revision: asNonNegativeInteger(item.revision, "event.revision"),
      typeId: asNonEmptyString(item.typeId, "event.typeId"),
      payload: item.payload,
    };
  });
  return {
    artifactId: asNonEmptyString(record.artifactId, "event page.artifactId"),
    revision: asNonNegativeInteger(record.revision, "event page.revision"),
    events,
    ...(record.nextCursor === undefined ? {} : { nextCursor: asString(record.nextCursor, "event page.nextCursor") }),
  };
}

export function parseArtifactTransactionResult(value: unknown): ArtifactTransactionResult {
  const record = asRecord(value, "artifact transaction result");
  return {
    ...parseCommitResult(value),
    canUndo: asBoolean(record.canUndo, "artifact transaction result.canUndo"),
    canRedo: asBoolean(record.canRedo, "artifact transaction result.canRedo"),
  };
}

export function parseArtifactTransactionHistoryState(value: unknown): ArtifactTransactionHistoryState {
  const record = asRecord(value, "artifact history state");
  return {
    canUndo: asBoolean(record.canUndo, "artifact history state.canUndo"),
    canRedo: asBoolean(record.canRedo, "artifact history state.canRedo"),
  };
}

export function parseApiError(value: unknown): ApiErrorEnvelope {
  const record = asRecord(value, "api error");
  return {
    error: asString(record.error, "api error.error"),
    code: asNonEmptyString(record.code, "api error.code"),
    requestId: asNonEmptyString(record.requestId, "api error.requestId"),
    retryable: asBoolean(record.retryable, "api error.retryable"),
    ...(record.details === undefined ? {} : { details: asRecord(record.details, "api error.details") }),
  };
}

export function parseArtifactMeta(value: unknown, name = "artifact meta"): ArtifactMeta {
  const record = asRecord(value, name);
  return {
    id: asNonEmptyString(record.id, `${name}.id`),
    kind: asArtifactKind(record.kind, `${name}.kind`),
    title: asString(record.title, `${name}.title`),
    ownerId: asNonEmptyString(record.ownerId, `${name}.ownerId`),
    size: asNonNegativeInteger(record.size, `${name}.size`),
    version: asNonNegativeInteger(record.version, `${name}.version`),
    starred: asBoolean(record.starred, `${name}.starred`),
    createdAt: asString(record.createdAt, `${name}.createdAt`),
    updatedAt: asString(record.updatedAt, `${name}.updatedAt`),
  };
}

function asRecord(value: unknown, name: string): Record<string, unknown> {
  if (typeof value !== "object" || value === null || Array.isArray(value)) throw new Error(`${name} 必须是对象`);
  return value as Record<string, unknown>;
}
function asArray(value: unknown, name: string): unknown[] {
  if (!Array.isArray(value)) throw new Error(`${name} 必须是数组`);
  return value;
}
function asStringArray(value: unknown, name: string): string[] {
  return asArray(value, name).map((item, index) => asString(item, `${name}[${index}]`));
}
function asString(value: unknown, name: string): string {
  if (typeof value !== "string") throw new Error(`${name} 必须是字符串`);
  return value;
}
function nullableString(value: unknown, name: string): string | null {
  return value === null ? null : asString(value, name);
}
function asNonEmptyString(value: unknown, name: string): string {
  const result = asString(value, name);
  if (!result.trim()) throw new Error(`${name} 不能为空`);
  return result;
}
function asNonEmptyStringArray(value: unknown, name: string): string[] {
  return asArray(value, name).map((item, index) => asNonEmptyString(item, `${name}[${index}]`));
}
function asNonNegativeInteger(value: unknown, name: string): number {
  if (typeof value !== "number" || !Number.isSafeInteger(value) || value < 0) throw new Error(`${name} 必须是非负整数`);
  return value;
}
function asFinitePositiveNumber(value: unknown, name: string): number {
  if (typeof value !== "number" || !Number.isFinite(value) || value <= 0) throw new Error(`${name} 必须是正有限数`);
  return value;
}
function asFiniteNumber(value: unknown, name: string): number {
  if (typeof value !== "number" || !Number.isFinite(value)) throw new Error(`${name} 必须是有限数`);
  return value;
}
function asPositiveInteger(value: unknown, name: string): number {
  const result = asNonNegativeInteger(value, name);
  if (result < 1) throw new Error(`${name} 必须是正整数`);
  return result;
}
function asBoolean(value: unknown, name: string): boolean {
  if (typeof value !== "boolean") throw new Error(`${name} 必须是布尔值`);
  return value;
}
function asArtifactKind(value: unknown, name: string): ArtifactKind {
  if (value === "document" || value === "spreadsheet" || value === "presentation" || value === "mindmap" || value === "whiteboard") return value;
  throw new Error(`${name} 类型无效`);
}
function asCapabilityStatus(value: unknown, name: string): CapabilityStatus {
  if (value === "stable" || value === "preview" || value === "planned" || value === "unsupported") return value;
  throw new Error(`${name} 无效`);
}
function asProjectionKind(value: unknown, name: string): ProjectionKind {
  if (
    value === "outline" || value === "tableOfContents" || value === "documentPrint" || value === "block" || value === "presentation" ||
    value === "presentationOutline" || value === "presentationSlide" ||
    value === "presentationNode" || value === "mindmap" ||
    value === "whiteboard" || value === "spreadsheet"
  ) return value;
  throw new Error(`${name} 无效`);
}

// Keep these imports in this boundary module so generated API consumers can
// use one package entry point without re-exporting engine internals.
export type { ArtifactCommandEnvelope, CommitResult, DocumentBlock, SnapshotEnvelope };

export type SharingScope = { id: string; name: string; parentId?: string; role: "viewer" | "editor" | null };
export interface SharingDirectory {
  organization: SharingScope | null;
  departments: SharingScope[];
  members: { userId: string; displayName: string; departmentId: string | null }[];
}
export interface ScopeUpdate {
  organizationId: string;
  departmentId: string;
  expectedRole: "none" | "viewer" | "editor";
  role: "none" | "viewer" | "editor";
}

export function parseSharingDirectory(value: unknown): SharingDirectory {
  const data = asRecord(value, "sharing directory");
  const field = (value: unknown, label: string) => {
    const text = asNonEmptyString(value, label);
    if (!text.trim() || text.trim() !== text || text.length > 128) throw new Error("无效的组织目录字段");
    return text;
  };
  const itemParent = (value: unknown) => {
    const parent = asRecord(value, "scope").parentId;
    return parent === undefined ? {} : { parentId: field(parent, "parentId") };
  };
  const scope = (value: unknown): SharingScope => {
    const { id, name, role } = asRecord(value, "scope");
    if (role !== null && role !== "editor" && role !== "viewer") throw new Error("组织授权角色无效");
    return { id: field(id, "scope.id"), name: field(name, "scope.name"), role,
      ...(itemParent(value)) };
  };
  const organization = data.organization === null ? null : scope(data.organization);
  const departments = asArray(data.departments, "departments").map(scope);
  const ids = new Set(departments.map(item => item.id));
  if (ids.size !== departments.length || !!organization !== !!ids.size) throw new Error("部门目录无效");
  const parents = new Map(departments.map(d => [d.id, d.parentId]));
  for (const item of departments) {
    let parent = item.parentId;
    for (let level = 1; parent; level++) {
      if (level >= 16 || !parents.has(parent)) throw new Error("上级部门无效");
      parent = parents.get(parent);
    }
  }
  const users = new Set<string>();
  const members = asArray(data.members, "members").map(value => {
    const item = asRecord(value, "member");
    const userId = field(item.userId, "userId");
    const departmentId = item.departmentId === null ? null : field(item.departmentId, "departmentId");
    if (users.has(userId) || (departmentId === null ? !!organization : !ids.has(departmentId)))
      throw new Error("成员归属无效");
    users.add(userId);
    return { userId, departmentId, displayName: field(item.displayName, "displayName") };
  });
  return { organization, departments, members };
}

export function parseTransferRequest(value: unknown) {
  if (value === null) return null;
  const row = asRecord(value, "transfer request");
  return { requestId: asNonEmptyString(row.requestId, "requestId"), ownerId: asNonEmptyString(row.ownerId, "ownerId"),
    userId: asNonEmptyString(row.userId, "userId"), to: asNonEmptyString(row.to, "to"), revision: asPositiveInteger(row.revision, "revision") };
}

export interface OwnershipPreview {
  external?: { from: string; to: string; pending: boolean; approved: boolean };
  artifactId: string;
  ownerId: string;
  userId: string;
  title: string;
  revision: number;
  generation: number;
  grantCreatedAt: string;
  role: "viewer" | "editor";
  spaces: { id: string; name: string; retained: boolean }[];
  documentProtected: boolean;
  spreadsheetProtected: boolean;
}

function parseExternalTransfer(value: unknown) {
  const data = asRecord(value, "external");
  const from = asNonEmptyString(data.from,"from"), to = asNonEmptyString(data.to,"to");
  const approved = asBoolean(data.approved,"approved"), pending = asBoolean(data.pending,"pending");
  if (from === to || (approved && pending)) throw new Error("跨组织审批无效");
  return { from, to, approved, pending };
}

export function parseOwnershipPreview(value: unknown, artifactId: string, userId: string): OwnershipPreview {
  const row = asRecord(value, "ownership preview");
  const ownerId = asNonEmptyString(row.ownerId, "ownerId");
  const grantCreatedAt = asNonEmptyString(row.grantCreatedAt, "grantCreatedAt");
  if (!artifactId || row.artifactId !== artifactId || !userId.trim() || userId !== row.userId || userId === ownerId
      || !Number.isFinite(Date.parse(grantCreatedAt)) || (row.role !== "viewer" && row.role !== "editor"))
    throw new Error("文件或接收人无效");
  const spaces = asArray(row.spaces, "spaces").map(value => {
    const space = asRecord(value, "space");
    return { id: asNonEmptyString(space.id, "space.id"), name: asNonEmptyString(space.name, "space.name"),
      retained: asBoolean(space.retained, "space.retained") };
  });
  if (new Set(spaces.map(item => item.id)).size !== spaces.length) throw new Error("空间重复");
  return {
    artifactId, ownerId, userId, grantCreatedAt, spaces, role: row.role,
    ...(row.external === undefined ? {} : { external: parseExternalTransfer(row.external) }),
    title: asNonEmptyString(row.title, "title"),
    revision: asPositiveInteger(row.revision, "revision"),
    generation: asNonNegativeInteger(row.generation, "generation"),
    documentProtected: asBoolean(row.documentProtected, "documentProtected"),
    spreadsheetProtected: asBoolean(row.spreadsheetProtected, "spreadsheetProtected"),
  };
}

export interface FileSecurity {
  version: number;
  allowCopy: boolean;
  allowComments: boolean;
  watermark: boolean;
  caption: string;
  opacity: number;
  fontSize: number;
  angle: -45 | -24 | 0;
  color: "gray" | "blue" | "red";
}

export function parseFileSecurity(value: unknown): FileSecurity {
  const row = asRecord(value, "security");
  const version = asNonNegativeInteger(row.version, "security.version");
  const caption = asString(row.caption, "security.caption");
  const opacity = asPositiveInteger(row.opacity, "security.opacity");
  const fontSize = asPositiveInteger(row.fontSize, "security.fontSize");
  const { angle, color } = row;
  if (!Number.isSafeInteger(version) || caption !== caption.trim() || Array.from(caption).length > 32
    || /[\p{Cc}\u2028-\u202e\u2066-\u2069]/u.test(caption)
    || opacity < 8 || opacity > 35 || fontSize < 12 || fontSize > 26
    || (angle !== -45 && angle !== -24 && angle !== 0)
    || (color !== "gray" && color !== "blue" && color !== "red")) throw new Error("文件安全设置无效");
  return { version, caption, opacity, fontSize, angle, color,
    allowCopy: asBoolean(row.allowCopy, "security.allowCopy"),
    allowComments: asBoolean(row.allowComments, "security.allowComments"),
    watermark: asBoolean(row.watermark, "security.watermark") };
}
