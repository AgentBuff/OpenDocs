import { accountStorage } from "../auth/accountStorage.js";
import { localWpsAvailable, hasWpsPictures, resolveWpsPictures } from "../interaction/wpsPaste.js";
import { getCurrentAccessToken } from "../auth/storage.js";
import { flushSync } from "react-dom";
import { computeDocumentStats, updateDocumentStats, type DocumentStats } from "../runtime/wordStats.js";
import {parseLineHeight, parseParagraphSpacing, parseIndent, parseLineTextAlignment, parseTabStops} from "@open-office/schema/artifact";
import { prepareVideo } from "../blocks/videoAttachment.js";
import { retainedCellImages } from "../blocks/table/cellImages.js";
import type { PromptRun, TableCellImage } from "@open-office/schema/artifact";
import { promptControl } from "../blocks/extension/promptControl.js";
import type { ArtifactAsset, CloudSelection, DocumentPresencePage } from "@open-office/schema/api";
import { subscribeDocumentRevisions } from "../runtime/documentLiveUpdates.js";
import { trackOfflineEngineLoad } from "../offline/registerOfflineShell.js";
import { readMixedTextRange, readSurfaceTextRange, restoreMixedTextRange, selectedUnits, targetKey } from "../interaction/mixedDocumentSelection.js";
import { inlineRangeContent, mixedInlineRanges, inlineRangeStyles, inlineRangeCommand, restoreInlineRanges } from "../toolbar/mixedInlineFormatting.js";
import { toInlineStylePatch } from "../blocks/inlineFormat.js";
import { cacheOfflineDocument, claimDocumentDraftOwner, readOfflineDocument } from "../runtime/documentOfflineCache.js";
import { BrowserDraftLease } from "../runtime/browserDraftLease.js";
import { downloadLocalSnapshot } from "../runtime/localDraft.js";
import { isOfflineTransportError } from "../runtime/offlineArtifactSession.js";
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from "react";

import {
  createDocumentEngine,
  loadWasmDocumentEngine,
  type DocumentEngineAdapter,
  type DocumentEngineSession,
  type DocumentSearchMatch,
  type DocumentSearchOptions,
  type DocumentTocItem,
  type DocumentPrintProjection,
} from "@open-office/document-engine";
import type {
  CodeBlockConfig,
  ArtifactPageSetup,
  BlockData,
  BlockExtension,
  BlockPresentation,
  Invalidation,
  DocumentBlock,
  DocumentBlockKind,
  DocumentModel,
  DocumentCommand,
  DocumentSection,
  DocumentNote,
  InlineStylePatch,
  UnderlineStyle,
  InlineStyle,
  RichText,
  SnapshotEnvelope,
  TableBorderPatch,
  TableBorder,
  TableBorderPreset,
  TextRange,
} from "@open-office/schema/artifact";
import { defaultCodeBlockConfig, defaultImageTransform } from "@open-office/schema/artifact";

import { api, ApiRequestError } from "../api.js";
import { AutosaveOutbox } from "../runtime/autosaveOutbox.js";
import { autosaveDelayMs } from "../runtime/autosaveTiming.js";
import { CommitApplier } from "../runtime/commitApplier.js";
import type { ConflictChoice } from "../runtime/conflictChoice.js";
import { ConflictRebaser, DocumentConflictError, type DocumentConflict } from "../runtime/conflictRebaser.js";
import { DurableOutbox } from "../runtime/durableOutbox.js";
import { HistoryAdapter } from "../runtime/historyAdapter.js";
import { DocumentLoader } from "../runtime/loader.js";
import { BlockProjectionStore } from "../store/blockProjectionStore.js";
import { documentSelectionRoot, readBlockTextRange, readBlockTextSelection, restoreBlockTextSelection, restoreTableCellTextSelection } from "../utils/blockSelection.js";
import { readTypingCaret } from "../utils/typingCaret.js";
import { inlineStyleAtCaret, TypingStyle, type TypingTarget } from "../runtime/typingStyle.js";
import { concatRichText, richTextEquals, richTextFromHtml, sliceRichText } from "../blocks/richText.js";
import { buildParagraphFormatCommands, type ParagraphFormatIntent } from "../toolbar/paragraphCommands.js";
import { isTableInlineSelection, readNativeTableInlineTarget, tableInlineCommand, tableInlineStyles, type TableInlineTarget, type ToolbarInlineSelection } from "../toolbar/inlineCommands.js";
import { buildParagraphBreakCommands, buildParagraphMergeCommands, type BlockTextBoundary, type BlockTextRange, type ParagraphBreakOptions } from "../blocks/behaviors/textInputCommands.js";
import { buildDocumentReplacementCommands, buildTextReplacementCommands } from "../blocks/behaviors/textReplacementCommands.js";
import { mixedReplacement } from "../interaction/mixedDocumentSelection.js";
import { parseRichClipboard, richPasteCommands } from "../interaction/richClipboard.js";
import { buildImageSelectionInsertCommands } from "../blocks/behaviors/imageInsertionCommands.js";
import { clearTableCellCommands, pasteTableCellCommands } from "../blocks/table/commands.js";
import type { TableSelection } from "../blocks/table/model.js";

export interface BlockSessionState {
  loading: boolean;
  offline: boolean;
  busySave: "retrying" | "failed" | null;
  error: string | null;
  dirty: boolean;
  saving: boolean;
  revision: number;
  stats: DocumentStats;
  blockCount: number;
  activeBlockId: string | null;
  canUndo: boolean;
  canRedo: boolean;
  /** Local read-only mode, history or conflict resolution prevents new edits. */
  editingLocked: boolean;
  conflicts: DocumentConflict[] | null;
  recoveryWarning: string | null;
  /** Ephemeral formatting for the next native input; never persisted in a snapshot. */
  typingStyle: InlineStyle | null;
}

const INITIAL: BlockSessionState = {
  loading: true,
  offline: false,
  busySave: null,
  error: null,
  dirty: false,
  saving: false,
  revision: 0,
  stats: computeDocumentStats(null),
  blockCount: 0,
  activeBlockId: null,
  canUndo: false,
  canRedo: false,
  editingLocked: false,
  conflicts: null,
  recoveryWarning: null,
  typingStyle: null,
};

interface ImageReplacement { id: string; expectedAssetId: string; file: File }

export interface BlockSessionApi {
  replaceImageAssets: (items: readonly ImageReplacement[], signal?: AbortSignal) => Promise<boolean>;
  presence: DocumentPresencePage | null;
  readDocumentModel: () => DocumentModel | null;
  readCommittedRevision: () => number | null;
  readTypingStyle: () => InlineStyle | null;
  snapshot: SnapshotEnvelope | null;
  /** Read-only block projection consumed by the DOM editor. */
  projection: BlockProjectionStore;
  state: BlockSessionState;
  setActiveBlock: (id: string | null) => void;
  updateContent: (id: string, content: RichText, coalesce?: boolean) => void;
  insertParagraphBreak: (id: string, content: RichText, options?: ParagraphBreakOptions) => string | null;
  mergeParagraphBoundary: (id: string, content: RichText, direction: "backward" | "forward") => BlockTextBoundary | null;
  replaceTextSelection: (content: readonly RichText[], selection?: BlockTextRange) => BlockTextBoundary | null;
  replaceMixedTextSelection: (content: readonly RichText[], selection: BlockTextRange) => BlockTextBoundary | null;
  pasteRichContent: (html: string, selection: BlockTextRange | "document", images?: readonly Blob[], rtf?: string) => Promise<BlockTextBoundary | null>;
  findText: (query: string, options?: DocumentSearchOptions) => DocumentSearchMatch[];
  tableOfContents: () => DocumentTocItem[];
  printProjection: () => DocumentPrintProjection | null;
  replaceAllText: (query: string, replacement: string, options: DocumentSearchOptions, revision: number) => boolean;
  replaceTextMatch: (
    match: DocumentSearchMatch,
    query: string,
    replacement: string,
    options?: DocumentSearchOptions,
  ) => boolean;
  convertBlock: (id: string, kind: DocumentBlockKind) => void;
  setBlockPresentation: (id: string, presentation: Record<string, unknown | null>) => void;
  formatParagraphs: (blockIds: readonly string[], intent: ParagraphFormatIntent) => boolean;
  insertAfter: (
    id: string,
    kind?: DocumentBlockKind,
    presentation?: Extract<DocumentCommand, { type: "setBlockPresentation" }>['patch'],
    initialContent?: RichText,
  ) => string | null;
  insertBefore: (
    id: string,
    kind?: DocumentBlockKind,
    presentation?: Extract<DocumentCommand, { type: "setBlockPresentation" }>['patch'],
  ) => string | null;
  insertCloudFilesAfter: (id: string, revision: number, files: CloudSelection[], signal: AbortSignal) => Promise<string>;
  insertAttachmentAfter: (id: string, file: File, kind?: "video") => Promise<string | null>;
  insertLinkAfter: (id: string, url: string, label?: string) => string | null;
  insertPastedImage: (id: string, file: File, placement?: "selection" | "after") => Promise<string | null>;
  /** Persist an image-domain patch through the canonical document transaction. */
  setImageConfig: (
    id: string,
    patch: Extract<DocumentCommand, { type: "setImageConfig" }>['patch'],
  ) => void;
  /** Upload a derived image asset and atomically switch the image block to it. */
  replaceImageAsset: (id: string, file: File, expectedAssetId: string) => Promise<boolean>;
  assetUrl: (assetId: string) => string;
  insertTableAfter: (id: string, rows?: number, columns?: number) => string | null;
  updateTableCell: (blockId: string, rowId: string, cellId: string, content: RichText, coalesce?: boolean, images?: TableCellImage[]) => void;
  clearTableCells: (blockId: string, selection: TableSelection) => boolean;
  pasteTableCells: (blockId: string, selection: TableSelection, text: string) => boolean;
  patchTableCellInlineRange: (
    blockId: string,
    rowId: string,
    cellId: string,
    range: TextRange,
    patch: InlineStylePatch,
  ) => void;
  formatTableCells: (
    blockId: string,
    selection: Extract<DocumentCommand, { type: "formatTableCells" }>["selection"],
    patch: Extract<DocumentCommand, { type: "formatTableCells" }>["patch"],
  ) => void;
  setTableBorders: (
    blockId: string,
    selection: Extract<DocumentCommand, { type: "setTableBorders" }>["selection"],
    patch: TableBorderPatch,
  ) => void;
  applyTableBorderPreset: (
    blockId: string,
    selection: Extract<DocumentCommand, { type: "applyTableBorderPreset" }>['selection'],
    preset: TableBorderPreset,
    border?: TableBorder,
  ) => void;
  setTodoChecked: (id: string, checked: boolean) => void;
  convertToLink: (id: string, url: string) => void;
  setLinkTarget: (id: string, url: string) => void;
  setCodeConfig: (id: string, config: CodeBlockConfig) => void;
  setExtensionData: (id: string, data: BlockExtension) => boolean;
  canFillPrompts?: boolean;
  editableBlocks?: readonly string[];
  setPromptValue: (id: string, value: string, runs: PromptRun[], typing: boolean) => void;
  insertExtensionAfter: (id: string, typeId: string, raw: unknown) => string | null;
  insertSectionBreakAfter: (id: string, type: NonNullable<DocumentSection["breakType"]>) => string | null;
  insertPageBreakAfter: (id: string) => string | null;
  moveBlock: (id: string, parentId: string | null, index: number) => boolean;
  moveBlockByOffset: (id: string, delta: -1 | 1) => boolean;
  duplicateBlock: (id: string) => string | null;
  insertCommandBatch: (commands: DocumentCommand[]) => boolean;
  insertTableRow: (blockId: string, boundaryIndex?: number) => void;
  insertTableColumn: (blockId: string, boundaryIndex?: number) => void;
  deleteTableRow: (blockId: string, rowIndex: number) => void;
  deleteTableColumn: (blockId: string, columnIndex: number) => void;
  setTableColumnWidth: (blockId: string, columnId: string, width: number) => void;
  setTableColumnWidths: (blockId: string, leftColumnId: string, leftWidth: number, rightColumnId: string, rightWidth: number) => void;
  setTableRowHeight: (blockId: string, rowId: string, height: number) => void;
  applyTableProperties: (blockId: string, expectedTable: string, commands: DocumentCommand[]) => boolean;
  mergeTableCells: (blockId: string, range: Extract<DocumentCommand, { type: "mergeTableCells" }>['range']) => void;
  splitTableCells: (blockId: string, range: Extract<DocumentCommand, { type: "splitTableCells" }>['range']) => void;
  setPageAppearance: (appearance: import("@open-office/schema/artifact").DocumentPageAppearance | null) => boolean;
  setPageSetup: (pageSetup: ArtifactPageSetup | null, sectionPatch?: Partial<ArtifactPageSetup>) => void;
  applyReferenceCommands: (commands: DocumentCommand[]) => boolean;
  upsertSection: (section: DocumentSection, index: number) => void;
  deleteSection: (sectionId: string) => void;
  upsertNote: (noteKind: "footnote" | "endnote", note: DocumentNote) => void;
  deleteNote: (noteKind: "footnote" | "endnote", noteId: string) => void;
  deleteBlock: (id: string) => void;
  /** Delete a native selection, including a selection spanning sibling blocks. */
  deleteTextSelection: () => string | null;
  clearDocument: (replacement?: RichText | readonly RichText[]) => boolean;
  toggleMark: (mark: "bold" | "italic" | "underline" | "strikethrough", ranges?: ToolbarInlineSelection, rememberedLine?: UnderlineStyle) => void;
  /** Superscript/subscript share one slot, so this sets, switches, or clears. */
  toggleVerticalAlign: (value: "superscript" | "subscript", ranges?: ToolbarInlineSelection) => void;
  setInlineAttrs: (attrs: Record<string, unknown | null>, ranges?: ToolbarInlineSelection) => void;
  captureInlineAttrs: (ranges?: ToolbarInlineSelection) => Record<string, unknown> | null;
  adjustFontSize: (delta: -1 | 1, ranges?: ToolbarInlineSelection) => void;
  undo: () => void;
  redo: () => void;
  /** Complete pending history focus only after the renderer has mounted and unlocked. */
  restoreHistoryFocus: (root: HTMLElement) => void;
  save: (source?: "explicit" | "blur") => Promise<boolean>;
  reload: () => Promise<void>;
  resolveConflict: (choice: ConflictChoice) => Promise<void>;
  downloadLocalDraft: () => void;
  reportError: (error: unknown) => void;
}

/**
 * Document session backed by the canonical Rust DocumentEngine adapter.
 *
 * React owns only a view snapshot. Writes are dispatched to the engine and the resulting ChangeSet
 * reads changed blocks (or a full snapshot for structural changes). The hook
 * is only a command facade over the canonical projection and engine snapshot.
 */
export function useBlockSession(documentId: string, readOnly = false, fillPrompts = false, editableBlocks?: readonly string[]): BlockSessionApi {
  const draftStorage = accountStorage();
  const exceptions = useRef(editableBlocks);
  useLayoutEffect(() => { exceptions.current = editableBlocks; }, [editableBlocks]);
  // A local view preference must not suspend autosave, remote updates or conflict
  // recovery. Check at dispatch time as uploads can finish after the mode changed.
  const fillPromptsRef = useRef(fillPrompts);
  useLayoutEffect(() => { fillPromptsRef.current = fillPrompts; }, [fillPrompts]);
  const readOnlyRef = useRef(readOnly);
  useLayoutEffect(() => { readOnlyRef.current = readOnly; }, [readOnly]);
  const [presence, setPresence] = useState<DocumentPresencePage | null>(null);
  const [snapshot, setSnapshot] = useState<SnapshotEnvelope | null>(null);
  const projectionRef = useRef<BlockProjectionStore | null>(null);
  const snapshotRef = useRef<SnapshotEnvelope | null>(null);
  const committedSnapshotRef = useRef<SnapshotEnvelope | null>(null);
  const latestObservedSnapshotRef = useRef<SnapshotEnvelope | null>(null);
  const recoveryRefreshRef = useRef(false);
  const adapterRef = useRef<DocumentEngineAdapter | null>(null);
  const engineRef = useRef<DocumentEngineSession | null>(null);
  const outboxRef = useRef<AutosaveOutbox | null>(null);
  const offlineRedoRef = useRef<import("../runtime/autosaveOutbox.js").AutosaveTransaction[]>([]);
  const loaderRef = useRef<DocumentLoader | null>(null);
  const commitApplierRef = useRef<CommitApplier | null>(null);
  const conflictRebaserRef = useRef<ConflictRebaser | null>(null);
  const historyAdapterRef = useRef<HistoryAdapter | null>(null);
  const sequenceRef = useRef(0);
  const baseRevisionRef = useRef(0);
  const autosaveTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const retryTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  const firstPendingAtRef = useRef<number | null>(null);
  const lastEditAtRef = useRef<number | null>(null);
  const flightRef = useRef(false);
  const historyFlightRef = useRef(false);
  const historyFocusRef = useRef<{
    source: Element | null;
    blockId: string | null;
    cellId: string | null;
    selection: { range: BlockTextRange; signature: string } | null;
  } | null>(null);
  const conflictRef = useRef<DocumentConflictError | null>(null);
  const writeLockedRef = useRef(false);
  const loadedArtifactRef = useRef<string | null>(null);
  const durableRef = useRef<{ artifactId: string; outbox: DurableOutbox } | null>(null);
  const durableUnreadableRef = useRef(false);
  const cachedRevisionRef = useRef<number | null>(null);
  const ownerLeaseRef = useRef<{ ownerId: string; release: () => void } | null>(null);
  const ownerClaimRef = useRef<{ artifactId: string; owner: BrowserDraftLease<{ ownerId: string; release: () => void }> } | null>(null);
  const loadGenerationRef = useRef(0);
  const flushRef = useRef<() => Promise<void>>(() => Promise.resolve());
  const captureFocusedDraftRef = useRef<() => void>(() => undefined);
  const typingRef = useRef(new TypingStyle());
  const typingEpochRef = useRef(0);
  const composingRef = useRef(false);
  const statsRef = useRef(INITIAL.stats);
  const [state, setState] = useState<BlockSessionState>(INITIAL);

  const projection = projectionRef.current ?? (projectionRef.current = new BlockProjectionStore());
  const historyAdapter = historyAdapterRef.current ?? (historyAdapterRef.current = new HistoryAdapter({
    getState: api.getHistoryState,
    submit: api.submitHistory,
  }));
  const outbox = outboxRef.current ?? (outboxRef.current = new AutosaveOutbox());
  const loader = loaderRef.current ?? (loaderRef.current = new DocumentLoader({
    getArtifact: api.getArtifact,
    getHistoryState: (id) => historyAdapter.readState(id),
  }));

  const clearAutosaveTimer = useCallback(() => {
    if (autosaveTimerRef.current) clearTimeout(autosaveTimerRef.current);
    autosaveTimerRef.current = null;
  }, []);

  const scheduleRetry = useCallback((delay: number) => {
    if (retryTimerRef.current) clearTimeout(retryTimerRef.current);
    retryTimerRef.current = setTimeout(() => {
      retryTimerRef.current = null;
      void flushRef.current();
    }, Math.max(25, delay));
  }, []);

  const scheduleAutosave = useCallback(() => {
    if (outbox.isEmpty || flightRef.current) return;
    const transportDelay = outbox.nextAttemptDelay();
    if (transportDelay === null) return;
    if (transportDelay > 0) {
      scheduleRetry(transportDelay);
      return;
    }
    const now = Date.now();
    firstPendingAtRef.current ??= now;
    lastEditAtRef.current ??= now;
    clearAutosaveTimer();
    autosaveTimerRef.current = setTimeout(() => {
      autosaveTimerRef.current = null;
      void flushRef.current();
    }, autosaveDelayMs({
      now,
      firstPendingAt: firstPendingAtRef.current,
      lastEditAt: lastEditAtRef.current,
    }));
  }, [clearAutosaveTimer, outbox, scheduleRetry]);

  const reportError = useCallback((error: unknown) => {
    setState((current) => ({
      ...current,
      error: error instanceof Error ? error.message : String(error),
      saving: false,
    }));
  }, []);

  const clearTypingStyle = useCallback(() => {
    if (typingRef.current.peek()) typingEpochRef.current += 1;
    typingRef.current.clear();
    setState((current) => current.typingStyle ? { ...current, typingStyle: null } : current);
  }, []);

  const readTypingStyle = useCallback(() => composingRef.current
    ? typingRef.current.peek()
    : typingRef.current.read(readTypingCaret()), []);

  const publishTypingStyle = useCallback(() => {
    const before = typingRef.current.peek();
    const style = readTypingStyle();
    if (before && !style) typingEpochRef.current += 1;
    setState((current) => JSON.stringify(current.typingStyle) === JSON.stringify(style)
      ? current : { ...current, typingStyle: style });
  }, [readTypingStyle]);

  const contentForTyping = useCallback((target: TypingTarget): RichText | null => {
    const block = projection.getBlock(target.blockId);
    if (target.rowId && target.cellId) return block?.data.type === "table"
      ? block.data.data.rows.find((row) => row.id === target.rowId)?.cells.find((cell) => cell.id === target.cellId)?.content ?? null
      : null;
    return block?.content ?? null;
  }, [projection]);

  const patchTypingStyle = useCallback((patch: InlineStylePatch): boolean => {
    if (readOnlyRef.current || writeLockedRef.current) return false;
    const caret = readTypingCaret();
    const content = caret ? contentForTyping(caret) : null;
    if (!caret || !content) return false;
    try {
      typingRef.current.patch(caret, content, patch);
      typingEpochRef.current += 1;
      publishTypingStyle();
      return true;
    } catch (error) { reportError(error); return false; }
  }, [contentForTyping, publishTypingStyle, reportError]);

  const normalizeTypedInput = useCallback((target: TypingTarget, content: RichText): RichText => {
    const before = contentForTyping(target);
    if (!before) return content;
    const result = typingRef.current.applyInput(target, before, content, readTypingCaret());
    publishTypingStyle();
    return result;
  }, [contentForTyping, publishTypingStyle]);

  const caretFormatting = useCallback((): InlineStyle | null => {
    const caret = readTypingCaret();
    const content = caret ? contentForTyping(caret) : null;
    return caret && content ? typingRef.current.read(caret) ?? inlineStyleAtCaret(content, caret) : null;
  }, [contentForTyping]);

  const durableOutbox = useCallback(() => {
    if (durableRef.current?.artifactId !== documentId) {
      // sessionStorage survives refresh but is separate for independently opened tabs.
      // Each tab can acknowledge/clear its own draft without deleting another tab's intent.
      const ownerKey = "open-office:document-draft-owner:v1";
      const ownerId = ownerLeaseRef.current?.ownerId ?? window.sessionStorage.getItem(ownerKey) ?? randomId();
      window.sessionStorage.setItem(ownerKey, ownerId);
      durableRef.current = { artifactId: documentId, outbox: new DurableOutbox(draftStorage, documentId, ownerId) };
    }
    return durableRef.current.outbox;
  }, [documentId]);

  const persistOutbox = useCallback(() => {
    const committed = committedSnapshotRef.current;
    if (!committed || durableUnreadableRef.current) return;
    try {
      durableOutbox().save(committed, outbox.entries(), offlineRedoRef.current);
      if (cachedRevisionRef.current !== committed.artifact.revision) {
        cacheOfflineDocument(draftStorage, committed);
        cachedRevisionRef.current = committed.artifact.revision;
      }
      setState((current) => current.recoveryWarning ? { ...current, recoveryWarning: null } : current);
    } catch {
      // Storage availability never controls the online transaction transport. The in-memory
      // queue and departure guard remain active, and the server can still commit these edits.
      setState((current) => ({ ...current, recoveryWarning: "浏览器无法保存本地恢复草稿。请保持页面打开，等待在线保存完成后再离开。" }));
    }
  }, [durableOutbox, outbox]);

  const syncState = useCallback((next: SnapshotEnvelope | null, patch?: Partial<BlockSessionState>) => {
    const model = next?.artifact.payload.kind === "document" ? next.artifact.payload.data : null;
    const stats = model ? statsRef.current : computeDocumentStats(null);
    setState((current) => {
      const nextActive = patch && "activeBlockId" in patch
        ? patch.activeBlockId
        : current.activeBlockId && model && !projection.getBlock(current.activeBlockId)
          ? model.root[0] ?? null
          : current.activeBlockId;
      return {
        ...current,
        revision: next?.artifact.revision ?? current.revision,
        stats,
        blockCount: model?.blocks.length ?? 0,
        ...patch,
        activeBlockId: nextActive ?? null,
      };
    });
  }, [projection]);

  const replaceEngine = useCallback((next: SnapshotEnvelope): DocumentEngineSession => {
    const adapter = adapterRef.current;
    if (!adapter) throw new Error("DocumentEngine 尚未加载");
    const engine = adapter.loadSnapshot(next);
    engineRef.current?.dispose();
    engineRef.current = engine;
    const payload = next.artifact.payload;
    statsRef.current = computeDocumentStats(payload.kind === "document" ? payload.data : null);
    return engine;
  }, []);

  const load = useCallback(async (projectionInvalidation?: Invalidation) => {
    const generation = ++loadGenerationRef.current;
    const current = () => generation === loadGenerationRef.current;
    clearTypingStyle();
    composingRef.current = false;
    setState((current) => ({ ...current, loading: true, error: null }));
    try {
      if (!ownerLeaseRef.current) {
        try {
          const ownerKey = "open-office:document-draft-owner:v1";
          const preferred = window.sessionStorage.getItem(ownerKey) ?? randomId();
          if (ownerClaimRef.current?.artifactId !== documentId) {
            ownerClaimRef.current?.owner.release();
            ownerClaimRef.current = { artifactId: documentId, owner: new BrowserDraftLease(() => claimDocumentDraftOwner(draftStorage, documentId, preferred)) };
          }
          const lease = await ownerClaimRef.current.owner.acquire();
          if (!current()) return;
          ownerLeaseRef.current = lease;
          window.sessionStorage.setItem(ownerKey, ownerLeaseRef.current.ownerId);
          durableRef.current = null;
        } catch { /* Online editing remains available when browser storage is unavailable. */ }
      }
      if (!current()) return;
      let loaded;
      let offline = false;
      try { loaded = await loader.load(documentId); }
      catch (reason) {
        if (!current()) return;
        if (!isOfflineTransportError(reason)) throw reason;
        const recovered = durableOutbox().load(documentId);
        const cached = recovered?.committedSnapshot ?? readOfflineDocument(draftStorage, documentId);
        if (!cached) throw new Error("此文档还没有本机离线副本，请联网打开一次。");
        offline = true;
        loaded = { snapshot: cached, history: { canUndo: false, canRedo: false } };
      }
      if (!current()) return;
      const { snapshot, history } = loaded;
      latestObservedSnapshotRef.current = snapshot;
      const adapter = adapterRef.current ?? await trackOfflineEngineLoad(createDocumentEngine(loadWasmDocumentEngine));
      if (!current()) return;
      adapterRef.current = adapter;
      commitApplierRef.current = new CommitApplier(adapterRef.current);
      conflictRebaserRef.current = new ConflictRebaser(commitApplierRef.current);
      if (loadedArtifactRef.current !== documentId) {
        try {
          const recovered = durableOutbox().load(documentId);
          if (recovered) {
            // Validate semantic commands in the canonical engine before accepting durable data.
            commitApplierRef.current.replayWithChange(recovered.committedSnapshot, recovered.transactions);
            // Keep the original base/envelopes until an uncertain in-flight request is resolved
            // idempotently by the server. Never infer acknowledgement from a revision alone.
            outbox.restore(recovered.transactions);
            offlineRedoRef.current = recovered.redoTransactions ?? [];
            recoveryRefreshRef.current = recovered.transactions.length > 0;
            committedSnapshotRef.current = recovered.committedSnapshot;
            sequenceRef.current = Math.max(0, ...recovered.transactions.map((item) => item.sequence));
          }
        } catch {
          // Preserve unreadable data instead of overwriting it with a new draft. Loading and
          // online saving remain available even if browser storage is blocked or corrupted.
          durableUnreadableRef.current = true;
          setState((current) => ({ ...current, recoveryWarning: "无法读取浏览器恢复草稿，原始数据已保留。在线保存仍可使用，请等待保存完成后再离开。" }));
        }
        loadedArtifactRef.current = documentId;
      }
      let committed = !outbox.isEmpty ? committedSnapshotRef.current ?? snapshot : snapshot;
      let local = !outbox.isEmpty
        ? commitApplierRef.current.replayWithChange(committed, outbox.entries()).snapshot
        : snapshot;
      if (outbox.peek()?.state === "conflicted") {
        try {
          const rebased = conflictRebaserRef.current.rebase(committed, snapshot, outbox.entries());
          committed = rebased.committedSnapshot;
          local = rebased.localSnapshot;
          outbox.retarget(committed.artifact.revision);
          outbox.retry(outbox.peek()!.envelope.transactionId);
          conflictRef.current = null;
        } catch (error) {
          if (!(error instanceof DocumentConflictError)) throw error;
          conflictRef.current = error;
        }
      }
      writeLockedRef.current = historyFlightRef.current || conflictRef.current !== null;
      replaceEngine(local);
      baseRevisionRef.current = committed.artifact.revision;
      committedSnapshotRef.current = committed;
      snapshotRef.current = local;
      if (projectionInvalidation && outbox.isEmpty) {
        const changedIds = projectionInvalidation.changedEntities
          .filter((entity) => entity.entityType === "document.block")
          .map((entity) => entity.entityId)
          .concat(projectionInvalidation.changedContainers
            .filter((entity) => entity.entityType === "document.container")
            .map((entity) => entity.entityId));
        // Notify so BlockEditor's structural subscription fires. The reload
        // re-renders the block list, including the virtual-scroll mount set:
        // history operations can change the root (undo of an insert) or the
        // relative position of the active block, and a silent projection
        // update left stale mounts in the DOM.
        projection.applySnapshot(local, changedIds, true);
      } else {
        projection.replaceSnapshot(local, true);
      }
      setSnapshot(local);
      syncState(local, {
        loading: false,
        offline,
        busySave: null,
        dirty: !outbox.isEmpty,
        saving: historyFlightRef.current,
        canUndo: offline ? outbox.entries().at(-1)?.attempts === 0 : history.canUndo,
        canRedo: offlineRedoRef.current.length > 0 || history.canRedo,
        editingLocked: writeLockedRef.current,
        conflicts: conflictRef.current?.conflicts ?? null,
        error: conflictRef.current?.message ?? (outbox.peek()?.state === "failed" ? `保存失败，请点击保存重试：${outbox.peek()?.lastError ?? "未知错误"}` : null),
      });
      persistOutbox();
      if (!outbox.isEmpty) scheduleAutosave();
    } catch (error) {
      if (!current()) return;
      reportError(error);
      setState((current) => ({ ...current, loading: false }));
    }
  }, [clearTypingStyle, documentId, durableOutbox, loader, outbox, persistOutbox, replaceEngine, reportError, scheduleAutosave, syncState]);

  useEffect(() => {
    outbox.clear();
    offlineRedoRef.current = [];
    loadedArtifactRef.current = null;
    historyFocusRef.current = null;
    durableUnreadableRef.current = false;
    cachedRevisionRef.current = null;
    recoveryRefreshRef.current = false;
    latestObservedSnapshotRef.current = null;
    conflictRef.current = null;
    writeLockedRef.current = false;
    firstPendingAtRef.current = null;
    lastEditAtRef.current = null;
    void load();
    return () => {
      loadGenerationRef.current += 1;
      clearAutosaveTimer();
      if (retryTimerRef.current) clearTimeout(retryTimerRef.current);
      retryTimerRef.current = null;
      engineRef.current?.dispose();
      engineRef.current = null;
      historyFocusRef.current = null;
      ownerClaimRef.current?.owner.release();
      ownerLeaseRef.current = null;
    };
  }, [clearAutosaveTimer, load]);

  useEffect(() => {
    const protectDeparture = (event: BeforeUnloadEvent) => {
      // A composing IME draft may only exist in the DOM until compositionend. Capture it
      // synchronously before deciding whether departure needs protection.
      captureFocusedDraftRef.current();
      if (outbox.isEmpty && !flightRef.current && !historyFlightRef.current) return;
      event.preventDefault();
      event.returnValue = "";
    };
    const preventLockedInput = (event: Event) => {
      if (!writeLockedRef.current || !(event.target instanceof Element)) return;
      if (!event.target.closest(".block-editor__stage")) return;
      event.preventDefault();
      event.stopImmediatePropagation();
    };
    const cancelHistoryFocus = () => { historyFocusRef.current = null; };
    const observeHistoryFocus = (event: FocusEvent) => {
      const pending = historyFocusRef.current;
      if (pending && event.target !== pending.source && event.target !== document.body) cancelHistoryFocus();
    };
    // A later click or keyboard focus move owns focus, even if history is still loading.
    document.addEventListener("pointerdown", cancelHistoryFocus, true);
    document.addEventListener("focusin", observeHistoryFocus, true);
    // Capture reads the synchronous lock, including the frame before React updates contentEditable.
    window.addEventListener("beforeunload", protectDeparture);
    document.addEventListener("beforeinput", preventLockedInput, true);
    document.addEventListener("paste", preventLockedInput, true);
    document.addEventListener("drop", preventLockedInput, true);
    return () => {
      document.removeEventListener("pointerdown", cancelHistoryFocus, true);
      document.removeEventListener("focusin", observeHistoryFocus, true);
      window.removeEventListener("beforeunload", protectDeparture);
      document.removeEventListener("beforeinput", preventLockedInput, true);
      document.removeEventListener("paste", preventLockedInput, true);
      document.removeEventListener("drop", preventLockedInput, true);
    };
  }, [outbox]);

  useEffect(() => {
    const observe = () => { if (!composingRef.current) publishTypingStyle(); };
    const startComposition = () => { composingRef.current = true; };
    const endComposition = () => {
      // React's compositionend handler captures the final DOM text before we inspect its caret.
      queueMicrotask(() => { composingRef.current = false; publishTypingStyle(); });
    };
    document.addEventListener("selectionchange", observe);
    document.addEventListener("beforeinput", observe, true);
    document.addEventListener("compositionstart", startComposition, true);
    document.addEventListener("compositionend", endComposition, true);
    return () => {
      document.removeEventListener("selectionchange", observe);
      document.removeEventListener("beforeinput", observe, true);
      document.removeEventListener("compositionstart", startComposition, true);
      document.removeEventListener("compositionend", endComposition, true);
    };
  }, [publishTypingStyle]);

  const readChangeIntoSnapshot = useCallback((engine: DocumentEngineSession, change: {
    revision: number;
    changedBlocks: string[];
    changedContainers: string[];
    structureChanged: boolean;
  }): { snapshot: SnapshotEnvelope; changedBlocks: DocumentBlock[]; previousBlocks: DocumentBlock[] } => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document" || change.structureChanged) {
      return { snapshot: engine.readSnapshot(), changedBlocks: [], previousBlocks: [] };
    }
    // Read all invalidated entities through one typed WASM boundary crossing. This keeps the
    // hot path proportional to the changed BlockIds without repeatedly serializing JSON.
    const changedBlocks = engine.readBlocks(change.changedBlocks);
    const previousBlocks = change.changedBlocks
      .map((id) => projection.getBlock(id))
      .filter((block): block is DocumentBlock => block !== null);
    // Keep the authoritative full snapshot in the engine/projection. The session ref only
    // carries the new revision here; copying `model.blocks` for every keystroke would turn a
    // block-local ChangeSet into an O(document-size) allocation.
    return {
      snapshot: {
        ...current,
        artifact: {
          ...current.artifact,
          revision: change.revision,
        },
      },
      changedBlocks,
      previousBlocks,
    };
  }, [projection]);

  const dispatchCommands = useCallback((commands: DocumentCommand[], queue = true, coalesce = false, promptEdit = false): boolean => {
    const engine = engineRef.current;
    if (!engine || commands.length === 0 || writeLockedRef.current) return false;
    if (readOnlyRef.current && !(promptEdit && fillPromptsRef.current) &&
        !commands.every(c => c.type === "replaceBlockText" && exceptions.current?.includes(c.blockId))) return false;
    if (!coalesce) clearTypingStyle();
    try {
      const change = engine.dispatch({ baseRevision: engine.revision(), commands: commands });
      const projectionChange = readChangeIntoSnapshot(engine, change);
      const next = projectionChange.snapshot;
      if (change.structureChanged) {
        projection.applySnapshot(next, [...change.changedBlocks, ...change.changedContainers]);
        const payload = next.artifact.payload;
        statsRef.current = computeDocumentStats(payload.kind === "document" ? payload.data : null, projection.getOrdinals());
      } else {
        const before = projection.getOrdinals();
        const affected = projection.applyChange({ revision: change.revision, blocks: projectionChange.changedBlocks });
        statsRef.current = updateDocumentStats(statsRef.current, projectionChange.previousBlocks, projectionChange.changedBlocks,
          { before, after: projection.getOrdinals(), affected, projection });
      }
      snapshotRef.current = next;
      // Structural changes need a new snapshot for root/page consumers. Block-local edits are
      // delivered through BlockProjectionStore and must not fan out a full document render.
      if (change.structureChanged) setSnapshot(next);
      if (queue) {
        offlineRedoRef.current = [];
        const coalesceKey = coalesce ? autosaveCoalesceKey(commands) : null;
        outbox.enqueue({
          artifactId: documentId,
          baseRevision: baseRevisionRef.current,
          sequence: ++sequenceRef.current,
          commands,
          coalesceKey: coalesceKey ? `${coalesceKey}:typing-${typingEpochRef.current}` : null,
        });
      }
      syncState(next, {
        dirty: queue || !outbox.isEmpty,
        error: null,
        canUndo: engine.canUndo(),
        canRedo: engine.canRedo(),
      });
      if (queue) {
        const now = Date.now();
        firstPendingAtRef.current ??= now;
        lastEditAtRef.current = now;
        scheduleAutosave();
        // Persist intent before returning control to the browser (and before any HTTP attempt).
        persistOutbox();
      }
      return true;
    } catch (error) {
      reportError(error);
      return false;
    }
  }, [clearTypingStyle, documentId, outbox, persistOutbox, projection, readChangeIntoSnapshot, reportError, scheduleAutosave, syncState]);

  const dispatchCommand = useCallback((command: DocumentCommand, queue = true, coalesce = false): boolean => {
    return dispatchCommands([command], queue, coalesce);
  }, [dispatchCommands]);

  const captureFocusedDraft = useCallback(() => {
    const active = document.activeElement;
    if (!(active instanceof HTMLElement) || !active.closest(".block-editor__stage") || !active.isContentEditable) return;
    const blockId = active.closest<HTMLElement>("[data-block-id]")?.dataset.blockId;
    if (!blockId) return;
    const parsed = richTextFromHtml(active);
    const content = normalizeTypedInput({ blockId, ...(active.dataset.tableCellId && active.dataset.tableRowId
      ? { rowId: active.dataset.tableRowId, cellId: active.dataset.tableCellId } : {}) }, parsed);
    const block = projection.getBlock(blockId);
    if (active.dataset.tableCellId && active.dataset.tableRowId) {
      const cell = block?.data.type === "table"
        ? block.data.data.rows.find((row) => row.id === active.dataset.tableRowId)?.cells.find((item) => item.id === active.dataset.tableCellId)
        : null;
      if (cell && !richTextEquals(content, cell.content)) {
        dispatchCommand({ type: "replaceTableCellText", blockId, rowId: active.dataset.tableRowId, cellId: active.dataset.tableCellId, content, images: retainedCellImages(active, cell.images) }, true, true);
      }
    } else if (active.classList.contains("block-row__content") && block && !richTextEquals(content, block.content)) {
      dispatchCommand({ type: "replaceBlockText", blockId, content }, true, true);
    }
  }, [dispatchCommand, normalizeTypedInput, projection]);
  captureFocusedDraftRef.current = captureFocusedDraft;

  const documentLoaded = Boolean(snapshot) && !state.loading && !state.offline;
  useEffect(() => {
    setPresence(null);
    if (!documentLoaded) return;
    return subscribeDocumentRevisions(documentId, {
      presence: setPresence,
      currentRevision: () => baseRevisionRef.current,
      ready: () => {
        if (!navigator.onLine || composingRef.current || writeLockedRef.current ||
            flightRef.current || historyFlightRef.current || !outbox.isEmpty || !engineRef.current) return false;
        captureFocusedDraftRef.current();
        return outbox.isEmpty;
      },
      read: async () => {
        const generation = loadGenerationRef.current;
        const result = await loader.load(documentId);
        if (loadGenerationRef.current !== generation) throw new Error("文档已重新加载");
        return result;
      },
      apply: ({ snapshot: incoming, history }, changed) => {
        if (incoming.artifact.payload.kind !== "document") return;
        const model = incoming.artifact.payload.data;
        let redoInvalidated = false;
        if (offlineRedoRef.current.length && committedSnapshotRef.current) {
          try {
            conflictRebaserRef.current!.rebase(committedSnapshotRef.current, incoming, [...offlineRedoRef.current].reverse());
          } catch {
            // An undone local edit must never overwrite a collaborator’s new text on redo.
            redoInvalidated = true;
          }
        }
        replaceEngine(incoming);
        if (redoInvalidated) offlineRedoRef.current = [];

        committedSnapshotRef.current = latestObservedSnapshotRef.current = snapshotRef.current = incoming;
        baseRevisionRef.current = incoming.artifact.revision;
        if (changed) projection.applySnapshot(incoming, changed);
        else projection.replaceSnapshot(incoming);
        setSnapshot(incoming);
        syncState(incoming, { ...history, canRedo: history.canRedo || offlineRedoRef.current.length > 0,
          ...(redoInvalidated ? { recoveryWarning: "协作者已修改原选区，之前撤销的本地操作已不能重做。" } : {}) });
        setState(current => current.activeBlockId && !projection.getBlock(current.activeBlockId)
          ? { ...current, activeBlockId: model.root[0] ?? null } : current);
        persistOutbox();
      },
    });
  }, [documentId, documentLoaded, loader, outbox, persistOutbox, projection, replaceEngine, syncState]);

  const flush = useCallback(async () => {
    if (navigator.onLine === false) { setState(current => ({ ...current, offline: true, saving: false })); return; }
    if (flightRef.current || outbox.isEmpty) return;
    const transaction = outbox.peekReady();
    if (!transaction) return;
    const engine = engineRef.current;
    const commitApplier = commitApplierRef.current;
    if (!engine || !commitApplier) return;
    if (!outbox.beginAttempt(transaction.envelope.transactionId)) return;
    flightRef.current = true;
    setState((current) => ({ ...current, saving: true, error: null }));
    try {
      persistOutbox();
      const result = await api.submitTransaction(documentId, transaction.envelope);
      if (recoveryRefreshRef.current || transaction.attempts > 1) {
        // Idempotent replay may return an earlier cached CommitResult. Read the current
        // authority before declaring the recovered queue saved, including later remote work.
        latestObservedSnapshotRef.current = await api.getArtifact(documentId);
      }
      const observed = latestObservedSnapshotRef.current;
      const history = await historyAdapter.stateAfterCommit(documentId, result, observed?.artifact.revision ?? result.revision);
      const committedBase = committedSnapshotRef.current;
      if (!committedBase) throw new Error("缺少已提交文档快照");
      const remaining = outbox.entries().slice(1);
      const applied = commitApplier.applyAcknowledgement({
        committedSnapshot: committedBase,
        transaction,
        revision: result.revision,
        invalidation: result.invalidation,
      }, remaining);
      committedSnapshotRef.current = applied.committedSnapshot;
      outbox.acknowledge(transaction.envelope.transactionId);
      baseRevisionRef.current = result.revision;
      outbox.retarget(result.revision);
      let normalizedLocal = applied.localSnapshot;
      if (observed && observed.artifact.revision > result.revision) {
        try {
          const rebased = conflictRebaserRef.current!.rebase(applied.committedSnapshot, observed, outbox.entries());
          committedSnapshotRef.current = rebased.committedSnapshot;
          baseRevisionRef.current = observed.artifact.revision;
          outbox.retarget(observed.artifact.revision);
          normalizedLocal = rebased.localSnapshot;
        } catch (error) {
          if (!(error instanceof DocumentConflictError)) throw error;
          conflictRef.current = error;
          writeLockedRef.current = true;
          if (outbox.peek()) outbox.markConflicted(outbox.peek()!.envelope.transactionId, error);
        }
      }
      if (outbox.isEmpty) recoveryRefreshRef.current = false;
      replaceEngine(normalizedLocal);
      snapshotRef.current = normalizedLocal;
      if (observed && observed.artifact.revision > result.revision) projection.replaceSnapshot(normalizedLocal, true);
      else projection.applySnapshot(normalizedLocal, [
          ...applied.localChangedBlockIds,
          ...applied.localChangedContainerIds,
        ]);
      setSnapshot(normalizedLocal);
      syncState(normalizedLocal, {
        dirty: !outbox.isEmpty,
        saving: false,
        canUndo: history.canUndo,
        canRedo: history.canRedo,
        offline: false,
        busySave: null,
        editingLocked: writeLockedRef.current,
        conflicts: conflictRef.current?.conflicts ?? null,
        error: conflictRef.current?.message ?? null,
      });
      persistOutbox();
    } catch (error) {
      if (isVersionConflict(error)) {
        setState(current => ({ ...current, busySave: null }));
        try {
          const latest = await api.getArtifact(documentId);
          latestObservedSnapshotRef.current = latest;
          if (latest.artifact.kind !== "document") throw new Error("当前文档不是 Document Artifact");
          const conflictRebaser = conflictRebaserRef.current;
          if (!conflictRebaser) throw new Error("ConflictRebaser 尚未加载");
          const base = committedSnapshotRef.current;
          if (!base) throw new Error("缺少冲突前的已提交快照");
          const rebased = conflictRebaser.rebase(base, latest, outbox.entries());
          committedSnapshotRef.current = rebased.committedSnapshot;
          baseRevisionRef.current = latest.artifact.revision;
          outbox.retarget(latest.artifact.revision);
          replaceEngine(rebased.localSnapshot);
          snapshotRef.current = rebased.localSnapshot;
          // A 409 response does not carry the remote invalidation set. The latest snapshot may
          // contain arbitrary changes made by another client, so a full projection refresh is
          // the only safe boundary here. Normal acknowledgements above stay block-local.
          if (rebased.requiresFullProjectionRefresh) projection.replaceSnapshot(rebased.localSnapshot);
          setSnapshot(rebased.localSnapshot);
          outbox.retry(transaction.envelope.transactionId);
          syncState(rebased.localSnapshot, { dirty: !outbox.isEmpty, error: null });
        } catch (rebaseError) {
          if (rebaseError instanceof DocumentConflictError) {
            outbox.markConflicted(transaction.envelope.transactionId, rebaseError);
            conflictRef.current = rebaseError;
            writeLockedRef.current = true;
            syncState(snapshotRef.current, {
              dirty: true,
              editingLocked: true,
              conflicts: rebaseError.conflicts,
              error: rebaseError.message,
            });
          } else {
            outbox.markRetry(transaction.envelope.transactionId, rebaseError);
            reportError(rebaseError);
          }
        }
      } else {
        const retry = isRetryableError(error)
          ? outbox.markRetry(transaction.envelope.transactionId, error)
          : (outbox.markFailed(transaction.envelope.transactionId, error) ? { state: "failed" as const } : null);
        const busy = error instanceof ApiRequestError && error.status === 503 && error.code === "database_busy";
        const message = error instanceof Error ? error.message : String(error);
        // A busy server still accepts reads. Keep presence and remote updates
        // live while the outbox retries the original transaction in order.
        setState(current => ({
          ...current,
          offline: busy ? navigator.onLine === false : current.offline || isOfflineTransportError(error),
          busySave: busy ? (retry?.state === "failed" ? "failed" : "retrying") : null,
          error: retry?.state === "failed" ? "保存失败，已停止重试：" + message : busy ? null : message,
        }));
      }
    } finally {
      flightRef.current = false;
      persistOutbox();
      setState((current) => ({ ...current, saving: false, dirty: !outbox.isEmpty }));
      const delay = outbox.nextAttemptDelay();
      if (delay === null) {
        firstPendingAtRef.current = null;
        lastEditAtRef.current = null;
      } else if (delay > 0) {
        scheduleRetry(delay);
      } else {
        // A user may have continued typing while this request was in flight.
        // Respect the same idle/max-latency policy instead of immediately
        // sending the next local draft in a request storm.
        firstPendingAtRef.current = lastEditAtRef.current ?? Date.now();
        scheduleAutosave();
      }
    }
  }, [documentId, historyAdapter, outbox, persistOutbox, projection, replaceEngine, reportError, scheduleAutosave, scheduleRetry, syncState]);
  flushRef.current = flush;

  useEffect(() => {
    const reconnect = () => {
      if (conflictRef.current) return;
      const head = outbox.peek();
      if (head) { outbox.retry(head.envelope.transactionId); void flushRef.current(); }
      else void load();
    };
    const disconnected = () => { setState(current => ({ ...current, offline: true })); };
    window.addEventListener("online", reconnect);
    window.addEventListener("offline", disconnected);
    return () => { window.removeEventListener("online", reconnect); window.removeEventListener("offline", disconnected); };
  }, [load, outbox]);

  const flushAll = useCallback(async () => {
    const deadline = Date.now() + 30_000;
    while (!outbox.isEmpty || flightRef.current) {
      if (navigator.onLine === false) { setState(current => ({ ...current, offline: true })); return; }
      if (Date.now() >= deadline) {
        reportError("保存重试超时，请稍后重试");
        return;
      }
      if (!flightRef.current) {
        const pendingBefore = outbox.size;
        await flushRef.current();
        if (!flightRef.current && outbox.size >= pendingBefore) {
          if (outbox.blocked) return;
          const delay = outbox.nextAttemptDelay();
          if (delay === null) break;
          await new Promise((resolve) => setTimeout(resolve, Math.max(25, delay)));
        }
      }
      if (flightRef.current) await new Promise((resolve) => setTimeout(resolve, 20));
    }
  }, [outbox]);

  const updateContent = useCallback((id: string, content: RichText, coalesce = true) => {
    const normalized = coalesce ? normalizeTypedInput({ blockId: id }, content) : content;
    if (coalesce && richTextEquals(normalized, projection.getBlock(id)?.content ?? null)) return;
    dispatchCommand({ type: "replaceBlockText", blockId: id, content: normalized }, true, coalesce);
  }, [dispatchCommand, normalizeTypedInput, projection]);

  // Restore before the browser can accept a newer selection. A queued
  // animation frame could otherwise reselect an older range after the user
  // had already selected the next word or crossed a section boundary.
  const formattingSelection = useRef<{ snapshot: SnapshotEnvelope | null; restore: () => void } | null>(null);
  const afterFormatting = useCallback((restore: () => void) => {
    formattingSelection.current = {snapshot:snapshotRef.current, restore};
  }, []);
  useLayoutEffect(() => {
    const pending = formattingSelection.current;
    if (!pending) return;
    formattingSelection.current = null;
    if (pending.snapshot === snapshotRef.current && pending.snapshot?.artifact.artifactId === documentId) pending.restore();
  });

  const formatParagraphs = useCallback((blockIds: readonly string[], intent: ParagraphFormatIntent) => {
    const ranges = readBlockTextSelection();
    const blocks = [...new Set(blockIds)].flatMap((id) => {
      const block = projection.getBlock(id);
      return block ? [block] : [];
    });
    const commands = buildParagraphFormatCommands(blocks, intent);
    // A paragraph style change does not cancel a pending character preset
    // at the same caret. Non-formatting transactions still clear it.
    const caret = intent.type === "style" && !intent.toggle && !ranges.length ? readTypingCaret() : null;
    const pending = caret && !caret.cellId ? readTypingStyle() : null;
    const applied = commands.length > 0 && dispatchCommands(commands);
    if (applied && pending && caret) {
      const current = readTypingCaret();
      if (current?.blockId === caret.blockId && !current.cellId && current.offset === caret.offset)
        patchTypingStyle(pending);
    }
    if (applied && ranges.length > 0) afterFormatting(() => restoreBlockTextSelection(ranges));
    return applied;
  }, [afterFormatting, dispatchCommands, projection, patchTypingStyle, readTypingStyle]);

  const clearTableCells = useCallback((blockId: string, selection: TableSelection) => {
    const block = projection.getBlock(blockId);
    if (block?.data.type !== "table") return false;
    try {
      const commands = clearTableCellCommands(blockId, block.data.data, selection);
      return commands.length === 0 ? true : dispatchCommands(commands);
    } catch (error) {
      reportError(error);
      return false;
    }
  }, [dispatchCommands, projection, reportError]);

  const pasteTableCells = useCallback((blockId: string, selection: TableSelection, text: string) => {
    const block = projection.getBlock(blockId);
    if (block?.data.type !== "table") return false;
    try {
      const commands = pasteTableCellCommands(blockId, block.data.data, selection, text);
      return commands.length > 0 && dispatchCommands(commands);
    } catch (error) {
      reportError(error);
      return false;
    }
  }, [dispatchCommands, projection, reportError]);

  const insertParagraphBreak = useCallback((id: string, content: RichText, options: ParagraphBreakOptions = {}) => {
    const selection = readBlockTextRange();
    if (!selection) return null;
    const nextBlockId = `block-${randomId()}`;
    const payload = snapshotRef.current?.artifact.payload;
    const commands = buildParagraphBreakCommands({ projection, selection, nextBlockId, liveBlock: { blockId: id, content }, sections: payload?.kind === "document" ? payload.data.pageSemantics.sections : [], ...options });
    if (!dispatchCommands(commands)) return null;
    setState((current) => ({ ...current, activeBlockId: nextBlockId }));
    return nextBlockId;
  }, [dispatchCommands, projection]);

  const replaceTextSelection = useCallback((content: readonly RichText[], suppliedSelection?: BlockTextRange) => {
    const selection = suppliedSelection ?? readBlockTextRange();
    const payload = snapshotRef.current?.artifact.payload;
    if (!selection || payload?.kind !== "document") return null;
    const plan = buildTextReplacementCommands({ projection, selection, content,
      pageSemantics: payload.data.pageSemantics, createBlockId: () => `block-${randomId()}` });
    if (!plan || !dispatchCommands(plan.commands)) return null;
    setState((current) => ({ ...current, activeBlockId: plan.focus.blockId }));
    return plan.focus;
  }, [dispatchCommands, projection]);

  const replaceMixedTextSelection = useCallback((content: readonly RichText[], selection: BlockTextRange) => {
    const payload = engineRef.current?.readSnapshot().artifact.payload;
    if (payload?.kind !== "document") return null;
    const plan = mixedReplacement(payload.data, selection, content);
    if (!plan || !dispatchCommands(plan.commands)) return null;
    setState(current => ({ ...current, activeBlockId: plan.focus.blockId }));
    return plan.focus;
  }, [dispatchCommands]);

  const pasteRichContent = useCallback(async (html: string, selection: BlockTextRange | "document", images: readonly Blob[] = [], rtf?: string): Promise<BlockTextBoundary | null> => {
    const engine = engineRef.current;
    const payload = engine?.readSnapshot().artifact.payload;
    if (!engine || payload?.kind !== "document" || readOnlyRef.current || writeLockedRef.current) return null;
    const revision = engine.revision();
    const created: string[] = [];
    try {
      const wps = !images.length && !rtf && hasWpsPictures(html) && localWpsAvailable();
      const token = wps ? getCurrentAccessToken() : null;
      const checkPaste = () => {
        if ((wps && token !== getCurrentAccessToken()) || engineRef.current !== engine
          || engine.revision() !== revision || readOnlyRef.current || writeLockedRef.current)
          throw new Error("粘贴准备期间正文或权限已变化，原文已保留，请重新粘贴。");
      };
      if (wps) {
        html = await resolveWpsPictures(html, documentId);
        checkPaste();
      }
      const cellImageType = (type: string) => /^image\/(?:png|jpeg|gif|bmp)$/i.test(type);
      let available: Map<string, string> | undefined;
      const upload = async (file: Blob, inCell?: boolean) => {
        checkPaste();
        if (inCell && !cellImageType(file.type)) throw new Error("表格内请粘贴 PNG、JPEG、GIF 或 BMP 图片，原文已保留。");
        if (!file.type.startsWith("image/") || !file.size || file.size > 20_000_000) throw new Error("粘贴图片格式无效或超过20MB，原文已保留。");
        const asset = await api.uploadAsset(documentId, file, "clipboard-image");
        created.push(asset.assetId);
        return asset.assetId;
      };
      const markup = images.length && !html.trim() ? images.map(() => '<img src="cid:clipboard">').join("") : html;
      const blocks = await parseRichClipboard(markup, async image => {
        if (image.file) return upload(image.file, image.inCell);
        const url = new URL(image.source, location.href);
        const assetPath = `/api/artifacts/${encodeURIComponent(documentId)}/assets/`;
        if (url.origin === location.origin && url.pathname.startsWith(assetPath) && !url.pathname.slice(assetPath.length).includes("/")) {
          const id = decodeURIComponent(url.pathname.slice(assetPath.length));
          if (image.inCell) {
            available ??= new Map((await api.listAssets(documentId)).map(asset => [asset.assetId, asset.contentType]));
            if (!cellImageType(available.get(id) ?? "")) throw new Error("当前文档缺少对应的图片资源，原文已保留。");
          }
          return id;
        }
        if (!["https:", "http:", "data:", "blob:"].includes(url.protocol) || (url.protocol === "data:" && !image.source.startsWith("data:image/"))) throw new Error("图片来源不受支持，原文已保留。");
        const response = await fetch(url, { credentials: "omit", mode: "cors" });
        if (!response.ok) throw new Error("粘贴图片读取失败，原文已保留。");
        return upload(await response.blob(), image.inCell);
      }, undefined, (count, nested, floating) => {
        const notes = [
          nested && "嵌套表格将展开为一张可编辑的表格，使用合并单元格保留相邻内容。",
          count && `表格中有 ${count} 张图片，将放在对应的单元格中。`,
          floating && `${floating} 张浮动图片。正文支持左右环绕和可识别的栏内、段落偏移，其他布局按内容顺序排列，不保留页面坐标。`,
          "是否继续粘贴？取消将保留原文。",
        ];
        return window.confirm(notes.filter(Boolean).join("\n"));
      },
      selection !== "document" && !!selection.start.cellId && selection.start.cellId === selection.end.cellId, {files: images, rtf});
      checkPaste();
      const plan = richPasteCommands(projection, payload.data, selection, blocks);
      if (!plan) throw new Error("当前无法完成对象粘贴，原文已保留。");
      // The replacement may unmount the focused editable. Commit the new
      // trailing paragraph before the caller restores the caret.
      flushSync(() => {
        if (!dispatchCommands(plan.commands)) throw new Error("当前无法完成对象粘贴，原文已保留。");
        setState(current => ({ ...current, activeBlockId: plan.focus.blockId }));
      });
      return plan.focus;
    } catch (error) {
      await Promise.all(created.map(assetId => api.deleteAsset(documentId, assetId).catch(() => undefined)));
      reportError(error); return null;
    }
  }, [dispatchCommands, documentId, projection, reportError]);

  const mergeParagraphBoundary = useCallback((id: string, content: RichText, direction: "backward" | "forward") => {
    const selection = readBlockTextRange();
    if (!selection) return null;
    const payload = snapshotRef.current?.artifact.payload;
    const plan = buildParagraphMergeCommands({ projection, selection, direction, liveBlock: { blockId: id, content }, sections: payload?.kind === "document" ? payload.data.pageSemantics.sections : [] });
    if (!plan || !dispatchCommands(plan.commands)) return null;
    setState((current) => ({ ...current, activeBlockId: plan.focus.blockId }));
    return plan.focus;
  }, [dispatchCommands, projection]);

  const convertBlock = useCallback((id: string, kind: DocumentBlockKind) => {
    if (kind.type === "link") return;
    dispatchCommand({ type: "convertBlock", blockId: id, kind });
  }, [dispatchCommand]);

  const setBlockPresentation = useCallback((id: string, presentation: Record<string, unknown | null>) => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document") return;
    const block = projection.getBlock(id);
    if (!block) return;
    type PresentationPatch = Extract<DocumentCommand, { type: "setBlockPresentation" }>["patch"];
    const patch = {} as PresentationPatch;
    for (const [key, value] of Object.entries(presentation)) {
      switch (key) {
        case "align":
          if (value !== null && !["left", "center", "right", "justify"].includes(String(value))) {
            reportError("无效的段落对齐方式");
            return;
          }
          patch.align = value as PresentationPatch["align"];
          break;
        case "listType": {
          if (value !== null && value !== "bullet" && value !== "ordered") {
            reportError("无效的列表类型");
            return;
          }
          const level = presentation.listLevel;
          if (level !== undefined && level !== null && (typeof level !== "number" || !Number.isInteger(level) || level < 0 || level > 9)) {
            reportError("列表级别必须在 0 到 9 之间");
            return;
          }
          patch.list = value === null
            ? null
            : { kind: value, level: typeof level === "number" ? level : block.presentation.list?.level ?? 0 };
          break;
        }
        case "listLevel":
          // listType owns the canonical wire representation. A level without
          // a list kind is ignored rather than producing an incomplete patch.
          break;
        case "indentLevel":
        case "indentRight": {
          const side = key === "indentLevel" ? "indentStart" : "indentEnd";
          try { patch[side] = value === null ? null : parseIndent(value, side); }
          catch { reportError("无效的段落缩进"); return; }
          break;
        }
        case "firstLineIndent":
        case "hangingIndent":
          if (value !== null && (typeof value !== "number" || !Number.isFinite(value))) {
            reportError(`${key} 必须是有限数字`);
            return;
          }
          if (value !== null && (value as number) < 0) {
            reportError(`${key} 不能为负数`);
            return;
          }
          patch[key] = value as never;
          break;
        case "textAlignment":
          try { patch.textAlignment = value === null ? null : parseLineTextAlignment(value); }
          catch { reportError("无效的文本对齐方式"); return; }
          break;
        case "outlineLevel":
          if (value !== null && (typeof value !== "number" || !Number.isInteger(value) || value < 0 || value > 9)) {
            reportError("大纲级别必须为正文或 1 至 9 级");
            return;
          }
          patch.outlineLevel = value;
          break;
        case "tabStops":
          try { patch.tabStops = value === null ? null : parseTabStops(value); }
          catch { reportError("制表位无效"); return; }
          break;
        case "lineHeight":
          try { patch.lineHeight = value === null ? null : parseLineHeight(value); }
          catch {reportError("无效的行距");return;}
          break;
        case "spacingBefore":
        case "spacingAfter":
          try { patch[key] = value === null ? null : parseParagraphSpacing(value); }
          catch { reportError("无效的段落间距"); return; }
          break;
        case "pageBreakBefore":
        case "keepNext":
        case "widowControl":
        case "snapToGrid":
        case "contextualSpacing":
        case "kinsoku":
        case "wrapLatin":
        case "autoSpaceLatin":
        case "autoSpaceDigits":
        case "keepLines":
        case "wordBreak":
          if (value !== null && typeof value !== "boolean") {
            reportError(`${key} 必须是布尔`);
            return;
          }
          patch[key] = value as never;
          break;
        default:
          reportError(`不支持的段落属性：${key}`);
          return;
      }
    }
    if (Object.keys(patch).length > 0) dispatchCommand({ type: "setBlockPresentation", blockId: id, patch });
  }, [dispatchCommand, reportError]);

  const insertRelative = useCallback((id: string, offset: 0 | 1, kind: DocumentBlockKind = { type: "paragraph" }, presentation: Extract<DocumentCommand, { type: "setBlockPresentation" }>['patch'] = {}, initialContent: RichText = { text: "", runs: [] }) => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document") return null;
    const location = projection.findLocation(id);
    if (!location) return null;
    const block: DocumentBlock = {
      id: `block-${randomId()}`,
      kind,
      presentation: presentationFromCommandPatch(presentation),
      content: kind.type === "divider" ? null : initialContent,
      children: [],
      data: kind.type === "code"
        ? { type: "code", data: defaultCodeBlockConfig() }
        : kind.type === "todo"
          ? { type: "todo", data: { checked: false } }
          : kind.type === "link"
            ? { type: "link", data: { url: "https://example.com" } }
            : { type: "none" },
    };
    return dispatchCommand({ type: "insertBlock", block, parentId: location.parentId, index: location.index + offset }) ? block.id : null;
  }, [dispatchCommand]);

  const insertLinkAfter = useCallback((id: string, url: string, label?: string): string | null => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document") return null;
    const location = projection.findLocation(id);
    if (!location) return null;
    const blockId = `block-${randomId()}`;
    const text = label?.trim() || url;
    const inserted = dispatchCommand({
      type: "insertLink",
      blockId,
      content: { text, runs: [] },
      url,
      parentId: location.parentId,
      index: location.index + 1,
    });
    return inserted ? blockId : null;
  }, [dispatchCommand, projection]);

  const insertAfter = useCallback((id: string, kind: DocumentBlockKind = { type: "paragraph" }, presentation: Extract<DocumentCommand, { type: "setBlockPresentation" }>['patch'] = {}, initialContent?: RichText) => (
    insertRelative(id, 1, kind, presentation, initialContent)
  ), [insertRelative]);

  const insertBefore = useCallback((id: string, kind: DocumentBlockKind = { type: "paragraph" }, presentation: Extract<DocumentCommand, { type: "setBlockPresentation" }>['patch'] = {}) => (
    insertRelative(id, 0, kind, presentation)
  ), [insertRelative]);

  const insertCloudFilesAfter = useCallback(async (id: string, revision: number, files: CloudSelection[], signal: AbortSignal) => {
    const engine = engineRef.current;
    const generation = loadGenerationRef.current;
    const anchor = projection.findLocation(id);
    const stillValid = () => !signal.aborted && generation === loadGenerationRef.current &&
      loadedArtifactRef.current === documentId && !readOnlyRef.current && !writeLockedRef.current &&
      engineRef.current === engine && engine?.revision() === revision;
    const moved = "正文或编辑权限已变化，请关闭后重新选择插入位置。";
    if (!files.length || !anchor || !engine || !stillValid()) throw new Error(moved);
    const staged: ArtifactAsset[] = [];
    let applied = false;
    try {
      // Keep the user's selection order. An incomplete transfer must not produce
      // a partial revision, and assets belonging to local recovery must survive.
      for (const item of files) {
        staged.push(await api.stageCloudFile(documentId, item));
        if (!stillValid()) throw new Error(moved);
      }
      const ids = staged.map(() => `block-${randomId()}`);
      const commands: DocumentCommand[] = staged.map(({ assetId, fileName, size }, i) => ({
        type: "insertAttachment", blockId: ids[i]!, parentId: anchor.parentId, index: anchor.index + 1 + i,
        attachment: { assetId, fileName, size },
      }));
      const ok = dispatchCommands(commands);
      applied = ok || engine.revision() !== revision;
      if (!ok) throw new Error("无法插入附件，请检查文档的保存状态。");
      return ids[0]!;
    } finally {
      if (!applied) await Promise.all(staged.map(asset => api.deleteAsset(documentId, asset.assetId).catch(() => undefined)));
    }
  }, [dispatchCommands, documentId, projection]);

  const insertAttachmentAfter = useCallback(async (id: string, file: File, kind?: "video"): Promise<string | null> => {
    const generation = loadGenerationRef.current;
    const anchor = projection.findLocation(id);
    if (!anchor || loadedArtifactRef.current !== documentId || readOnlyRef.current || writeLockedRef.current) return null;
    const currentPosition = () => {
      if (generation !== loadGenerationRef.current || loadedArtifactRef.current !== documentId
        || readOnlyRef.current || writeLockedRef.current) return null;
      const position = projection.findLocation(id);
      return position && position.parentId === anchor.parentId ? position : null;
    };
    try {
      if (kind === "video") {
        file = await prepareVideo(file);
        if (!currentPosition()) throw new Error("视频检查期间插入位置或权限已变更，请重试。");
      }
      const asset = await api.uploadAsset(documentId, file, file.name);
      const currentSession = generation === loadGenerationRef.current && loadedArtifactRef.current === documentId;
      const position = currentPosition();
      if (position) {
        const blockId = `block-${randomId()}`;
        const before = engineRef.current?.revision();
        const inserted = dispatchCommand({
          type: "insertAttachment", blockId, parentId: position.parentId, index: position.index + 1,
          attachment: { assetId: asset.assetId, fileName: asset.fileName, size: asset.size },
        });
        if (inserted) return blockId;
        // If the engine applied the batch before a projection or outbox error,
        // the staged asset may already belong to a recoverable local revision.
        if (before !== engineRef.current?.revision()) return null;
      } else if (currentSession) {
        reportError("上传期间插入位置已变动，请重新选择附件的插入位置。");
      }
      await api.deleteAsset(documentId, asset.assetId).catch(() => undefined);
    } catch (error) {
      if (generation === loadGenerationRef.current) reportError(error);
    }
    return null;
  }, [dispatchCommand, documentId, projection, reportError]);

  const insertPastedImage = useCallback(async (id: string, file: File, placement: "selection" | "after" = "selection"): Promise<string | null> => {
    const initial = snapshotRef.current;
    if (readOnlyRef.current || writeLockedRef.current || !initial || initial.artifact.payload.kind !== "document" || !file.type.startsWith("image/")) return null;
    const source = projection.getBlock(id);
    const initialLocation = projection.findLocation(id);
    if (!source || !initialLocation) return null;
    // Capture before uploading: neither a moved caret nor an intervening edit
    // may retarget this paste while the network request is pending.
    const selection = placement === "after" ? null : readBlockTextRange();
    if (placement === "selection" && !selection && typeof window !== "undefined" && window.getSelection()?.isCollapsed === false) {
      reportError("当前选区不支持粘贴图片，原内容已保留。请在正文文字内重新选择。");
      return null;
    }
    const revision = engineRef.current?.revision();

    try {
      const asset = await api.uploadAsset(documentId, file, file.name || "pasted-image.png");
      const latestSource = projection.getBlock(id);
      const location = projection.findLocation(id);
      if (loadedArtifactRef.current !== documentId || !latestSource || !location || engineRef.current?.revision() !== revision) {
        await api.deleteAsset(documentId, asset.assetId).catch(() => undefined);
        reportError("图片上传期间文档已更改，原内容已保留。请重新粘贴图片。");
        return null;
      }

      const imageBlockId = `block-${randomId()}`;
      const commands = selection ? buildImageSelectionInsertCommands({
        projection, selection, pageSemantics: initial.artifact.payload.data.pageSemantics,
        imageBlockId, suffixBlockId: `block-${randomId()}`, assetId: asset.assetId, alt: file.name || "粘贴图片",
      }) : buildPastedImageInsertCommands({
        source: latestSource,
        insertAfter: placement === "after",
        parentId: location.parentId ?? null,
        index: location.index,
        imageBlockId,
        assetId: asset.assetId,
        alt: file.name || "粘贴图片",
      });
      if (commands && dispatchCommands(commands)) return imageBlockId;
      await api.deleteAsset(documentId, asset.assetId).catch(() => undefined);
      if (!commands) reportError("当前选区不支持粘贴图片，原内容已保留。请在正文文字内重新选择。");
      return null;
    } catch (error) {
      reportError(error);
      return null;
    }
  }, [dispatchCommands, documentId, projection, reportError]);

  const setImageConfig = useCallback((id: string, patch: Extract<DocumentCommand, { type: "setImageConfig" }>['patch']) => {
    if (Object.keys(patch).length > 0) dispatchCommand({ type: "setImageConfig", blockId: id, patch });
  }, [dispatchCommand]);

  // Upload immutable resources first and dispatch only once. A stale selection
  // or partial upload must not leave some of the blocks replaced.
  const replaceImageAssets = useCallback(async (items: readonly ImageReplacement[], signal?: AbortSignal) => {
    if (!items.length || readOnlyRef.current || writeLockedRef.current) return false;
    const uploaded: string[] = [];
    let applied = false;
    const current = ({ id, expectedAssetId }: ImageReplacement) => {
      signal?.throwIfAborted();
      if (readOnlyRef.current || writeLockedRef.current) throw new Error("当前无法修改文档");
      const block = projection.getBlock(id);
      if (block?.data.type !== "image" || block.data.data.assetId !== expectedAssetId) {
        throw new Error("处理期间图片已更改或删除，未替换图片。请重新选择。");
      }
      return block.data.data;
    };
    try {
      if (new Set(items.map(item => item.id)).size !== items.length) throw new Error("图片选区重复");
      items.forEach(current);
      for (const item of items) {
        current(item);
        if (!item.file.type.startsWith("image/")) throw new Error("只能替换为图片文件");
        const asset = await api.uploadAsset(documentId, item.file, item.file.name || "image.webp");
        uploaded.push(asset.assetId);
      }
      const commands = items.map((item,i): DocumentCommand => {
        const image = current(item);
        return { type:"setImageConfig", blockId:item.id, patch:{
          assetId:uploaded[i], originalAssetId:image.originalAssetId ?? image.assetId,
        } };
      });
      applied = dispatchCommands(commands);
      return applied;
    } catch (error) {
      if (!signal?.aborted) reportError(error);
      return false;
    } finally {
      if (!applied) await Promise.all(uploaded.map(id=>api.deleteAsset(documentId,id).catch(()=>undefined)));
    }
  }, [dispatchCommands, documentId, projection, reportError]);

  const replaceImageAsset = useCallback((id:string,file:File,expectedAssetId:string) =>
    replaceImageAssets([{id,file,expectedAssetId}]), [replaceImageAssets]);

  const assetUrl = useCallback((assetId: string) => api.assetUrl(documentId, assetId), [documentId]);

  const insertTableAfter = useCallback((id: string, rows = 2, columns = 2) => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document") return null;
    const location = projection.findLocation(id);
    if (!location) return null;
    const safeRows = Math.max(1, Math.min(20, Math.floor(rows)));
    const safeColumns = Math.max(1, Math.min(12, Math.floor(columns)));
    const columnIds = Array.from({ length: safeColumns }, () => `column-${randomId()}`);
    const data: BlockData = {
      type: "table",
      data: {
        columns: columnIds.map((columnId) => ({ id: columnId, width: null })),
        rows: Array.from({ length: safeRows }, () => ({
          id: `row-${randomId()}`,
          height: null,
          cells: columnIds.map(() => ({ id: `cell-${randomId()}`, content: { text: "", runs: [] } })),
        })),
        mergedRanges: [],
      },
    };
    const block: DocumentBlock = {
      id: `block-${randomId()}`,
      kind: { type: "table" },
      presentation: defaultBlockPresentation(),
      content: null,
      children: [],
      data,
    };
    return dispatchCommand({ type: "insertBlock", block, parentId: location.parentId, index: location.index + 1 }) ? block.id : null;
  }, [dispatchCommand]);

  const updateTableCell = useCallback((blockId: string, rowId: string, cellId: string, content: RichText, coalesce = true, images?: TableCellImage[]) => {
    const normalized = coalesce ? normalizeTypedInput({ blockId, rowId, cellId }, content) : content;
    if (coalesce && richTextEquals(normalized, contentForTyping({ blockId, rowId, cellId }))) return;
    dispatchCommand({ type: "replaceTableCellText", blockId, rowId, cellId, content: normalized, images }, true, coalesce);
  }, [contentForTyping, dispatchCommand, normalizeTypedInput]);

  const patchTableCellInlineRange = useCallback((
    blockId: string,
    rowId: string,
    cellId: string,
    range: TextRange,
    patch: InlineStylePatch,
  ) => {
    dispatchCommand({ type: "patchTableCellInlineRange", blockId, rowId, cellId, range, patch });
  }, [dispatchCommand]);

  const formatTableCells = useCallback((
    blockId: string,
    selection: Extract<DocumentCommand, { type: "formatTableCells" }>["selection"],
    patch: Extract<DocumentCommand, { type: "formatTableCells" }>["patch"],
  ) => {
    dispatchCommand({ type: "formatTableCells", blockId, selection, patch });
  }, [dispatchCommand]);

  const setTableBorders = useCallback((
    blockId: string,
    selection: Extract<DocumentCommand, { type: "setTableBorders" }>["selection"],
    patch: TableBorderPatch,
  ) => {
    dispatchCommand({ type: "setTableBorders", blockId, selection, patch });
  }, [dispatchCommand]);

  const applyTableBorderPreset = useCallback((
    blockId: string,
    selection: Extract<DocumentCommand, { type: "applyTableBorderPreset" }>['selection'],
    preset: TableBorderPreset,
    border?: TableBorder,
  ) => {
    dispatchCommand({ type: "applyTableBorderPreset", blockId, selection, preset, border });
  }, [dispatchCommand]);

  const setTodoChecked = useCallback((id: string, checked: boolean) => {
    dispatchCommand({ type: "setTodoChecked", blockId: id, checked });
  }, [dispatchCommand]);

  const convertToLink = useCallback((id: string, url: string) => {
    dispatchCommand({ type: "convertToLink", blockId: id, url });
  }, [dispatchCommand]);

  const setLinkTarget = useCallback((id: string, url: string) => {
    dispatchCommand({ type: "setLinkTarget", blockId: id, url });
  }, [dispatchCommand]);

  const setCodeConfig = useCallback((id: string, config: CodeBlockConfig) => {
    dispatchCommand({ type: "setCodeConfig", blockId: id, config });
  }, [dispatchCommand]);

  // In protected forms, derive the complete extension from the existing
  // projection. The caller can supply only a value, never a new definition.
  const setPromptValue = useCallback((id: string, value: string, runs: PromptRun[], typing: boolean) => {
    const raw = promptControl(projection.getBlock(id));
    if (!raw) return;
    const next: Record<string, unknown> = { ...raw, value };
    if (runs.length) next.promptRunsV1 = runs;
    else delete next.promptRunsV1;
    const data = { typeId: "oo.control", raw: next };
    dispatchCommands([{ type: "setExtensionData", blockId: id, data }], true, typing, true);
  }, [dispatchCommands, projection]);

  const setExtensionData = useCallback((id: string, data: BlockExtension) => {
    return dispatchCommand({ type: "setExtensionData", blockId: id, data });
  }, [dispatchCommand]);

  const insertExtensionAfter = useCallback((id: string, typeId: string, raw: unknown): string | null => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document") return null;
    const location = projection.findLocation(id);
    if (!location) return null;
    const block: DocumentBlock = {
      id: `block-${randomId()}`,
      kind: { type: "extension", typeId },
      presentation: defaultBlockPresentation(),
      content: null,
      children: [],
      data: { type: "extension", data: { typeId, raw } },
    };
    return dispatchCommand({ type: "insertBlock", block, parentId: location.parentId, index: location.index + 1 }) ? block.id : null;
  }, [dispatchCommand, projection]);

  const insertSectionBreakAfter = useCallback((id: string, type: NonNullable<DocumentSection["breakType"]>) => {
    const payload = snapshotRef.current?.artifact.payload;
    if (payload?.kind !== "document") return null;
    const { root, pageSemantics: { sections } } = payload.data;
    const index = root.indexOf(id);
    if (index < 0) { reportError("请在正文顶层段落中插入分节符"); return null; }
    const starts = new Set(root.slice(0, index + 1));
    let current = sections.length - 1;
    while (current >= 0 && !starts.has(sections[current].startBlockId)) current--;
    const base: DocumentSection = sections[current] ?? {
      id: "section-" + randomId(), startBlockId: root[0], pageSetup: null,
      header: null, footer: null, pageNumbering: null,
    };
    const nextBlockId = "block-" + randomId();
    const selection = readBlockTextRange();
    const commands: DocumentCommand[] = selection?.start.blockId === id && selection.end.blockId === id &&
      projection.getBlock(id)?.kind.type === "paragraph"
      ? buildParagraphBreakCommands({ projection, selection, nextBlockId, sections })
      : [{ type: "insertBlock", parentId: null, index: index + 1, block: {
          id: nextBlockId, kind: { type: "paragraph" }, children: [], data: { type: "none" },
          presentation: defaultBlockPresentation(), content: { text: "", runs: [] },
        } }];
    if (!commands.length) return null;
    if (current < 0) commands.push({ type: "upsertSection", index: 0, section: base });
    commands.push({ type: "upsertSection", index: Math.max(0, current) + 1, section: {
      ...base, id: "section-" + randomId(), startBlockId: nextBlockId, breakType: type, pageNumbering: null,
    } });
    if (!dispatchCommands(commands)) return null;
    setState(state => ({ ...state, activeBlockId: nextBlockId }));
    return nextBlockId;
  }, [dispatchCommands, projection, reportError]);

  const insertPageBreakAfter = useCallback((id: string): string | null => {
    return insertRelative(id, 1, { type: "paragraph" }, { pageBreakBefore: true }, { text: "", runs: [] });
  }, [insertRelative]);

  const moveBlock = useCallback((id: string, parentId: string | null, index: number): boolean => {
    return dispatchCommand({ type: "moveBlock", blockId: id, parentId, index });
  }, [dispatchCommand]);

  const moveBlockByOffset = useCallback((id: string, delta: -1 | 1): boolean => {
    const targets = projection.siblingMoves(id);
    if (!targets) return false;
    const index = delta === -1 ? targets.up : targets.down;
    if (index === null) return false;
    return dispatchCommand({ type: "moveBlock", blockId: id, parentId: targets.parentId, index });
  }, [dispatchCommand, projection]);

  const duplicateBlock = useCallback((id: string): string | null => {
    const source = projection.getBlock(id);
    const location = projection.findLocation(id);
    if (!source || !location) return null;
    const cloned = cloneBlockWithFreshIds(source);
    return dispatchCommand({ type: "insertBlock", block: cloned, parentId: location.parentId, index: location.index + 1 })
      ? cloned.id
      : null;
  }, [dispatchCommand, projection]);

  const insertTableRow = useCallback((blockId: string, boundaryIndex?: number) => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document") return;
    const block = projection.getBlock(blockId);
    if (!block || block.data.type !== "table" || block.data.data.rows.length >= 100) return;
    const index = Math.max(0, Math.min(boundaryIndex ?? block.data.data.rows.length, block.data.data.rows.length));
    dispatchCommand({
      type: "insertTableRow",
      blockId,
      index,
      row: {
        id: `row-${randomId()}`,
        height: null,
        cells: block.data.data.columns.map(() => ({ id: `cell-${randomId()}`, content: { text: "", runs: [] } })),
      },
    });
  }, [dispatchCommand]);

  const insertTableColumn = useCallback((blockId: string, boundaryIndex?: number) => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document") return;
    const block = projection.getBlock(blockId);
    if (!block || block.data.type !== "table" || block.data.data.columns.length >= 20) return;
    const index = Math.max(0, Math.min(boundaryIndex ?? block.data.data.columns.length, block.data.data.columns.length));
    dispatchCommand({
      type: "insertTableColumn",
      blockId,
      index,
      column: { id: `column-${randomId()}`, width: null },
      cells: block.data.data.rows.map(() => ({ id: `cell-${randomId()}`, content: { text: "", runs: [] } })),
    });
  }, [dispatchCommand]);

  const deleteTableRow = useCallback((blockId: string, rowIndex: number) => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document") return;
    const block = projection.getBlock(blockId);
    if (!block || block.data.type !== "table" || block.data.data.rows.length <= 1) return;
    const index = Math.max(0, Math.min(Math.floor(rowIndex), block.data.data.rows.length - 1));
    dispatchCommand({ type: "deleteTableRow", blockId, rowId: block.data.data.rows[index].id });
  }, [dispatchCommand]);

  const deleteTableColumn = useCallback((blockId: string, columnIndex: number) => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document") return;
    const block = projection.getBlock(blockId);
    if (!block || block.data.type !== "table" || block.data.data.columns.length <= 1) return;
    const index = Math.max(0, Math.min(Math.floor(columnIndex), block.data.data.columns.length - 1));
    dispatchCommand({ type: "deleteTableColumn", blockId, columnId: block.data.data.columns[index].id });
  }, [dispatchCommand]);

  const setTableColumnWidth = useCallback((blockId: string, columnId: string, width: number) => {
    dispatchCommand({ type: "setTableColumnWidth", blockId, columnId, width });
  }, [dispatchCommand]);

  const setTableColumnWidths = useCallback((blockId: string, leftColumnId: string, leftWidth: number, rightColumnId: string, rightWidth: number) => {
    dispatchCommands([
      { type: "setTableColumnWidth", blockId, columnId: leftColumnId, width: leftWidth },
      { type: "setTableColumnWidth", blockId, columnId: rightColumnId, width: rightWidth },
    ]);
  }, [dispatchCommands]);

  const setTableRowHeight = useCallback((blockId: string, rowId: string, height: number) => {
    dispatchCommand({ type: "setTableRowHeight", blockId, rowId, height });
  }, [dispatchCommand]);

  const applyTableProperties = useCallback((blockId: string, expectedTable: string, commands: DocumentCommand[]): boolean => {
    const block = projection.getBlock(blockId);
    if (block?.data.type !== "table" || JSON.stringify(block.data.data) !== expectedTable) return false;
    return commands.length === 0 || dispatchCommands(commands);
  }, [dispatchCommands, projection]);

  const mergeTableCells = useCallback((blockId: string, range: Extract<DocumentCommand, { type: "mergeTableCells" }>['range']) => {
    dispatchCommand({ type: "mergeTableCells", blockId, range });
  }, [dispatchCommand]);

  const splitTableCells = useCallback((blockId: string, range: Extract<DocumentCommand, { type: "splitTableCells" }>['range']) => {
    dispatchCommand({ type: "splitTableCells", blockId, range });
  }, [dispatchCommand]);

  const setPageAppearance = useCallback<BlockSessionApi["setPageAppearance"]>((appearance) => {
    return dispatchCommand({ type: "setPageAppearance", appearance });
  }, [dispatchCommand]);
  const setPageSetup = useCallback((pageSetup: ArtifactPageSetup | null, sectionPatch?: Partial<ArtifactPageSetup>) => {
    const commands: DocumentCommand[] = [{ type: "setPageSetup", pageSetup }];
    const payload = snapshotRef.current?.artifact.payload;
    if (sectionPatch && payload?.kind === "document") {
      payload.data.pageSemantics.sections.forEach((section, index) => {
        if (!section.pageSetup) return;
        const setup = { ...section.pageSetup, ...sectionPatch };
        commands.push({ type: "upsertSection", section: { ...section, pageSetup: setup }, index });
      });
    }
    dispatchCommands(commands);
  }, [dispatchCommands]);

  const upsertSection = useCallback((section: DocumentSection, index: number) => {
    dispatchCommand({ type: "upsertSection", section, index });
  }, [dispatchCommand]);

  const deleteSection = useCallback((sectionId: string) => {
    dispatchCommand({ type: "deleteSection", sectionId });
  }, [dispatchCommand]);

  const upsertNote = useCallback((noteKind: "footnote" | "endnote", note: DocumentNote) => {
    dispatchCommand({ type: "upsertNote", noteKind, note });
  }, [dispatchCommand]);

  const deleteNote = useCallback((noteKind: "footnote" | "endnote", noteId: string) => {
    dispatchCommand({ type: "deleteNote", noteKind, noteId });
  }, [dispatchCommand]);

  const clearDocument = useCallback((replacement?: RichText | readonly RichText[]) => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document") return false;
    const content = replacement === undefined ? [] : "text" in replacement ? [replacement] : replacement;
    const commands = buildDocumentReplacementCommands(projection, current.artifact.payload.data.pageSemantics, content, () => `block-${randomId()}`);
    if (!dispatchCommands(commands)) return false;
    setState((value) => ({ ...value, activeBlockId: projection.getStructureSnapshot().root[0] ?? null }));
    return true;
  }, [dispatchCommands, projection]);

  const deleteBlock = useCallback((id: string) => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document") return;
    const root = projection.getStructureSnapshot().root;
    if (root.length === 1 && root[0] === id) {
      // The last object still has to be deletable. Keep an editable paragraph
      // and the first section's page bands in the same undoable transaction.
      if (projection.getBlock(id)?.content === null) clearDocument();
      return;
    }
    const location = projection.findLocation(id);
    const siblings = location?.parentId ? (projection.getBlock(location.parentId)?.children ?? []) : root;
    const fallbackActive = location
      ? (siblings[location.index + 1] ?? siblings[location.index - 1] ?? location.parentId ?? root.find((item) => item !== id) ?? null)
      : (root.find((item) => item !== id) ?? null);
    if (dispatchCommand({ type: "deleteBlock", blockId: id })) {
      setState((current) => (current.activeBlockId && !projection.getBlock(current.activeBlockId)
        ? { ...current, activeBlockId: fallbackActive && projection.getBlock(fallbackActive) ? fallbackActive : projection.getStructureSnapshot().root[0] ?? null }
        : current));
    }
  }, [clearDocument, dispatchCommand, projection]);

  const deleteTextSelection = useCallback((): string | null => {
    const current = snapshotRef.current;
    const ranges = readBlockTextSelection();
    if (!current || current.artifact.payload.kind !== "document" || ranges.length === 0) return null;
    const blocks = new Map(ranges.map(({ blockId }) => [blockId, projection.getBlock(blockId)] as const));
    const first = ranges[0];
    const firstBlock = blocks.get(first.blockId);
    if (!firstBlock?.content) return null;
    if (ranges.length === 1) {
      const length = Array.from(firstBlock.content.text).length;
      const nextContent = concatRichText(
        sliceRichText(firstBlock.content, 0, first.start),
        sliceRichText(firstBlock.content, first.end, length),
      );
      if (nextContent.text === firstBlock.content.text && JSON.stringify(nextContent.runs) === JSON.stringify(firstBlock.content.runs)) return null;
      return dispatchCommands([{ type: "replaceBlockText", blockId: first.blockId, content: nextContent }]) ? first.blockId : null;
    }

    const last = ranges[ranges.length - 1];
    const lastBlock = blocks.get(last.blockId);
    if (!lastBlock?.content) return null;
    const firstLength = Array.from(firstBlock.content.text).length;
    const lastLength = Array.from(lastBlock.content.text).length;
    // Keep the unselected prefix and suffix in the first block. Removing the
    // intervening blocks as one command batch preserves undo/autosave atomicity.
    const merged = concatRichText(
      sliceRichText(firstBlock.content, 0, first.start),
      sliceRichText(lastBlock.content, last.end, lastLength),
    );
    const commands: DocumentCommand[] = [{ type: "replaceBlockText", blockId: first.blockId, content: merged }];
    const seen = new Set<string>([first.blockId]);
    for (const range of ranges.slice(1)) {
      if (seen.has(range.blockId)) continue;
      seen.add(range.blockId);
      commands.push({ type: "deleteBlock", blockId: range.blockId });
    }
    // A selection may end at the first block's end and begin at the last
    // block's start; this still intentionally leaves one editable block.
    if (firstLength === first.start && merged.text.length === 0 && commands.length === 1) return null;
    return dispatchCommands(commands) ? first.blockId : null;
  }, [dispatchCommands]);

  const tableFormattingTarget = useCallback((supplied?: ToolbarInlineSelection): TableInlineTarget | null => (
    isTableInlineSelection(supplied) ? supplied : supplied === undefined ? readNativeTableInlineTarget() : null
  ), []);

  const tableFormattingStyles = useCallback((target: TableInlineTarget): InlineStyle[] => {
    const block = projection.getBlock(target.blockId);
    return block?.data.type === "table" ? tableInlineStyles(block.data.data, target) : [];
  }, [projection]);

  const patchTableFormatting = useCallback((target: TableInlineTarget, patch: InlineStylePatch) => {
    const applied = dispatchCommand(tableInlineCommand(target, patch));
    if (applied && target.textRange) afterFormatting(() => {
      const root = documentSelectionRoot()?.querySelector<HTMLElement>(`[data-block-id="${CSS.escape(target.blockId)}"]`);
      if (root) restoreTableCellTextSelection(root, target.textRange!);
    });
    return applied;
  }, [afterFormatting, dispatchCommand]);

  const mixedFormattingRanges = useCallback((supplied?: ToolbarInlineSelection) => {
    const current = snapshotRef.current;
    if (!current || current.artifact.payload.kind !== "document" || isTableInlineSelection(supplied)) return null;
    if (supplied) return supplied.some(range => range.cellId) ? supplied : null;
    const mixed = readMixedTextRange();
    return mixed ? mixedInlineRanges(current.artifact.payload.data, mixed) : null;
  }, []);
  const applyMixedFormatting = useCallback((ranges: readonly import("../utils/blockSelection.js").BlockTextSelection[], patch: InlineStylePatch) => {
    const commands = ranges.map(range => inlineRangeCommand(range, patch));
    if (commands.length && dispatchCommands(commands)) afterFormatting(() => restoreInlineRanges(ranges));
  }, [afterFormatting, dispatchCommands]);
  const mixedFormattingStyles = useCallback((ranges: readonly import("../utils/blockSelection.js").BlockTextSelection[]) => ranges.flatMap(range => inlineRangeStyles(projection.getBlock(range.blockId), range)), [projection]);

  const toggleMark = useCallback((mark: "bold" | "italic" | "underline" | "strikethrough", suppliedRanges?: ToolbarInlineSelection, rememberedLine?: UnderlineStyle) => {
    const patchFor = (enabled: boolean): InlineStylePatch =>
      mark === "underline" && enabled && rememberedLine
        ? { underline: true, underlineStyle: rememberedLine === "solid" ? null : rememberedLine }
        : { [mark]: enabled };
    const mixed = mixedFormattingRanges(suppliedRanges);
    if (mixed) { const styles = mixedFormattingStyles(mixed); if (styles.length) applyMixedFormatting(mixed, patchFor(!styles.every(style => style[mark]))); return; }
    const target = tableFormattingTarget(suppliedRanges);
    if (target) {
      const styles = tableFormattingStyles(target);
      if (styles.length > 0) patchTableFormatting(target, patchFor(!styles.every((style) => style[mark])));
      return;
    }
    const current = snapshotRef.current;
    const ranges = isTableInlineSelection(suppliedRanges) ? [] : suppliedRanges ?? readBlockTextSelection();
    if (!current || current.artifact.payload.kind !== "document") return;
    if (ranges.length === 0) {
      const style = suppliedRanges === undefined ? caretFormatting() : null;
      if (style) patchTypingStyle(patchFor(!style[mark]));
      return;
    }
    const blocks = new Map(ranges.map(({ blockId }) => [blockId, projection.getBlock(blockId)] as const));
    const enabled = ranges.some(({ blockId, start, end }) => {
      const block = blocks.get(blockId);
      return Boolean(block?.content && !isRichTextRangeMarked(block.content, start, end, mark));
    });
    const commands = ranges.flatMap(({ blockId, start, end }) => {
      const block = blocks.get(blockId);
      return block?.content
        ? [{
            type: "patchInlineRange" as const,
            blockId,
            range: { start, end },
            patch: patchFor(enabled),
          }]
        : [];
    });
    if (commands.length > 0 && dispatchCommands(commands)) afterFormatting(() => restoreBlockTextSelection(ranges));
  }, [afterFormatting, applyMixedFormatting, mixedFormattingRanges, mixedFormattingStyles, caretFormatting, dispatchCommands, patchTableFormatting, patchTypingStyle, tableFormattingStyles, tableFormattingTarget]);

  const toggleVerticalAlign = useCallback((value: "superscript" | "subscript", suppliedRanges?: ToolbarInlineSelection) => {
    const mixed = mixedFormattingRanges(suppliedRanges);
    if (mixed) { const styles = mixedFormattingStyles(mixed); if (styles.length) applyMixedFormatting(mixed, { verticalAlign: styles.every(style => style.verticalAlign === value) ? null : value }); return; }
    const target = tableFormattingTarget(suppliedRanges);
    if (target) {
      const styles = tableFormattingStyles(target);
      if (styles.length > 0) patchTableFormatting(target, { verticalAlign: styles.every((style) => style.verticalAlign === value) ? null : value });
      return;
    }
    const current = snapshotRef.current;
    const ranges = isTableInlineSelection(suppliedRanges) ? [] : suppliedRanges ?? readBlockTextSelection();
    if (!current || current.artifact.payload.kind !== "document") return;
    if (ranges.length === 0) {
      const style = suppliedRanges === undefined ? caretFormatting() : null;
      if (style) patchTypingStyle({ verticalAlign: style.verticalAlign === value ? null : value });
      return;
    }
    const blocks = new Map(ranges.map(({ blockId }) => [blockId, projection.getBlock(blockId)] as const));
    // Re-applying the align the whole selection already carries removes it; any other
    // state (baseline, the opposite align, or a mixed range) applies the requested one.
    const enabled = ranges.some(({ blockId, start, end }) => {
      const block = blocks.get(blockId);
      return Boolean(block?.content && !isRichTextRangeVerticalAligned(block.content, start, end, value));
    });
    const commands = ranges.flatMap(({ blockId, start, end }) => {
      const block = blocks.get(blockId);
      return block?.content
        ? [{
            type: "patchInlineRange" as const,
            blockId,
            range: { start, end },
            patch: { verticalAlign: enabled ? value : null },
          }]
        : [];
    });
    if (commands.length > 0 && dispatchCommands(commands)) afterFormatting(() => restoreBlockTextSelection(ranges));
  }, [afterFormatting, applyMixedFormatting, mixedFormattingRanges, mixedFormattingStyles, caretFormatting, dispatchCommands, patchTableFormatting, patchTypingStyle, tableFormattingStyles, tableFormattingTarget]);

  const setInlineAttrs = useCallback((attrs: Record<string, unknown | null>, suppliedRanges?: ToolbarInlineSelection) => {
    const current = snapshotRef.current;
    const ranges = isTableInlineSelection(suppliedRanges) ? [] : suppliedRanges ?? readBlockTextSelection();
    if (!current || current.artifact.payload.kind !== "document") return;
    const patch = toInlineStylePatch(attrs);
    if (!patch) {
      reportError("不支持的行内格式属性");
      return;
    }
    const mixed = mixedFormattingRanges(suppliedRanges);
    if (mixed) { applyMixedFormatting(mixed, patch); return; }
    const target = tableFormattingTarget(suppliedRanges);
    if (target) { patchTableFormatting(target, patch); return; }
    if (ranges.length === 0) {
      if (suppliedRanges === undefined) patchTypingStyle(patch);
      return;
    }
    const blocks = new Map(ranges.map(({ blockId }) => [blockId, projection.getBlock(blockId)] as const));
    const commands = ranges.flatMap(({ blockId, start, end }) => {
      const block = blocks.get(blockId);
      return block?.content
        ? [{ type: "patchInlineRange" as const, blockId, range: { start, end }, patch }]
        : [];
    });
    if (commands.length > 0 && dispatchCommands(commands)) afterFormatting(() => restoreBlockTextSelection(ranges));
  }, [afterFormatting, applyMixedFormatting, mixedFormattingRanges, dispatchCommands, patchTableFormatting, patchTypingStyle, reportError, tableFormattingTarget]);

  const captureInlineAttrs = useCallback((suppliedRanges?: ToolbarInlineSelection): Record<string, unknown> | null => {
    const mixed = mixedFormattingRanges(suppliedRanges);
    if (mixed) { const style = mixedFormattingStyles(mixed)[0]; return style ? { ...style } : null; }
    const target = tableFormattingTarget(suppliedRanges);
    if (target) {
      const style = tableFormattingStyles(target)[0];
      return style ? { ...style } : null;
    }
    const current = snapshotRef.current;
    const range = (isTableInlineSelection(suppliedRanges) ? [] : suppliedRanges ?? readBlockTextSelection())[0];
    if (!current || current.artifact.payload.kind !== "document") return null;
    if (!range) {
      const style = suppliedRanges === undefined ? caretFormatting() : null;
      return style ? { ...style } : null;
    }
    const block = projection.getBlock(range.blockId);
    if (!block?.content) return null;
    const chars = Array.from(block.content.text);
    const runs = block.content.runs.length > 0 ? block.content.runs : [{ start: 0, end: chars.length, style: emptyInlineStyle() }];
    return { ...(runs.find((run) => range.start >= run.start && range.start < run.end)?.style ?? emptyInlineStyle()) };
  }, [mixedFormattingRanges, mixedFormattingStyles, caretFormatting, projection, tableFormattingStyles, tableFormattingTarget]);

  /** Adjust the selected runs by one readable step without mutating the DOM. */
  const adjustFontSize = useCallback((delta: -1 | 1, suppliedRanges?: ToolbarInlineSelection) => {
    setInlineAttrs({ fontSizeStep: delta }, suppliedRanges);
  }, [setInlineAttrs]);

  // History remounts editable hosts. Reuse scalar offsets only when every
  // selected host still has the same address, order and complete text.
  const historySelectionSignature = useCallback((range: BlockTextRange) => {
    const { start, end } = range;
    if (targetKey(start) === targetKey(end)) {
      const content = inlineRangeContent(projection.getBlock(start.blockId), {
        ...start, start: start.offset, end: end.offset,
      });
      return content && start.offset < end.offset && end.offset <= Array.from(content.text).length
        ? content.text : null;
    }
    const payload = engineRef.current?.readSnapshot().artifact.payload;
    const span = payload?.kind === "document" && selectedUnits(payload.data, range);
    return span ? JSON.stringify(span.map(unit => [targetKey(unit.target), unit.content?.text])) : null;
  }, [projection]);

  const restoreHistoryFocus = useCallback((root: HTMLElement) => {
    if (historyFlightRef.current || writeLockedRef.current) return;
    const pending = historyFocusRef.current;
    if (!pending) return;
    const active = document.activeElement;
    if (active && active !== document.body && active !== pending.source) {
      historyFocusRef.current = null;
      return;
    }
    const block = pending.blockId
      ? root.querySelector<HTMLElement>(`[data-block-id="${CSS.escape(pending.blockId)}"]`)
      : null;
    const target = (pending.cellId
      ? block?.querySelector<HTMLElement>(`[data-table-cell-id="${CSS.escape(pending.cellId)}"][contenteditable="true"]`)
      : null)
      ?? block?.querySelector<HTMLElement>('[contenteditable="true"], .block-image[tabindex]')
      ?? root.querySelector<HTMLElement>('[contenteditable="true"], .block-image[tabindex]');
    // A structural undo can replace every virtual root. Keep the request until
    // its visible roots mount; a later user interaction still cancels it.
    if (!target) return;
    historyFocusRef.current = null;
    target.focus({ preventScroll: true });
    const selection = pending.selection;
    if (selection && historySelectionSignature(selection.range) === selection.signature)
      restoreMixedTextRange(selection.range);
  }, [historySelectionSignature]);

  const submitHistory = useCallback(async (action: "undo" | "redo") => {
    if (readOnlyRef.current || historyFlightRef.current || conflictRef.current) return;
    // IME owns the active DOM until compositionend. Capture that draft before exclusively
    // locking writes so starting history cannot abandon a composing paragraph/table cell.
    captureFocusedDraft();
    clearTypingStyle();
    const source = document.activeElement;
    const range = source?.closest(".block-editor__stage") ? readSurfaceTextRange() : null;
    const signature = range && historySelectionSignature(range);
    const focus = source?.closest(".editor") ? {
      source,
      blockId: source.closest<HTMLElement>("[data-block-id]")?.dataset.blockId ?? null,
      cellId: source.closest<HTMLElement>("[data-table-cell-id]")?.dataset.tableCellId ?? null,
      selection: range && signature !== null ? { range, signature } : null,
    } : null;
    if (navigator.onLine === false || (action === "redo" && offlineRedoRef.current.length > 0)) {
      const base = committedSnapshotRef.current;
      const applier = commitApplierRef.current;
      if (!base || !applier) return;
      try {
        const entries = outbox.entries();
        const candidate = action === "undo" ? entries.at(-1) : offlineRedoRef.current.at(-1);
        if (!candidate || candidate.attempts !== 0 || candidate.state !== "pending") {
          reportError("离线时只能撤销尚未发送的操作；已发送操作请联网后处理。"); return;
        }
        const nextEntries = action === "undo" ? entries.slice(0, -1) : [...entries, candidate];
        const next = applier.replayWithChange(base, nextEntries).snapshot;
        if (action === "undo") { outbox.takeUnsentTail(); offlineRedoRef.current.push(candidate); }
        else { offlineRedoRef.current.pop(); outbox.appendUnsent(candidate, base.artifact.revision); }
        historyFocusRef.current = focus;
        replaceEngine(next); snapshotRef.current = next; projection.replaceSnapshot(next, true); setSnapshot(next);
        syncState(next, { dirty: !outbox.isEmpty, error: null, canUndo: outbox.entries().at(-1)?.attempts === 0, canRedo: offlineRedoRef.current.length > 0 });
        persistOutbox();
        if (navigator.onLine !== false) scheduleAutosave();
      } catch (reason) { reportError(reason); }
      return;
    }
    historyFocusRef.current = focus;
    historyFlightRef.current = true;
    writeLockedRef.current = true;
    clearAutosaveTimer();
    setState((current) => ({ ...current, editingLocked: true, saving: true, error: null }));
    try {
      await flushAll();
      // The lock covers draining autosave, history HTTP, and installing its snapshot.
      if (!outbox.isEmpty || flightRef.current) return;
      setState((current) => ({ ...current, saving: true }));
      const result = await historyAdapter.submit(documentId, action, baseRevisionRef.current);
      await load(result.invalidation);
      setState((current) => ({ ...current, canUndo: result.canUndo, canRedo: result.canRedo }));
    } catch (error) {
      reportError(error);
      await load();
    } finally {
      historyFlightRef.current = false;
      writeLockedRef.current = conflictRef.current !== null;
      if (writeLockedRef.current) historyFocusRef.current = null;
      // BlockEditor's layout effect consumes the request in this unlocked DOM commit.
      // A frame callback can run before React remounts the content and lose it forever.
      setState((current) => ({ ...current, saving: false, editingLocked: writeLockedRef.current }));
    }
  }, [captureFocusedDraft, clearAutosaveTimer, clearTypingStyle, documentId, flushAll, historyAdapter, historySelectionSignature, load, outbox, persistOutbox, projection, replaceEngine, reportError, scheduleAutosave, syncState]);

  const undo = useCallback(() => { void submitHistory("undo"); }, [submitHistory]);
  const redo = useCallback(() => { void submitHistory("redo"); }, [submitHistory]);

  const save = useCallback(async (source: "explicit" | "blur" = "explicit") => {
    // Blur runs between pointerdown and click. Moving focus to a draft
    // download or conflict choice must not restart a failed save or
    // interrupt an existing retry, which can unmount the clicked control.
    if (conflictRef.current) return false;
    if (source === "blur" && (outbox.blocked || flightRef.current || outbox.peek()?.nextAttemptAt != null)) return false;
    if (writeLockedRef.current || historyFlightRef.current) {
      reportError("当前正在处理历史操作或保存冲突，请完成后再保存");
      return false;
    }
    captureFocusedDraft();
    clearAutosaveTimer();
    if (retryTimerRef.current) clearTimeout(retryTimerRef.current);
    retryTimerRef.current = null;
    const failed = outbox.peek();
    if (failed?.state === "failed") {
      outbox.retry(failed.envelope.transactionId);
      persistOutbox();
    }
    await flushAll();
    return outbox.isEmpty && !flightRef.current && !conflictRef.current;
  }, [captureFocusedDraft, clearAutosaveTimer, flushAll, outbox, persistOutbox, reportError]);

  const resolveConflict = useCallback(async (choice: ConflictChoice) => {
    const reviewed = conflictRef.current;
    const generation = loadGenerationRef.current;
    if (!reviewed || historyFlightRef.current || flightRef.current) return;
    historyFlightRef.current = true;
    setState((current) => ({ ...current, saving: true }));
    try {
      // Re-read before applying the user's choice. The next revision guard still protects
      // another edit that arrives after this read, and will ask again if scopes overlap.
      const latest = await api.getArtifact(documentId);
      if (generation !== loadGenerationRef.current || reviewed !== conflictRef.current) return;
      latestObservedSnapshotRef.current = latest;
      const base = committedSnapshotRef.current;
      const rebaser = conflictRebaserRef.current;
      if (!base || !rebaser) throw new Error("缺少待解决冲突的文档快照");
      const { retained, localSnapshot: local } = rebaser.resolve(base, latest, outbox.entries(), reviewed, choice);
      outbox.replaceRejected(retained, latest.artifact.revision);
      committedSnapshotRef.current = latest;
      baseRevisionRef.current = latest.artifact.revision;
      replaceEngine(local);
      snapshotRef.current = local;
      projection.replaceSnapshot(local, true);
      setSnapshot(local);
      persistOutbox();
      conflictRef.current = null;
      writeLockedRef.current = false;
      syncState(local, { conflicts: null, editingLocked: false, error: null, busySave: null, dirty: !outbox.isEmpty });
      if (!outbox.isEmpty) await flushAll();
      else await load();
    } catch (error) {
      if (generation !== loadGenerationRef.current) return;
      if (error instanceof DocumentConflictError) {
        conflictRef.current = error;
        syncState(snapshotRef.current, {
          conflicts: error.conflicts, dirty: true, editingLocked: true,
          error: "远端内容再次更新，请重新比较后选择。",
        });
      } else reportError(error);
    } finally {
      historyFlightRef.current = false;
      writeLockedRef.current = conflictRef.current !== null;
      setState((current) => ({ ...current, saving: false, editingLocked: writeLockedRef.current }));
    }
  }, [documentId, flushAll, load, outbox, persistOutbox, projection, replaceEngine, reportError, syncState]);

  const downloadLocalDraft = useCallback(() => {
    const local = engineRef.current?.readSnapshot();
    if (local) downloadLocalSnapshot(local);
  }, []);

  const setActiveBlock = useCallback((id: string | null) => {
    setState((current) => ({ ...current, activeBlockId: id }));
  }, []);

  const readDocumentModel = useCallback(() => {
    const payload = engineRef.current?.readSnapshot().artifact.payload;
    return payload?.kind === "document" ? payload.data : null;
  }, []);

  const findText = useCallback((query: string, options: DocumentSearchOptions = {}) => (
    engineRef.current?.findText(query, options) ?? []
  ), []);

  const tableOfContents = useCallback(() => engineRef.current?.tableOfContents() ?? [], []);

  const printProjection = useCallback(() => engineRef.current?.printProjection() ?? null, []);

  const replaceAllText = useCallback((
    query: string,
    replacement: string,
    options: DocumentSearchOptions,
    revision: number,
  ) => engineRef.current?.revision() === revision &&
    dispatchCommand({ type: "replaceAllText", query, replacement, options }), [dispatchCommand]);

  const replaceTextMatch = useCallback((
    match: DocumentSearchMatch,
    query: string,
    replacement: string,
    options: DocumentSearchOptions = {},
  ) => dispatchCommand({
    type: "replaceTextMatch",
    target: match.target,
    range: { start: match.start, end: match.end },
    query,
    replacement,
    options,
  }), [dispatchCommand]);

  return {
    presence,
    readDocumentModel,
    readCommittedRevision: () => committedSnapshotRef.current?.artifact.revision ?? null,
    readTypingStyle,
    snapshot,
    projection,
    state: readOnly ? { ...state, editingLocked: true, canUndo: false, canRedo: false } : state,
    setActiveBlock,
    updateContent,
    clearTableCells,
    pasteTableCells,
    insertParagraphBreak,
    mergeParagraphBoundary,
    replaceTextSelection,
    replaceMixedTextSelection,
    pasteRichContent,
    findText,
    tableOfContents,
    printProjection,
    replaceAllText,
    replaceTextMatch,
    convertBlock,
    setBlockPresentation,
    formatParagraphs,
    insertAfter,
    insertBefore,
    insertCloudFilesAfter,
    insertAttachmentAfter,
    insertLinkAfter,
    insertPastedImage,
    setImageConfig,
    replaceImageAsset,
    replaceImageAssets,
    assetUrl,
    insertTableAfter,
    updateTableCell,
    patchTableCellInlineRange,
    formatTableCells,
    setTableBorders,
    applyTableBorderPreset,
    setTodoChecked,
    convertToLink,
    setLinkTarget,
    setCodeConfig,
    editableBlocks: state.editingLocked || state.loading ? undefined : editableBlocks,
    canFillPrompts: fillPrompts && !state.editingLocked && !state.loading,
    setPromptValue,
    setExtensionData,
    insertExtensionAfter,
    insertSectionBreakAfter,
    insertPageBreakAfter,
    moveBlock,
    moveBlockByOffset,
    duplicateBlock,
    insertCommandBatch: dispatchCommands,
    insertTableRow,
    insertTableColumn,
    deleteTableRow,
    deleteTableColumn,
    setTableColumnWidth,
    setTableColumnWidths,
    setTableRowHeight,
    applyTableProperties,
    mergeTableCells,
    splitTableCells,
    setPageAppearance,
    setPageSetup,
    applyReferenceCommands: dispatchCommands,
    upsertSection,
    deleteSection,
    upsertNote,
    deleteNote,
    deleteBlock,
    deleteTextSelection,
    clearDocument,
    toggleMark,
    toggleVerticalAlign,
    setInlineAttrs,
    captureInlineAttrs,
    adjustFontSize,
    undo,
    redo,
    restoreHistoryFocus,
    save,
    reload: load,
    resolveConflict,
    downloadLocalDraft,
    reportError,
  };
}

/**
 * Build the canonical structural transaction for a pasted image. An empty
 * text/list item is replaced in place; otherwise the image becomes the next
 * sibling. Presentation is copied so list kind/level and paragraph indents
 * remain semantic document state rather than renderer-only CSS.
 */
export function buildPastedImageInsertCommands({
  source,
  insertAfter = false,
  parentId,
  index,
  imageBlockId,
  assetId,
  alt,
}: {
  source: DocumentBlock;
  insertAfter?: boolean;
  parentId: string | null;
  index: number;
  imageBlockId: string;
  assetId: string;
  alt: string;
}): DocumentCommand[] {
  const imageBlock: DocumentBlock = {
    id: imageBlockId,
    kind: { type: "image" },
    presentation: insertAfter ? defaultBlockPresentation() : {
      ...source.presentation,
      list: source.presentation.list ? { ...source.presentation.list } : null,
      namedStyle: source.presentation.namedStyle ? { ...source.presentation.namedStyle } : null,
    },
    content: null,
    children: [],
    data: {
      type: "image",
      data: {
        assetId,
        alt,
        originalAssetId: null,
        transform: defaultImageTransform(),
        size: { width: null, height: null, lockAspectRatio: true },
        placement: { offsetX: 0, offsetY: 0 },
        caption: "",
      },
    },
  };
  const replaceEmptyTextItem = !insertAfter && source.data.type === "none"
    && source.children.length === 0
    && (source.kind.type === "paragraph" || source.kind.type === "heading")
    && !source.content?.text.trim();
  const commands: DocumentCommand[] = [{
    type: "insertBlock",
    block: imageBlock,
    parentId,
    index: replaceEmptyTextItem ? index : index + 1,
  }];
  if (replaceEmptyTextItem) commands.push({ type: "deleteBlock", blockId: source.id });
  return commands;
}

function defaultBlockPresentation(): BlockPresentation {
  return {
    align: "left",
    list: null,
    indentStart: 0,
    indentEnd: 0,
    firstLineIndent: 0,
    hangingIndent: 0,
    spacingBefore: 0,
    spacingAfter: 0,
    lineHeight: 1,
    namedStyle: null,
    pageBreakBefore: false,
    keepLines: false,
    wordBreak: false,
  };
}

/** Translate the editor's semantic presentation command into its canonical block projection. */
function presentationFromCommandPatch(
  patch: Extract<DocumentCommand, { type: "setBlockPresentation" }>['patch'],
): BlockPresentation {
  const next = defaultBlockPresentation();
  if (patch.align !== undefined && patch.align !== null) next.align = patch.align;
  if (patch.list !== undefined && patch.list !== null) {
    next.list = patch.list;
  }
  if (patch.indentStart !== undefined && patch.indentStart !== null) next.indentStart = patch.indentStart;
  if (patch.indentEnd !== undefined && patch.indentEnd !== null) next.indentEnd = patch.indentEnd;
  if (patch.firstLineIndent !== undefined && patch.firstLineIndent !== null) next.firstLineIndent = patch.firstLineIndent;
  if (patch.hangingIndent !== undefined && patch.hangingIndent !== null) next.hangingIndent = patch.hangingIndent;
  if (patch.spacingBefore !== undefined && patch.spacingBefore !== null) next.spacingBefore = patch.spacingBefore;
  if (patch.spacingAfter !== undefined && patch.spacingAfter !== null) next.spacingAfter = patch.spacingAfter;
  if (patch.textAlignment != null) next.textAlignment = patch.textAlignment;
  if (patch.outlineLevel != null) next.outlineLevel = patch.outlineLevel;
  if (patch.tabStops !== undefined) next.tabStops = patch.tabStops ?? [];
  if (patch.lineHeight !== undefined && patch.lineHeight !== null) next.lineHeight = patch.lineHeight;
  if (patch.namedStyle !== undefined && patch.namedStyle !== null) next.namedStyle = patch.namedStyle;
  if (patch.pageBreakBefore !== undefined && patch.pageBreakBefore !== null) next.pageBreakBefore = patch.pageBreakBefore;
  for(const key of ["keepNext","widowControl","contextualSpacing","snapToGrid","autoSpaceLatin","autoSpaceDigits","kinsoku","wrapLatin"] as const) {
    if(patch[key] != null) next[key]=patch[key];
  }
  if (patch.keepLines !== undefined && patch.keepLines !== null) next.keepLines = patch.keepLines;
  if (patch.wordBreak !== undefined && patch.wordBreak !== null) next.wordBreak = patch.wordBreak;
  return next;
}

export function toggleRichTextMark(
  content: RichText,
  start: number,
  end: number,
  mark: "bold" | "italic" | "underline" | "strikethrough",
  enabledOverride?: boolean,
): RichText {
  const chars = Array.from(content.text);
  const runs = content.runs.length > 0 ? content.runs : [{ start: 0, end: chars.length, style: emptyInlineStyle() }];
  const stylesByChar = chars.map((_, index) => ({ ...(runs.find((run) => index >= run.start && index < run.end)?.style ?? emptyInlineStyle()) }));
  const selected = stylesByChar.slice(start, end);
  const enabled = enabledOverride ?? (selected.length > 0 && !selected.every((style) => style[mark] === true));
  for (let index = Math.max(0, start); index < Math.min(chars.length, end); index += 1) {
    stylesByChar[index][mark] = enabled;
  }
  return { text: content.text, runs: compactRuns(stylesByChar) };
}

function isRichTextRangeMarked(
  content: RichText,
  start: number,
  end: number,
  mark: "bold" | "italic" | "underline" | "strikethrough",
): boolean {
  if (start >= end) return false;
  const chars = Array.from(content.text);
  const runs = content.runs.length > 0 ? content.runs : [{ start: 0, end: chars.length, style: emptyInlineStyle() }];
  return chars.slice(start, end).every((_, index) => {
    const offset = start + index;
    return runs.find((run) => offset >= run.start && offset < run.end)?.style[mark] === true;
  });
}

function isRichTextRangeVerticalAligned(
  content: RichText,
  start: number,
  end: number,
  value: "superscript" | "subscript",
): boolean {
  if (start >= end) return false;
  const chars = Array.from(content.text);
  const runs = content.runs.length > 0 ? content.runs : [{ start: 0, end: chars.length, style: emptyInlineStyle() }];
  return chars.slice(start, end).every((_, index) => {
    const offset = start + index;
    return runs.find((run) => offset >= run.start && offset < run.end)?.style.verticalAlign === value;
  });
}

export function setRichTextAttrs(content: RichText, start: number, end: number, patch: Record<string, unknown | null>): RichText {
  const chars = Array.from(content.text);
  const runs = content.runs.length > 0 ? content.runs : [{ start: 0, end: chars.length, style: emptyInlineStyle() }];
  const stylesByChar = chars.map((_, index) => ({ ...(runs.find((run) => index >= run.start && index < run.end)?.style ?? emptyInlineStyle()) }));
  for (let index = Math.max(0, start); index < Math.min(chars.length, end); index += 1) {
    for (const [key, value] of Object.entries(patch)) {
      if (key in stylesByChar[index]) {
        if (key === "bold" || key === "italic" || key === "underline" || key === "strikethrough") {
          (stylesByChar[index] as Record<string, unknown>)[key] = value === true;
        } else {
          (stylesByChar[index] as Record<string, unknown>)[key] = value;
        }
      }
    }
  }
  return { text: content.text, runs: compactRuns(stylesByChar) };
}

function compactRuns(stylesByChar: InlineStyle[]): RichText["runs"] {
  const nextRuns: RichText["runs"] = [];
  stylesByChar.forEach((style, index) => {
    const previous = nextRuns[nextRuns.length - 1];
    if (previous && JSON.stringify(previous.style) === JSON.stringify(style)) previous.end = index + 1;
    else nextRuns.push({ start: index, end: index + 1, style });
  });
  return nextRuns;
}

function emptyInlineStyle(): InlineStyle {
  return { bold: false, italic: false, underline: false, strikethrough: false, fontFamily: null, fontSize: null, color: null, highlight: null, verticalAlign: null, link: null };
}

/**
 * Only commands whose later value fully supersedes their earlier unsent value
 * are folded. Structural and formatting commands remain individually ordered
 * semantic events, so the outbox never changes document meaning to save I/O.
 */
function autosaveCoalesceKey(commands: readonly DocumentCommand[]): string | null {
  if (commands.length !== 1) return null;
  const [command] = commands;
  switch (command.type) {
    case "replaceBlockText":
      return `block-text:${command.blockId}`;
    case "replaceTableCellText":
      return `table-cell-text:${command.blockId}:${command.rowId}:${command.cellId}`;
    case "setCodeConfig":
      return `code-config:${command.blockId}`;
    case "setExtensionData":
      return `extension-data:${command.blockId}`;
    default:
      return null;
  }
}

function cloneBlockWithFreshIds(source: DocumentBlock): DocumentBlock {
  const clonedPresentation: BlockPresentation = {
    ...source.presentation,
    list: source.presentation.list ? { ...source.presentation.list } : null,
    namedStyle: source.presentation.namedStyle ? { ...source.presentation.namedStyle } : null,
    pageBreakBefore: false,
  };
  const clonedContent: RichText | null = source.content
    ? {
        text: source.content.text,
        runs: source.content.runs.map((run) => ({
          ...run,
          style: {
            ...run.style,
            link: run.style.link ? { ...run.style.link } : run.style.link,
          },
        })),
      }
    : null;
  let clonedData: BlockData;
  if (source.data.type === "table") {
    const colMap = new Map<string, string>();
    const rowMap = new Map<string, string>();
    const columns = source.data.data.columns.map((column) => {
      const nextId = `column-${randomId()}`;
      colMap.set(column.id, nextId);
      return { ...column, id: nextId };
    });
    const rows = source.data.data.rows.map((row) => {
      const nextRowId = `row-${randomId()}`;
      rowMap.set(row.id, nextRowId);
      return {
        ...row,
        id: nextRowId,
        cells: row.cells.map((cell) => ({
          ...cell,
          id: `cell-${randomId()}`,
          content: {
            text: cell.content.text,
            runs: cell.content.runs.map((run) => ({ ...run, style: { ...run.style } })),
          },
          style: cell.style ? JSON.parse(JSON.stringify(cell.style)) : cell.style,
        })),
      };
    });
    const mergedRanges = source.data.data.mergedRanges.map((range) => ({
      startRowId: rowMap.get(range.startRowId) ?? range.startRowId,
      endRowId: rowMap.get(range.endRowId) ?? range.endRowId,
      startColumnId: colMap.get(range.startColumnId) ?? range.startColumnId,
      endColumnId: colMap.get(range.endColumnId) ?? range.endColumnId,
    }));
    clonedData = { type: "table", data: { columns, rows, mergedRanges } };
  } else {
    clonedData = JSON.parse(JSON.stringify(source.data)) as BlockData;
  }
  return {
    id: `block-${randomId()}`,
    kind: { ...source.kind },
    presentation: clonedPresentation,
    content: clonedContent,
    children: [],
    data: clonedData,
  };
}

function randomId(): string {
  return globalThis.crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(16).slice(2)}`;
}

function isVersionConflict(error: unknown): boolean {
  return error instanceof ApiRequestError && error.status === 409;
}

function isRetryableError(error: unknown): boolean {
  if (!(error instanceof ApiRequestError)) return true;
  return error.status === 408 || error.status === 425 || error.status === 429 || error.status >= 500;
}
