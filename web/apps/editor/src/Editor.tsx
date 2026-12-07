import { DocumentSharePanel } from "./chrome/DocumentSharePanel.js";
import { describeDocxLosses } from "./runtime/documentOutput.js";
import { mixedInlineRanges, wholeDocumentInlineRanges } from "./toolbar/mixedInlineFormatting.js";
/**
 * Document 编辑器壳层。
 *
 * 文档正文是 Block Tree 的 DOM 视图，编辑动作通过 `DocumentCommand` 进入会话；
 * 组件只负责顶栏、工具栏和页面布局，不再维护第二套 Paragraph/Canvas 状态。
 */

import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { flushSync } from "react-dom";
import type { ClipboardEvent as ReactClipboardEvent, KeyboardEvent as ReactKeyboardEvent } from "react";

import type { ArtifactPageSetup, DocumentBlockKind, RichText, InlineLink } from "@open-office/schema/artifact";
import { parseInlineLink } from "@open-office/schema/artifact";
import type { DocumentReviewAnchor } from "@open-office/schema/api";
import { useThemeRuntime } from "@open-office/ui";

import { api } from "./api.js";
import type { DocumentSnapshotMeta } from "./api.js";
import { action, resolveShortcut } from "./actions/registry.js";
import type { EditorActionContext } from "./actions/registry.js";
import { BlockEditor } from "./blockEditor.js";
import { HomeIcon, StarIcon, ThemeIcon } from "./icons/index.js";
import { useBlockSession } from "./hooks/useBlockSession.js";
import { BlockToolbar } from "./chrome/BlockToolbar.js";
import { DocumentFindBar, DocumentToc } from "./chrome/DocumentNavigation.js";
import { DocumentPrintPreview } from "./chrome/DocumentPrintPreview.js";
import { DocumentPageSemantics } from "./chrome/DocumentPageSemantics.js";
import { DocumentReviewPanel } from "./chrome/DocumentReviewPanel.js";
import { reviewAnchorContext, reviewAnchorForRange } from "./interaction/documentReviewAnchor.js";
import { ParagraphSettingsDialog, type ParagraphSettingsValue } from "./chrome/ParagraphSettingsDialog.js";
import { DocumentReferenceView, resolveDocumentReference } from "./interaction/documentReferences.js";
import { DocumentReferencesPanel } from "./chrome/DocumentReferencesPanel.js";
import { InlineLinkDialog } from "./chrome/InlineLinkDialog.js";
import { FontSettingsDialog } from "./chrome/FontSettingsDialog.js";
import { DEFAULT_PAGE_SETUP } from "./chrome/PageSetupPanel.js";
import { documentSelectionRoot, readBlockTextRange, readBlockTextSelection, restoreBlockTextSelection } from "./utils/blockSelection.js";
import { readTypingCaret } from "./utils/typingCaret.js";
import { focusBlock } from "./blocks/focus.js";
import { formatDate } from "./utils/date.js";
import { EMPTY_TOOLBAR_SELECTION, readTableToolbarSelectionState, readToolbarSelectionState, type ToolbarSelectionState } from "./toolbar/selectionState.js";
import { isTableInlineSelection, readNativeTableInlineTarget, type ToolbarInlineSelection } from "./toolbar/inlineCommands.js";
import { useBlockProjection, useBlockProjectionStructure } from "./store/blockProjectionStore.js";
import { applyDomTextSelection, readDomTextSelection } from "./interaction/domSelection.js";
import { InteractionStore, useEditorSelection } from "./interaction/interactionStore.js";
import { documentClipboardPayload, documentTextRanges, writeDocumentClipboard } from "./interaction/documentSelection.js";
import { DocumentClipboardContext } from "./interaction/DocumentClipboardContext.js";
import { DocumentContextMenuContext, type DocumentMenuSelection } from "./interaction/DocumentContextMenuContext.js";
import { normalizeParagraphPresentationPatch, selectedParagraphBlockIds } from "./toolbar/paragraphCommands.js";
import { clipboardTextParagraphs } from "./interaction/documentInput.js";
import { isMixedRange, readMixedTextRange, restoreMixedTextRange } from "./interaction/mixedDocumentSelection.js";
import { containsRichObjects } from "./interaction/richClipboard.js";
import type { BlockTextBoundary, BlockTextRange } from "./blocks/behaviors/textInputCommands.js";
import { richTextToDom } from "./blocks/richText.js";
import { readTextClipboard } from "./blocks/clipboard.js";
import { captureDocumentRange, commitCapturedDocumentCut } from "./interaction/documentRangeClipboard.js";
import { commitArtifactTitle, hasPendingArtifactTitleCommits, waitForArtifactTitleCommits, openArtifactTitleDraft, retryArtifactTitleDraft, type ArtifactTitleDraftStore } from "./interaction/artifactTitleCommits.js";
import { BrowserDraftLease } from "./runtime/browserDraftLease.js";
import { isOfflineTransportError } from "./runtime/offlineArtifactSession.js";

interface Props {
  role?: "owner" | "editor";
  importWarnings?: string[];
  id: string;
  title: string;
  onBack: () => void;
}

interface TitleCommitState {
  id: string;
  persisted: string;
  draft: string;
  editVersion: number;
  savedVersion: number;
  pending: number;
  submitted: string | null;
  submissionVersion: number;
}

const initialTitleState = (id: string, title: string): TitleCommitState => ({ id, persisted: title, draft: title, editVersion: 0, savedVersion: 0, pending: 0, submitted: null, submissionVersion: 0 });

export function Editor({ id, title, onBack, role = "owner", importWarnings }: Props) {
  const { theme, toggleTheme } = useThemeRuntime();
  const session = useBlockSession(id);
  const interaction = useMemo(() => new InteractionStore(), [id]);
  const editorSelection = useEditorSelection(interaction);
  const clipboardPending = useRef(false);
  const editorRoot = useRef<HTMLDivElement>(null);
  const activeArtifactId = useRef(id);
  activeArtifactId.current = id;
  const composingSelection = useRef<{ selection: BlockTextRange | "document"; model: string } | null>(null);
  const projectionStructure = useBlockProjectionStructure(session.projection);
  const projectedActiveBlock = useBlockProjection(session.projection, session.state.activeBlockId ?? "");
  const [docTitle, setDocTitle] = useState(title);
  const titleCommit = useRef(initialTitleState(id, title));
  const [titleSaving, setTitleSaving] = useState(false);
  const [titleSaveError, setTitleSaveError] = useState<string | null>(null);
  const [titleConflict, setTitleConflict] = useState<string | null>(null);
  const [titleRetry, setTitleRetry] = useState(false);
  const titleDraftStore = useRef<ArtifactTitleDraftStore | null>(null);
  const titleDraftLease = useRef<{ id: string; owner: BrowserDraftLease<ArtifactTitleDraftStore> } | null>(null);
  const [starred, setStarred] = useState(false);
  const [shareOpen, setShareOpen] = useState(false);
  const [snapshots, setSnapshots] = useState<DocumentSnapshotMeta[]>([]);
  const [historyOpen, setHistoryOpen] = useState(false);
  const [showImportReport, setShowImportReport] = useState(true);
  const [outputNotice, setOutputNotice] = useState<string | null>(null);
  const [exporting, setExporting] = useState(false);
  const exportingRef = useRef(false);
  const [historyLoading, setHistoryLoading] = useState(false);
  const [restoringVersion, setRestoringVersion] = useState<number | null>(null);
  const formatPainterRef = useRef<Record<string, unknown> | null>(null);
  const [formatPainterActive, setFormatPainterActive] = useState(false);
  const [pageSetupOpen, setPageSetupOpen] = useState(false);
  const [toolbarSelection, setToolbarSelection] = useState<ToolbarSelectionState>(EMPTY_TOOLBAR_SELECTION);
  const [findOpen, setFindOpen] = useState(false);
  const [tocOpen, setTocOpen] = useState(true);
  const [preview, setPreview] = useState<{ id: string; printOnOpen: boolean } | null>(null);
  const [pageSemanticsOpen, setPageSemanticsOpen] = useState(false);
  const [referenceFocus, setReferenceFocus] = useState<{ kind: "bookmark" | "caption" } | null>(null);
  const [referencesOpen, setReferencesOpen] = useState(false);
  const [linkDialog, setLinkDialog] = useState<{ initial: InlineLink | null; apply: (attrs: Record<string, unknown | null>) => void } | null>(null);
  const referenceMetadata = session.snapshot?.artifact.payload.kind === "document" ? session.snapshot.artifact.payload.data.references : null;
  const referenceModel = useMemo(() => referenceMetadata && (referenceMetadata.bookmarks.length + referenceMetadata.captions.length + referenceMetadata.crossReferences.length) > 0 ? session.readDocumentModel() : null, [session.state.revision, referenceMetadata, session.readDocumentModel]);
  const [reviewOpen, setReviewOpen] = useState(false);
  const showRecoveredReview = useCallback(() => setReviewOpen(true), []);
  const [reviewAnchor, setReviewAnchor] = useState<DocumentReviewAnchor | null>(null);
  const [contextParagraph, setContextParagraph] = useState<{ selection: DocumentMenuSelection; ids: string[]; model: string; value: ParagraphSettingsValue } | null>(null);
  const [contextFont, setContextFont] = useState<{ selection: DocumentMenuSelection; model: string; value: ToolbarSelectionState } | null>(null);
  const revisionRef = useRef(session.state.revision);
  revisionRef.current = session.state.revision;

  const readCurrentToolbarSelection = useCallback(() => {
    if (readMixedTextRange()) return readToolbarSelectionState();
    const selected = interaction.getSnapshot();
    if (selected.kind === "table" && selected.selection.kind !== "cell") {
      const block = session.projection.getBlock(selected.blockId);
      if (block?.data.type === "table") return readTableToolbarSelectionState(block.data.data, selected.selection);
    }
    return readToolbarSelectionState(undefined, session.readTypingStyle());
  }, [interaction, session.projection, session.readTypingStyle]);

  const captureReviewSelection = useCallback((): DocumentReviewAnchor | null => {
    const model = session.readDocumentModel();
    if (!model) return null;
    if (interaction.getSnapshot().kind === "document") return reviewAnchorForRange(model, "document", revisionRef.current);
    const bodyRange = readMixedTextRange() ?? readBlockTextRange();
    if (bodyRange) return reviewAnchorForRange(model, bodyRange, revisionRef.current);
    const selection = window.getSelection();
    const node = selection?.rangeCount ? selection.getRangeAt(0).startContainer : null;
    const element = node instanceof Element ? node : node?.parentElement;
    const cell = element?.closest<HTMLElement>('[data-table-cell-id][contenteditable]');
    const blockId = cell?.closest<HTMLElement>('[data-block-id]')?.dataset.blockId;
    if (!cell || !blockId || !cell.dataset.tableRowId || !cell.dataset.tableCellId) return null;
    const semantic = readDomTextSelection(cell, blockId);
    return semantic ? { version: 2, revision: revisionRef.current, ranges: [{ blockId, rowId: cell.dataset.tableRowId, cellId: cell.dataset.tableCellId, start: semantic.range.start, end: semantic.range.end }] } : null;
  }, [interaction, session.readDocumentModel]);

  useEffect(() => {
    const updateToolbarSelection = () => {
      setToolbarSelection(readCurrentToolbarSelection());
      const anchor = captureReviewSelection();
      if (anchor) setReviewAnchor(current => JSON.stringify(current) === JSON.stringify(anchor) ? current : anchor);
    };
    document.addEventListener("selectionchange", updateToolbarSelection);
    updateToolbarSelection();
    return () => document.removeEventListener("selectionchange", updateToolbarSelection);
  }, [captureReviewSelection, readCurrentToolbarSelection, session.state.typingStyle, editorSelection, projectedActiveBlock]);

  const logicalRanges = useCallback((): ToolbarInlineSelection | undefined => {
    const mixed = readMixedTextRange();
    const model = session.readDocumentModel();
    if (mixed && model) return mixedInlineRanges(model, mixed);
    const selected = interaction.getSnapshot();
    if (selected.kind === "table" && selected.selection.kind !== "cell") return { blockId: selected.blockId, selection: selected.selection };
    if (selected.kind !== "document") return undefined;
    return model ? wholeDocumentInlineRanges(model) : [];
  }, [interaction, session.readDocumentModel]);

  const captureInlineAttrs = useCallback(() => {
    const artifactId = id;
    const model = JSON.stringify(session.readDocumentModel());
    const target = logicalRanges() ?? readNativeTableInlineTarget() ?? readBlockTextSelection();
    const caret = !isTableInlineSelection(target) && target.length === 0 ? readTypingCaret() : null;
    return (attrs: Record<string, unknown | null>) => {
      if (!editorRoot.current?.isConnected || activeArtifactId.current !== artifactId) return;
      if (JSON.stringify(session.readDocumentModel()) !== model) {
        session.reportError("正文已变化，请重新选择文字后设置字体。"); return;
      }
      if (caret) {
        const root = documentSelectionRoot()?.querySelector<HTMLElement>(`[data-block-id="${CSS.escape(caret.blockId)}"]`);
        const content = caret.rowId && caret.cellId
          ? root?.querySelector<HTMLElement>(`[data-table-row-id="${CSS.escape(caret.rowId)}"][data-table-cell-id="${CSS.escape(caret.cellId)}"][contenteditable="true"]`)
          : root?.querySelector<HTMLElement>('.block-row__content[contenteditable="true"]');
        if (!content) { session.reportError("原输入位置已不可用，请重新选择文字后设置字体。"); return; }
        interaction.clear();
        content.focus();
        if (!applyDomTextSelection(content, { start: caret.offset, end: caret.offset })) return;
        session.setInlineAttrs(attrs);
      } else if (isTableInlineSelection(target) || target.length > 0) {
        session.setInlineAttrs(attrs, target);
      }
    };
  }, [id, interaction, logicalRanges, session]);

  const openInlineLink = useCallback(() => {
    const target = logicalRanges() ?? readNativeTableInlineTarget() ?? readBlockTextSelection();
    if (isTableInlineSelection(target) ? !target.textRange || target.textRange.start === target.textRange.end : !target.some(range => range.end > range.start)) {
      session.reportError("请先选择需要添加链接的文字。"); return;
    }
    const initial = session.captureInlineAttrs(target)?.link as InlineLink | null | undefined;
    setLinkDialog({ initial: initial ?? null, apply: captureInlineAttrs() });
  }, [logicalRanges, session, captureInlineAttrs]);

  const selectedParagraphs = useCallback(() => {
    const model = session.readDocumentModel();
    return model ? selectedParagraphBlockIds(model, readBlockTextRange(), session.state.activeBlockId, interaction.getSnapshot().kind === "document") : [];
  }, [interaction, session.readDocumentModel, session.state.activeBlockId]);

  const selectWholeDocument = useCallback(() => {
    const active = document.activeElement;
    const target = active instanceof HTMLElement && active.matches('.block-row__content[contenteditable="true"]')
      ? active : document.querySelector<HTMLElement>('.block-row__content[contenteditable="true"]');
    target?.focus();
    if (target) applyDomTextSelection(target, { start: 0, end: 0 });
    else window.getSelection()?.removeAllRanges();
    interaction.select({ kind: "document" });
  }, [interaction]);

  const restoreMenuSelection = useCallback((selection: DocumentMenuSelection) => {
    if (selection.wholeDocument) { selectWholeDocument(); return; }
    focusBlock(selection.range?.start.blockId ?? selection.blockId);
    restoreBlockTextSelection(selection.ranges.length ? selection.ranges : [{
      blockId: selection.range?.start.blockId ?? selection.blockId,
      start: selection.range?.start.offset ?? 0,
      end: selection.range?.end.offset ?? 0,
    }]);
  }, [selectWholeDocument]);

  const openContextParagraph = useCallback((selection: DocumentMenuSelection) => {
    const model = session.readDocumentModel();
    if (!model || session.state.editingLocked) return;
    const ids = selectedParagraphBlockIds(model, selection.range, selection.blockId, selection.wholeDocument);
    const block = session.projection.getBlock(ids[0] ?? selection.blockId);
    if (!block) return;
    const attrs = block.presentation;
    setContextParagraph({ selection, ids, model: JSON.stringify(model), value: {
      align: attrs.align, indentLevel: attrs.indentStart, indentRight: attrs.indentEnd,
      firstLineIndent: attrs.firstLineIndent, hangingIndent: attrs.hangingIndent,
      spacingBefore: attrs.spacingBefore, spacingAfter: attrs.spacingAfter, lineHeight: attrs.lineHeight,
      pageBreakBefore: attrs.pageBreakBefore, keepLines: attrs.keepLines, wordBreak: attrs.wordBreak,
    } });
  }, [session]);

  const openContextFont = useCallback((selection: DocumentMenuSelection) => {
    if (session.state.editingLocked) return;
    setContextFont({ selection, model: JSON.stringify(session.readDocumentModel()), value: readCurrentToolbarSelection() });
  }, [readCurrentToolbarSelection, session]);

  const openContextReview = useCallback((selection: DocumentMenuSelection) => {
    const model = session.readDocumentModel();
    if (!model) return;
    const anchor: DocumentReviewAnchor | null = selection.ranges.some(range => range.cellId) && !selection.wholeDocument
      ? { version: 2, revision: session.state.revision, ranges: selection.ranges }
      : reviewAnchorForRange(model, selection.wholeDocument ? "document" : selection.range ?? {
        start: { blockId: selection.blockId, offset: 0 }, end: { blockId: selection.blockId, offset: 0 },
      }, session.state.revision);
    if (!anchor || !reviewAnchorContext(model, anchor)) { session.reportError("请选择正文文字或表格中可见的单元格。"); return; }
    setReviewAnchor(anchor);
    setReviewOpen(true);
  }, [session]);

  const replaceWholeDocument = useCallback((content?: RichText | readonly RichText[]) => {
    let applied = false;
    flushSync(() => { applied = session.clearDocument(content); });
    if (!applied) return false;
    interaction.clear();
    const paragraphs = content === undefined ? [] : "text" in content ? [content] : content;
    const blockId = session.projection.getStructureSnapshot().root[Math.max(0, paragraphs.length - 1)];
    if (blockId) {
      focusBlock(blockId);
      const offset = Array.from(paragraphs.at(-1)?.text ?? "").length;
      restoreBlockTextSelection([{ blockId, start: offset, end: offset }]);
    }
    return true;
  }, [interaction, session]);

  const replaceLogicalText = useCallback((content: readonly RichText[], selection: BlockTextRange | "document") => {
    if (selection === "document") return replaceWholeDocument(content);
    let focus: BlockTextBoundary | null = null;
    flushSync(() => { focus = isMixedRange(selection) ? session.replaceMixedTextSelection(content, selection) : session.replaceTextSelection(content, selection); });
    if (!focus) return false;
    const boundary: BlockTextBoundary = focus;
    interaction.clear();
    if (boundary.cellId) restoreMixedTextRange({ start: boundary, end: boundary });
    else {
      focusBlock(boundary.blockId);
      restoreBlockTextSelection([{ blockId: boundary.blockId, start: boundary.offset, end: boundary.offset }]);
    }
    return true;
  }, [interaction, replaceWholeDocument, session]);

  const selectedInputRange = useCallback((): BlockTextRange | "document" | null => {
    if (interaction.getSnapshot().kind === "document") return "document";
    const selection = readBlockTextRange();
    return selection && selection.start.blockId !== selection.end.blockId ? selection : readMixedTextRange();
  }, [interaction]);

  useEffect(() => {
    const root = editorRoot.current;
    if (!root) return;
    const input = (event: InputEvent) => {
      if (event.defaultPrevented || event.isComposing || composingSelection.current || session.state.editingLocked) return;
      const selection = selectedInputRange();
      if (!selection) return;
      const content = event.inputType === "insertParagraph" ? [{ text: "", runs: [] }, { text: "", runs: [] }]
        : event.inputType === "insertLineBreak" ? [{ text: "\n", runs: [] }]
        : ["insertText", "insertReplacementText"].includes(event.inputType) && event.data !== null ? [{ text: event.data, runs: [] }] : null;
      if (!content) return;
      event.preventDefault();
      replaceLogicalText(content, selection);
    };
    root.addEventListener("beforeinput", input, true);
    return () => root.removeEventListener("beforeinput", input, true);
  }, [replaceLogicalText, selectedInputRange, session.state.editingLocked]);

  const handleLogicalPaste = useCallback((event: ReactClipboardEvent<HTMLDivElement>) => {
    if (event.defaultPrevented || session.state.editingLocked) return;
    const html = event.clipboardData.getData("text/html");
    const rich = containsRichObjects(html);
    const selection = selectedInputRange() ?? (rich ? readBlockTextRange() : null);
    if (!selection) return;
    if (rich) {
      event.preventDefault(); event.stopPropagation();
      void session.pasteRichContent(html, selection).then(focus => {
        if (!focus) return;
        interaction.clear();
        requestAnimationFrame(() => { focusBlock(focus.blockId); restoreBlockTextSelection([{ blockId: focus.blockId, start: focus.offset, end: focus.offset }]); });
      });
      return;
    }
    const image = Array.from(event.clipboardData.items).some((item) => item.kind === "file" && item.type.startsWith("image/"))
      || Array.from(event.clipboardData.files).some((file) => file.type.startsWith("image/"));
    if (image && selection !== "document") return;
    event.preventDefault(); event.stopPropagation();
    if (image) { session.reportError("全文选区暂不支持图片替换，原文已保留。请先选择图片插入位置。"); return; }
    try {
      const paragraphs = clipboardTextParagraphs(event.clipboardData);
      if (paragraphs) replaceLogicalText(paragraphs, selection);
      else session.reportError("没有可粘贴的文本，原文已保留。");
    } catch (error) { session.reportError(error); }
  }, [interaction, replaceLogicalText, selectedInputRange, session]);

  const copyWholeDocument = useCallback(async (cut: boolean) => {
    if (clipboardPending.current) return false;
    const model = session.readDocumentModel();
    if (!model || interaction.getSnapshot().kind !== "document") return false;
    const captured = JSON.stringify(model);
    clipboardPending.current = true;
    try {
      await writeDocumentClipboard(documentClipboardPayload(model, session.assetUrl));
      if (cut) {
        if (interaction.getSnapshot().kind !== "document" || JSON.stringify(session.readDocumentModel()) !== captured) {
          session.reportError("内容或选区已变化，已复制原选区；原文已保留，请重新选择后剪切。");
          return false;
        }
        return replaceWholeDocument();
      }
      return true;
    } catch {
      session.reportError(cut ? "剪切失败，原文已保留。请检查剪贴板权限。" : "复制失败，请检查剪贴板权限。");
      return false;
    } finally { clipboardPending.current = false; }
  }, [interaction, replaceWholeDocument, session]);

  const cutTextRange = useCallback(async (selection: BlockTextRange) => {
    if (clipboardPending.current || session.state.editingLocked) return false;
    const model = session.readDocumentModel();
    const captured = model && captureDocumentRange(model, selection, session.assetUrl);
    if (!captured) return false;
    clipboardPending.current = true;
    try {
      const result = await commitCapturedDocumentCut(captured, {
        write: writeDocumentClipboard, readModel: session.readDocumentModel,
        selectionUnchanged: () => JSON.stringify(readBlockTextRange() ?? readMixedTextRange()) === JSON.stringify(captured.selection),
        replace: (range) => replaceLogicalText([{ text: "", runs: [] }], range),
      });
      if (result === "stale") session.reportError("内容或选区已变化，已复制原选区；原文已保留，请重新选择后剪切。");
      else if (result === "unavailable") session.reportError("当前无法完成剪切，原文已保留。");
      return result === "applied";
    } catch { session.reportError("剪切失败，原文已保留。请检查剪贴板权限。"); return false; }
    finally { clipboardPending.current = false; }
  }, [replaceLogicalText, session]);

  const pasteWholeDocument = useCallback(async (plainOnly = false) => {
    if (clipboardPending.current || interaction.getSnapshot().kind !== "document") return false;
    const captured = JSON.stringify(session.readDocumentModel());
    clipboardPending.current = true;
    try {
      const { text, html } = await readTextClipboard(plainOnly);
      if (interaction.getSnapshot().kind !== "document" || JSON.stringify(session.readDocumentModel()) !== captured) {
        session.reportError("内容或选区已变化，原文已保留，请重新选择后粘贴。");
        return false;
      }
      if (containsRichObjects(html)) {
        const focus = await session.pasteRichContent(html, "document");
        if (!focus) return false;
        interaction.clear();
        requestAnimationFrame(() => { focusBlock(focus.blockId); restoreBlockTextSelection([{ blockId: focus.blockId, start: focus.offset, end: focus.offset }]); });
        return true;
      }
      const paragraphs = clipboardTextParagraphs({ getData: (type) => type === "text/html" ? html : type === "text/plain" ? text : "" });
      if (!paragraphs) { session.reportError("剪贴板中没有可粘贴的文本，原文已保留。"); return false; }
      return replaceLogicalText(paragraphs, "document");
    } catch (error) { session.reportError(error); return false; }
    finally { clipboardPending.current = false; }
  }, [interaction, replaceLogicalText, session]);

  const handleDocumentClipboard = useCallback((event: ReactClipboardEvent<HTMLDivElement>, cut: boolean) => {
    if (event.defaultPrevented || event.target instanceof HTMLInputElement || event.target instanceof HTMLTextAreaElement) return;
    const wholeDocument = interaction.getSnapshot().kind === "document";
    const selected = wholeDocument ? null : selectedInputRange();
    if (!wholeDocument && (!selected || selected === "document")) return;
    event.preventDefault();
    event.stopPropagation();
    if (cut) { if (wholeDocument) void copyWholeDocument(true); else if (selected && selected !== "document") void cutTextRange(selected); return; }
    const model = session.readDocumentModel();
    if (!model) return;
    try {
      const payload = wholeDocument ? documentClipboardPayload(model, session.assetUrl)
        : selected && selected !== "document" ? captureDocumentRange(model, selected, session.assetUrl)?.payload : null;
      if (!payload) return;
      event.clipboardData.setData("text/plain", payload.text);
      event.clipboardData.setData("text/html", payload.html);
    } catch { if (wholeDocument) void copyWholeDocument(false); else session.reportError("复制失败，请检查剪贴板权限。"); }
  }, [copyWholeDocument, cutTextRange, interaction, selectedInputRange, session]);

  useEffect(() => {
    if (role === "editor") { setDocTitle(title); return; }
    if (titleCommit.current.id !== id) {
      titleCommit.current = initialTitleState(id, title);
      setOutputNotice(null); setDocTitle(title); setTitleSaving(false); setTitleSaveError(null); setTitleConflict(null); setTitleRetry(false);
    }
    const current = titleCommit.current;
    const editVersion = current.editVersion;
    const savedVersion = current.savedVersion;
    const cleanAtStart = current.draft === current.persisted;
    let cancelled = false;
    if (hasPendingArtifactTitleCommits(id)) setTitleSaving(true);
    if (titleDraftLease.current?.id !== id) {
      titleDraftLease.current?.owner.release();
      titleDraftLease.current = { id, owner: new BrowserDraftLease(() => openArtifactTitleDraft(id)) };
    }
    const lease = titleDraftLease.current.owner;
    let store: ArtifactTitleDraftStore | null = null;
    void lease.acquire().then(recoveredStore => {
      store = recoveredStore;
      if (cancelled) return;
      titleDraftStore.current = store;
      const recovered = store.read();
      if (recovered && current.editVersion === editVersion) {
        current.persisted = recovered.baseline; current.draft = recovered.title; current.editVersion += 1;
        setDocTitle(recovered.title); setTitleSaveError("标题草稿已恢复，正在等待同步。"); setTitleRetry(true);
      } else if (current.draft !== current.persisted) store.write({ title: current.draft, baseline: current.persisted });
    }).catch(() => { if (!cancelled) setTitleSaveError("浏览器无法保存标题草稿，请保持页面打开并完成保存。"); }).then(() => waitForArtifactTitleCommits(id)).then(() => api.getMeta(id)).then((meta) => {
      if (cancelled || titleCommit.current !== current) return;
      if (!current.pending && current.savedVersion === savedVersion) {
        const draft = store?.read();
        if (draft && draft.title.trim() !== meta.title && draft.baseline !== meta.title) {
          setTitleConflict(meta.title); setTitleSaveError("标题已被其他编辑者修改。两份标题已保留，请选择后保存。");
        } else if (!draft || draft.title.trim() === meta.title || draft.baseline === meta.title) {
          current.persisted = meta.title;
          if (draft?.title.trim() === meta.title) { store?.acknowledge(meta.title); setTitleSaveError(null); setTitleRetry(false); }
        }
        // A previous Editor can acknowledge and remove this draft while we wait for its
        // pending request. The authoritative title still confirms that recovery is complete.
        if (current.draft.trim() === meta.title) { setTitleSaveError(null); setTitleRetry(false); }
        if ((cleanAtStart && current.editVersion === editVersion) || draft?.title.trim() === meta.title) {
          current.draft = meta.title;
          setDocTitle(meta.title);
        }
      }
      setStarred(meta.starred);
    }).catch((error: unknown) => {
      if (!cancelled && titleCommit.current === current) session.reportError(error);
    }).finally(() => {
      if (!cancelled && titleCommit.current === current) setTitleSaving(current.pending > 0);
    });
    return () => {
      cancelled = true; lease.release();
      if (titleDraftStore.current === store) titleDraftStore.current = null;
    };
  }, [id, role, session.reportError, title]);

  // Block content is subscribed through the projection store. This keeps a local text change
  // from making the editor walk the complete snapshot just to resolve the active block.
  const activeBlock = projectedActiveBlock;

  // Insertion is still valid before the first caret focus. Use the last root
  // block as the deterministic target so the toolbar never looks inert on a
  // freshly opened document.
  const insertTarget = useMemo(() => {
    if (activeBlock) return activeBlock;
    const lastId = projectionStructure.root.length > 0
      ? projectionStructure.root[projectionStructure.root.length - 1]
      : null;
    return lastId ? session.projection.getBlock(lastId) : null;
  }, [activeBlock, projectionStructure.root, session.projection]);

  const pageSetup = projectionStructure.pageSetup;

  const exportDocument = useCallback(async (format: "docx" | "print" = "docx") => {
    if (exportingRef.current || session.state.editingLocked) return;
    exportingRef.current = true;
    setExporting(true);
    try {
      // An export reads the committed snapshot, so pending local text must
      // cross the transaction boundary before requesting the file.
      setOutputNotice(null);
      if (!await session.save() || activeArtifactId.current !== id) return;
      if (format === "print") {
        setPreview({ id, printOnOpen: true });
        return;
      }
      const response = await fetch(api.exportDocx(id));
      if (!response.ok) throw new Error(`导出失败（${response.status}）`);
      const url = URL.createObjectURL(await response.blob());
      const anchor = document.createElement("a");
      anchor.href = url;
      anchor.download = `${docTitle || "文档"}.docx`;
      anchor.click();
      setOutputNotice(describeDocxLosses(response.headers.get("x-docx-losses")));
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (error) {
      session.reportError(error);
    } finally {
      exportingRef.current = false;
      setExporting(false);
    }
  }, [docTitle, id, session]);

  const updatePageSetup = useCallback((patch: Partial<ArtifactPageSetup>) => {
    const next = { ...DEFAULT_PAGE_SETUP, ...pageSetup, ...patch };
    next.marginLeft = Math.min(next.marginLeft, Math.max(0, next.width - next.marginRight - 1));
    next.marginRight = Math.min(next.marginRight, Math.max(0, next.width - next.marginLeft - 1));
    next.marginTop = Math.min(next.marginTop, Math.max(0, next.height - next.marginBottom - 1));
    next.marginBottom = Math.min(next.marginBottom, Math.max(0, next.height - next.marginTop - 1));
    session.setPageSetup(next);
  }, [pageSetup, session]);

  const commitTitle = useCallback((next: string): Promise<boolean> => {
    const current = titleCommit.current;
    if (current.id !== id || titleConflict !== null) return Promise.resolve(false);
    const value = next.trim() || current.persisted;
    current.draft = value;
    setDocTitle(value);
    const store = titleDraftStore.current;
    try { store?.write({ title: value, baseline: current.persisted }); } catch { setTitleSaveError("标题草稿无法保存到本机，请保持页面打开完成保存。"); }
    if (current.pending && current.submitted === value) return Promise.resolve(false);
    setTitleSaveError(null);
    if (!current.pending && value === current.persisted && !hasPendingArtifactTitleCommits(current.id)) { try { store?.acknowledge(value); } catch { /* Keep recoverable storage. */ } setTitleRetry(false); return Promise.resolve(true); }
    current.pending += 1; current.submitted = value;
    const submissionVersion = ++current.submissionVersion;
    setTitleSaving(true);
    // Enqueue every submitted intent immediately, before this Editor can unmount.
    return commitArtifactTitle(current.id, value, current.persisted).then((meta) => {
      try { store?.acknowledge(meta.title); } catch { /* Preserve a recoverable draft if cleanup fails. */ }
      current.persisted = meta.title; current.savedVersion += 1;
      if (titleCommit.current === current) {
        if (current.submissionVersion === submissionVersion) { setTitleSaveError(null); setTitleRetry(false); }
        if (current.draft === value) { current.draft = meta.title; setDocTitle(meta.title); }
      }
      return true;
    }).catch((error: unknown) => {
      if (titleCommit.current === current && current.submissionVersion === submissionVersion) {
        setTitleRetry(isOfflineTransportError(error));
        setTitleSaveError(`标题保存失败，草稿已保留。${error instanceof Error ? error.message : "请重试。"}`);
        if (error && typeof error === "object" && "status" in error && error.status === 409) void api.getMeta(current.id).then(meta => {
          if (titleCommit.current === current && current.submissionVersion === submissionVersion) setTitleConflict(meta.title);
        }).catch(() => undefined);
      }
      return false;
    }).finally(() => {
      current.pending -= 1;
      if (titleCommit.current === current) setTitleSaving(current.pending > 0);
    });
  }, [id, titleConflict]);

  useEffect(() => {
    const reconnect = () => { if (titleConflict === null && titleCommit.current.draft !== titleCommit.current.persisted) commitTitle(titleCommit.current.draft); };
    window.addEventListener("online", reconnect); return () => window.removeEventListener("online", reconnect);
  }, [commitTitle, titleConflict]);

  useEffect(() => {
    if (!titleRetry || titleConflict !== null) return;
    return retryArtifactTitleDraft(async () => {
      const current = titleCommit.current;
      if (current.id !== id || current.draft === current.persisted) return true;
      if (current.pending || hasPendingArtifactTitleCommits(id)) return false;
      // navigator.onLine and its event can be stale after an offline navigation. The HTTP
      // result, protected by expectedTitle, is the authoritative connectivity signal.
      return commitTitle(current.draft);
    });
  }, [commitTitle, id, titleConflict, titleRetry]);

  const toggleStar = useCallback(() => {
    const next = !starred;
    setStarred(next);
    void api.patch(id, { starred: next }).catch((error) => {
      setStarred(!next);
      session.reportError(error);
    });
  }, [id, session.reportError, starred]);

  const closeFind = useCallback(() => {
    setFindOpen(false);
    const blockId = session.state.activeBlockId;
    if (blockId) focusBlock(blockId);
    else document.querySelector<HTMLElement>('.block-row__content[contenteditable="true"]')?.focus();
  }, [session.state.activeBlockId]);

  const refreshHistory = useCallback(async () => {
    setHistoryLoading(true);
    try {
      setSnapshots(await api.listSnapshots(id));
    } catch (error) {
      session.reportError(error);
    } finally {
      setHistoryLoading(false);
    }
  }, [id, session.reportError]);

  const toggleHistory = useCallback(() => {
    const next = !historyOpen;
    setHistoryOpen(next);
    if (next) void refreshHistory();
  }, [historyOpen, refreshHistory]);

  const restoreVersion = useCallback(async (version: number) => {
    if (version === session.state.revision) return;
    setRestoringVersion(version);
    try {
      await api.restoreSnapshot(id, version, session.state.revision);
      await session.reload();
      await refreshHistory();
    } catch (error) {
      session.reportError(error);
    } finally {
      setRestoringVersion(null);
    }
  }, [id, refreshHistory, session]);

  const applyKind = useCallback((kind: DocumentBlockKind) => {
    if (activeBlock) session.convertBlock(activeBlock.id, kind);
  }, [activeBlock, session]);

  const insertCodeBlock = useCallback(() => {
    if (insertTarget) session.insertAfter(insertTarget.id, { type: "code" });
  }, [insertTarget, session]);

  const insertQuoteBlock = useCallback(() => {
    if (insertTarget) session.insertAfter(insertTarget.id, { type: "quote" });
  }, [insertTarget, session]);

  const insertCalloutBlock = useCallback(() => {
    if (insertTarget) session.insertAfter(insertTarget.id, { type: "callout" });
  }, [insertTarget, session]);

  const insertDivider = useCallback(() => {
    if (insertTarget) session.insertAfter(insertTarget.id, { type: "divider" });
  }, [insertTarget, session]);

  const insertTodoBlock = useCallback(() => {
    if (insertTarget) session.insertAfter(insertTarget.id, { type: "todo" });
  }, [insertTarget, session]);

  const insertAttachment = useCallback(async (file: File) => {
    if (!insertTarget) return;
    const blockId = await session.insertAttachmentAfter(insertTarget.id, file);
    if (blockId) session.setActiveBlock(blockId);
  }, [insertTarget, session]);

  const insertImageFile = useCallback(async (file: File) => {
    if (!insertTarget) return;
    const imageBlockId = await session.insertPastedImage(insertTarget.id, file);
    if (imageBlockId) session.setActiveBlock(imageBlockId);
  }, [insertTarget, session]);

  const actionContext = useMemo<EditorActionContext>(() => ({
    hasActiveBlock: activeBlock !== null,
    hasTextSelection: editorSelection.kind === "document" || toolbarSelection.hasTextSelection,
    hasTextCaret: editorSelection.kind !== "document" && toolbarSelection.hasTextCaret,
    canUndo: session.state.canUndo && !session.state.editingLocked,
    canRedo: session.state.canRedo && !session.state.editingLocked,
    onBold: () => session.toggleMark("bold", logicalRanges()),
    onItalic: () => session.toggleMark("italic", logicalRanges()),
    onUnderline: () => session.toggleMark("underline", logicalRanges()),
    onStrike: () => session.toggleMark("strikethrough", logicalRanges()),
    onVerticalAlign: (value) => session.toggleVerticalAlign(value, logicalRanges()),
    onFormatPainter: () => {
      if (formatPainterRef.current) {
        session.setInlineAttrs(formatPainterRef.current, logicalRanges());
        formatPainterRef.current = null;
        setFormatPainterActive(false);
      } else {
        const captured = session.captureInlineAttrs(logicalRanges());
        formatPainterRef.current = captured;
        setFormatPainterActive(Boolean(captured));
      }
    },
    onClearFormat: () => session.setInlineAttrs({
      bold: null,
      italic: null,
      underline: null,
      strikethrough: null,
      fontFamily: null,
      fontSize: null,
      color: null,
      highlight: null,
      verticalAlign: null,
    }, logicalRanges()),
    onFontSizeAdjust: (delta) => session.adjustFontSize(delta, logicalRanges()),
    onKind: applyKind,
    onAlignment: (align) => { session.formatParagraphs(selectedParagraphs(), { type: "presentation", patch: { align } }); },
    onList: (kind) => { session.formatParagraphs(selectedParagraphs(), { type: "list", kind }); },
    onTodo: () => { session.formatParagraphs(selectedParagraphs(), { type: "todo" }); },
    onIndent: (delta) => { session.formatParagraphs(selectedParagraphs(), { type: "indent", delta }); },
    onLink: () => {
      if (!insertTarget) return;
      const currentUrl = insertTarget.data.type === "link" ? insertTarget.data.data.url : "";
      const url = window.prompt("链接地址", currentUrl || "https://");
      if (!url?.trim()) return;
      if (insertTarget.kind.type === "link") session.setLinkTarget(insertTarget.id, url.trim());
      else session.convertToLink(insertTarget.id, url.trim());
    },
    onInsertTable: (rows = 2, columns = 2) => {
      if (insertTarget) session.insertTableAfter(insertTarget.id, rows, columns);
    },
    onInsert: () => insertTarget && session.insertAfter(insertTarget.id),
    onDelete: () => activeBlock && session.deleteBlock(activeBlock.id),
    onSelectAll: selectWholeDocument,
    onDeleteSelection: () => { replaceWholeDocument(); },
    onUndo: session.undo,
    onRedo: session.redo,
  }), [activeBlock, applyKind, editorSelection.kind, insertTarget, logicalRanges, replaceWholeDocument, selectWholeDocument, selectedParagraphs, session, toolbarSelection.hasTextCaret, toolbarSelection.hasTextSelection]);

  const handleShortcut = useCallback((event: ReactKeyboardEvent<HTMLDivElement>) => {
    if (event.defaultPrevented) return;
    if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
    const isFind = event.key.toLowerCase() === "f" && (event.metaKey || event.ctrlKey) && !event.altKey;
    if (isFind) {
      event.preventDefault();
      setFindOpen(true);
      return;
    }
    const isSelectAll = event.key.toLowerCase() === "a"
      && (event.metaKey || event.ctrlKey)
      && !event.altKey
      && !event.shiftKey;
    if (isSelectAll && event.target instanceof HTMLInputElement) {
      event.preventDefault();
      event.target.select();
      return;
    }
    if (isSelectAll && event.target instanceof HTMLTextAreaElement) {
      event.preventDefault();
      event.target.select();
      return;
    }
    if (event.target instanceof HTMLInputElement || event.target instanceof HTMLTextAreaElement) return;
    if ((event.metaKey || event.ctrlKey) && !event.altKey && event.key.toLowerCase() === "k") { event.preventDefault(); openInlineLink(); return; }
    if ((event.metaKey || event.ctrlKey) && event.altKey && event.key.toLowerCase() === "m") {
      event.preventDefault();
      const anchor = captureReviewSelection();
      if (anchor) { setReviewAnchor(anchor); setReviewOpen(true); }
      else session.reportError("请先选择连续正文段落或单元格文字。");
      return;
    }
    if (interaction.getSnapshot().kind === "document" && (event.metaKey || event.ctrlKey)
      && !event.altKey && ["c", "x"].includes(event.key.toLowerCase())) {
      event.preventDefault();
      void copyWholeDocument(event.key.toLowerCase() === "x");
      return;
    }
    if ((event.metaKey || event.ctrlKey) && !event.altKey && event.key.toLowerCase() === "x") {
      const selection = selectedInputRange();
      if (selection && selection !== "document") {
        event.preventDefault();
        void cutTextRange(selection);
        return;
      }
    }
    if (interaction.getSnapshot().kind === "document" && event.key === "Enter") {
      event.preventDefault();
      replaceWholeDocument([{ text: "", runs: [] }, { text: "", runs: [] }]);
      return;
    }
    if ((event.key === "Backspace" || event.key === "Delete") && interaction.getSnapshot().kind === "document") {
      event.preventDefault();
      window.getSelection()?.removeAllRanges();
      action("deleteSelection").run(actionContext);
      return;
    }
    if (event.key === "Backspace" || event.key === "Delete") {
      const logical = selectedInputRange();
      if (logical && logical !== "document") {
        event.preventDefault();
        replaceLogicalText([{ text: "", runs: [] }], logical);
        return;
      }
      const deletedBlockId = session.deleteTextSelection();
      if (deletedBlockId) {
        event.preventDefault();
        window.getSelection()?.removeAllRanges();
        requestAnimationFrame(() => focusBlock(deletedBlockId));
        return;
      }
    }
    const id = resolveShortcut(event.nativeEvent);
    if (!id) return;
    const registered = action(id);
    // selectionchange is asynchronous; a fast Shift+Arrow then Mod+B must
    // read the range from this keystroke, not yesterday's toolbar projection.
    const currentSelection = readCurrentToolbarSelection();
    const currentContext = { ...actionContext,
      hasTextSelection: interaction.getSnapshot().kind === "document" || currentSelection.hasTextSelection,
      hasTextCaret: interaction.getSnapshot().kind !== "document" && currentSelection.hasTextCaret,
    };
    if (!registered.isEnabled(currentContext)) return;
    event.preventDefault();
    registered.run(currentContext);
  }, [actionContext, openInlineLink, captureReviewSelection, copyWholeDocument, cutTextRange, interaction, readCurrentToolbarSelection, replaceLogicalText, replaceWholeDocument, selectedInputRange, session]);

  const titleDirty = titleSaveError || docTitle.trim() !== titleCommit.current.persisted;
  const statusText = session.state.conflicts ? "需要解决保存冲突" : session.state.offline ? session.state.dirty || titleDirty ? "离线 · 更改已保留在此浏览器" : "离线 · 正在查看本地副本" : session.state.saving || titleSaving ? "正在保存…" : session.state.dirty || titleDirty ? "有未保存的更改" : "所有更改已保存";

  return (
    <DocumentReferenceView model={referenceModel}><div ref={editorRoot} className="editor" onKeyDownCapture={handleShortcut}
      onClickCapture={event => {
        const link = (event.target instanceof Element ? event.target : null)?.closest<HTMLAnchorElement>("a[data-inline-link]");
        if (!link) return;
        event.preventDefault();
        if (!event.metaKey && !event.ctrlKey) return;
        try { const target = parseInlineLink(JSON.parse(link.dataset.inlineLink!));
          if (target.type === "external") window.open(target.url, "_blank", "noopener,noreferrer");
          else { const model = session.readDocumentModel(); const resolved = model && resolveDocumentReference(model, target.targetId, "text"); if (!resolved) { session.reportError("链接目标已删除。"); return; } session.setActiveBlock(resolved.blockId); requestAnimationFrame(() => document.querySelector(`[data-block-id="${CSS.escape(resolved.blockId)}"]`)?.scrollIntoView({ block: "center" })); }
        } catch { session.reportError("链接无效。"); }
      }}
      onCopyCapture={(event) => handleDocumentClipboard(event, false)}
      onCutCapture={(event) => handleDocumentClipboard(event, true)}
      onPasteCapture={handleLogicalPaste}
      onCompositionStartCapture={() => {
        const selection = selectedInputRange();
        if (!selection || session.state.editingLocked) return;
        composingSelection.current = { selection, model: JSON.stringify(session.readDocumentModel()) };
        // Keep IME preview inside one editable. The canonical range is replaced
        // only when composition commits, so cancellation leaves the document intact.
        if (selection !== "document") {
          if (isMixedRange(selection)) restoreMixedTextRange({ start: selection.start, end: selection.start });
          else restoreBlockTextSelection([{ blockId: selection.start.blockId, start: selection.start.offset, end: selection.start.offset }]);
        }
      }}
      onCompositionEndCapture={(event) => {
        const composing = composingSelection.current;
        composingSelection.current = null;
        if (!composing) return;
        if (JSON.stringify(session.readDocumentModel()) !== composing.model) {
          session.reportError("输入期间正文已变化，原文已保留，请重新选择后输入。");
        } else if (event.data && replaceLogicalText([{ text: event.data, runs: [] }], composing.selection)) return;
        // Restore the browser-only preview before the child captures its final
        // DOM draft. A cancelled composition must not create an undo entry.
        const element = event.target instanceof HTMLElement ? event.target.closest<HTMLElement>(".block-row__content") : null;
        const blockId = element?.closest<HTMLElement>("[data-block-id]")?.dataset.blockId;
        const block = blockId ? session.projection.getBlock(blockId) : null;
        if (element && block?.content) element.replaceChildren(richTextToDom(block.content));
        if (composing.selection === "document") interaction.select({ kind: "document" });
        else if (isMixedRange(composing.selection)) {
          const cellTarget = composing.selection.start;
          if (cellTarget.cellId) {
            const block = session.projection.getBlock(cellTarget.blockId);
            const cell = block?.data.type === "table" ? block.data.data.rows.find(row => row.id === cellTarget.rowId)?.cells.find(cell => cell.id === cellTarget.cellId) : null;
            const editable = document.querySelector<HTMLElement>(`[data-block-id="${CSS.escape(cellTarget.blockId)}"] [data-table-cell-id="${CSS.escape(cellTarget.cellId)}"]`);
            if (editable && cell) editable.replaceChildren(richTextToDom(cell.content));
          }
          restoreMixedTextRange(composing.selection);
        } else {
          const { start, end } = composing.selection;
          const length = Array.from(session.projection.getBlock(start.blockId)?.content?.text ?? "").length;
          restoreBlockTextSelection([{ blockId: start.blockId, start: start.offset, end: length }, { blockId: end.blockId, start: 0, end: end.offset }]);
        }
      }}
      onFocusCapture={(event) => {
        if ((event.target instanceof HTMLInputElement || event.target instanceof HTMLTextAreaElement) && interaction.getSnapshot().kind === "document") interaction.clear();
      }}>
      <header className="editor__topbar">
        <button className="btn btn--ghost" onClick={onBack} title="返回文档列表"><HomeIcon /></button>
        <input
          className="editor__title"
          readOnly={role !== "owner"}
          value={docTitle}
          onChange={(event) => {
            titleCommit.current.draft = event.target.value; titleCommit.current.editVersion += 1; setDocTitle(event.target.value);
            if (navigator.onLine === false) setTitleRetry(true);
            try { titleDraftStore.current?.write({ title: event.target.value, baseline: titleCommit.current.persisted }); }
            catch { setTitleSaveError("标题草稿无法保存到本机，请保持页面打开完成保存。"); }
          }}
          onBlur={(event) => { if (role === "owner") void commitTitle(event.target.value); }}
          onKeyDown={(event) => { if (event.key === "Enter" && !event.nativeEvent.isComposing && event.nativeEvent.keyCode !== 229) event.currentTarget.blur(); }}
          aria-label="文档标题"
        />
        {titleSaveError && titleConflict === null && <button className="btn btn--ghost btn--sm" disabled={titleSaving} onClick={() => commitTitle(titleCommit.current.draft)}>重试保存标题</button>}
        {role === "owner" && <button className={`editor__star${starred ? " is-on" : ""}`} onClick={toggleStar} title={starred ? "取消收藏" : "收藏"}>
          <StarIcon filled={starred} />
        </button>}
        <span className={`editor__status${session.state.saving ? " is-saving" : session.state.dirty ? " is-dirty" : ""}`}>{statusText}</span>
        <button
          className="editor__theme-toggle"
          type="button"
          onClick={toggleTheme}
          aria-pressed={theme === "office-dark"}
          aria-label={theme === "office-dark" ? "切换浅色主题" : "切换深色主题"}
          title={theme === "office-dark" ? "切换浅色主题" : "切换深色主题"}
        >
          <ThemeIcon dark={theme === "office-dark"} />
        </button>
        <span className="editor__spacer" />
        <button className="btn btn--ghost btn--sm" type="button" onClick={() => setShareOpen(open => !open)} aria-pressed={shareOpen}>分享</button>
        <button className="btn btn--ghost btn--sm" type="button" disabled={session.state.loading} onClick={() => setPreview({ id, printOnOpen: false })}>分页预览</button>
        <button className="btn btn--ghost btn--sm" type="button" disabled={exporting || session.state.loading || session.state.editingLocked} onClick={() => void exportDocument("print")}>打印 / 另存 PDF</button>
        <button className="btn btn--ghost btn--sm" type="button" onClick={() => findOpen ? closeFind() : setFindOpen(true)} aria-pressed={findOpen}>查找</button>
        <button className="btn btn--ghost btn--sm" type="button" onClick={() => setTocOpen((open) => !open)} aria-pressed={tocOpen}>目录</button>
        <button className="btn btn--ghost btn--sm" type="button" onMouseDown={event => event.preventDefault()} onClick={openInlineLink}>文字链接</button>
        <button className="btn btn--ghost btn--sm" type="button" onClick={() => setReferencesOpen(open => !open)} aria-pressed={referencesOpen}>书签与引用</button>
        <button className="btn btn--ghost btn--sm" type="button" onClick={() => setPageSemanticsOpen((open) => !open)} aria-pressed={pageSemanticsOpen}>页眉与注释</button>
        <button className="btn btn--ghost btn--sm" type="button" onClick={() => setReviewOpen((open) => !open)} aria-pressed={reviewOpen}>审阅</button>
      </header>

      {shareOpen && <DocumentSharePanel id={id} role={role} onClose={() => setShareOpen(false)} />}
      {findOpen && <DocumentFindBar session={session} revision={session.state.revision} onClose={closeFind} />}

      {historyOpen && (
        <aside className="history-panel" aria-label="历史版本">
          <div className="history-panel__head">
            <strong>历史版本</strong>
            <button className="btn btn--ghost btn--sm" onClick={() => setHistoryOpen(false)}>关闭</button>
          </div>
          {historyLoading ? <p className="history-panel__empty">正在加载…</p> : snapshots.length === 0 ? (
            <p className="history-panel__empty">暂无已保存版本</p>
          ) : (
            <ul className="history-panel__list">
              {snapshots.map((snapshot) => (
                <li key={snapshot.version}>
                  <button
                    className={`history-panel__item${snapshot.current ? " is-current" : ""}`}
                    disabled={role !== "owner" || snapshot.current || restoringVersion !== null}
                    onClick={() => void restoreVersion(snapshot.version)}
                  >
                    <span>版本 {snapshot.version}{snapshot.current ? "（当前）" : ""}</span>
                    <time dateTime={snapshot.createdAt}>{formatDate(snapshot.createdAt)}</time>
                    {restoringVersion === snapshot.version && <small>恢复中…</small>}
                  </button>
                </li>
              ))}
            </ul>
          )}
        </aside>
      )}

      <BlockToolbar
        activeKind={activeBlock?.kind ?? { type: "paragraph" }}
        lineHeight={typeof activeBlock?.presentation.lineHeight === "number" && Number.isFinite(activeBlock.presentation.lineHeight) ? activeBlock.presentation.lineHeight : undefined}
        actionContext={actionContext}
        formatPainterActive={formatPainterActive}
        insertEnabled={insertTarget !== null}
        onInsertCode={insertCodeBlock}
        onInsertQuote={insertQuoteBlock}
        onInsertCallout={insertCalloutBlock}
        onInsertTodo={insertTodoBlock}
        onInsertDivider={insertDivider}
        onInsertImage={insertImageFile}
        onInsertAttachment={insertAttachment}
        onInlineAttrs={(attrs) => session.setInlineAttrs(attrs, logicalRanges())}
        onCaptureInlineAttrs={captureInlineAttrs}
        onBlockPresentation={(attrs) => session.formatParagraphs(selectedParagraphs(), { type: "presentation", patch: normalizeParagraphPresentationPatch(attrs) })}
        onHistory={toggleHistory}
        historyOpen={historyOpen}
        onExport={() => void exportDocument()}
        exportDisabled={exporting || session.state.editingLocked}
        onPageSetupOpenChange={setPageSetupOpen}
        pageSetupOpen={pageSetupOpen}
        pageSetup={{ ...DEFAULT_PAGE_SETUP, ...pageSetup }}
        onPageSetupChange={updatePageSetup}
        onSave={() => void session.save()}
        saveDisabled={!session.state.dirty || session.state.saving}
        paragraphSettings={{
          align: activeBlock?.presentation.align ?? "left",
          indentLevel: activeBlock?.presentation.indentStart ?? 0,
          indentRight: activeBlock?.presentation.indentEnd ?? 0,
          firstLineIndent: activeBlock?.presentation.firstLineIndent ?? 0,
          hangingIndent: activeBlock?.presentation.hangingIndent ?? 0,
          spacingBefore: activeBlock?.presentation.spacingBefore ?? 0,
          spacingAfter: activeBlock?.presentation.spacingAfter ?? 0,
          lineHeight: activeBlock?.presentation.lineHeight ?? 1,
          pageBreakBefore: activeBlock?.presentation.pageBreakBefore ?? false,
          keepLines: activeBlock?.presentation.keepLines ?? false,
          wordBreak: activeBlock?.presentation.wordBreak ?? false,
        }}
        toolbarSelection={toolbarSelection}
        activePresentation={{
          align: activeBlock?.presentation.align ?? "left",
          // Headings must not wear a list marker; reflect that in the toolbar
          // active state even if a stale snapshot still carries both.
          list: activeBlock?.kind.type === "heading" ? null : activeBlock?.presentation.list?.kind ?? null,
        }}
      />

      {contextParagraph && <ParagraphSettingsDialog open value={contextParagraph.value}
        onClose={() => { restoreMenuSelection(contextParagraph.selection); setContextParagraph(null); }}
        onApply={(value) => {
          if (JSON.stringify(session.readDocumentModel()) !== contextParagraph.model) {
            session.reportError("正文已变化，请重新选择段落后设置格式。"); return;
          }
          session.formatParagraphs(contextParagraph.ids, { type: "presentation", patch: normalizeParagraphPresentationPatch(value) });
        }} />}
      {linkDialog && <InlineLinkDialog initial={linkDialog.initial} bookmarks={referenceModel?.references.bookmarks ?? []} onClose={() => setLinkDialog(null)} onApply={link => { linkDialog.apply({ link }); setLinkDialog(null); }} />}
      {contextFont && <FontSettingsDialog value={contextFont.value}
        onClose={() => { restoreMenuSelection(contextFont.selection); setContextFont(null); }}
        onApply={(patch) => {
          if (JSON.stringify(session.readDocumentModel()) !== contextFont.model) {
            session.reportError("正文已变化，请重新选择文字后设置字体。"); setContextFont(null); return;
          }
          restoreMenuSelection(contextFont.selection);
          if (Object.keys(patch).length > 0) {
            const ranges = contextFont.selection.wholeDocument
              ? documentTextRanges(session.readDocumentModel()!) : contextFont.selection.ranges;
            session.setInlineAttrs(patch, ranges.length ? ranges : undefined);
          }
          setContextFont(null);
        }} />}

      {showImportReport && importWarnings && importWarnings.length > 0 && <aside className="alert" aria-label="DOCX 导入报告">
        <strong>导入时有格式差异</strong>
        <ul>{importWarnings.map((warning, index) => <li key={index}>{warning}</li>)}</ul>
        <a href={`/api/artifacts/${encodeURIComponent(id)}/source`} download>下载原始 DOCX</a>{" "}
        <button type="button" onClick={() => setShowImportReport(false)}>关闭报告</button>
      </aside>}
      {outputNotice && <p className="alert" role="status">{outputNotice} <button type="button" onClick={() => setOutputNotice(null)}>关闭</button></p>}
      {titleSaveError && <p className="alert" role="alert">{titleSaveError}</p>}
      {titleConflict !== null && <section className="alert" role="region" aria-label="标题冲突">
        <p>我的标题：{docTitle}</p><p>远端标题：{titleConflict}</p>
        <button type="button" onClick={() => {
          titleCommit.current.persisted = titleConflict;
          try { titleDraftStore.current?.write({ title: titleCommit.current.draft, baseline: titleConflict }); } catch { /* Existing draft remains visible. */ }
          setTitleConflict(null); setTitleSaveError("已保留本地标题，请点击重试保存标题确认提交。");
        }}>保留本地标题</button>
        <button type="button" onClick={() => {
          titleCommit.current.persisted = titleConflict; titleCommit.current.draft = titleConflict; setDocTitle(titleConflict);
          try { titleDraftStore.current?.clear(); } catch { /* Never hide a storage failure. */ }
          setTitleConflict(null); setTitleSaveError(null);
        }}>采用远端标题</button>
      </section>}
      {session.state.error && <p className="alert" role="alert">{session.state.error}</p>}
      {session.state.recoveryWarning && <p className="alert" role="status">{session.state.recoveryWarning}</p>}
      {session.state.conflicts && (
        <section className="editor__conflict" role="region" aria-label="保存冲突">
          <p>相同内容已被其他编辑者修改。你的本地更改已保留，选择后再继续编辑。采用远端版本会放弃冲突内容及依赖它的新内容，其余本地更改会继续保存。</p>
          {session.state.conflicts.map((conflict) => (
            <div key={conflict.targetId}>
              <strong>本地未保存内容</strong><pre>{conflict.localText}</pre>
              <strong>其他编辑者已保存内容</strong><pre>{conflict.remoteText}</pre>
            </div>
          ))}
          <button type="button" disabled={session.state.saving} onClick={() => void session.resolveConflict("local")}>保存本地版本</button>
          <button type="button" disabled={session.state.saving} onClick={() => void session.resolveConflict("remote")}>采用远端版本</button>
          <button type="button" onClick={session.downloadLocalDraft}>下载本地草稿</button>
        </section>
      )}

      <div className="editor__workspace">
        <main className="editor__surface editor__surface--blocks">
          <DocumentClipboardContext.Provider value={{ isSelected: () => interaction.getSnapshot().kind === "document", copy: () => copyWholeDocument(false), cut: () => copyWholeDocument(true), paste: pasteWholeDocument, clearFormat: actionContext.onClearFormat }}>
            <DocumentContextMenuContext.Provider value={{ paragraph: openContextParagraph, font: openContextFont, review: openContextReview, link: selection => { restoreMenuSelection(selection); openInlineLink(); }, references: (selection, kind) => { setReferenceFocus(kind ? { kind } : null); session.setActiveBlock(selection.blockId); setReferencesOpen(true); } }}>
              <BlockEditor session={session} interaction={interaction} />
            </DocumentContextMenuContext.Provider>
          </DocumentClipboardContext.Provider>
        </main>
        {tocOpen && <DocumentToc session={session} revision={session.state.revision} onClose={() => setTocOpen(false)} />}
        {pageSemanticsOpen && <DocumentPageSemantics session={session} revision={session.state.revision} onClose={() => setPageSemanticsOpen(false)} />}
        {referencesOpen && <DocumentReferencesPanel focus={referenceFocus} session={session} onClose={() => setReferencesOpen(false)} />}
        <DocumentReviewPanel key={id} open={reviewOpen} onRecover={showRecoveredReview} artifactId={id} session={session} selectionAnchor={reviewAnchor} onClose={() => setReviewOpen(false)} />
      </div>

      <footer className="editor__statusbar">
        <span>{session.state.loading ? "正在加载…" : `${session.state.wordCount} 个字`}</span>
        <span>{session.state.blockCount} 个块</span>
        <span>revision {session.state.revision}</span>
      </footer>
    </div>{preview?.id === id && <DocumentPrintPreview session={session} printOnOpen={preview.printOnOpen} onClose={() => setPreview(null)} />}</DocumentReferenceView>
  );
}
