import { startFileDownload } from "./interaction/fileDownload.js";
import { previousNumbering } from "./blocks/listMarkers.js";
import { DiagramDialog } from "./blocks/diagrams/DiagramDialog.js";
import type { DiagramKind } from "./blocks/diagrams/diagramLink.js";
import { newShape, newTextBox, newWordArt, type BoxMode } from "./blocks/shapes/shapeView.js";
import {PdfOfficeDialog} from "./pdf/PdfOfficeDialog.js";
import type {OfficeFormat} from "./pdf/officeLayout.js";
import { DocumentImageBatch } from "./chrome/DocumentImageBatch.js";
import type { ImageMode } from "./chrome/batchImages.js";
import { AgentProposalBanner } from "./chrome/AgentProposalBanner.js";
import { OfficeAgentButton } from "./chrome/OfficeAgentButton.js";
import { authFetch, EditorAccountBadge, useOptionalAuth } from "./auth/index.js";
import { buildOfficeAgentContext } from "./runtime/agentContext.js";
import { StudioBar } from "./StudioBar.js";
import type { StudioConnection } from "./studioBridge.js";
import type { DocumentPageAppearance } from "@open-office/schema/artifact";
import { effectiveOutlineLevel, cachedTocItems, currentToc, readTocSettings, tocData, TocItemsContext } from "./runtime/tocSettings.js";
import { DocumentTocDialog } from "./chrome/DocumentTocDialog.js";
import {documentText,draftCommands} from "./plugins/pluginText.js";
import { editablePageGroups, samePageGroups } from "./runtime/editablePages.js";
import { COLUMN_OPTIONS } from "./runtime/pageAppearance.js";
import { useArtifactVisit } from "./hooks/useArtifactVisit.js";
import { useParagraphDrag } from "./interaction/useParagraphDrag.js";
import { applyToolbarFormat, capturePainter, type FormatPainter } from "./toolbar/formatPainter.js";
import { DocumentSharePanel } from "./chrome/DocumentSharePanel.js";
import { describeDocxLosses } from "./runtime/documentOutput.js";
import { mixedInlineRanges, restoreInlineRanges, wholeDocumentInlineRanges } from "./toolbar/mixedInlineFormatting.js";
/**
 * Document 编辑器壳层。
 *
 * 文档正文是 Block Tree 的 DOM 视图，编辑动作通过 `DocumentCommand` 进入会话；
 * 组件只负责顶栏、工具栏和页面布局，不再维护第二套 Paragraph/Canvas 状态。
 */

import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { flushSync } from "react-dom";
import type { ClipboardEvent as ReactClipboardEvent, KeyboardEvent as ReactKeyboardEvent } from "react";

import type { ArtifactPageSetup, DocumentBlockKind, DocumentCommand, RichText, InlineLink } from "@open-office/schema/artifact";
import { parseInlineLink, isUnderlineStyle, type UnderlineStyle } from "@open-office/schema/artifact";
import type { DocumentReviewAnchor } from "@open-office/schema/api";
import { ThemeSwitcher, useThemeRuntime } from "@open-office/ui";

import { api } from "./api.js";
import { AutosaveOutbox } from "./runtime/autosaveOutbox.js";
import { spanColumnCommands } from "./runtime/spanColumns.js";
import { translationCommands } from "./runtime/translateCopy.js";
import type { ArtifactKind } from "./api.js";
import { action, resolveShortcut } from "./actions/registry.js";
import type { EditorActionContext } from "./actions/registry.js";
import { BlockEditor } from "./blockEditor.js";
import { CheckCircleIcon, HomeIcon, PlusIcon, PresentIcon, ReviewIcon, StarIcon } from "./icons/index.js";
import { promptControl } from "./blocks/extension/promptControl.js";
import { useDocumentProtection } from "./hooks/useDocumentProtection.js";
import { DocumentProtectionDialog } from "./chrome/DocumentProtectionDialog.js";
import { useBlockSession } from "./hooks/useBlockSession.js";
import { useDocumentColors } from "./chrome/documentColors.js";
import { BlockToolbar } from "./chrome/BlockToolbar.js";
import { DecorationPanel, useDocumentDecoration } from "./chrome/DocumentDecoration.js";
import { usePhoneticGuide } from "./chrome/usePhoneticGuide.js";
import { DocumentRibbon } from "./chrome/DocumentRibbon.js";
import {
  DEFAULT_WATERMARK,
  DocumentHorizontalRuler,
  DocumentOcrDialog,
  DocumentPreferencesDialog,
  DocumentProofreadDrawer,
  DocumentStylesPane,
  DocumentTranslateDrawer,
  DocumentWatermarkDialog,
  type DocumentWatermarkConfig,
} from "./chrome/DocumentRibbonPanels.js";
import { paragraphStyleKey, quickInlinePatch } from "./toolbar/documentStyles.js";
import { DocumentFileMenu } from "./chrome/DocumentFileMenu.js";
import { ToolbarModeMenu, useToolbarMode } from "./chrome/ToolbarModeMenu.js";
import { DocumentFeatureMenu } from "./chrome/DocumentFeatureMenu.js";
import { conflictMessage } from "./runtime/conflictRebaser.js";
import { ConflictReview } from "./chrome/ConflictReview.js";
import { FloatingNoticeCard, FloatingNoticeStack, FloatingToast } from "./chrome/FloatingNotice.js";
import {
  buildFixProofreadCommands,
  buildFullDocAdjustCommands,
  buildStylePaneCommands,
  buildGb9704FormatCommands,
  buildOfficialAgencyBlocks,
  buildOfficialColophonBlocks,
  buildOfficialDividerBlock,
  buildOfficialDocTemplateCommands,
  buildOfficialLetterheadBlocks,
  exportDocumentToLongPng,
  remapRunsAfterTransform,
  runDocumentProofread,
  transformTextCase,
  type FullDocAdjustOp,
  type OfficialAgencyId,
  type OfficialColophonId,
  type OfficialDividerId,
  type OfficialDocTemplateId,
  type OfficialLetterheadId,
  type ProofreadIssue,
  type TextCaseMode,
} from "./toolbar/documentBulkOps.js";
import { SelectionFloatingToolbar, type FloatingToolbarPosition } from "./chrome/SelectionFloatingToolbar.js";
import { selectionWordStats } from "./runtime/wordStats.js";
import { EditorStatusBar } from "./chrome/EditorStatusBar.js";
import { DocumentPresentationModal } from "./chrome/DocumentPresentationModal.js";
import { adjustmentScope, type AdjustmentScope } from "./toolbar/adjustScope.js";
import { CleanupDialog } from "./chrome/CleanupDialog.js";
import { DocumentInfoDialog } from "./chrome/DocumentInfoDialog.js";
import { ShortcutsDialog } from "./chrome/ShortcutsDialog.js";
import { SymbolPickerPopover } from "./chrome/SymbolPickerPopover.js";
import { buildContentTemplateCommands, type ContentTemplateDescriptor } from "./toolbar/contentTemplates.js";
import {
  translateParagraphBatch,
  type TranslateSourceLang,
  type TranslateTargetLang,
} from "./runtime/translateService.js";
import { DocumentFindBar, DocumentToc } from "./chrome/DocumentNavigation.js";
import { DocumentPrintPreview } from "./chrome/DocumentPrintPreview.js";
import type { BandFocus } from "./chrome/DocumentSectionSettings.js";
import { DocumentPageSemantics, type PageSemanticsTab } from "./chrome/DocumentPageSemantics.js";
import type { FormatReviewActions } from "./interaction/reviewFormat.js";
import type { DirectReviewRouter } from "./interaction/directReviewRouter.js";
import type { ReviewMode } from "./interaction/reviewProjection.js";
import { commitComposition, InlineReviewContext, type InlineReview } from "./blocks/useTextSurface.js";
import { DocumentReviewPanel } from "./chrome/DocumentReviewPanel.js";
import { reviewAnchorContext, reviewAnchorForRange, reviewQuotedText } from "./interaction/documentReviewAnchor.js";
import { ParagraphSettingsDialog, type ParagraphSettingsValue } from "./chrome/ParagraphSettingsDialog.js";
import { DocumentReferenceView, resolveDocumentReference } from "./interaction/documentReferences.js";
import { DocumentReferencesPanel } from "./chrome/DocumentReferencesPanel.js";
import { CloudFileDialog } from "./CloudFileDialog.js";
import { OnlineDocumentDialog } from "./OnlineDocumentDialog.js";
import { InlineLinkDialog, LinkBlockDialog } from "./chrome/InlineLinkDialog.js";
import { useRevisionCopy } from "./hooks/useRevisionCopy.js";
import { FontSettingsDialog } from "./chrome/FontSettingsDialog.js";
import { DEFAULT_PAGE_SETUP, PageSetupPanel } from "./chrome/PageSetupPanel.js";
import { documentSelectionRoot, readBlockTextRange, readBlockTextSelection, restoreBlockTextSelection } from "./utils/blockSelection.js";
import { readTypingCaret } from "./utils/typingCaret.js";
import { focusBlock } from "./blocks/focus.js";
import { insertCodeAndFocus } from "./blocks/behaviors/blockContinuation.js";
import { DocumentHistoryPanel } from "./chrome/DocumentHistoryPanel.js";
import { EMPTY_TOOLBAR_SELECTION, readTableToolbarSelectionState, readToolbarSelectionState, type ToolbarSelectionState } from "./toolbar/selectionState.js";
import { isTableInlineSelection, readNativeTableInlineTarget, type ToolbarInlineSelection } from "./toolbar/inlineCommands.js";
import { useBlockProjection, useBlockProjectionStructure } from "./store/blockProjectionStore.js";
import { applyDomTextSelection, readDomTextSelection } from "./interaction/domSelection.js";
import { InteractionStore, useEditorSelection } from "./interaction/interactionStore.js";
import { documentClipboardPayload, documentTextRanges, writeDocumentClipboard } from "./interaction/documentSelection.js";
import { DocumentClipboardContext } from "./interaction/DocumentClipboardContext.js";
import { DocumentContextMenuContext, type DocumentMenuSelection } from "./interaction/DocumentContextMenuContext.js";
import { paragraphCharacterPt, normalizeParagraphPresentationPatch, selectedParagraphBlockIds, type ParagraphFormatIntent } from "./toolbar/paragraphCommands.js";
import { clipboardTextParagraphs } from "./interaction/documentInput.js";
import { isMixedRange, readMixedTextRange, readSurfaceTextRange, restoreMixedTextRange } from "./interaction/mixedDocumentSelection.js";
import { containsPictureMarkup } from "./interaction/officePictures.js";
import { containsParagraphStyles, containsRichObjects } from "./interaction/richClipboard.js";
import type { BlockTextBoundary, BlockTextRange } from "./blocks/behaviors/textInputCommands.js";
import { richTextToDom } from "./blocks/richText.js";
import { readTextClipboard } from "./blocks/clipboard.js";
import { singleSurfaceClipboard, captureDocumentRange, commitCapturedDocumentCut } from "./interaction/documentRangeClipboard.js";
import { commitArtifactTitle, hasPendingArtifactTitleCommits, waitForArtifactTitleCommits, openArtifactTitleDraft, retryArtifactTitleDraft, type ArtifactTitleDraftStore } from "./interaction/artifactTitleCommits.js";
import { BrowserDraftLease } from "./runtime/browserDraftLease.js";
import { isOfflineTransportError } from "./runtime/offlineArtifactSession.js";

interface Props {
  pendingDocument?: { current: boolean };
  studio?: StudioConnection;
  role?: "owner" | "editor";
  importWarnings?: string[];
  id: string;
  title: string;
  onBack: () => void;
  onOpenArtifact?: (id: string, title: string, kind: ArtifactKind) => void;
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

function readStoredPref<T extends string>(key: string, allowed: readonly T[], fallback: T): T {
  try {
    const raw = window.localStorage.getItem(key);
    if (raw && (allowed as readonly string[]).includes(raw)) return raw as T;
  } catch { /* Storage unavailable in restricted test environments. */ }
  return fallback;
}

export function Editor({ pendingDocument, studio, id, title, onBack, onOpenArtifact, role = "owner", importWarnings }: Props) {
  const auth = useOptionalAuth();
  const [askedStudio, setAskedStudio] = useState(0);
  const { theme, setTheme, toggleTheme } = useThemeRuntime();
  const [readOnlyGuard, setReadOnlyGuard] = useState(false);
  const [restoring, setRestoring] = useState(false);
  const [duplicating, setDuplicating] = useState(false);
  const reviewFormats = useRef<FormatReviewActions | null>(null);
  const [formatSelection, setFormatSelection] = useState<ToolbarSelectionState | null>(null);
  // The session can change on every render. Skip redundant layout updates before dispatching to React.
  const lastFormatSelection = useRef<ToolbarSelectionState | null>(null);
  const updateFormatSelection = useCallback((next: ToolbarSelectionState | null) => {
    const previous = lastFormatSelection.current;
    if (previous === next || JSON.stringify(previous) === JSON.stringify(next)) return;
    lastFormatSelection.current = next;
    setFormatSelection(next);
  }, []);
  const directReview = useRef<DirectReviewRouter | null>(null);
  const [manualTracking, setTrackChangesMode] = useState(false);
  const protection = useDocumentProtection(id);
  const [protectionOpen, setProtectionOpen] = useState(false);
  const policy = protection.policy;
  const forcedTracking = policy?.mode === "suggestionsOnly";
  const trackChangesMode = forcedTracking || manualTracking;
  const canSuggestFormat = trackChangesMode && !!formatSelection;
  const restricted = readOnlyGuard || policy?.mode !== "off";
  const protectionLabel = !policy ? (protection.offline ? "保护状态未知" : "正在检查保护")
    : forcedTracking ? "仅修订" : policy.mode === "commentsOnly" ? "仅批注"
    : policy.mode === "readOnly" ? (policy.editableBlocks?.length ? "部分段落可编辑" : "整篇只读") : policy.mode === "controlsOnly" ? "仅填写控件" : undefined;
  const preventDirectEdits = restricted || trackChangesMode;
  const session = useBlockSession(id, preventDirectEdits || restoring,
    !restoring && !readOnlyGuard && !trackChangesMode && policy?.mode === "controlsOnly",
    !restoring && !readOnlyGuard && !trackChangesMode && !protection.offline && policy?.mode === "readOnly" ? policy.editableBlocks : undefined);
  useArtifactVisit(id, !studio && !!session.snapshot && !session.state.loading && !session.state.offline);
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
  const decoration = useDocumentDecoration();
  type RightPanelKind = "decoration" | "pageSemantics" | "references" | "review" | "styles" | "translate" | "proofread" | "share" | "history";
  const [linkedReview] = useState(() => new URLSearchParams(location.search).get("reviewThread"));
  const [rightPanel, setRightPanel] = useState<RightPanelKind | null>(linkedReview ? "review" : null);
  const [bandFocus, setBandFocus] = useState<BandFocus>();
  const [pageSemanticsTab, setPageSemanticsTab] = useState<PageSemanticsTab>("headerFooter");
  const shareOpen = rightPanel === "share";
  const historyOpen = rightPanel === "history";
  const pageSemanticsOpen = rightPanel === "pageSemantics";
  const referencesOpen = rightPanel === "references";
  const reviewOpen = rightPanel === "review";
  const [watchReviews, setWatchReviews] = useState(false);
  const [reviewTargetId, setReviewTargetId] = useState<string | null>(null);
  const stylesPaneOpen = rightPanel === "styles";
  const translateOpen = rightPanel === "translate";
  const proofreadOpen = rightPanel === "proofread";
  const openRightPanel = useCallback((panel: RightPanelKind) => setRightPanel(panel), []);
  const closeRightPanel = useCallback((panel?: RightPanelKind) => {
    setRightPanel((current) => (!panel || current === panel ? null : current));
  }, []);
  const toggleRightPanel = useCallback((panel: RightPanelKind) => {
    setRightPanel((current) => (current === panel ? null : panel));
  }, []);
  // A directory search or copied link takes the native selection out of the editor.
  // Remember model addresses, including an empty paragraph's caret, while sharing.
  const shareSelection = useRef<{ artifact: string; revision: typeof session.state.revision; range: BlockTextRange } | null>(null);
  const closeShare = () => {
    closeRightPanel("share");
    const saved = shareSelection.current;
    shareSelection.current = null;
    if (saved?.artifact === id && saved.revision === session.state.revision && !session.state.editingLocked
        && !readSurfaceTextRange() && !readTypingCaret()) {
      restoreMixedTextRange(saved.range);
    }
  };
  const toggleShare = () => {
    if (shareOpen) { closeShare(); return; }
    const caret = readTypingCaret();
    const range = caret ? { start: caret, end: caret } : readSurfaceTextRange();
    shareSelection.current = range && { artifact: id, revision: session.state.revision, range };
    openRightPanel("share");
  };
  const [showImportReport, setShowImportReport] = useState(true);
  const [outputNotice, setOutputNotice] = useState<string | null>(null);
  useEffect(() => {
    if (!outputNotice) return;
    const timer = window.setTimeout(() => setOutputNotice(null), 3500);
    return () => window.clearTimeout(timer);
  }, [outputNotice]);
  const [exporting, setExporting] = useState(false);
  const exportingRef = useRef(false);
  const [formatPainter, setFormatPainter] = useState<FormatPainter | null>(null);
  const paragraphDrag = useParagraphDrag(session.state.revision);
  const formatPainterActive = formatPainter !== null;
  useEffect(() => { setFormatPainter(null); }, [id, session.state.editingLocked]);
  const [pageSetupOpen, setPageSetupOpen] = useState(false);
  const [toolbarSelection, setToolbarSelection] = useState<ToolbarSelectionState>(EMPTY_TOOLBAR_SELECTION);
  const [findOpen, setFindOpen] = useState(false);
  const [configureToc, setConfigureToc] = useState(false);
  const readToc = useMemo(() => cachedTocItems(session.tableOfContents), [session.tableOfContents, session.state.revision, session.snapshot]);
  // Below this breakpoint the outline overlays the editing surface.
  const [tocOpen, setTocOpen] = useState(() => window.innerWidth > 720);
  useEffect(() => {
    const narrow = window.matchMedia?.("(max-width: 720px)");
    const collapse = () => { if (narrow?.matches) setTocOpen(false); };
    narrow?.addEventListener("change", collapse);
    return () => narrow?.removeEventListener("change", collapse);
  }, []);
  const [preview, setPreview] = useState<{ id: string; printOnOpen: boolean; ofd?: boolean } | null>(null);
  const [referenceFocus, setReferenceFocus] = useState<{ kind: "bookmark" | "caption" } | null>(null);
  const [linkDialog, setLinkDialog] = useState<{
    initial: InlineLink | null;
    showTextInput: boolean;
    apply: (link: InlineLink | null, displayText?: string) => void;
  } | null>(null);
  const [cloudAnchor, setCloudAnchor] = useState<{ artifactId: string; blockId: string; revision: number } | null>(null);
  const [onlineAnchor, setOnlineAnchor] = useState<{ blockId: string; revision: number } | null>(null);
  const [linkBlockDialog, setLinkBlockDialog] = useState<{
    targetId: string;
    mode: "edit" | "convert" | "insert";
    dialogTitle?: string;
    initialUrl: string;
    initialLabel?: string;
    showLabelInput?: boolean;
    urlPlaceholder?: string;
    presets?: ReadonlyArray<{ label: string; url: string }>;
  } | null>(null);
  const referenceMetadata = session.snapshot?.artifact.payload.kind === "document" ? session.snapshot.artifact.payload.data.references : null;
  const referenceModel = useMemo(() => referenceMetadata && (referenceMetadata.bookmarks.length + referenceMetadata.captions.length + referenceMetadata.crossReferences.length) > 0 ? session.readDocumentModel() : null, [session.state.revision, referenceMetadata, session.readDocumentModel]);
  const showRecoveredReview = useCallback(() => openRightPanel("review"), [openRightPanel]);
  const [reviewAnchor, setReviewAnchor] = useState<DocumentReviewAnchor | null>(null);
  const reviewTarget = useRef(reviewAnchor);
  reviewTarget.current = reviewAnchor;
  const [contextParagraph, setContextParagraph] = useState<{ selection: DocumentMenuSelection; ids: string[]; model: string; characterPt: number; defaultTabStopTwips?: number; mixedTabs: boolean; value: ParagraphSettingsValue } | null>(null);
  const [contextFont, setContextFont] = useState<{ selection: DocumentMenuSelection; model: string; value: ToolbarSelectionState } | null>(null);
  const documentColors = useDocumentColors(id);
  const [toolbarMode, changeToolbarMode] = useToolbarMode("open-office.doc.toolbarMode.v2");
  const [viewLayout, setViewLayout] = useState<"page" | "wide" | "paged">(() =>
    readStoredPref("open-office.doc.layoutMode", ["page", "wide", "paged"], "page"));
  const paginated = viewLayout === "paged";
  const layoutMode = paginated ? "page" : viewLayout;
  const [markdownEnabled, setMarkdownEnabled] = useState<boolean>(() => readStoredPref("open-office.doc.markdown", ["on", "off"], "on") === "on");
  const [rulerVisible, setRulerVisible] = useState<boolean>(() => readStoredPref("open-office.doc.ruler", ["on", "off"], "off") === "on");
  const appearance = session.snapshot?.artifact.payload.kind === "document"
    ? session.snapshot.artifact.payload.data.pageSemantics.appearance : undefined;
  const sheetColumns = appearance?.columns ?? "single";
  const pageShading = appearance?.shading ?? "#FFFFFF";
  const watermark: DocumentWatermarkConfig = useMemo(() => appearance?.watermark
    ? { ...appearance.watermark, enabled: true } : DEFAULT_WATERMARK, [appearance?.watermark]);
  function updateAppearance(patch: Partial<DocumentPageAppearance>) {
    const current = session.readDocumentModel()?.pageSemantics.appearance;
    const next: DocumentPageAppearance = { columns: "single", shading: "#FFFFFF", watermark: null, ...current, ...patch };
    return session.setPageAppearance(next.columns === "single" && next.shading === "#FFFFFF" && !next.watermark ? null : next);
  }
  const setPageShading = (shading: string) => updateAppearance({ shading });
  const [watermarkOpen, setWatermarkOpen] = useState(false);
  const [imageBatch, setImageBatch] = useState<ImageMode | null>(null);
  const [officeFormat,setOfficeFormat] = useState<OfficeFormat>();
  const [ocrOpen, setOcrOpen] = useState(false);
  const [prefsOpen, setPrefsOpen] = useState(false);
  const [markupViewMode, setMarkupViewMode] = useState<ReviewMode | null>(null);
  const [inlineReview, setInlineReview] = useState<InlineReview | null>(null);
  const [reviewNavRequest, setReviewNavRequest] = useState<{ seq: number; direction: -1 | 1; threadId?: string } | null>(linkedReview ? { seq: -1, direction: 1, threadId: linkedReview } : null);
  const [noteTarget, setNoteTarget] = useState<{ kind: "footnote" | "endnote"; id: string } | null>(null);
  const [zoom, setZoom] = useState(100);
  const [focusMode, setFocusMode] = useState(false);
  const ownsFullscreen = useRef(false);
  const toggleFocusMode = useCallback(() => {
    if (focusMode) {
      setFocusMode(false);
      return;
    }
    setFocusMode(true);
    // Request within the user gesture. Keep portals visible and leave any
    // fullscreen session started by the host alone.
    if (document.fullscreenElement || !document.fullscreenEnabled) return;
    ownsFullscreen.current = true;
    void document.documentElement.requestFullscreen().then(() => {
      if (!ownsFullscreen.current && document.fullscreenElement === document.documentElement) {
        void document.exitFullscreen().catch(() => undefined);
      }
    }, () => {
      if (ownsFullscreen.current) setOutputNotice("浏览器未允许全屏，已切换为专注模式");
      ownsFullscreen.current = false;
    });
  }, [focusMode]);
  useEffect(() => {
    if (!focusMode) return;
    const changed = () => {
      if (ownsFullscreen.current && !document.fullscreenElement) setFocusMode(false);
    };
    document.addEventListener("fullscreenchange", changed);
    return () => {
      document.removeEventListener("fullscreenchange", changed);
      if (ownsFullscreen.current && document.fullscreenElement === document.documentElement) {
        void document.exitFullscreen().catch(() => undefined);
      }
      ownsFullscreen.current = false;
    };
  }, [focusMode]);
  const [presentationOpen, setPresentationOpen] = useState(false);
  const [infoOpen, setInfoOpen] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);
  const [symbolModalOpen, setSymbolModalOpen] = useState(false);
  const [wordStatsOpen, setWordStatsOpen] = useState(false);
  const selectingText = useRef(false);
  const [floatingToolbarPos, setFloatingToolbarPos] = useState<FloatingToolbarPosition | null>(null);
  const surfaceRef = useRef<HTMLElement>(null);
  const revisionRef = useRef(session.state.revision);
  revisionRef.current = session.state.revision;

  useEffect(() => {
    if (
      !watermarkOpen && !ocrOpen && !infoOpen && !shortcutsOpen
      && !symbolModalOpen && !wordStatsOpen && !pageSetupOpen
      && !contextFont && !contextParagraph && !linkDialog && !linkBlockDialog
    ) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape" || event.defaultPrevented) return;
      event.preventDefault();
      if (symbolModalOpen) setSymbolModalOpen(false);
      else if (linkBlockDialog) setLinkBlockDialog(null);
      else if (linkDialog) setLinkDialog(null);
      else if (contextFont) setContextFont(null);
      else if (contextParagraph) setContextParagraph(null);
      else if (pageSetupOpen) setPageSetupOpen(false);
      else if (watermarkOpen) setWatermarkOpen(false);
      else if (ocrOpen) setOcrOpen(false);
      else if (shortcutsOpen) setShortcutsOpen(false);
      else if (infoOpen) setInfoOpen(false);
      else if (wordStatsOpen) setWordStatsOpen(false);
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [contextFont, contextParagraph, infoOpen, linkBlockDialog, linkDialog, ocrOpen, pageSetupOpen, shortcutsOpen, symbolModalOpen, watermarkOpen, wordStatsOpen]);

  const changeLayoutMode = useCallback((next: "page" | "wide" | "paged") => {
    setViewLayout(next);
    try { window.localStorage.setItem("open-office.doc.layoutMode", next); } catch { /* ignore */ }
  }, []);

  const toggleMarkdownEnabled = useCallback(() => {
    setMarkdownEnabled((current) => {
      const next = !current;
      try { window.localStorage.setItem("open-office.doc.markdown", next ? "on" : "off"); } catch { /* ignore */ }
      return next;
    });
  }, []);

  const toggleRulerVisible = useCallback(() => {
    setRulerVisible((current) => {
      const next = !current;
      try { window.localStorage.setItem("open-office.doc.ruler", next ? "on" : "off"); } catch { /* ignore */ }
      return next;
    });
  }, []);

  const proofreadIssues = useMemo(
    () => runDocumentProofread(session.readDocumentModel()),
    [session.readDocumentModel, session.state.revision, session.snapshot],
  );

  const documentStats = session.state.stats;
  // Review anchors persist for replies. The status bar follows only the live selection.
  const [countRanges, setCountRanges] = useState<DocumentReviewAnchor["ranges"]>([]);
  const selectedStats = useMemo(() => editorSelection.kind === "document"
    ? documentStats : selectionWordStats(countRanges, session.projection),
    [editorSelection.kind, documentStats, countRanges, session.projection]);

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
    const computeFloatingPos = (): FloatingToolbarPosition | null => {
      if (selectingText.current || formatPainterActive || session.state.editingLocked || presentationOpen) return null;
      const sel = window.getSelection();
      if (!sel || sel.isCollapsed || sel.rangeCount === 0 || !sel.toString().trim()) return null;
      const range = sel.getRangeAt(0);
      const container = range.commonAncestorContainer;
      const el = container instanceof Element ? container : container.parentElement;
      if (!el?.closest('.block-row__content[contenteditable="true"]')) return null;
      const rect = range.getBoundingClientRect();
      if (rect.width === 0 && rect.height === 0) return null;
      const top = Math.max(56, rect.top - 10);
      const margin = Math.min(window.innerWidth / 2, 235);
      const left = Math.max(margin, Math.min(window.innerWidth - margin, rect.left + rect.width / 2));
      return { top, left };
    };
    const updateToolbarSelection = () => {
      setToolbarSelection(readCurrentToolbarSelection());
      setFloatingToolbarPos(computeFloatingPos());
      const anchor = captureReviewSelection();
      const ranges = anchor && editorSelection.kind !== "document" && !window.getSelection()?.isCollapsed ? anchor.ranges : null;
      setCountRanges(current => ranges ?? (current.length ? [] : current));
      if (anchor) setReviewAnchor(current => JSON.stringify(current) === JSON.stringify(anchor) ? current : anchor);
    };
    // A toolbar above a live selection can swallow the pointer-up of an
    // upward drag. Wait for the editor to resolve the final selection.
    const finishSelection = () => {
      if (!selectingText.current) return;
      selectingText.current = false;
      setFloatingToolbarPos(computeFloatingPos());
    };
    document.addEventListener("pointerup", finishSelection);
    document.addEventListener("pointercancel", finishSelection);
    const reposition = () => setFloatingToolbarPos(computeFloatingPos());
    window.addEventListener("resize", reposition);
    window.addEventListener("blur", finishSelection);
    document.addEventListener("selectionchange", updateToolbarSelection);
    updateToolbarSelection();
    return () => {
      document.removeEventListener("selectionchange", updateToolbarSelection);
      document.removeEventListener("pointerup", finishSelection);
      document.removeEventListener("pointercancel", finishSelection);
      window.removeEventListener("resize", reposition);
      window.removeEventListener("blur", finishSelection);
    };
  }, [captureReviewSelection, formatPainterActive, presentationOpen, readCurrentToolbarSelection, session.state.editingLocked, session.state.typingStyle, editorSelection, projectedActiveBlock]);

  const logicalRanges = useCallback((): ToolbarInlineSelection | undefined => {
    const mixed = readMixedTextRange();
    const model = session.readDocumentModel();
    if (mixed && model) return mixedInlineRanges(model, mixed);
    const selected = interaction.getSnapshot();
    if (selected.kind === "table" && selected.selection.kind !== "cell") return { blockId: selected.blockId, selection: selected.selection };
    if (selected.kind !== "document") return undefined;
    return model ? wholeDocumentInlineRanges(model) : [];
  }, [interaction, session.readDocumentModel]);

  // Toolbar preference only. Persist the chosen line on formatted runs,
  // never on the document itself or on unrelated typing attributes.
  const recentUnderline = useRef<UnderlineStyle | undefined>(undefined);
  useEffect(() => { recentUnderline.current = undefined; }, [id]);
  const captureInlineAttrs = useCallback(() => {
    const artifactId = id;
    let model = JSON.stringify(session.readDocumentModel());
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
      if (attrs.underline === true && Object.hasOwn(attrs, "underlineStyle")) {
        recentUnderline.current = isUnderlineStyle(attrs.underlineStyle) ? attrs.underlineStyle : "solid";
      }
      // Repeated ribbon steps may reuse this range only across their own style writes.
      model = JSON.stringify(session.readDocumentModel());
    };
  }, [id, interaction, logicalRanges, session]);

  const openInlineLink = useCallback(() => {
    const target = logicalRanges() ?? readNativeTableInlineTarget() ?? readBlockTextSelection();
    const hasSelection = isTableInlineSelection(target)
      ? Boolean(target.textRange && target.textRange.end > target.textRange.start)
      : target.some((range) => range.end > range.start);
    if (hasSelection) {
      const initial = session.captureInlineAttrs(target)?.link as InlineLink | null | undefined;
      const applyCaptured = captureInlineAttrs();
      setLinkDialog({
        initial: initial ?? null,
        showTextInput: false,
        apply: (link) => applyCaptured({ link }),
      });
      return;
    }
    const caretRange = readMixedTextRange() ?? readBlockTextRange();
    const fallbackBlockId = session.state.activeBlockId
      ?? projectionStructure.root[projectionStructure.root.length - 1]
      ?? null;
    setLinkDialog({
      initial: null,
      showTextInput: true,
      apply: (link: InlineLink | null, displayText?: string) => {
        if (!link) return;
        const bookmarkName = link.type === "reference"
          ? session.readDocumentModel()?.references.bookmarks.find((b) => b.id === link.targetId)?.name
          : undefined;
        const label = (displayText && displayText.trim())
          || (link.type === "external" ? link.url : bookmarkName || "文档链接");
        const rich: RichText = {
          text: label,
          runs: [{
            start: 0,
            end: Array.from(label).length,
            style: {
              bold: false,
              italic: false,
              underline: false,
              strikethrough: false,
              fontFamily: null,
              fontSize: null,
              color: null,
              highlight: null,
              verticalAlign: null,
              link,
            },
          }],
        };
        if (caretRange) {
          let focus: BlockTextBoundary | null = null;
          flushSync(() => {
            focus = isMixedRange(caretRange)
              ? session.replaceMixedTextSelection([rich], caretRange)
              : session.replaceTextSelection([rich], caretRange);
          });
          if (focus) {
            const boundary: BlockTextBoundary = focus;
            interaction.clear();
            if (boundary.cellId) restoreMixedTextRange({ start: boundary, end: boundary });
            else {
              focusBlock(boundary.blockId);
              restoreBlockTextSelection([{ blockId: boundary.blockId, start: boundary.offset, end: boundary.offset }]);
            }
          }
          return;
        }
        if (fallbackBlockId) {
          const targetBlock = session.projection.getBlock(fallbackBlockId);
          if (targetBlock?.content) {
            const endOffset = Array.from(targetBlock.content.text).length;
            const prefix = endOffset > 0 && !targetBlock.content.text.endsWith(" ") ? " " : "";
            const insertText = `${prefix}${label}`;
            const insertRich: RichText = {
              text: insertText,
              runs: [{
                start: Array.from(prefix).length,
                end: Array.from(insertText).length,
                style: rich.runs[0]!.style,
              }],
            };
            const endRange: BlockTextRange = {
              start: { blockId: fallbackBlockId, offset: endOffset },
              end: { blockId: fallbackBlockId, offset: endOffset },
            };
            let focus: BlockTextBoundary | null = null;
            flushSync(() => { focus = session.replaceTextSelection([insertRich], endRange); });
            if (focus) {
              const boundary: BlockTextBoundary = focus;
              focusBlock(boundary.blockId);
              restoreBlockTextSelection([{ blockId: boundary.blockId, start: boundary.offset, end: boundary.offset }]);
            }
          } else {
            const nextId = session.insertAfter(fallbackBlockId, { type: "paragraph" }, {}, rich);
            if (nextId) requestAnimationFrame(() => focusBlock(nextId));
          }
        }
      },
    });
  }, [logicalRanges, session, captureInlineAttrs, projectionStructure.root, interaction]);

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
    const level = effectiveOutlineLevel(block);
    const alignment = attrs.textAlignment ?? "auto";
    const mixedAlignment = ids.some(id => (session.projection.getBlock(id)?.presentation.textAlignment ?? "auto") !== alignment);
    const mixed = ids.some(id => {
      const other = session.projection.getBlock(id);
      return other && effectiveOutlineLevel(other) !== level;
    });
    const characterPt = paragraphCharacterPt(block);
    const mixedTabs = ids.some(id => JSON.stringify(session.projection.getBlock(id)?.presentation.tabStops ?? []) !== JSON.stringify(attrs.tabStops ?? []));
    setContextParagraph({ selection, ids, model: JSON.stringify(model), characterPt, mixedTabs,
      defaultTabStopTwips: model.pageSemantics.defaultTabStopTwips, value: {
      tabStops: attrs.tabStops,
      align: attrs.align, indentLevel: attrs.indentStart, indentRight: attrs.indentEnd,
      firstLineIndent: attrs.firstLineIndent, hangingIndent: attrs.hangingIndent,
      spacingBefore: attrs.spacingBefore, spacingAfter: attrs.spacingAfter, lineHeight: attrs.lineHeight,
      outlineLevel: mixed ? undefined : level,
      textAlignment: mixedAlignment ? undefined : alignment,
      keepNext: attrs.keepNext, widowControl: attrs.widowControl, contextualSpacing: attrs.contextualSpacing, snapToGrid: attrs.snapToGrid, kinsoku: attrs.kinsoku, wrapLatin: attrs.wrapLatin, autoSpaceLatin: attrs.autoSpaceLatin, autoSpaceDigits: attrs.autoSpaceDigits,
      pageBreakBefore: attrs.pageBreakBefore, keepLines: attrs.keepLines, wordBreak: attrs.wordBreak,
    } });
  }, [session]);

  const captureParagraphAction = useCallback(() => {
    const blockId = session.state.activeBlockId ?? session.projection.getStructureSnapshot().root[0];
    const selection = { blockId, range: readBlockTextRange(), ranges: readBlockTextSelection(),
      wholeDocument: interaction.getSnapshot().kind === "document" };
    const inlineTarget = logicalRanges() ?? readNativeTableInlineTarget() ?? selection.ranges;
    const caret = readTypingCaret();
    const ids = selectedParagraphs();
    if (!ids.length && blockId && !selection.range) ids.push(blockId);
    const revision = session.projection.getStructureSnapshot().revision;
    return (intent: ParagraphFormatIntent | "settings" | "restore") => {
      if (intent === "restore") {
        if (session.projection.getStructureSnapshot().revision === revision) restoreMenuSelection(selection);
        return;
      }
      if (session.projection.getStructureSnapshot().revision !== revision) {
        session.reportError("正文已变化，请重新选择段落后设置格式。");
        return;
      }
      if (intent === "settings") { openContextParagraph(selection); return; }
      const attrs = intent.type === "style" ? quickInlinePatch(intent.namedStyle) : undefined;
      if (intent.type === "style" && attrs) {
        if (session.state.editingLocked) return;
        if (isTableInlineSelection(inlineTarget)) {
          session.setInlineAttrs(attrs, inlineTarget);
          return;
        }
        if (!selection.wholeDocument && inlineTarget.some(range => range.cellId)) {
          // Native selections spanning editing hosts have no single paragraph
          // range. Include the selected headings and cells in the same undo.
          const body = inlineTarget.filter(range => !range.cellId && range.end > range.start);
          if (session.formatParagraphs(body.map(range => range.blockId), { ...intent, inlineRanges: inlineTarget }))
            requestAnimationFrame(() => restoreInlineRanges(inlineTarget));
          return;
        }
        if (inlineTarget.length === 0) {
          // Opening a menu can move focus away from the captured caret.
          // Set a typing preset without changing any existing characters.
          if (!caret || selection.wholeDocument) return;
          if (!caret.cellId) restoreMenuSelection(selection);
          const active = readTypingCaret();
          if (!active || active.blockId !== caret.blockId || active.offset !== caret.offset ||
              active.cellId !== caret.cellId || active.rowId !== caret.rowId) return;
          if (!caret.cellId) session.formatParagraphs(ids, intent);
          session.setInlineAttrs(attrs);
          return;
        }
        session.formatParagraphs(ids, { ...intent, inlineRanges: inlineTarget });
      } else {
        session.formatParagraphs(ids, intent);
      }
      if (selection.ranges.length || selection.wholeDocument || (intent.type==="list" && intent.levels)) requestAnimationFrame(() => restoreMenuSelection(selection));
    };
  }, [interaction, logicalRanges, openContextParagraph, restoreMenuSelection, selectedParagraphs, session]);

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
    openRightPanel("review");
  }, [openRightPanel, session]);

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
    // Native paste would materialize <rt> inside the editable, shifting the
    // caret and making the annotation part of the next input's text offsets.
    const annotated = /<ruby\b|\bdata-enclosure=/i.test(html);
    const images = Array.from(event.clipboardData.files).filter(file => file.type.startsWith("image/"));
    if (!images.length) for (const item of Array.from(event.clipboardData.items)) {
      const file = item.kind === "file" && item.type.startsWith("image/") ? item.getAsFile() : null;
      if (file) images.push(file);
    }
    const activeSelection = interaction.getSnapshot();
    if (activeSelection.kind === "table" && activeSelection.mode !== "cell") return;
    const cellImage = event.target instanceof Element && !!event.target.closest("[data-table-cell-id][contenteditable]")
      && (containsPictureMarkup(html) || (!html.trim() && images.length > 0));
    const caret = annotated || cellImage ? readTypingCaret() : null;
    const selection = selectedInputRange() ?? (annotated || cellImage ? readSurfaceTextRange() ??
      (caret ? { start: caret, end: caret } : null) : rich ? readBlockTextRange() : null);
    if (!selection) return;
    if (rich || cellImage || (selection === "document" && (images.length > 0 || containsParagraphStyles(html)))) {
      event.preventDefault(); event.stopPropagation();
      void session.pasteRichContent(html, selection, images, containsPictureMarkup(html) ? event.clipboardData.getData("text/rtf") : undefined).then(focus => {
        if (!focus) return;
        interaction.clear();
        requestAnimationFrame(() => {
          if (focus.cellId) restoreMixedTextRange({ start: focus, end: focus });
          else { focusBlock(focus.blockId); restoreBlockTextSelection([{ blockId: focus.blockId, start: focus.offset, end: focus.offset }]); }
        });
      });
      return;
    }
    if (images.length) return;
    event.preventDefault(); event.stopPropagation();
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
      const { text, html, images, rtf } = await readTextClipboard(plainOnly);
      if (interaction.getSnapshot().kind !== "document" || JSON.stringify(session.readDocumentModel()) !== captured) {
        session.reportError("内容或选区已变化，原文已保留，请重新选择后粘贴。");
        return false;
      }
      if (images?.length || containsRichObjects(html) || containsParagraphStyles(html)) {
        const focus = await session.pasteRichContent(html, "document", images, rtf);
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
    const copyAnnotation = !cut && event.target instanceof Element && !!event.target.closest("[contenteditable]")?.querySelector("ruby,[data-enclosure]");
    const single = (trackChangesMode || copyAnnotation) && !wholeDocument && !selected ? readSurfaceTextRange() : null;
    if (!wholeDocument && !single && (!selected || selected === "document")) return;
    event.preventDefault();
    event.stopPropagation();
    if (cut) { if (wholeDocument) void copyWholeDocument(true); else if (selected && selected !== "document") void cutTextRange(selected); return; }
    const model = session.readDocumentModel();
    if (!model) return;
    try {
      const payload = wholeDocument ? documentClipboardPayload(model, session.assetUrl)
        : single ? singleSurfaceClipboard(model, single)
        : selected && selected !== "document" ? captureDocumentRange(model, selected, session.assetUrl)?.payload : null;
      if (!payload) return;
      event.clipboardData.setData("text/plain", payload.text);
      event.clipboardData.setData("text/html", payload.html);
    } catch { if (wholeDocument) void copyWholeDocument(false); else session.reportError("复制失败，请检查剪贴板权限。"); }
  }, [copyWholeDocument, cutTextRange, interaction, selectedInputRange, session, trackChangesMode]);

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

  const exportDocument = useCallback(async (format: "docx" | "md" | "html" | "txt" | "print" | "ofd" = "docx") => {
    if (exportingRef.current || (session.state.editingLocked && !preventDirectEdits)) return;
    exportingRef.current = true;
    setExporting(true);
    try {
      // An export reads the committed snapshot, so pending local text must
      // cross the transaction boundary before requesting the file.
      setOutputNotice(null);
      if (!await session.save() || activeArtifactId.current !== id) return;
      if (format === "print" || format === "ofd") {
        setPreview({ id, printOnOpen: format === "print", ofd: format === "ofd" });
        return;
      }
      const response = await authFetch(api.exportDocument(id, format));
      if (!response.ok) throw new Error(`导出失败（${response.status}）`);
      const url = URL.createObjectURL(await response.blob());
      const anchor = document.createElement("a");
      anchor.href = url;
      anchor.download = `${docTitle || "文档"}.${format}`;
      startFileDownload(anchor);
      if (format === "docx") {
        setOutputNotice(describeDocxLosses(response.headers.get("x-docx-losses")));
      } else {
        setOutputNotice(`已导出为 ${docTitle || "文档"}.${format}`);
      }
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (error) {
      session.reportError(error);
    } finally {
      exportingRef.current = false;
      setExporting(false);
    }
  }, [docTitle, id, preventDirectEdits, session]);

  const createNewDocument = useCallback(async () => {
    try {
      const meta = await api.create("document", "未命名文档");
      if (onOpenArtifact) onOpenArtifact(meta.id, meta.title, meta.kind);
      else window.location.assign(`/?doc=${encodeURIComponent(meta.id)}`);
    } catch (error) {
      session.reportError(error);
    }
  }, [onOpenArtifact, session]);

  const copyRevision = useRevisionCopy(id, "document", onOpenArtifact);
  const duplicateDocument = useCallback(async () => {
    if (duplicating || restoring || role !== "owner") return;
    setDuplicating(true);
    try {
      if (!await session.save() || activeArtifactId.current !== id) return;
      const revision = session.readCommittedRevision();
      if (revision !== null) await copyRevision(revision);
    } catch (error) {
      session.reportError(error);
    } finally {
      setDuplicating(false);
    }
  }, [copyRevision, duplicating, id, restoring, role, session]);

  const updatePageSetup = useCallback((patch: Partial<ArtifactPageSetup>, sectionId?: string) => {
    const sections = session.readDocumentModel()?.pageSemantics.sections ?? [];
    const index = sections.findIndex(section => section.id === sectionId);
    if (sectionId && index === -1) { setOutputNotice("节已变更，请重新选择应用范围"); return; }
    const prev = { ...DEFAULT_PAGE_SETUP, ...(sections[index]?.pageSetup ?? pageSetup) };
    const next = { ...prev, ...patch };
    if (next.marginLeft + next.marginRight >= next.width || next.marginTop + next.marginBottom >= next.height) {
      setOutputNotice("两侧页边距之和须小于纸张尺寸，请先调整页边距或纸张大小");
      return;
    }
    if (sectionId) session.upsertSection({ ...sections[index], pageSetup: next }, index);
    else session.setPageSetup(next, patch);
    if ((patch.width !== undefined || patch.height !== undefined) && layoutMode === "wide") {
      changeLayoutMode("page");
    }
    const prevLandscape = prev.width > prev.height;
    const nextLandscape = next.width > next.height;
    if (nextLandscape !== prevLandscape) {
      const wCm = (next.width / 72 * 2.54).toFixed(1);
      const hCm = (next.height / 72 * 2.54).toFixed(1);
      setOutputNotice(nextLandscape
        ? `已切换为横向页面（${wCm} × ${hCm} cm）`
        : `已切换为纵向页面（${wCm} × ${hCm} cm）`);
    }
  }, [changeLayoutMode, layoutMode, pageSetup, session]);

  const pageSetupPanel = <PageSetupPanel session={session} value={{ ...DEFAULT_PAGE_SETUP, ...pageSetup }}
    onChange={updatePageSetup} onShowPages={paginated ? undefined : () => changeLayoutMode("paged")} />;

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

  const toggleTrackChanges = () => {
    if (forcedTracking) { openRightPanel("review"); return; }
    if (trackChangesMode) {
      setTrackChangesMode(false);
      setOutputNotice("已关闭修订模式");
      return;
    }
    if (session.state.editingLocked) return;
    setFormatPainter(null);
    const anchor = captureReviewSelection();
    if (anchor) setReviewAnchor(anchor);
    setTrackChangesMode(true);
    openRightPanel("review");
    setOutputNotice("在正文中输入、粘贴或删除即可提出修订。回车提交，Esc 取消。");
  };

  useEffect(() => {
    if (!policy || policy.mode === "off") return;
    setTrackChangesMode(false);
    setReadOnlyGuard(false);
    setFormatPainter(null);
  }, [policy]);

  const toggleReadOnly = () => {
    setTrackChangesMode(false);
    if (!readOnlyGuard) {
      setFormatPainter(null);
    }
    setReadOnlyGuard(!readOnlyGuard);
    setOutputNotice(readOnlyGuard ? "已恢复正文编辑" : "当前窗口已切换为只读，不影响其他协作者。刷新后恢复编辑。");
  };

  const manageProtection = () => readOnlyGuard && !protectionLabel ? toggleReadOnly() : setProtectionOpen(true);

  const closeFind = useCallback(() => {
    setFindOpen(false);
    const blockId = session.state.activeBlockId;
    if (blockId) focusBlock(blockId);
    else document.querySelector<HTMLElement>('.block-row__content[contenteditable="true"]')?.focus();
  }, [session.state.activeBlockId]);

  const [nameRequest, setNameRequest] = useState(0);
  const openHistory = useCallback(() => {
    setNameRequest(0);
    openRightPanel("history");
  }, [openRightPanel]);
  const nameCurrentVersion = async () => {
    if (!await session.save() || activeArtifactId.current !== id) return;
    setNameRequest(n => n + 1);
    openRightPanel("history");
  };
  const toggleHistory = useCallback(() => {
    if (historyOpen) closeRightPanel("history");
    else openHistory();
  }, [closeRightPanel, historyOpen, openHistory]);

  const restoreVersion = useCallback(async (version: number, expectedRevision: number) => {
    if (role !== "owner" || session.state.editingLocked || session.state.dirty || session.state.saving ||
        duplicating || version === expectedRevision || expectedRevision !== revisionRef.current) return;
    setRestoring(true);
    try {
      await api.restoreSnapshot(id, version, expectedRevision);
      if (activeArtifactId.current !== id) return;
      await session.reload();
      setOutputNotice(`已将版本 ${version} 恢复为新版本`);
    } catch (error) {
      session.reportError(error);
    } finally {
      setRestoring(false);
    }
  }, [duplicating, id, role, session]);

  const getTranslateSelectionText = useCallback((): string => {
    const sel = window.getSelection();
    if (sel && !sel.isCollapsed) {
      const anchorEl = sel.anchorNode instanceof Element ? sel.anchorNode : sel.anchorNode?.parentElement;
      if (anchorEl?.closest(".block-editor__page")) {
        const picked = sel.toString().trim();
        if (picked) return picked;
      }
    }
    return activeBlock?.content?.text ?? "";
  }, [activeBlock]);

  const translateCopy = async (source: TranslateSourceLang, target: TranslateTargetLang, signal: AbortSignal) => {
    if (role !== "owner" || !await session.save() || activeArtifactId.current !== id) throw new Error("请先保存原文档。");
    const revision = session.readCommittedRevision();
    const model = session.readDocumentModel();
    if (!model || revision == null) throw new Error("原文档不可用。");
    signal.throwIfAborted();
    const commands = await translationCommands(model, source, target, signal);
    signal.throwIfAborted();
    if (activeArtifactId.current !== id || revision !== session.readCommittedRevision() ||
        JSON.stringify(model) !== JSON.stringify(session.readDocumentModel())) {
      throw new Error("原文档已变化，请重新翻译。");
    }
    const copy = await api.copyRevision(id, revision, "document");
    const { envelope } = new AutosaveOutbox().enqueue({ artifactId: copy.id, baseRevision: copy.version,
      actorId: copy.ownerId, commands, sequence: 1 });
    try {
      await api.submitTransaction(copy.id, envelope);
    } catch {
      throw new Error("未能确认译文保存结果，请在工作台检查副本「" + copy.title + "」。原文未修改。");
    }
    const meta = await api.patch(copy.id, { expectedTitle: copy.title,
      title: Array.from(docTitle).slice(0, 80).join("") + " - 译文 (" + target + ")" }).catch(() => copy);
    if (signal.aborted || activeArtifactId.current !== id) return;
    if (onOpenArtifact) onOpenArtifact(meta.id, meta.title, meta.kind);
    else window.location.assign("/?doc=" + encodeURIComponent(meta.id));
  };

  const handleTranslateDocument = useCallback(async (
    sourceLang: TranslateSourceLang,
    targetLang: TranslateTargetLang,
    signal: AbortSignal,
  ) => {
    const model = session.readDocumentModel();
    if (!model) return;
    const byId = new Map(model.blocks.map((block) => [block.id, block]));
    const targets: Array<{ rootIndex: number; text: string }> = [];
    model.root.forEach((rootId, rootIndex) => {
      const block = byId.get(rootId);
      const text = block?.content?.text?.trim() ?? "";
      if (block && text && (block.kind.type === "paragraph" || block.kind.type === "heading" || block.kind.type === "quote" || block.kind.type === "todo")) {
        targets.push({ rootIndex, text });
      }
    });
    if (targets.length === 0) {
      setOutputNotice("当前文档没有可翻译的正文段落");
      return;
    }
    const translatedList = await translateParagraphBatch(
      targets.map((item) => item.text),
      sourceLang,
      targetLang,
      signal,
    );
    signal.throwIfAborted();
    const commands: DocumentCommand[] = [];
    let offset = 0;
    targets.forEach((item, idx) => {
      const translated = (translatedList[idx] ?? "").trim();
      if (!translated) return;
      commands.push({
        type: "insertBlock",
        parentId: null,
        index: item.rootIndex + 1 + offset,
        block: {
          id: `block-${crypto.randomUUID()}`,
          kind: { type: "paragraph" },
          presentation: {
            align: "left",
            indentStart: 0,
            indentEnd: 0,
            firstLineIndent: 0,
            hangingIndent: 0,
            spacingBefore: 0,
            spacingAfter: 6,
            lineHeight: 1.5,
            list: null,
            namedStyle: null,
            pageBreakBefore: false,
            keepLines: false,
            wordBreak: false,
          },
          content: {
            text: translated,
            runs: [
              {
                start: 0,
                end: [...translated].length,
                style: {
                  bold: false,
                  italic: false,
                  underline: false,
                  strikethrough: false,
                  fontFamily: null,
                  fontSize: null,
                  color: "#4B5563",
                  highlight: null,
                  verticalAlign: null,
                },
              },
            ],
          },
          children: [],
          data: { type: "none" },
        },
      });
      offset += 1;
    });
    if (commands.length > 0) {
      if (activeArtifactId.current !== id || JSON.stringify(model) !== JSON.stringify(session.readDocumentModel())) {
        throw new Error("原文档已变化，请重新翻译。");
      }
      if (!session.insertCommandBatch(commands)) throw new Error("插入译文失败，请检查编辑权限。");
      setOutputNotice(`已生成全文双语译文（共 ${commands.length} 段），可按 ⌘Z 撤销`);
    }
  }, [id, session]);

  const applyKind = useCallback((kind: DocumentBlockKind, namedStyle?: string) => {
    if (!session.state.editingLocked) captureParagraphAction()({ type: "style", kind, namedStyle });
  }, [captureParagraphAction, session]);

  const insertCodeBlock = useCallback(() => {
    if (insertTarget) insertCodeAndFocus(session, insertTarget.id);
  }, [insertTarget, session]);

  const insertQuoteBlock = useCallback(() => {
    if (insertTarget) session.insertAfter(insertTarget.id, { type: "quote" });
  }, [insertTarget, session]);

  const insertCalloutBlock = useCallback(() => {
    if (insertTarget) session.insertAfter(insertTarget.id, { type: "callout" });
  }, [insertTarget, session]);

  const insertDivider = useCallback((style: "default" | "dashed" | "double" | "wavy" | "red" | "star" = "default") => {
    if (!insertTarget) return;
    if (style === "default") {
      session.insertAfter(insertTarget.id, { type: "divider" });
      return;
    }
    if (style === "red" || style === "star") {
      const location = session.projection.findLocation(insertTarget.id);
      if (!location) return;
      const block = buildOfficialDividerBlock(style === "star" ? "red-star-line" : "red-line");
      if (session.insertCommandBatch([{ type: "insertBlock", block, parentId: location.parentId ?? null, index: location.index + 1 }])) {
        session.setActiveBlock(block.id);
        setOutputNotice(style === "star" ? "已插入五角星分隔线" : "已插入公文红色分隔线");
      }
      return;
    }
    const lineText = style === "dashed"
      ? "- - - - - - - - - - - - - - - - - - - - - - - - - - - - -"
      : style === "double"
        ? "════════════════════════════════════════════"
        : "～～～～～～～～～～～～～～～～～～～～～～～～";
    session.insertAfter(insertTarget.id, { type: "paragraph" }, { align: "center" }, { text: lineText, runs: [] });
  }, [insertTarget, session]);

  const insertTodoBlock = useCallback(() => {
    if (insertTarget) session.insertAfter(insertTarget.id, { type: "todo" });
  }, [insertTarget, session]);

  const insertPageBreak = useCallback(() => {
    if (!insertTarget) return;
    const nextId = session.insertPageBreakAfter(insertTarget.id);
    if (nextId) requestAnimationFrame(() => focusBlock(nextId));
  }, [insertTarget, session]);

  const insertFormulaBlock = useCallback((latex?: string) => {
    if (!insertTarget) return;
    const nextId = session.insertExtensionAfter(insertTarget.id, "oo.formula", {
      latex: latex || "x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}",
    });
    if (nextId) session.setActiveBlock(nextId);
  }, [insertTarget, session]);

  const insertTocBlock = useCallback(() => {
    if (!insertTarget) return;
    const nextId = session.insertExtensionAfter(insertTarget.id, "oo.toc", {});
    if (nextId) session.setActiveBlock(nextId);
  }, [insertTarget, session]);

  const insertCountdownBlock = useCallback(() => {
    if (!insertTarget) return;
    const target = new Date(Date.now() + 7 * 86_400_000);
    const targetDate = `${target.getFullYear()}-${String(target.getMonth() + 1).padStart(2, "0")}-${String(target.getDate()).padStart(2, "0")}`;
    const nextId = session.insertExtensionAfter(insertTarget.id, "oo.countdown", {
      title: "距离项目里程碑",
      targetDate,
    });
    if (nextId) session.setActiveBlock(nextId);
  }, [insertTarget, session]);

  const insertSignatureBlock = useCallback(() => {
    if (!insertTarget) return;
    const now = new Date();
    const signedAt = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
    const nextId = session.insertExtensionAfter(insertTarget.id, "oo.signature", {
      signer: "签署人",
      signedAt,
      strokes: [],
      inkColor: "#111827",
      strokeWidth: 2.8,
      viewBox: [480, 140],
    });
    if (nextId) session.setActiveBlock(nextId);
  }, [insertTarget, session]);

  const insertDocControlBlock = useCallback((controlKind: "status" | "date" | "prompt") => {
    if (!insertTarget) return;
    const today = new Date().toISOString().slice(0, 10);
    const raw = controlKind === "status"
      ? { controlKind: "status", label: "项目状态", value: "进行中", options: ["进行中", "已完成", "待评审", "已阻塞"] }
      : controlKind === "date"
        ? { controlKind: "date", label: "截止日期", value: today, options: [] }
        : { controlKind: "prompt", label: "待填写项", value: "", options: [] };
    const nextId = session.insertExtensionAfter(insertTarget.id, "oo.control", raw);
    if (nextId) session.setActiveBlock(nextId);
  }, [insertTarget, session]);

  const insertShapeBlock = useCallback((shapeKind: string) => {
    if (!insertTarget) return;
    const nextId = session.insertExtensionAfter(insertTarget.id, "oo.shape", newShape(shapeKind));
    if (nextId) session.setActiveBlock(nextId);
  }, [insertTarget, session]);

  const insertTextbox = useCallback((mode: BoxMode) => {
    if (!insertTarget) return;
    if (typeof mode !== "boolean") {
      const art = typeof mode === "object";
      const id = session.insertExtensionAfter(insertTarget.id, "oo.shape", art ? newWordArt(mode.textWarp) : newTextBox(mode === "vertical"));
      if (id) {
        session.setActiveBlock(id);
        requestAnimationFrame(() => {
          const row = editorRoot.current?.querySelector(`[data-block-id="${CSS.escape(id)}"]`);
          row?.querySelector<HTMLElement>(art ? ".block-shape-card" : ".shape-text-editor")?.focus();
        });
      }
    } else if (mode) {
      session.insertAfter(insertTarget.id, { type: "heading", level: 1 }, { align: "center" }, {
        text: "艺术字主标题",
        runs: [{
          start: 0,
          end: 6,
          style: {
            bold: true, italic: false, underline: false, strikethrough: false,
            fontFamily: "Songti SC, SimSun, serif", fontSize: 26, color: "#1E6FFF",
            highlight: null, verticalAlign: null, link: null,
          },
        }],
      });
    } else {
      session.insertAfter(insertTarget.id, { type: "callout" }, {}, { text: "在此输入文本框重点内容…", runs: [] });
    }
  }, [insertTarget, session]);

  const insertWebEmbed = useCallback((presetName = "网页卡片", presetUrl = "https://") => {
    if (!insertTarget) return;
    if (!presetUrl || presetUrl === "https://") {
      const isVideo = presetName.includes("视频");
      const meeting = presetName === "会议链接";
      setLinkBlockDialog({
        targetId: insertTarget.id,
        mode: "insert",
        dialogTitle: isVideo ? "插入在线视频" : meeting ? "插入会议链接" : "插入网页卡片",
        initialUrl: isVideo ? "https://www.bilibili.com" : "https://",
        initialLabel: presetName,
        showLabelInput: true,
        urlPlaceholder: isVideo
          ? "粘贴 B站 / 腾讯视频 / YouTube 或 .mp4 视频地址"
          : meeting ? "粘贴腾讯会议或其他会议的邀请网址" : "https://example.com",
        presets: isVideo
          ? [
            { label: "哔哩哔哩视频", url: "https://www.bilibili.com" },
            { label: "腾讯视频", url: "https://v.qq.com" },
            { label: "YouTube", url: "https://www.youtube.com" },
          ]
          : undefined,
      });
      return;
    }
    const nextId = session.insertLinkAfter(insertTarget.id, presetUrl, presetName);
    if (nextId) {
      session.setActiveBlock(nextId);
      setOutputNotice(`已插入「${presetName}」链接卡片`);
    }
  }, [insertTarget, session]);

  const [diagramAnchor, setDiagramAnchor] = useState<{
    kind: DiagramKind; artifactId: string; blockId: string; revision: number;
  } | null>(null);
  const openLinkedDiagram = (kind: DiagramKind) => {
    if (!insertTarget || session.state.editingLocked) return;
    setDiagramAnchor({ kind, artifactId: id, blockId: insertTarget.id, revision: session.state.revision });
  };
  const canInsertDiagram = () => !!diagramAnchor && activeArtifactId.current === diagramAnchor.artifactId
    && revisionRef.current === diagramAnchor.revision && !session.state.editingLocked
    && !!session.projection.getBlock(diagramAnchor.blockId);

  const hasToc = useMemo(() => {
    const model = session.readDocumentModel();
    return !!model?.blocks.some(block => tocData(block));
  }, [session.readDocumentModel, session.state.revision, session.snapshot, projectionStructure.root]);

  const handleUpdateToc = useCallback(() => {
    const model = session.readDocumentModel();
    if (!model) return;
    const block = currentToc(model, session.state.activeBlockId);
    if (!block) return;
    const settings = readTocSettings(tocData(block)?.raw);
    const headings = session.tableOfContents().filter(item => item.level <= settings.maxLevel).length;
    const id = block.id;
    session.setActiveBlock(id);
    requestAnimationFrame(() => document.querySelector(`[data-block-id="${CSS.escape(id)}"],[data-virtual-block-id="${CSS.escape(id)}"]`)?.scrollIntoView({ block: "center" }));
    setOutputNotice(`已刷新文档目录（共 ${headings} 个标题）`);
  }, [session]);

  const handleNavigateNote = useCallback((kind: "footnote" | "endnote", direction: -1 | 1) => {
    const model = session.readDocumentModel();
    const list = kind === "footnote" ? (model?.pageSemantics.footnotes ?? []) : (model?.pageSemantics.endnotes ?? []);
    if (list.length === 0) {
      setOutputNotice(kind === "footnote" ? "当前文档暂无脚注" : "当前文档暂无尾注");
      return;
    }
    const prev = noteTarget?.kind === kind ? list.findIndex(note => note.id === noteTarget.id) : -1;
    const nextIdx = prev < 0 ? (direction > 0 ? 0 : list.length - 1) : (prev + direction + list.length) % list.length;
    const note = list[nextIdx];
    setNoteTarget({ kind, id: note.id });
    session.setActiveBlock(note.anchor.blockId);
    setPageSemanticsTab("notes");
    openRightPanel("pageSemantics");
    requestAnimationFrame(() => document.querySelector(`[data-block-id="${CSS.escape(note.anchor.blockId)}"]`)?.scrollIntoView({ block: "center" }));
    setOutputNotice(`已定位至第 ${nextIdx + 1}/${list.length} 条${kind === "footnote" ? "脚注" : "尾注"}`);
  }, [noteTarget, openRightPanel, session]);

  const insertQuickNote = useCallback((noteKind: "footnote" | "endnote") => {
    const model = session.readDocumentModel();
    if (!model) return;
    const targetId = activeBlock?.content
      ? activeBlock.id
      : model.blocks.find((b) => Boolean(b.content))?.id;
    if (!targetId) {
      setOutputNotice("当前文档暂无可附加注释的正文段落。");
      return;
    }
    const id = `${noteKind}-${crypto.randomUUID()}`;
    session.upsertNote(noteKind, {
      id,
      anchor: { blockId: targetId, rowId: null, cellId: null, start: 0, end: 0 },
      content: [{ text: noteKind === "footnote" ? "在此补充脚注说明内容…" : "在此补充尾注参考文献信息…", runs: [] }],
    });
    setNoteTarget({ kind: noteKind, id });
    setPageSemanticsTab("notes");
    openRightPanel("pageSemantics");
    setOutputNotice(noteKind === "footnote" ? "已插入脚注，可在右侧面板编辑注释内容" : "已插入尾注，可在右侧面板编辑注释内容");
  }, [activeBlock, openRightPanel, session]);

  const openRibbonFontSettings = useCallback(() => {
    const targetId = activeBlock?.id ?? insertTarget?.id;
    if (!targetId) return;
    const ranges = readBlockTextSelection();
    const wholeDocument = interaction.getSnapshot().kind === "document";
    openContextFont({
      blockId: targetId,
      wholeDocument,
      range: readBlockTextRange(),
      ranges,
    });
  }, [activeBlock, insertTarget, interaction, openContextFont]);

  const phonetic = usePhoneticGuide(id, session, preventDirectEdits, logicalRanges, insertTarget?.id, setOutputNotice);

  const handleTransformCase = useCallback((mode: TextCaseMode) => {
    const model = session.readDocumentModel();
    if (!model) return;
    const blockRange = readBlockTextRange();
    if (blockRange && blockRange.start.blockId === blockRange.end.blockId && blockRange.end.offset > blockRange.start.offset) {
      const target = model.blocks.find((b) => b.id === blockRange.start.blockId);
      if (target?.content) {
        const chars = Array.from(target.content.text);
        const before = chars.slice(0, blockRange.start.offset).join("");
        const mid = transformTextCase(chars.slice(blockRange.start.offset, blockRange.end.offset).join(""), mode);
        const after = chars.slice(blockRange.end.offset).join("");
        const nextText = `${before}${mid}${after}`;
        if (nextText !== target.content.text) {
          session.insertCommandBatch([{ type: "replaceBlockText", blockId: target.id, content: remapRunsAfterTransform(target.content, nextText, 0) }]);
          setOutputNotice("已完成所选文字大小写 / 全半角 / 字符转换");
        }
        return;
      }
    }
    const target = activeBlock?.content ? activeBlock : insertTarget;
    if (!target?.content) return;
    const nextText = transformTextCase(target.content.text, mode);
    if (nextText !== target.content.text) {
      session.insertCommandBatch([{ type: "replaceBlockText", blockId: target.id, content: remapRunsAfterTransform(target.content, nextText, 0) }]);
      setOutputNotice("已完成当前段落大小写 / 全半角 / 字符转换");
    } else {
      setOutputNotice("当前段落无需转换");
    }
  }, [activeBlock, insertTarget, session]);

  const adjustment = useRef<{ id: string; revision: typeof session.state.revision; scope?: AdjustmentScope } | null>(null);
  const captureAdjustment = useCallback(() => {
    const model = session.readDocumentModel();
    adjustment.current = model ? {
      id, revision: session.state.revision,
      scope: adjustmentScope(model, interaction.getSnapshot(), readSurfaceTextRange()),
    } : null;
  }, [id, interaction, session]);
  const [cleanup, setCleanup] = useState<{
    id: string; revision: typeof session.state.revision; title: string; quantity: string; action?: "移除";
    commands: DocumentCommand[]; summary: string; pages?: string[][]; scoped: boolean; tail?: readonly string[];
  } | null>(null);
  const cleanupStale = !!cleanup && (cleanup.id !== id || cleanup.revision !== session.state.revision
    || preventDirectEdits || session.state.editingLocked);
  const applyPaneStyle = (action: "unify" | "clear") => {
    if (preventDirectEdits || session.state.editingLocked) return;
    const model = session.readDocumentModel();
    if (!model) return;
    const { commands, summary } = buildStylePaneCommands(model, action);
    if (!commands.length || session.insertCommandBatch(commands)) setOutputNotice(summary);
  };
  const handleFullDocAdjust = useCallback((op: FullDocAdjustOp) => {
    const model = session.readDocumentModel();
    if (!model) return;
    if (op === "deleteBlankPages" && !paginated) return;
    const pages = op === "deleteBlankPages" ? editablePageGroups(editorRoot.current) : undefined;
    const captured = adjustment.current;
    adjustment.current = null;
    if (!captured || captured.id !== id || captured.revision !== session.state.revision) {
      setOutputNotice("文档已变化，请重新选择要调整的内容");
      return;
    }
    const { commands, summary, confirmation } = buildFullDocAdjustCommands(model, op, pages, captured.scope);
    if (confirmation) {
      setCleanup({ id, revision: session.state.revision, ...confirmation, commands, summary, pages, scoped: !!captured.scope });
      return;
    }
    if (commands.length === 0) {
      setOutputNotice(summary);
      return;
    }
    if (session.insertCommandBatch(commands)) {
      setOutputNotice(summary);
    }
  }, [id, session, paginated]);

  const handleGenerateLongImage = useCallback(async () => {
    const model = session.readDocumentModel();
    if (!model) return;
    const ok = await exportDocumentToLongPng(docTitle, model, {
      pageBackground: pageShading,
      watermarkText: watermark.enabled ? watermark.text : undefined,
      watermarkOpacity: watermark.opacity,
      watermarkColor: watermark.color,
      watermarkDensity: watermark.density,
      assetUrl: session.assetUrl,
    });
    setOutputNotice(ok ? `已生成高清长图：${docTitle || "文档"}-长图.png` : "长图生成失败，请重试");
  }, [docTitle, pageShading, session, watermark]);

  const insertOfficialBlocks = useCallback((blocks: ReturnType<typeof buildOfficialLetterheadBlocks>, notice: string) => {
    if (!insertTarget || blocks.length === 0) return;
    const location = session.projection.findLocation(insertTarget.id);
    if (!location) return;
    const commands = blocks.map((block, offset) => ({
      type: "insertBlock" as const,
      block,
      parentId: location.parentId ?? null,
      index: location.index + 1 + offset,
    }));
    if (session.insertCommandBatch(commands)) {
      session.setActiveBlock(blocks[0].id);
      requestAnimationFrame(() => focusBlock(blocks[0].id));
      setOutputNotice(notice);
    }
  }, [insertTarget, session]);

  const handleInsertOfficialTemplate = useCallback((templateId: OfficialDocTemplateId) => {
    if (!insertTarget) return;
    const location = session.projection.findLocation(insertTarget.id);
    if (!location) return;
    const { commands, firstBlockId } = buildOfficialDocTemplateCommands(templateId, location.parentId ?? null, location.index + 1);
    if (session.insertCommandBatch(commands)) {
      session.setActiveBlock(firstBlockId);
      requestAnimationFrame(() => focusBlock(firstBlockId));
      setOutputNotice("已插入标准红头公文模板（GB/T 9704）");
    }
  }, [insertTarget, session]);

  const handleInsertOfficialLetterhead = useCallback((letterheadId: OfficialLetterheadId) => {
    insertOfficialBlocks(buildOfficialLetterheadBlocks(letterheadId), "已插入标准公文版头");
  }, [insertOfficialBlocks]);

  const handleInsertOfficialDivider = useCallback((dividerId: OfficialDividerId) => {
    insertOfficialBlocks([buildOfficialDividerBlock(dividerId)], "已插入公文标准分隔线");
  }, [insertOfficialBlocks]);

  const handleInsertOfficialAgency = useCallback((agencyId: OfficialAgencyId) => {
    insertOfficialBlocks(buildOfficialAgencyBlocks(agencyId), "已插入发文机关落款与成文日期");
  }, [insertOfficialBlocks]);

  const handleInsertOfficialColophon = useCallback((colophonId: OfficialColophonId) => {
    insertOfficialBlocks(buildOfficialColophonBlocks(colophonId), "已插入公文版记区域");
  }, [insertOfficialBlocks]);

  const handleApplyGb9704 = useCallback(() => {
    const model = session.readDocumentModel();
    if (!model) return;
    const { commands, summary } = buildGb9704FormatCommands(model);
    if (commands.length > 0 && session.insertCommandBatch(commands)) {
      setOutputNotice(summary);
    }
  }, [session]);

  const handleInsertOcrLines = useCallback((lines: string[]) => {
    if (!insertTarget || lines.length === 0) return;
    const location = session.projection.findLocation(insertTarget.id);
    if (!location) return;
    const blocks = lines.map((line) => ({
      id: `block-${crypto.randomUUID()}`,
      kind: { type: "paragraph" as const },
      presentation: {
        align: "left" as const,
        list: null,
        indentStart: 0,
        indentEnd: 0,
        firstLineIndent: 0,
        hangingIndent: 0,
        spacingBefore: 0,
        spacingAfter: 0,
        lineHeight: 1.5,
        namedStyle: null,
        pageBreakBefore: false,
        keepLines: false,
        wordBreak: false,
      },
      content: { text: line, runs: [] },
      children: [],
      data: { type: "none" as const },
    }));
    const commands = blocks.map((block, offset) => ({
      type: "insertBlock" as const,
      block,
      parentId: location.parentId ?? null,
      index: location.index + 1 + offset,
    }));
    if (session.insertCommandBatch(commands)) {
      session.setActiveBlock(blocks[0].id);
      setOutputNotice(`已插入 ${lines.length} 段图片识别文字`);
    }
  }, [insertTarget, session]);

  const handleFixProofread = useCallback((issues: readonly ProofreadIssue[]) => {
    const model = session.readDocumentModel();
    if (!model || issues.length === 0) return;
    const commands = buildFixProofreadCommands(model, issues);
    if (commands.length > 0) {
      session.insertCommandBatch(commands);
      setOutputNotice(`已修复 ${issues.length} 处纠错建议`);
    }
  }, [session]);

  const handleNewComment = useCallback(() => {
    const anchor = captureReviewSelection();
    if (anchor) {
      setReviewAnchor(anchor);
      openRightPanel("review");
      return;
    }
    const model = session.readDocumentModel();
    const targetId = activeBlock?.id ?? insertTarget?.id;
    if (model && targetId) {
      const fallback = reviewAnchorForRange(model, {
        start: { blockId: targetId, offset: 0 },
        end: { blockId: targetId, offset: 0 },
      }, session.state.revision);
      if (fallback) setReviewAnchor(fallback);
    }
    openRightPanel("review");
  }, [activeBlock, captureReviewSelection, insertTarget, openRightPanel, session]);

  const insertTemplateBlock = useCallback((templateId: ContentTemplateDescriptor["id"]) => {
    if (!insertTarget) return;
    const location = session.projection.findLocation(insertTarget.id);
    if (!location) return;
    const { commands, firstBlockId } = buildContentTemplateCommands(templateId, location.parentId ?? null, location.index + 1);
    if (session.insertCommandBatch(commands)) {
      session.setActiveBlock(firstBlockId);
      requestAnimationFrame(() => focusBlock(firstBlockId));
    }
  }, [insertTarget, session]);

  const insertSymbolText = useCallback((symbolText: string) => {
    const selection = readBlockTextRange();
    if (selection) {
      let boundary: BlockTextBoundary | null = null;
      flushSync(() => { boundary = session.replaceTextSelection([{ text: symbolText, runs: [] }], selection); });
      if (boundary) {
        const target: BlockTextBoundary = boundary;
        focusBlock(target.blockId);
        restoreBlockTextSelection([{ blockId: target.blockId, start: target.offset, end: target.offset }]);
      }
      return;
    }
    if (insertTarget?.content) {
      const nextText = `${insertTarget.content.text}${symbolText}`;
      session.updateContent(insertTarget.id, { text: nextText, runs: insertTarget.content.runs }, false);
      requestAnimationFrame(() => focusBlock(insertTarget.id));
    } else if (insertTarget) {
      const nextId = session.insertAfter(insertTarget.id, { type: "paragraph" }, {}, { text: symbolText, runs: [] });
      if (nextId) requestAnimationFrame(() => focusBlock(nextId));
    }
  }, [insertTarget, session]);

  const insertAttachment = useCallback(async (file: File, kind?: "video") => {
    if (!insertTarget) return;
    if (kind === "video") setOutputNotice("正在检查并上传视频…");
    const blockId = await session.insertAttachmentAfter(insertTarget.id, file, kind);
    if (kind === "video" && activeArtifactId.current === id) setOutputNotice(blockId ? "视频已插入" : null);
    if (blockId) session.setActiveBlock(blockId);
  }, [id, insertTarget, session]);

  const insertImageFile = useCallback(async (file: File) => {
    if (!insertTarget) return;
    const imageBlockId = await session.insertPastedImage(insertTarget.id, file);
    if (imageBlockId) session.setActiveBlock(imageBlockId);
  }, [insertTarget, session]);

  const actionContext = useMemo<EditorActionContext>(() => ({
    hasActiveBlock: !session.state.editingLocked && activeBlock !== null,
    hasTextSelection: !session.state.editingLocked && (editorSelection.kind === "document" || toolbarSelection.hasTextSelection),
    hasTextCaret: !session.state.editingLocked && editorSelection.kind !== "document" && toolbarSelection.hasTextCaret,
    canUndo: session.state.canUndo && !session.state.editingLocked,
    canRedo: session.state.canRedo && !session.state.editingLocked,
    onBold: () => session.toggleMark("bold", logicalRanges()),
    onItalic: () => session.toggleMark("italic", logicalRanges()),
    onUnderline: () => session.toggleMark("underline", logicalRanges(), recentUnderline.current),
    onStrike: () => session.toggleMark("strikethrough", logicalRanges()),
    onVerticalAlign: (value) => session.toggleVerticalAlign(value, logicalRanges()),
    formatPainterHint: formatPainter?.repeat ? "连续格式刷，单击或按 Esc 退出" : "格式刷，双击可重复使用",
    onFormatPainter: (repeat = false) => {
      if (session.state.editingLocked) return;
      if (repeat && formatPainter) {
        // The first click has already captured the source. The second click
        // locks it without applying a redundant transaction to that source.
        setFormatPainter({ ...formatPainter, repeat: true });
      } else if (formatPainter) {
        if (!formatPainter.repeat) applyToolbarFormat(session, logicalRanges(), formatPainter);
        setFormatPainter(null);
      } else {
        setFormatPainter(capturePainter(session, logicalRanges(), repeat));
      }
    },
    onClearFormat: () => applyToolbarFormat(session, logicalRanges(), null),
    onFontSizeAdjust: (delta) => session.adjustFontSize(delta, logicalRanges()),
    onKind: applyKind,
    onAlignment: (align, wordBreak = false) => { session.formatParagraphs(selectedParagraphs(), { type: "presentation", patch: { align, wordBreak } }); },
    onList: (kind) => { session.formatParagraphs(selectedParagraphs(), { type: "list", kind }); },
    onTodo: () => { session.formatParagraphs(selectedParagraphs(), { type: "todo" }); },
    onIndent: (delta) => { session.formatParagraphs(selectedParagraphs(), { type: "indent", delta }); },
    onLink: () => {
      if (!insertTarget) return;
      const isLink = insertTarget.kind.type === "link";
      const currentUrl = insertTarget.data.type === "link" ? insertTarget.data.data.url : "";
      const canConvertEmpty = !isLink && insertTarget.content !== null && !insertTarget.content.text.trim();
      setLinkBlockDialog({
        targetId: insertTarget.id,
        mode: isLink ? "edit" : canConvertEmpty ? "convert" : "insert",
        dialogTitle: isLink ? "编辑链接块" : "插入链接卡片",
        initialUrl: currentUrl || "https://",
        initialLabel: isLink ? (insertTarget.content?.text ?? "") : "",
        showLabelInput: !isLink && !canConvertEmpty,
      });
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
  }), [activeBlock, applyKind, editorSelection.kind, formatPainter, insertTarget, logicalRanges, replaceWholeDocument, selectWholeDocument, selectedParagraphs, session, toolbarSelection.hasTextCaret, toolbarSelection.hasTextSelection]);

  const handleShortcut = useCallback((event: ReactKeyboardEvent<HTMLDivElement>) => {
    if (event.target instanceof HTMLMediaElement) return;
    if (event.target instanceof Element && event.target.closest(".document-find dialog")) return;
    // Text in a frame has its own selection and undo while typing. Commit
    // the field before an explicit save, without formatting the body.
    if (event.target instanceof HTMLTextAreaElement && event.target.classList.contains("shape-text-editor")) {
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "s" && !event.altKey && !event.nativeEvent.isComposing) {
        event.preventDefault();
        event.target.blur();
        void session.save();
      }
      return;
    }
    if (event.target instanceof Element && event.target.closest(".plugin-studio")) return;
    const shortcut = resolveShortcut(event.nativeEvent);
    const alignment = shortcut && action(shortcut).alignment;
    if (reviewFormats.current && !event.defaultPrevented && !event.nativeEvent.isComposing && event.nativeEvent.keyCode !== 229
      && event.target instanceof Element && event.target.closest(".direct-review textarea, .block-editor__page [contenteditable=false]")) {
      const key = event.key.toLowerCase();
      const attribute = !event.shiftKey && !event.altKey && (event.ctrlKey || event.metaKey)
        ? key === "b" ? "bold" : key === "i" ? "italic" : key === "u" ? "underline" : null
        : shortcut === "strike" ? "strikethrough" : null;
      const script = shortcut === "superscript" || shortcut === "subscript" ? shortcut : null;
      const step = shortcut === "increaseFontSize" ? 1 : shortcut === "decreaseFontSize" ? -1 : 0;
      if (attribute || script || step || alignment) {
        event.preventDefault();
        event.stopPropagation();
        if (alignment) reviewFormats.current.suggest(alignment);
        else if (attribute) reviewFormats.current.suggest(attribute);
        else if (script) reviewFormats.current.apply({ verticalAlign: lastFormatSelection.current?.verticalAlign === script ? null : script });
        else reviewFormats.current.apply({ fontSizeStep: step });
        return;
      }
    }
    if (event.target instanceof Element && event.target.closest(".review-preview, .direct-review")) return;
    directReview.current?.keydown(event.nativeEvent);
    if (event.nativeEvent.defaultPrevented) { event.stopPropagation(); return; }
    if (event.defaultPrevented) return;
    if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
    if (event.key.toLowerCase() === "s" && (event.metaKey || event.ctrlKey) && !event.altKey) {
      event.preventDefault();
      void session.save();
      return;
    }
    const hasOpenModal = Boolean(
      phonetic.dialog || symbolModalOpen || linkBlockDialog || linkDialog || contextFont || contextParagraph
      || pageSetupOpen || watermarkOpen || ocrOpen || officeFormat || imageBatch || prefsOpen || shortcutsOpen || infoOpen || wordStatsOpen,
    );
    if (event.key === "Escape" && formatPainterActive && !hasOpenModal) {
      event.preventDefault();
      setFormatPainter(null);
      return;
    }
    const isFind = event.key.toLowerCase() === "f" && (event.metaKey || event.ctrlKey) && !event.altKey;
    if (isFind) {
      event.preventDefault();
      setFindOpen(true);
      const search = editorRoot.current?.querySelector<HTMLInputElement>(".document-find input[type=search]");
      search?.focus();
      search?.select();
      return;
    }
    if (event.key === "/" && (event.metaKey || event.ctrlKey) && !event.altKey) {
      event.preventDefault();
      setShortcutsOpen((open) => !open);
      return;
    }
    if (event.key === "Escape" && focusMode && !presentationOpen && !infoOpen && !shortcutsOpen) {
      event.preventDefault();
      setFocusMode(false);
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
    if (session.state.editingLocked && !isSelectAll) {
      if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "c" && interaction.getSnapshot().kind === "document") {
        event.preventDefault();
        void copyWholeDocument(false);
      }
      return;
    }
    if ((event.metaKey || event.ctrlKey) && !event.altKey && event.key.toLowerCase() === "k") { event.preventDefault(); openInlineLink(); return; }
    // On macOS, Option+M may yield µ even with Command held.
    const commentKey = event.key.toLowerCase() === "m" || (event.metaKey && event.code === "KeyM");
    if ((event.metaKey || event.ctrlKey) && event.altKey && commentKey) {
      event.preventDefault();
      const anchor = captureReviewSelection();
      if (anchor) { setReviewAnchor(anchor); openRightPanel("review"); }
      else session.reportError("请先选择连续正文段落或单元格文字。");
      return;
    }
    if (interaction.getSnapshot().kind === "document" && (event.metaKey || event.ctrlKey)
      && !event.shiftKey && !event.altKey && ["c", "x"].includes(event.key.toLowerCase())) {
      event.preventDefault();
      void copyWholeDocument(event.key.toLowerCase() === "x");
      return;
    }
    if ((event.metaKey || event.ctrlKey) && !event.shiftKey && !event.altKey && event.key.toLowerCase() === "x") {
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
    if (!shortcut) return;
    // Do not route paragraph keys from a title, another editor, a cell,
    // a non-editable projection or a modal into the last active paragraph.
    if (alignment || shortcut === "indentIncrease" || shortcut === "indentDecrease"
      || shortcut === "bulletList" || shortcut === "orderedList" || shortcut === "todo") {
      if (preventDirectEdits || hasOpenModal || !(event.target instanceof Element)
        || !event.target.closest('.block-row__content[contenteditable="true"]')) return;
    }
    const registered = action(shortcut);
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
  }, [actionContext, preventDirectEdits, focusMode, formatPainterActive, infoOpen, openInlineLink, presentationOpen, shortcutsOpen, captureReviewSelection, copyWholeDocument, cutTextRange, interaction, readCurrentToolbarSelection, replaceLogicalText, replaceWholeDocument, selectedInputRange, session]);

  const toolbarAttrs = (attrs: Record<string, unknown>) => {
    if (trackChangesMode) reviewFormats.current?.apply(attrs);
    else session.setInlineAttrs(attrs, logicalRanges());
  };
  const captureToolbarAttrs = () => {
    if (!trackChangesMode) return captureInlineAttrs();
    const anchor = reviewAnchor;
    return (attrs: Record<string, unknown>) => {
      if (reviewFormats.current && anchor === reviewTarget.current) reviewFormats.current.apply(attrs);
      else session.reportError("修订选区已变化，请重新选择文字。");
    };
  };
  const titleDirty = titleSaveError || docTitle.trim() !== titleCommit.current.persisted;
  const hasUnsavedChanges = session.state.dirty || session.state.saving || !!titleDirty || titleSaving;
  useLayoutEffect(() => {
    if (!pendingDocument) return;
    pendingDocument.current = hasUnsavedChanges;
    return () => { pendingDocument.current = false; };
  }, [pendingDocument, hasUnsavedChanges]);
  const offlineStatus = !session.state.dirty && !titleDirty ? "离线 · 正在查看本地副本"
    : session.state.recoveryWarning || titleSaveError ? "离线 · 请保持页面打开"
    : "离线 · 更改已保留在此浏览器";
  const statusText = session.state.conflicts ? "需要解决保存冲突"
    : session.state.offline ? offlineStatus
    : session.state.dirty && session.state.busySave === "retrying" ? "服务繁忙，正在重试保存…"
    : session.state.dirty && session.state.busySave === "failed" && !session.state.saving ? "服务繁忙，点击重试保存"
    : session.state.saving || titleSaving ? "正在保存…"
    : session.state.dirty || titleDirty ? "有未保存的更改" : "所有更改已保存";

  const studioBlocked = !session.snapshot || session.state.loading || session.state.offline || hasUnsavedChanges ||
    session.state.conflicts || restoring ? "请先完成当前编辑并同步文件" : null;
  const locateStudioText = (target: string, range?: { start: number; end: number }) => {
    session.setActiveBlock(target);
    requestAnimationFrame(() => {
      document.querySelector(`[data-block-id="${CSS.escape(target)}"],[data-virtual-block-id="${CSS.escape(target)}"]`)?.scrollIntoView({ block: "center" });
      if (range) requestAnimationFrame(() => restoreBlockTextSelection([{ blockId: target, ...range }]));
    });
  };
  const buildDocAgentContext = useCallback(() => {
    const model = session.readDocumentModel();
    const anchor = captureReviewSelection();
    const context = model && anchor ? reviewAnchorContext(model, anchor) : null;
    const quoted = anchor && context ? reviewQuotedText(anchor, context) : "";
    const selected = !preventDirectEdits && !session.state.editingLocked && anchor?.ranges.length === 1 && !anchor.ranges[0].cellId && quoted.trim() &&
      Array.from(quoted).length <= 1200 ? anchor.ranges[0] : undefined;
    const firstBlockId = anchor?.ranges[0]?.blockId ?? session.state.activeBlockId ?? model?.root[0] ?? null;
    const rootIndex = model && firstBlockId ? model.root.indexOf(firstBlockId) : -1;
    const paraAnchor = rootIndex >= 0 ? `para-${rootIndex + 1}` : firstBlockId ? `para-${firstBlockId}` : "para-1";
    const selectionText = quoted || window.getSelection()?.toString().trim() || undefined;
    return buildOfficeAgentContext({
      tenant: auth?.actor?.tenantCode ?? auth?.actor?.tenantId,
      format: "doc",
      artifactId: id,
      anchor: paraAnchor,
      title: docTitle || "未命名文档",
      selectionText,
      prompt: selectionText ? "请协助审阅或改写以下选中段落：" : `请结合当前文档「${docTitle || "未命名文档"}」协助优化内容：`,
      metadata: {
        blockId: firstBlockId,
        revision: session.state.revision,
        selectionStart: selected?.start, selectionEnd: selected?.end,
        paragraphIndex: rootIndex >= 0 ? rootIndex + 1 : undefined,
      },
    });
  }, [auth?.actor?.tenantCode, auth?.actor?.tenantId, captureReviewSelection, docTitle, id, preventDirectEdits, session]);

  return (
    <DocumentReferenceView model={referenceModel}><div ref={editorRoot} className={`editor${focusMode ? " editor--focus-mode" : ""}`} onKeyDownCapture={handleShortcut}
      onMouseUpCapture={event => directReview.current?.dragEnd(event.nativeEvent)}
      onClickCapture={event => {
        const mark = event.target instanceof Element ? event.target.closest<HTMLElement>("[data-inline-review]") : null;
        if (mark && !event.ctrlKey && !event.metaKey && !event.shiftKey && window.getSelection()?.isCollapsed) {
          event.preventDefault();
          openRightPanel("review");
          setReviewNavRequest(prev => ({ seq: (prev?.seq ?? 0) + 1, direction: 1, threadId: mark.dataset.inlineReview }));
          return;
        }
        directReview.current?.click(event.nativeEvent);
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
      onPasteCapture={event => {
        if (event.target instanceof Element && event.target.closest(".plugin-studio")) return;
        directReview.current?.paste(event.nativeEvent);
        if (!event.nativeEvent.defaultPrevented) handleLogicalPaste(event);
      }}
      onCompositionStartCapture={event => {
        if (event.target instanceof Element && event.target.closest(".plugin-studio")) return;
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
        } else if (event.data && commitComposition(event.target, () =>
          replaceLogicalText([{ text: event.data, runs: [] }], composing.selection))) return;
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
      {studio ? (
        <StudioBar
          studio={studio}
          session={session}
          capture={captureReviewSelection}
          review={(threadId) => {
            if (threadId) setReviewTargetId(threadId);
            setWatchReviews(true);
            openRightPanel("review");
          }}
          status={statusText}
        />
      ) : (
      <header className="editor__topbar editor__topbar--document">
        <button className="editor__topbar-icon-btn" type="button" onClick={onBack} aria-label="返回文档列表" title="返回文档列表"><HomeIcon /></button>
        <button className="editor__topbar-icon-btn" type="button" disabled={session.state.loading} onClick={() => void createNewDocument()} aria-label="新建空白文档" title="新建空白文档"><PlusIcon /></button>
        <span className="editor__topbar-sep" aria-hidden="true" />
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
        {role === "owner" && <button className={`editor__star${starred ? " is-on" : ""}`} type="button" onClick={toggleStar} aria-label={starred ? "取消收藏" : "收藏"} title={starred ? "取消收藏" : "收藏"}>
          <StarIcon filled={starred} />
        </button>}
        <button
          type="button"
          className={`editor__status${session.state.saving ? " is-saving" : session.state.dirty ? " is-dirty" : ""}`}
          aria-label="保存"
          title={session.state.offline ? statusText : session.state.dirty ? "点击立即保存 (⌘S)" : "所有更改已保存"}
          disabled={!session.state.dirty || session.state.saving}
          onClick={() => void session.save()}
        >
          <CheckCircleIcon className="editor__status-icon" />
          <span>{statusText}</span>
        </button>
        {role === "owner" && session.state.dirty && !session.state.conflicts && (session.state.offline || session.state.busySave || session.state.recoveryWarning) && (
          <button type="button" className="btn btn--ghost btn--sm" aria-label="下载本地草稿" title="下载当前正文的 JSON 快照，不含未保存的标题和外部资源" onClick={session.downloadLocalDraft}>下载本地草稿</button>
        )}
        <span className="editor__spacer" />
        {trackChangesMode && !forcedTracking && toolbarMode !== "pro" && (
          <button className="doc-ribbon__mode-pill" type="button" onClick={toggleTrackChanges}>退出修订模式</button>
        )}
        {restricted && toolbarMode !== "pro" && (
          <button className="doc-ribbon__readonly-pill" type="button" onClick={manageProtection}>{protectionLabel ?? "本窗口只读 · 解除"}</button>
        )}
        <div className="editor__topbar-actions" role="group" aria-label="文档快捷操作">
          <DocumentFileMenu
            variant="hamburger"
            disabled={session.state.loading}
            canDuplicate={role === "owner"}
            theme={theme}
            isDarkTheme={theme === "office-dark"}
            onNewDocument={() => void createNewDocument()}
            onDuplicateDocument={() => void duplicateDocument()}
            onSave={() => void session.save()}
            saveLocked={session.state.editingLocked}
            onNameVersion={() => void nameCurrentVersion()}
            onHistory={toggleHistory}
            onExport={(format) => void exportDocument(format)}
            onPrintPreview={() => setPreview({ id, printOnOpen: false })}
            onPrintPdf={() => void exportDocument("print")}
            onShowInfo={() => setInfoOpen(true)}
            onShowShortcuts={() => setShortcutsOpen(true)}
            onStartPresentation={() => setPresentationOpen(true)}
            onSelectTheme={setTheme}
            onToggleTheme={toggleTheme}
          />
          <button
            className="editor__topbar-icon-btn"
            type="button"
            onClick={() => setPresentationOpen(true)}
            aria-label="开始演示"
            title="本地演示"
          >
            <PresentIcon />
          </button>
          <button
            className={`editor__topbar-icon-btn${reviewOpen ? " is-active" : ""}`}
            type="button"
            onClick={() => toggleRightPanel("review")}
            aria-label="审阅"
            aria-pressed={reviewOpen}
            title="审阅与批注 (⌘⌥M)"
          >
            <ReviewIcon />
          </button>
          <OfficeAgentButton context={buildDocAgentContext} disabled={!!studioBlocked} onPrepared={() => setAskedStudio(Date.now())} />
          <ThemeSwitcher compact />
          <button
            className={`editor__share-btn${shareOpen ? " is-active" : ""}`}
            type="button"
            onMouseDown={event => event.preventDefault()}
            onClick={toggleShare}
            aria-pressed={shareOpen}
          >
            分享
          </button>
          <EditorAccountBadge />
        </div>
      </header>
      )}
        {!studio && !presentationOpen && auth?.actor?.apps.includes("studio") && <AgentProposalBanner
          key={JSON.stringify([id, auth.actor.tenantId, auth.actor.userId])}
          artifactId={id} revision={session.state.revision} askedAt={askedStudio}
          blocked={preventDirectEdits || session.state.editingLocked ? "当前文档不允许直接编辑" : studioBlocked}
          textReview={{ format: "doc", locate: locateStudioText }}
          onSaved={async () => {
            // The revision subscription reconciles the edit without overwriting new typing.
            setOutputNotice("Studio 的文字修改已保存，可撤销");
          }}
        />}

      {shareOpen && <DocumentSharePanel id={id}
          revision={session.state.dirty || session.state.saving || session.state.offline || session.state.conflicts || titleDirty || titleSaving || restoring ? null : session.state.revision} role={role} onClose={closeShare} />}

      {historyOpen && (
        <DocumentHistoryPanel
          key={`${id}:${nameRequest}`}
          nameRequest={nameRequest}
          id={id}
          title={docTitle}
          revision={session.state.dirty || session.state.saving ? null : session.state.revision}
          owner={role === "owner"}
          locked={session.state.editingLocked}
          busy={restoring || duplicating}
          onClose={() => closeRightPanel("history")}
          onRestore={restoreVersion}
          onOpenArtifact={onOpenArtifact}
        />
      )}

      {toolbarMode === "simple" ? (
        <BlockToolbar
          suggesting={trackChangesMode}
          onSuggestFormat={canSuggestFormat ? attribute => reviewFormats.current?.suggest(attribute) : undefined}
          colors={documentColors}
          editingLocked={session.state.editingLocked}
          onParagraphSettings={() => captureParagraphAction()("settings")}
          leftSlot={(
            <DocumentFeatureMenu
              editingLocked={session.state.editingLocked}
              disabled={session.state.loading}
              tocOpen={tocOpen}
              reviewOpen={reviewOpen}
              referencesOpen={referencesOpen}
              pageSemanticsOpen={pageSemanticsOpen}
              layoutMode={layoutMode}
              markdownEnabled={markdownEnabled}
              toolbarMode={toolbarMode}
              onToggleToc={() => setTocOpen((open) => !open)}
              onToggleReview={() => toggleRightPanel("review")}
              onToggleReferences={() => toggleRightPanel("references")}
              onTogglePageSemantics={() => {
                if (pageSemanticsOpen) closeRightPanel("pageSemantics");
                else { setPageSemanticsTab("headerFooter"); openRightPanel("pageSemantics"); }
              }}
              onOpenInlineLink={openInlineLink}
              onOpenPageSetup={() => setPageSetupOpen(true)}
              onToggleFind={() => (findOpen ? closeFind() : setFindOpen(true))}
              onOpenWordStats={() => setWordStatsOpen(true)}
              onOpenPrintPreview={() => setPreview({ id, printOnOpen: false })}
              onPrintPdf={() => void exportDocument("print")}
              onExportFormat={(format) => void exportDocument(format)}
              onLayoutModeChange={changeLayoutMode}
              onToggleMarkdown={toggleMarkdownEnabled}
              onStartPresentation={() => setPresentationOpen(true)}
              onToggleFocusMode={toggleFocusMode}
              onToolbarModeChange={changeToolbarMode}
              onShowShortcuts={() => setShortcutsOpen(true)}
            />
          )}
          rightSlot={<ToolbarModeMenu mode={toolbarMode} onChange={changeToolbarMode} />}
          onOpenInlineLink={openInlineLink}
          onToggleReferences={() => toggleRightPanel("references")}
          referencesOpen={referencesOpen}
          onTogglePageSemantics={() => {
            if (pageSemanticsOpen) closeRightPanel("pageSemantics");
            else { setPageSemanticsTab("headerFooter"); openRightPanel("pageSemantics"); }
          }}
          pageSemanticsOpen={pageSemanticsOpen}
          onToggleFind={() => (findOpen ? closeFind() : setFindOpen(true))}
          findOpen={findOpen}
          activeKind={activeBlock?.kind ?? { type: "paragraph" }}
          lineHeight={activeBlock?.presentation.lineHeight}
          actionContext={actionContext}
          formatPainterActive={formatPainterActive}
          insertEnabled={!session.state.editingLocked && insertTarget !== null}
          onInsertCode={insertCodeBlock}
          onInsertQuote={insertQuoteBlock}
          onInsertCallout={insertCalloutBlock}
          onInsertTodo={insertTodoBlock}
          onInsertDivider={insertDivider}
          onInsertPageBreak={insertPageBreak}
          onInsertFormula={insertFormulaBlock}
          onInsertToc={insertTocBlock}
          onInsertCountdown={insertCountdownBlock}
          onInsertTemplate={insertTemplateBlock}
          onOpenSymbolPicker={() => setSymbolModalOpen(true)}
          onInsertImage={insertImageFile}
          onInsertAttachment={insertAttachment}
          onInlineAttrs={toolbarAttrs}
          onCaptureInlineAttrs={captureToolbarAttrs}
          onBlockPresentation={(attrs) => session.formatParagraphs(selectedParagraphs(), { type: "presentation", patch: normalizeParagraphPresentationPatch(attrs) })}
          onHistory={toggleHistory}
          historyOpen={historyOpen}
          onExport={() => void exportDocument()}
          exportDisabled={exporting || (session.state.editingLocked && !preventDirectEdits)}
          onPageSetupOpenChange={setPageSetupOpen}
          pageSetupOpen={pageSetupOpen}
          pageSetupPanel={pageSetupPanel}
          onSave={() => void session.save()}
          saveDisabled={!session.state.dirty || session.state.saving}
          toolbarSelection={trackChangesMode ? formatSelection ?? EMPTY_TOOLBAR_SELECTION : toolbarSelection}
          activePresentation={{
            namedStyle: activeBlock?.presentation.namedStyle?.name,
            align: activeBlock?.presentation.align ?? "left",
            wordBreak: !!activeBlock?.presentation.wordBreak,
            // Headings must not wear a list marker; reflect that in the toolbar
            // active state even if a stale snapshot still carries both.
            list: activeBlock?.kind.type === "heading" ? null : activeBlock?.presentation.list?.kind ?? null,
          }}
        />
      ) : toolbarMode === "pro" ? (
        <DocumentRibbon
          pluginHost={{
            artifactId: id,
            revision: session.state.revision,
            anchor: insertTarget?.id ?? null,
            read: () => {
              const model = session.readDocumentModel();
              return model ? documentText(model) : "";
            },
            insert: async (output, anchor) => {
              if (activeArtifactId.current !== id || session.state.editingLocked || trackChangesMode || restricted) return false;
              const location = session.projection.findLocation(anchor);
              if (!location) return false;
              if (output instanceof File) {
                const created = output.type.startsWith("audio/")
                  ? await session.insertAttachmentAfter(anchor, output)
                  : await session.insertPastedImage(anchor, output, "after");
                if (created && activeArtifactId.current === id) session.setActiveBlock(created);
                return Boolean(created);
              }
              return session.insertCommandBatch(draftCommands(output, { ...location, parentId: location.parentId ?? null }));
            },
          }}
          colors={documentColors}
          activeKind={activeBlock?.kind ?? { type: "paragraph" }}
          actionContext={actionContext}
          formatPainterActive={formatPainterActive}
          insertEnabled={!session.state.editingLocked && insertTarget !== null}
          toolbarSelection={trackChangesMode ? formatSelection ?? EMPTY_TOOLBAR_SELECTION : toolbarSelection}
          activePresentation={{
            namedStyle: activeBlock?.presentation.namedStyle?.name,
            align: activeBlock?.presentation.align ?? "left",
            list: activeBlock?.kind.type === "heading" ? null : activeBlock?.presentation.list?.kind ?? null,
          }}
          lineHeight={activeBlock?.presentation.lineHeight}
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
          pageSetup={{ ...DEFAULT_PAGE_SETUP, ...pageSetup }}
          pageSetupPanel={pageSetupPanel}
          onPageSetupChange={updatePageSetup}
          onInlineAttrs={toolbarAttrs}
          onCaptureInlineAttrs={captureToolbarAttrs}
          onOpenFontSettings={openRibbonFontSettings}
          onPhonetic={phonetic.open}
          onTransformCase={handleTransformCase}
          onCaptureAdjustment={captureAdjustment}
          onFullDocAdjust={handleFullDocAdjust}
          currentList={activeBlock?.presentation.list ?? null}
          previousNumbering={() => previousNumbering(session.readDocumentModel(), selectedParagraphs()[0] ?? activeBlock?.id)}
          captureParagraphAction={captureParagraphAction}
          stylesPaneOpen={stylesPaneOpen}
          onToggleStylesPane={() => toggleRightPanel("styles")}
          translateOpen={translateOpen}
          onToggleTranslate={() => toggleRightPanel("translate")}
          onGenerateLongImage={() => void handleGenerateLongImage()}
          onInsertCode={insertCodeBlock}
          onInsertQuote={insertQuoteBlock}
          onInsertCallout={insertCalloutBlock}
          onInsertTodo={insertTodoBlock}
          onInsertDivider={insertDivider}
          onInsertPageBreak={insertPageBreak}
          onInsertSectionBreak={type => {
            if (!insertTarget) return;
            const id = session.insertSectionBreakAfter(insertTarget.id, type);
            if (id) requestAnimationFrame(() => focusBlock(id));
          }}
          onInsertFormula={insertFormulaBlock}
          onInsertToc={insertTocBlock}
          onUpdateToc={handleUpdateToc}
          onConfigureToc={() => setConfigureToc(true)}
          onInsertCountdown={insertCountdownBlock}
          onInsertSignature={insertSignatureBlock}
          onInsertDocControl={insertDocControlBlock}
          onInsertShape={insertShapeBlock}
          onInsertTextbox={insertTextbox}
          onInsertCloudFile={() => {
            if (insertTarget) setCloudAnchor({ artifactId: id, blockId: insertTarget.id, revision: session.state.revision });
          }}
          onInsertOnlineDocument={() => {
            if (insertTarget) setOnlineAnchor({ blockId: insertTarget.id, revision: session.state.revision });
          }}
          onInsertWebEmbed={insertWebEmbed}
          onOpenLinkedDiagram={openLinkedDiagram}
          onInsertTemplate={insertTemplateBlock}
          onInsertSymbol={insertSymbolText}
          onOpenSymbolPicker={() => setSymbolModalOpen(true)}
          onInsertImage={insertImageFile}
          onInsertAttachment={insertAttachment}
          onOpenInlineLink={openInlineLink}
          onInsertQuickNote={insertQuickNote}
          onNavigateNote={handleNavigateNote}
          hasToc={hasToc}
          onWatchReviews={setWatchReviews}
          canNavigateReview={reviewTargetId === id}
          paginated={paginated}
          onToggleToc={() => setTocOpen((open) => !open)}
          tocOpen={tocOpen}
          onToggleReferences={(focusKind) => {
            if (focusKind) {
              if (referencesOpen && referenceFocus?.kind === focusKind) {
                closeRightPanel("references");
              } else {
                setReferenceFocus({ kind: focusKind });
                openRightPanel("references");
              }
            } else {
              toggleRightPanel("references");
            }
          }}
          referencesOpen={referencesOpen}
          onTogglePageSemantics={(tab = "headerFooter", field) => {
            setBandFocus(field ? { field } : undefined);
            if (!field && pageSemanticsOpen && pageSemanticsTab === tab) closeRightPanel("pageSemantics");
            else { setPageSemanticsTab(tab); openRightPanel("pageSemantics"); }
          }}
          pageSemanticsOpen={pageSemanticsOpen}
          onToggleReview={() => toggleRightPanel("review")}
          onOpenReview={() => openRightPanel("review")}
          onNavigateReview={(direction) => {
            setMarkupViewMode(null);
            openRightPanel("review");
            setReviewNavRequest((prev) => ({ seq: (prev?.seq ?? 0) + 1, direction }));
          }}
          onNewComment={handleNewComment}
          reviewOpen={reviewOpen}
          trackChangesMode={trackChangesMode}
          onSuggestFormat={canSuggestFormat ? attribute => reviewFormats.current?.suggest(attribute) : undefined}
          onToggleTrackChanges={toggleTrackChanges}
          markupViewMode={markupViewMode}
          onMarkupViewModeChange={setMarkupViewMode}
          proofreadOpen={proofreadOpen}
          proofreadIssueCount={proofreadIssues.length}
          onToggleProofread={() => toggleRightPanel("proofread")}
          onOpenProofread={() => openRightPanel("proofread")}
          readOnlyGuard={restricted && !forcedTracking}
          protectionLabel={protectionLabel}
          onToggleReadOnlyGuard={manageProtection}
          rulerVisible={rulerVisible}
          onToggleRuler={toggleRulerVisible}
          sheetColumns={sheetColumns}
          onSpanColumns={!session.state.editingLocked && !preventDirectEdits && activeBlock && ["image","table"].includes(activeBlock.kind.type) ? () => {
            const model = session.readDocumentModel();
            if (!model || session.state.editingLocked || preventDirectEdits) return;
            const commands = spanColumnCommands(model, activeBlock.id, () => "section-" + crypto.randomUUID());
            if (!commands.length) setOutputNotice("请选择多栏正文中未设置分栏符的顶层图片或表格。");
            else if (session.insertCommandBatch(commands)) setOutputNotice("已将所选图表设为通栏，可撤销或在本节分栏设置中调整。");
          } : undefined}
          onSheetColumnsChange={(cols) => {
            if (updateAppearance({ columns: cols })) setOutputNotice(`已设置分栏为${typeof cols === "string" ? COLUMN_OPTIONS[cols] : "自定义"}`);
          }}
          watermarkEnabled={watermark.enabled}
          onOpenWatermark={() => setWatermarkOpen(true)}
          pageShading={pageShading}
          onPageShadingChange={setPageShading}
          batchImagesPending={restoring || session.state.loading || (session.state.editingLocked && !preventDirectEdits)}
          onBatchImages={setImageBatch}
          onPdfToOffice={setOfficeFormat}
          onExportOfd={() => void exportDocument("ofd")}
          onOpenOcr={() => setOcrOpen(true)}
          decoration={decoration}
          decorationOpen={rightPanel === "decoration"}
          onToggleDecoration={() => toggleRightPanel("decoration")}
          onOpenPreferences={() => setPrefsOpen(true)}
          onOpenShortcuts={() => setShortcutsOpen(true)}
          onOpenInfo={() => setInfoOpen(true)}
          onInsertOfficialTemplate={handleInsertOfficialTemplate}
          onInsertOfficialLetterhead={handleInsertOfficialLetterhead}
          onInsertOfficialDivider={handleInsertOfficialDivider}
          onInsertOfficialAgency={handleInsertOfficialAgency}
          onInsertOfficialColophon={handleInsertOfficialColophon}
          onApplyGb9704={handleApplyGb9704}
          onToggleFind={() => findOpen ? closeFind() : setFindOpen(true)}
          findOpen={findOpen}
          onToggleHistory={toggleHistory}
          onOpenHistory={openHistory}
          onOpenPreview={() => setPreview({ id, printOnOpen: false })}
          onPrintPdf={() => void exportDocument("print")}
          onExportFormat={(format) => void exportDocument(format)}
          onOpenWordStats={() => setWordStatsOpen(true)}
          layoutMode={layoutMode}
          onLayoutModeChange={changeLayoutMode}
          zoom={zoom}
          onZoomChange={setZoom}
          markdownEnabled={markdownEnabled}
          onToggleMarkdown={toggleMarkdownEnabled}
          theme={theme}
          onSelectTheme={setTheme}
          onToggleTheme={toggleTheme}
          isDarkTheme={theme === "office-dark"}
          onStartPresentation={() => setPresentationOpen(true)}
          focusMode={focusMode}
          onToggleFocusMode={toggleFocusMode}
          toolbarMode={toolbarMode}
          onToolbarModeChange={changeToolbarMode}
          onSave={() => void session.save()}
          saveDisabled={!session.state.dirty || session.state.saving}
        />
      ) : (
        <div className="editor__toolbar-restore-bar">
          <button
            type="button"
            className="editor__toolbar-restore-btn"
            onClick={() => changeToolbarMode("pro")}
            aria-label="展开工具栏"
          >
            展开工具栏 ▾
          </button>
        </div>
      )}

      {contextParagraph && <ParagraphSettingsDialog open value={contextParagraph.value} characterPt={contextParagraph.characterPt}
        defaultTabStopTwips={contextParagraph.defaultTabStopTwips} mixedTabs={contextParagraph.mixedTabs}
        onClose={() => { restoreMenuSelection(contextParagraph.selection); setContextParagraph(null); }}
        onApply={(_, changed, defaultTabStopTwips) => {
          if (JSON.stringify(session.readDocumentModel()) !== contextParagraph.model) {
            session.reportError("正文已变化，请重新选择段落后设置格式。"); return;
          }
          session.formatParagraphs(contextParagraph.ids, { type: "presentation", defaultTabStopTwips, patch: normalizeParagraphPresentationPatch(changed) });
        }} />}
      {linkDialog && (
        <InlineLinkDialog
          initial={linkDialog.initial}
          showTextInput={linkDialog.showTextInput}
          bookmarks={referenceModel?.references.bookmarks ?? []}
          onClose={() => setLinkDialog(null)}
          onApply={(link, displayText) => {
            linkDialog.apply(link, displayText);
            setLinkDialog(null);
          }}
        />
      )}
      {cloudAnchor?.artifactId === id && (
        <CloudFileDialog id={id} close={() => setCloudAnchor(null)}
          insert={async (choice, signal) => {
            if (restricted || revisionRef.current !== cloudAnchor.revision || !session.projection.getBlock(cloudAnchor.blockId)) {
              throw new Error("正文或编辑权限已变化，请关闭后重新选择插入位置。");
            }
            const next = choice.kind === "link"
              ? session.insertLinkAfter(cloudAnchor.blockId, choice.address, choice.label)
              : await session.insertCloudFilesAfter(cloudAnchor.blockId, cloudAnchor.revision, choice.files, signal);
            if (!next) throw new Error("插入未完成，请检查编辑权限和同步状态。");
            if (!signal.aborted) session.setActiveBlock(next);
          }} />
      )}
      {diagramAnchor && diagramAnchor.artifactId === id && (
        <DiagramDialog kind={diagramAnchor.kind} close={() => setDiagramAnchor(null)} valid={canInsertDiagram}
          insert={(href, label) => {
            if (!canInsertDiagram()) return false;
            const next = session.insertLinkAfter(diagramAnchor.blockId, href, label);
            if (next) session.setActiveBlock(next);
            return !!next;
          }} />
      )}
      {onlineAnchor && (
        <OnlineDocumentDialog id={id} close={() => setOnlineAnchor(null)}
          insert={(address, text) => {
            if (revisionRef.current !== onlineAnchor.revision || !session.projection.getBlock(onlineAnchor.blockId)) {
              return "正文已发生变化，请重新选择插入位置。";
            }
            const next = session.insertLinkAfter(onlineAnchor.blockId, address, text);
            if (!next) return "插入未完成，请检查编辑权限和同步状态。";
            session.setActiveBlock(next);
            return null;
          }} />
      )}
      {linkBlockDialog && (
        <LinkBlockDialog
          dialogTitle={linkBlockDialog.dialogTitle}
          initialUrl={linkBlockDialog.initialUrl}
          initialLabel={linkBlockDialog.initialLabel}
          showLabelInput={linkBlockDialog.showLabelInput}
          urlPlaceholder={linkBlockDialog.urlPlaceholder}
          presets={linkBlockDialog.presets}
          onClose={() => setLinkBlockDialog(null)}
          onApply={(url, label) => {
            if (linkBlockDialog.mode === "edit") {
              session.setLinkTarget(linkBlockDialog.targetId, url);
            } else if (linkBlockDialog.mode === "convert") {
              session.convertToLink(linkBlockDialog.targetId, url);
            } else {
              const nextId = session.insertLinkAfter(linkBlockDialog.targetId, url, label || url);
              if (nextId) {
                session.setActiveBlock(nextId);
                setOutputNotice(`已插入「${label || url}」`);
              }
            }
            setLinkBlockDialog(null);
          }}
        />
      )}
      {phonetic.dialog}
      {contextFont && <FontSettingsDialog value={contextFont.value} recent={documentColors.recent.underlineColor}
        onClose={() => { restoreMenuSelection(contextFont.selection); setContextFont(null); }}
        onApply={(patch) => {
          if (JSON.stringify(session.readDocumentModel()) !== contextFont.model) {
            session.reportError("正文已变化，请重新选择文字后设置字体。"); setContextFont(null); return;
          }
          restoreMenuSelection(contextFont.selection);
          if (typeof patch.underlineColor === "string" && patch.underline !== false)
            documentColors.remember("underlineColor", patch.underlineColor);
          if (Object.keys(patch).length > 0) {
            const ranges = contextFont.selection.wholeDocument
              ? documentTextRanges(session.readDocumentModel()!) : contextFont.selection.ranges;
            session.setInlineAttrs(patch, ranges.length ? ranges : undefined);
          }
          setContextFont(null);
        }} />}

      <FloatingNoticeStack aboveStatusBar={!session.state.conflicts && !!(session.state.error || session.state.recoveryWarning)}>
        {showImportReport && importWarnings && importWarnings.length > 0 && (
          <FloatingNoticeCard
            as="aside"
            tone="warning"
            ariaLabel="DOCX 导入报告"
            title="导入时有格式差异"
            onClose={() => setShowImportReport(false)}
            actions={
              <>
                <a href={`/api/artifacts/${encodeURIComponent(id)}/source`} download>下载原始文件</a>
                <button type="button" className="oo-notify-btn--primary" onClick={() => setShowImportReport(false)}>关闭报告</button>
              </>
            }
          >
            <ul className="oo-notify-card__list">
              {importWarnings.map((warning, index) => <li key={index}>{warning}</li>)}
            </ul>
          </FloatingNoticeCard>
        )}
        {outputNotice && (
          <FloatingToast tone="info" role="status" onClose={() => setOutputNotice(null)}>
            {outputNotice}
          </FloatingToast>
        )}
        {titleSaveError && (
          <FloatingToast tone="danger" role="alert" onClose={() => setTitleSaveError(null)}>
            {titleSaveError}
          </FloatingToast>
        )}
        {titleConflict !== null && (
          <FloatingNoticeCard
            as="section"
            tone="warning"
            role="region"
            ariaLabel="标题冲突"
            title="标题存在并发修改"
            actions={
              <>
                <button
                  type="button"
                  className="oo-notify-btn--primary"
                  onClick={() => {
                    titleCommit.current.persisted = titleConflict;
                    try { titleDraftStore.current?.write({ title: titleCommit.current.draft, baseline: titleConflict }); } catch { /* Existing draft remains visible. */ }
                    setTitleConflict(null); setTitleSaveError("已保留本地标题，请点击重试保存标题确认提交。");
                  }}
                >
                  保留本地标题
                </button>
                <button
                  type="button"
                  onClick={() => {
                    titleCommit.current.persisted = titleConflict; titleCommit.current.draft = titleConflict; setDocTitle(titleConflict);
                    try { titleDraftStore.current?.clear(); } catch { /* Never hide a storage failure. */ }
                    setTitleConflict(null); setTitleSaveError(null);
                  }}
                >
                  采用远端标题
                </button>
              </>
            }
          >
            <p>我的标题：{docTitle}</p>
            <p>远端标题：{titleConflict}</p>
          </FloatingNoticeCard>
        )}
        {session.state.error && !session.state.conflicts && (
          <FloatingToast tone="danger" role="alert">
            {session.state.error}
          </FloatingToast>
        )}
        {session.state.recoveryWarning && (
          <FloatingToast tone="warning" role="status">
            {session.state.recoveryWarning}
          </FloatingToast>
        )}
        {session.state.conflicts && (
          <FloatingNoticeCard
            as="section"
            tone="danger"
            role="region"
            ariaLabel="保存冲突"
            title="保存冲突"
          >
            <p>{session.state.conflicts[0]?.paragraph !== undefined
              ? "多处文字同时修改，可逐段选择要保留的版本。其他段落会继续保存。"
              : "相同内容已被其他编辑者修改。你的本地更改已保留，选择后再继续编辑。采用远端版本会放弃冲突内容及依赖它的新内容，其余本地更改会继续保存。"}</p>
            {session.state.error && session.state.error !== conflictMessage && <p role="alert">{session.state.error}</p>}
            <ConflictReview
              items={session.state.conflicts}
              saving={session.state.saving}
              independent={session.state.conflicts[0]?.paragraph !== undefined}
              onResolve={session.resolveConflict}
              documentDraft={<button type="button" onClick={session.downloadLocalDraft}>下载本地草稿</button>}
              describe={({ targetId, paragraph, localText, remoteText }, index) => ({
                target: targetId,
                label: paragraph ? `第 ${paragraph} 段` : `冲突内容 ${index + 1}`,
                local: localText || "（空白）",
                remote: remoteText || "（空白）",
              })}
            />
          </FloatingNoticeCard>
        )}
      </FloatingNoticeStack>

      <div className="editor__workspace">
        {!tocOpen && !focusMode && (
          <button
            type="button"
            className="editor__outline-tab"
            onClick={() => setTocOpen(true)}
            aria-label="目录"
            title="显示文档大纲"
          >
            <span>大</span>
            <span>纲</span>
          </button>
        )}
        {tocOpen && !focusMode && <DocumentToc session={session} revision={session.state.revision} onClose={() => setTocOpen(false)} />}
        {findOpen && <DocumentFindBar session={session} revision={session.state.revision} onClose={closeFind} />}
        <main
          ref={surfaceRef}
          className="editor__surface editor__surface--blocks"
          data-smart-invert={decoration.inverted || undefined}
          data-doc-background={decoration.background === "default" ? undefined : decoration.background}
          style={decoration.style}
          data-paint-format={formatPainter ? (formatPainter.repeat ? "repeat" : "once") : undefined}
          onPointerDownCapture={(event) => {
            if (event.button === 0) {
              selectingText.current = true;
              setFloatingToolbarPos(null);
            }
            paragraphDrag.start(event);
          }}
          onPointerMoveCapture={paragraphDrag.move}
          onMouseMoveCapture={paragraphDrag.preventNativeDrag}
          onMouseDownCapture={paragraphDrag.keepContextSelection}
          onPointerCancel={paragraphDrag.cancel}
          onDragStartCapture={paragraphDrag.cancel}
          onPointerUp={(event) => {
            const drag = paragraphDrag.finish(event);
            if (drag === null || !formatPainter || event.button !== 0 || session.state.editingLocked) return;
            if (!(event.target instanceof Element) || !event.target.closest('.block-row__content[contenteditable="true"], [data-table-cell-id]')) return;
            const model = drag && session.readDocumentModel();
            const target = drag && model ? mixedInlineRanges(model, drag) : logicalRanges();
            const applied = applyToolbarFormat(session, target, formatPainter, event.target);
            if (applied && !formatPainter.repeat) setFormatPainter(null);
          }}
        >
          <DocumentClipboardContext.Provider value={{ isSelected: () => interaction.getSnapshot().kind === "document", copy: () => copyWholeDocument(false), cut: () => copyWholeDocument(true), paste: pasteWholeDocument, clearFormat: actionContext.onClearFormat }}>
            <DocumentContextMenuContext.Provider value={{
              paragraph: openContextParagraph,
              font: openContextFont,
              review: openContextReview,
              link: selection => { restoreMenuSelection(selection); openInlineLink(); },
              openLinkBlock: (blockId) => {
                const target = session.projection.getBlock(blockId);
                if (!target) return;
                const isLink = target.kind.type === "link";
                const currentUrl = target.data.type === "link" ? target.data.data.url : "";
                const canConvertEmpty = !isLink && target.content !== null && !target.content.text.trim();
                setLinkBlockDialog({
                  targetId: target.id,
                  mode: isLink ? "edit" : canConvertEmpty ? "convert" : "insert",
                  dialogTitle: isLink ? "编辑链接块" : "插入链接块",
                  initialUrl: currentUrl || "https://",
                  initialLabel: isLink ? (target.content?.text ?? "") : "",
                  showLabelInput: !isLink && !canConvertEmpty,
                });
              },
              references: (selection, kind) => { setReferenceFocus(kind ? { kind } : null); session.setActiveBlock(selection.blockId); openRightPanel("references"); },
            }}>
              {paginated && rulerVisible && !focusMode && (() => {
                const fallbackRootId = session.readDocumentModel()?.root[0] ?? null;
                const rulerBlock = activeBlock ?? (fallbackRootId ? session.projection.getBlock(fallbackRootId) : null);
                const effectivePageSetup = { ...DEFAULT_PAGE_SETUP, ...pageSetup };
                return (
                  <DocumentHorizontalRuler
                    pageSetup={effectivePageSetup}
                    layoutMode={layoutMode}
                    zoom={zoom}
                    containerRef={surfaceRef}
                    canEdit={!session.state.editingLocked && !readOnlyGuard}
                    tabStops={rulerBlock?.presentation.tabStops}
                    defaultTabStopTwips={session.snapshot?.artifact.payload.kind === "document" ? session.snapshot.artifact.payload.data.pageSemantics.defaultTabStopTwips : undefined}
                    captureTabChange={rulerBlock?.content && rulerBlock.kind.type !== "code" ? captureParagraphAction : undefined}
                    layoutKey={`${layoutMode}:${zoom}:${tocOpen}:${rightPanel ?? "none"}:${JSON.stringify(sheetColumns)}:${rulerBlock?.id ?? ""}:${pageSetup?.width ?? ""}:${pageSetup?.height ?? ""}:${pageSetup?.marginLeft ?? ""}:${pageSetup?.marginRight ?? ""}`}
                    indent={{
                      indentStart: rulerBlock?.presentation.indentStart ?? 0,
                      indentEnd: rulerBlock?.presentation.indentEnd ?? 0,
                      firstLineIndent: rulerBlock?.presentation.firstLineIndent ?? 0,
                      hangingIndent: rulerBlock?.presentation.hangingIndent ?? 0,
                    }}
                    onChangeIndent={(patch) => {
                      const ids = selectedParagraphs();
                      session.formatParagraphs(ids.length ? ids : rulerBlock ? [rulerBlock.id] : [], { type: "presentation", patch });
                    }}
                    onChangeMargins={updatePageSetup}
                  />
                );
              })()}
              <InlineReviewContext.Provider value={trackChangesMode && (!restricted || forcedTracking) && !session.state.dirty
                && inlineReview?.artifactId === id && inlineReview.revision === session.state.revision ? inlineReview : null}>
              <TocItemsContext.Provider value={readToc}>
              <BlockEditor
                session={session}
                interaction={interaction}
                markdownEnabled={markdownEnabled}
                layoutMode={layoutMode}
                paginated={paginated}
                zoom={zoom}
                readOnlyGuard={preventDirectEdits}
              />
              </TocItemsContext.Provider>
              </InlineReviewContext.Provider>
            </DocumentContextMenuContext.Provider>
          </DocumentClipboardContext.Provider>
        </main>
        {rightPanel === "decoration" && !focusMode && (
          <DecorationPanel value={decoration} onClose={() => closeRightPanel("decoration")} />
        )}
        {stylesPaneOpen && !focusMode && (
          <DocumentStylesPane
            disabled={preventDirectEdits || session.state.editingLocked || !activeBlock}
            activeKindKey={paragraphStyleKey(activeBlock?.kind ?? { type: "paragraph" }, activeBlock?.presentation.namedStyle?.name)}
            onSelectKind={applyKind}
            onUnifyBody={() => applyPaneStyle("unify")}
            onClearAllFormat={() => applyPaneStyle("clear")}
            onClose={() => closeRightPanel("styles")}
          />
        )}
        {translateOpen && !focusMode && (
          <DocumentTranslateDrawer
            initialText={getTranslateSelectionText()}
            onReadCurrentText={getTranslateSelectionText}
            onInsertBelow={(translated) => {
              if (!insertTarget) return;
              session.insertAfter(insertTarget.id, { type: "paragraph" }, {}, { text: translated, runs: [] });
              setOutputNotice("已在下方插入翻译结果");
            }}
            onReplaceActive={(translated) => {
              const target = activeBlock?.content ? activeBlock : insertTarget;
              if (!target?.content) return;
              session.insertCommandBatch([{ type: "replaceBlockText", blockId: target.id, content: { text: translated, runs: [] } }]);
              setOutputNotice("已使用译文替换当前段落");
            }}
            onTranslateDocument={handleTranslateDocument}
            onTranslateCopy={role === "owner" && !session.state.editingLocked ? translateCopy : undefined}
            onClose={() => closeRightPanel("translate")}
          />
        )}
        {proofreadOpen && !focusMode && (
          <DocumentProofreadDrawer
            issues={proofreadIssues}
            onLocate={(blockId) => {
              session.setActiveBlock(blockId);
              requestAnimationFrame(() => document.querySelector(`[data-block-id="${CSS.escape(blockId)}"]`)?.scrollIntoView({ block: "center" }));
            }}
            onFixOne={(issue) => handleFixProofread([issue])}
            onFixAll={() => handleFixProofread(proofreadIssues)}
            onClose={() => closeRightPanel("proofread")}
          />
        )}
        {pageSemanticsOpen && !focusMode && (
          <DocumentPageSemantics
            session={session}
            revision={session.state.revision}
            initialTab={pageSemanticsTab}
            bandFocus={pageSemanticsTab === "headerFooter" ? bandFocus : undefined}
            noteTarget={pageSemanticsTab === "notes" ? noteTarget : null}
            onClose={() => closeRightPanel("pageSemantics")}
          />
        )}
        {referencesOpen && !focusMode && <DocumentReferencesPanel focus={referenceFocus} session={session} onClose={() => closeRightPanel("references")} />}
        <DocumentReviewPanel
          key={id}
          watchNavigation={watchReviews && !focusMode && toolbarMode === "pro"}
          onNavigationTarget={setReviewTargetId}
          open={reviewOpen && !focusMode}
          previewMode={markupViewMode}
          onPreviewMode={setMarkupViewMode}
          onRecover={showRecoveredReview}
          artifactId={id}
          session={session}
          selectionAnchor={reviewAnchor}
          suggesting={trackChangesMode && (!restricted || forcedTracking) && !restoring && !presentationOpen}
          directoryOwner={role === "owner"}
          bodyMentions={!restricted && !trackChangesMode && !restoring && !presentationOpen}
          commentsOnly={policy?.mode === "commentsOnly"}
          decisionsLocked={forcedTracking || policy?.mode === "commentsOnly"}
          formatActions={reviewFormats}
          onFormatAvailable={updateFormatSelection}
          onInlineReview={setInlineReview}
          directRouter={directReview}
          onDirectSelection={setReviewAnchor}
          captureDirectSelection={captureReviewSelection}
          navigateRequest={reviewNavRequest}
          onNavigateNotice={setOutputNotice}
          onClose={() => closeRightPanel("review")}
        />
      </div>

      {focusMode && (
        <button type="button" className="editor__focus-exit" onClick={() => setFocusMode(false)}>
          退出专注模式 (Esc)
        </button>
      )}

      <SelectionFloatingToolbar
        position={floatingToolbarPos}
        selection={toolbarSelection}
        onBold={actionContext.onBold}
        onItalic={actionContext.onItalic}
        onUnderline={actionContext.onUnderline}
        captureUnderline={captureInlineAttrs}
        onFontSizeAdjust={actionContext.onFontSizeAdjust}
        onStrike={actionContext.onStrike}
        onTextColor={(color) => session.setInlineAttrs({ color }, logicalRanges())}
        onHighlight={(highlight) => session.setInlineAttrs({ highlight }, logicalRanges())}
        onLink={openInlineLink}
        onComment={() => {
          const anchor = captureReviewSelection();
          if (anchor) { setReviewAnchor(anchor); openRightPanel("review"); }
          else session.reportError("请先选择连续正文段落或单元格文字。");
        }}
        onClearFormat={actionContext.onClearFormat}
      />

      <EditorStatusBar
        loading={session.state.loading}
        blockCount={session.state.blockCount}
        revision={session.state.revision}
        stats={documentStats}
        tocOpen={tocOpen}
        onToggleToc={() => setTocOpen((open) => !open)}
        layoutMode={viewLayout}
        onLayoutModeChange={changeLayoutMode}
        onOpenPrintPreview={() => setPreview({ id, printOnOpen: false })}
        markdownEnabled={markdownEnabled}
        onToggleMarkdown={toggleMarkdownEnabled}
        onStartPresentation={() => setPresentationOpen(true)}
        focusMode={focusMode}
        onToggleFocusMode={toggleFocusMode}
        zoom={zoom}
        onZoomChange={setZoom}
        selectedStats={selectedStats}
        wordStatsOpen={wordStatsOpen}
        onWordStatsOpenChange={setWordStatsOpen}
      />

      {cleanup && (
        <CleanupDialog
          stale={cleanupStale}
          title={cleanup.title}
          action={cleanup.action}
          quantity={cleanup.quantity}
          scoped={cleanup.scoped}
          canKeepTail={!!cleanup.tail}
          onCancel={() => setCleanup(null)}
          onConfirm={keepTail => {
            setCleanup(null);
            if (cleanupStale) return;
            // Fonts and media can repaginate the same revision while the dialog is open.
            if (cleanup.pages) {
              const current = editablePageGroups(editorRoot.current);
              if (!paginated || !samePageGroups(cleanup.pages, current)) {
                setOutputNotice("分页已变化，请重新检查空白页");
                return;
              }
            }
            const keep = new Set(keepTail ? cleanup.tail : []);
            const commands = cleanup.commands.filter(c => c.type !== "deleteBlock" || !keep.has(c.blockId));
            if (session.insertCommandBatch(commands)) setOutputNotice(keep.size ? "已清理空白页并保留一张空白尾页" : cleanup.summary);
          }}
        />
      )}
      <DocumentInfoDialog
        open={infoOpen}
        id={id}
        title={docTitle}
        revision={session.state.revision}
        pageSetup={{ ...DEFAULT_PAGE_SETUP, ...pageSetup }}
        stats={documentStats}
        onClose={() => setInfoOpen(false)}
      />
      {configureToc && insertTarget && <DocumentTocDialog key={id} session={session}
        insertAfter={insertTarget.id} locked={preventDirectEdits || session.state.editingLocked}
        onClose={() => setConfigureToc(false)} />}
      {watermarkOpen && <DocumentWatermarkDialog
        key={id}
        value={watermark}
        onApply={(next) => {
          const { enabled, ...mark } = next;
          if (!updateAppearance({ watermark: enabled ? mark : null })) return;
          setOutputNotice(next.enabled ? `已启用文档水印：「${next.text}」` : "已清除文档水印");
        }}
        onClose={() => setWatermarkOpen(false)}
      />}
      {officeFormat && <PdfOfficeDialog initial={officeFormat} close={()=>setOfficeFormat(undefined)} />}
      {imageBatch && <DocumentImageBatch artifactId={id} title={docTitle} mode={imageBatch}
        session={session} readOnly={preventDirectEdits || session.state.editingLocked}
        close={() => setImageBatch(null)} />}
      <DocumentOcrDialog
        open={ocrOpen}
        onInsertLines={handleInsertOcrLines}
        onClose={() => setOcrOpen(false)}
      />
      {prefsOpen && <DocumentPreferencesDialog
        shadingDisabled={preventDirectEdits || session.state.editingLocked || restoring}
        toolbarMode={toolbarMode}
        layoutMode={layoutMode}
        markdownEnabled={markdownEnabled}
        paginated={paginated}
        rulerVisible={rulerVisible}
        theme={theme}
        isDarkTheme={theme === "office-dark"}
        pageShading={pageShading}
        onToolbarModeChange={changeToolbarMode}
        onLayoutModeChange={changeLayoutMode}
        onToggleMarkdown={toggleMarkdownEnabled}
        onToggleRuler={toggleRulerVisible}
        onThemeChange={setTheme}
        onToggleTheme={toggleTheme}
        onPageShadingChange={setPageShading}
        onClose={() => setPrefsOpen(false)}
      />}
      <ShortcutsDialog open={shortcutsOpen} onClose={() => setShortcutsOpen(false)} />
      {symbolModalOpen && (
        <div className="oo-modal-backdrop" role="presentation" onClick={() => setSymbolModalOpen(false)}>
          <div className="symbol-picker-modal" onClick={(event) => event.stopPropagation()}>
            <SymbolPickerPopover onSelect={insertSymbolText} onClose={() => setSymbolModalOpen(false)} />
          </div>
        </div>
      )}
    </div>
    {presentationOpen && (
      <DocumentPresentationModal
        title={docTitle}
        model={session.readDocumentModel()}
        assetUrl={session.assetUrl}
        onClose={() => setPresentationOpen(false)}
      />
    )}
    {protectionOpen && <DocumentProtectionDialog
      id={id}
      paragraphs={(session.readDocumentModel()?.blocks ?? []).flatMap(b =>
        b.content && (b.kind.type === "paragraph" || b.kind.type === "heading")
          ? [{ id: b.id, label: b.content.text.slice(0,50) || "空段落" }] : [])}
      editableCount={policy?.editableBlocks?.length ?? 0}
      key={policy?.version}
      mode={policy?.mode}
      offline={protection.offline}
      owner={role === "owner"}
      hasPrompt={policy?.mode === "off" && !!session.readDocumentModel()?.blocks.some(promptControl)}
      onClose={() => setProtectionOpen(false)}
      onLocal={() => { setProtectionOpen(false); toggleReadOnly(); }}
      onApply={async (mode, password, grants) => {
        if (!policy || restoring) throw new Error("请等待文档加载完成");
        if (mode !== "off" && !(await session.save())) throw new Error("请先保存更改，再启动保护");
        const expectedRevision = session.readCommittedRevision();
        if (expectedRevision === null) throw new Error("请等待文档加载完成");
        await protection.update({ mode, password, grants, expectedRevision, expectedVersion: policy.version });
        setOutputNotice(mode === "off" ? "已解除文档保护" : "文档保护已生效");
      }}
    />}
    {preview?.id === id && <DocumentPrintPreview ofdSource={{ id, title: docTitle, auto: preview.ofd }} session={session} printOnOpen={preview.printOnOpen} onClose={() => setPreview(null)} />}</DocumentReferenceView>
  );
}
