import { useAssetSource } from "../hooks/useAssetSource.js";
import { AgentProposalBanner } from "../chrome/AgentProposalBanner.js";
import { OfficeAgentButton } from "../chrome/OfficeAgentButton.js";
import { authFetch, downloadAuthenticatedFile, EditorAccountBadge, useOptionalAuth } from "../auth/index.js";
import { useStudioSession } from "../hooks/useStudioSession.js";
import { buildOfficeAgentContext } from "../runtime/agentContext.js";
import type { StudioConnection } from "../studioBridge.js";
import { SceneReviewButton, SceneReviewPanel, useSlideReviews, slideAddress } from "../reviews/SceneReviews.js";
import { DocumentSharePanel } from "../chrome/DocumentSharePanel.js";
import { useArtifactVisit } from "../hooks/useArtifactVisit.js";
import {
  patchPresentationParagraphRange,
  patchPresentationTextRange,
  presentationRangeStyle,
  commonStyle, stepPresentationSize, type PresentationTextPatch,
} from "./PresentationRichText.js";
import {
  Fragment,
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import { OpenOfficeSdk } from "@open-office/sdk";
import { resolveMultiSelectionControls } from "@open-office/presentation-ui";
import { Popover, ThemeSwitcher, useThemeRuntime } from "@open-office/ui";
import { CheckCircleIcon, ClockIcon, HamburgerIcon, HomeIcon, PlusIcon, RefreshIcon } from "../icons/index.js";
import type { PresentationV5Deck, PresentationV5Node, PresentationV5SlideTransition } from "@open-office/schema";
import {
  tableCellStyleCommand,
  deckPageSpecCommand,
  deckThemeCommand,
  deleteAnimationCommand,
  deleteSlideCommand,
  duplicateSlideCommand,
  moveAnimationCommand,
  moveSlideCommand,
  slideBackgroundCommand,
  slideLayoutCommand,
  slideNotesCommand,
  slideTransitionCommand,
  upsertAnimationCommand,
} from "./commands.js";
import { PresentationCommandBar } from "./PresentationCommandBar.js";
import { PresentationCanvasLayer } from "./PresentationCanvasLayer.js";
import { PresentationThumbnailNavigator } from "./PresentationThumbnails.js";
import { usePresentationPrint } from "./PresentationPrint.js";
import { PlaybackNode, PresentationPlayback } from "./PresentationPlayback.js";
import { PresentationConnectorOverlay } from "./PresentationConnectorOverlay.js";
import { PresentationFooterDialog } from "./PresentationFooterDialog.js";
import {
  PresentationFindReplaceDialog,
  PresentationHistoryDrawer,
  PresentationInfoDialog,
  PresentationShortcutsDialog,
  PresentationSlideSorter,
  PresentationTemplatesDialog,
} from "./PresentationDialogs.js";
import {
  PRESENTATION_THEMES,
  buildApplyThemeCommands,
  buildBatchTransitionCommands,
  buildDeckTemplateCommands,
  buildLayoutSlideCommands,
  buildReplacePresentationCommands,
  buildUnifyFontCommands,
  exportSlideToPng,
  hexToColorRef,
  type DeckTemplateDescriptor,
  type PresentationSearchMatch,
  type PresentationThemePreset,
  type SlideLayoutTemplateId,
} from "./presentationTemplates.js";
import type { TextFormatTarget } from "./PresentationTextEditor.js";
import { colorRefInputValue } from "./presentationInspectorValues.js";
import { nodesWithConnectorPreview, presentationPaintOrder, slideBackgroundCss } from "./presentationGeometry.js";
import { SlideNavigation } from "./SlideNavigation.js";
import { WebLinkDialog, usePresentationLinks } from "./PresentationLinks.js";
import { usePresentationSession } from "./usePresentationSession.js";
import { OfflineSyncPanel } from "../chrome/OfflineSyncPanel.js";
import { FloatingNoticeStack, FloatingToast } from "../chrome/FloatingNotice.js";
import { ArtifactInputDraftProvider, artifactInputDraftKeys } from "../runtime/artifactInputDrafts.js";
export { SlideNode } from "./PresentationStageNodes.js";
import { PresenceOverlay, PresentationSnapGuides, SlideNodeWithUi } from "./PresentationStageOverlays.js";
import {
  MultiNodeToolbar,
  MultiSelectionInspector,
  NodeToolbar,
  SlideToolbar,
  TableToolbar,
} from "./PresentationToolbars.js";
import { DeckInspector, SlideInspector } from "./PresentationDeckInspectors.js";
import { NodeInspector } from "./PresentationNodeInspectors.js";
import { tableAnchorsInSelection, type PresentationTableNode } from "./presentationTableSelection.js";
import {
  createNodeContext,
  presentationNodeUiRegistry as nodeUiRegistry,
} from "./presentationNodeContext.js";
import { usePresentationGestures } from "./usePresentationGestures.js";
import { usePresentationActions } from "./usePresentationActions.js";
import { usePresentationSelection } from "./usePresentationSelection.js";
import { usePresentationLauncher } from "./usePresentationLauncher.js";
import { syncedRevision, useRevisionCopy } from "../hooks/useRevisionCopy.js";
import { api, type ArtifactKind } from "../api.js";

const sdk = new OpenOfficeSdk({ fetcher: authFetch });
export interface PresentationStudioProps {
  studio?: StudioConnection;
  id: string;
  title: string;
  role?: "owner" | "editor";
  onAccessChange?: () => void;
  onBack: () => void;
  onOpenArtifact?: (id: string, title: string, kind: ArtifactKind) => void;
}

/** Projection-first shell: render state never becomes a second Deck model. */
export function PresentationStudio({ studio, id, title, role = "owner", onBack, onOpenArtifact, onAccessChange }: PresentationStudioProps) {
  const auth = useOptionalAuth();
  const [askedStudio, setAskedStudio] = useState(0);
  const { theme, themeLabel, toggleTheme } = useThemeRuntime();
  const darkTheme = theme.includes("dark");

  const {
    selectedNodeId,
    selectedNodeIds,
    tableSelection,
    tableSelectionRef,
    editingNodeId,
    inspectorOpen,
    slideInspectorOpen,
    deckInspectorOpen,
    setSelectedNodeId,
    setSelectedNodeIds,
    setTableSelection,
    setEditingNodeId,
    setInspectorOpen,
    setSlideInspectorOpen,
    setDeckInspectorOpen,
    clearTableSelection,
    clearNodeSelection,
    reconcileSelection,
    selectNodes,
    selectTableCell,
  } = usePresentationSelection();
  const {
    data,
    activeSlideId,
    error,
    saving,
    availableCapabilities: allCapabilities,
    capabilitiesLoaded,
    slideLocks,
    beginEditing,
    setField,
    setGesture,
    thumbnailDirtyIds,
    remotePresence,
    refresh,
    submit,
    submitHistory,
    setError,
    setSaving,
    updatePresenceCursor,
    offlineSession,
    offlineState,
  } = usePresentationSession(id, selectedNodeIds, !!editingNodeId);
  const pageLock = slideLocks.find(lock => lock.slideId === activeSlideId);
  const editTarget = useRef({ activeSlideId, selectedNodeId });
  editTarget.current = { activeSlideId, selectedNodeId };
  const thumbnailLocked = (slideId: string) => slideLocks.some(lock => !lock.mine && lock.slideId === slideId);
  const readOnlyPage = !!pageLock && !pageLock.mine;
  const startTextEdit = useCallback((nodeId: string) => {
    if (!activeSlideId || readOnlyPage) return;
    void beginEditing(activeSlideId).then(granted => {
      const target = editTarget.current;
      if (granted && target.activeSlideId === activeSlideId && target.selectedNodeId === nodeId) {
        setEditingNodeId(nodeId);
      }
    });
  }, [activeSlideId, beginEditing, readOnlyPage, setEditingNodeId]);
  const availableCapabilities = useMemo(() => readOnlyPage
    ? new Set(["presentation.createSlide", "presentation.duplicateSlide", "presentation.history"]
        .filter(type => allCapabilities.has(type)))
    : allCapabilities, [readOnlyPage, allCapabilities]);
  useArtifactVisit(id, !!data);

  // Title editing & Shell state
  const savedTitle = useRef(title);
  const titleQueue = useRef(Promise.resolve());
  const [docTitle, setDocTitle] = useState(title || "未命名演示文稿");
  useEffect(() => {
    if (title) setDocTitle(title);
    savedTitle.current = title;
  }, [title]);
  const [fileMenuOpen, setFileMenuOpen] = useState(false);
  const [notice, setNotice] = useState("");
  useEffect(() => {
    if (!notice) return;
    const t = window.setTimeout(() => setNotice(""), 4000);
    return () => window.clearTimeout(t);
  }, [notice]);

  // View preferences
  const [viewMode, setViewMode] = useState<"normal" | "sorter">("normal");
  const [showRulers, setShowRulers] = useState(false);
  const [showGridlines, setShowGridlines] = useState(false);
  const [showNotesBar, setShowNotesBar] = useState(true);
  const [zoom, setZoom] = useState<number | "fit">("fit");
  const [notesDraft, setNotesDraft] = useState("");

  // Dialogs & Drawers & Context Menus
  const [footerOpen, setFooterOpen] = useState(false);
  const [templatesOpen, setTemplatesOpen] = useState(false);
  const [findOpen, setFindOpen] = useState(false);
  const [infoOpen, setInfoOpen] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);
  const [nameRequest, setNameRequest] = useState(0);
  const [sharing, setSharing] = useState(false);
  const [historyOpen, setHistoryOpen] = useState(false);
  const [historyBusy, setHistoryBusy] = useState(false);
  const [thumbMenu, setThumbMenu] = useState<{ slideId: string; index: number; x: number; y: number } | null>(null);
  const [nodeCtxMenu, setNodeCtxMenu] = useState<{ node: PresentationV5Node; x: number; y: number } | null>(null);

  const fullDeck: PresentationV5Deck | null =
    offlineState.snapshot?.artifact.payload.kind === "presentation"
      ? offlineState.snapshot.artifact.payload.data
      : null;

  const reviews = useSlideReviews(id, data?.revision ?? 0, onAccessChange);
  const printing = usePresentationPrint(id, fullDeck);
  const draftOwnerRestored = useRef<string | null>(null);
  useEffect(() => {
    if (!data || draftOwnerRestored.current === `${id}:${offlineState.ownerId}`) return;
    draftOwnerRestored.current = `${id}:${offlineState.ownerId}`;
    const snapshot = offlineState.snapshot;
    if (snapshot?.artifact.payload.kind !== "presentation") return;
    const keys = artifactInputDraftKeys(id, offlineState.ownerId);
    for (const slide of snapshot.artifact.payload.data.slides) {
      const node = slide.nodes.find((node) => node.kind.type === "text" && keys.includes(`presentation:${node.id}`));
      if (!node) continue;
      void refresh(slide.id);
      setSelectedNodeId(node.id);
      setSelectedNodeIds([node.id]);
      setEditingNodeId(node.id);
      break;
    }
  }, [data, id, offlineState.ownerId, offlineState.snapshot, refresh, setSelectedNodeId, setSelectedNodeIds, setEditingNodeId]);

  const playback = usePresentationLauncher(id);
  const [fittedStageWidth, setFittedStageWidth] = useState(920);
  const stageFrame = useRef<HTMLDivElement>(null);
  const pageSpec = data?.deck.pageSpec;
  const pageAspect = pageSpec && pageSpec.height > 0 ? pageSpec.width / pageSpec.height : 16 / 9;

  const measureFitWidth = useCallback(
    (width: number, height: number) => {
      if (width <= 0) return;
      const byWidth = Math.max(320, width - 56);
      const byHeight = height > 180 ? Math.max(320, (height - 44) * pageAspect) : byWidth;
      setFittedStageWidth(Math.round(Math.min(byWidth, byHeight)));
    },
    [pageAspect],
  );

  useLayoutEffect(() => {
    const target = stageFrame.current;
    if (!target) return undefined;
    measureFitWidth(target.clientWidth, target.clientHeight);
    const observer = new ResizeObserver(([entry]) => {
      if (!entry) return;
      measureFitWidth(entry.contentRect.width, entry.contentRect.height);
    });
    observer.observe(target);
    return () => observer.disconnect();
  }, [viewMode, playback.launch, Boolean(data), measureFitWidth]);

  useEffect(() => {
    const nodes = data?.activeSlide?.nodes ?? [];
    reconcileSelection(nodes);
  }, [data?.activeSlide, reconcileSelection]);

  const openSlide = useCallback((slideId: string) => {
    clearNodeSelection();
    void refresh(slideId).catch((reason: unknown) => setError(message(reason)));
  }, [clearNodeSelection, refresh, setError]);

  const slide = data?.activeSlide ?? null;
  useEffect(() => {
    setNotesDraft(slide?.notes ?? "");
  }, [slide?.notes, slide?.slideId]);

  const activeSlideIndex = slide && data ? data.slides.findIndex((candidate) => candidate.slideId === slide.slideId) : -1;
  const stageWidth = zoom === "fit" ? fittedStageWidth : Math.round(920 * (zoom / 100));
  const stageHeight = pageSpec ? stageWidth * pageSpec.height / pageSpec.width : stageWidth * 9 / 16;
  const scale = pageSpec ? stageWidth / pageSpec.width : 1;
  const renderedNodes = slide?.nodes ?? [];
  const paintNodes = useMemo(() => presentationPaintOrder(renderedNodes), [renderedNodes]);
  const links = usePresentationLinks({
    artifactId: id, revision: data?.revision, slideId: slide?.slideId, nodes: renderedNodes,
    page: pageSpec, submit, select: selectNodes, report: setError,
    currentRevision: () => offlineSession.readState().snapshot?.artifact.revision,
  });

  const selectedNode = useMemo(
    () => renderedNodes.find((node) => node.id === selectedNodeId) ?? null,
    [renderedNodes, selectedNodeId],
  );

  const selectedNodes = useMemo(
    () => renderedNodes.filter((node) => selectedNodeIds.includes(node.id)),
    [renderedNodes, selectedNodeIds],
  );

  const activeTableSelection = useMemo(() => (
    selectedNode?.kind.type === "table" && tableSelection?.nodeId === selectedNode.id
      ? tableSelection
      : null
  ), [selectedNode, tableSelection]);

  const [formatTarget, setFormatTarget] = useState<TextFormatTarget | null>(null);
  const selectedImageUrl = useAssetSource(selectedNode?.kind.type === "image" ? sdk.assetUrl(id, selectedNode.kind.data.originalAssetId ?? selectedNode.kind.data.assetId) : "");
  const textTarget = formatTarget?.id === editingNodeId && editingNodeId === selectedNodeId ? formatTarget : null;
  const reviewPoint = slide ? {
    slideId: slide.slideId, ...(selectedNodes.length === 1 ? { objectId: selectedNodes[0]!.id } : {}),
  } : undefined;
  const editableNode = selectedNodeIds.length === 1 && selectedNode && !selectedNode.locked ? selectedNode : null;
  const cells = editableNode?.kind.type === "table" && activeTableSelection
    ? tableAnchorsInSelection(editableNode as PresentationTableNode, activeTableSelection) : [];
  const fontCells = cells.filter(cell => cell.content.text.length > 0);
  const textBody = editableNode?.kind.type === "text" ? editableNode.kind.data.frame.body : null;
  const activeTextStyle = textTarget?.style ?? commonStyle((textBody ? [textBody] : fontCells.map(cell => cell.content))
    .map(body => presentationRangeStyle(body, 0, [...body.text].length)));
  const editableTable = cells.length > 0 && availableCapabilities.has("presentation.setTableCellStyle");
  const editableShape = editableNode?.kind.type === "shape" && availableCapabilities.has("presentation.setShapeStyle");
  const canFormat = textBody ? (Boolean(textTarget) || Boolean(textBody.text)) && availableCapabilities.has("presentation.setTextContent")
    : fontCells.length > 0 && availableCapabilities.has("presentation.setTableCellContent");
  const paragraphs = textTarget ? (textTarget.paragraph ? [textTarget.paragraph] : [])
    : textBody?.paragraphs ?? fontCells.flatMap(cell => cell.content.paragraphs);
  const listType = paragraphs[0]?.list?.type ?? null;
  const alignment = paragraphs[0]?.alignment;
  const cellStyle = cells[0]?.style;
  const shapeStyle = editableNode?.kind.type === "shape" ? editableNode.kind.data.style : null;
  const fill = shapeStyle?.fill ?? (cells.every(c => JSON.stringify(c.style.fill) === JSON.stringify(cellStyle?.fill)) ? cellStyle?.fill : null);
  const stroke = shapeStyle?.stroke?.color;

  const selectedNodeUi = useMemo(() => {
    if (!slide || !selectedNode || !data) return null;
    return nodeUiRegistry.resolve(createNodeContext({
      artifactId: id,
      revision: data.revision,
      slide,
      node: selectedNode,
      selectedNodeIds,
      mode: editingNodeId === selectedNode.id ? "text" : "node",
      availableCapabilities,
    }));
  }, [availableCapabilities, data, editingNodeId, id, selectedNode, selectedNodeIds, slide]);

  const multiSelectionControls = useMemo(
    () => resolveMultiSelectionControls(availableCapabilities, selectedNodes),
    [availableCapabilities, selectedNodes],
  );
  const layerMoves = useMemo(() => {
    if (!selectedNode || !availableCapabilities.has("presentation.reorderNode")) return {};
    const ids = new Set(selectedNodeIds);
    const siblings = renderedNodes.filter(n => n.parentId === selectedNode.parentId)
      .sort((a, b) => a.orderKey.localeCompare(b.orderKey));
    const selected = siblings.map(n => ids.has(n.id));
    return {
      forward: selected.some((yes, index) => yes && selected[index + 1] === false),
      backward: selected.some((yes, index) => yes && selected[index - 1] === false),
    };
  }, [selectedNode, selectedNodeIds, renderedNodes, availableCapabilities]);
  const hasMultiSelectionSurface = selectedNodeIds.length > 1 && multiSelectionControls.length > 0;

  const {
    preview,
    connectorPreview,
    snapGuides,
    effectiveTransform,
    pointerDown,
    connectorPointerDown,
    pointerMove,
    connectorPointerMove,
    recordPresenceCursor,
    pointerUp,
    connectorPointerUp,
    cancelConnectorPointer,
    stagePointerDown,
    keyboardNudge,
    keyboardNudgeCommit,
    resetPreviews,
  } = usePresentationGestures({
    artifactId: id,
    revision: data?.revision ?? null,
    slide,
    pageSpec,
    scale,
    nodes: renderedNodes,
    selectedNodeIds,
    availableCapabilities,
    submit,
    updatePresenceCursor,
    setSelectedNodeId,
    setSelectedNodeIds,
    selectNodes,
    clearTableSelection,
    setEditingNodeId,
    setInspectorOpen,
    setSlideInspectorOpen,
    setDeckInspectorOpen,
  });

  useEffect(() => {
    const moving = Object.keys(preview).length > 0 || Object.keys(connectorPreview).length > 0;
    setGesture(moving && !readOnlyPage ? activeSlideId : null);
  }, [activeSlideId, connectorPreview, preview, readOnlyPage, setGesture]);
  useEffect(() => resetPreviews(), [data?.activeSlide, resetPreviews]);

  const {
    imageInput,
    submitNodeAction,
    handleNodeToolbarAction,
    submitTableAction,
    handleMultiSelectionAction,
    createText,
    createShape,
    createConnector,
    createChart,
    createTable,
    insertImageFile,
    requestImageInsert,
    createSlide,
    createMaster,
    updateMaster,
    deleteMaster,
    createLayout,
    updateLayout,
    deleteLayout,
    duplicateActiveSlide,
    moveActiveSlide,
    deleteActiveSlide,
    submitSlideProperty,
    openSlideInspector,
    openDeckInspector,
    saveText,
  } = usePresentationActions({
    artifactId: id,
    data,
    slide,
    nodes: renderedNodes,
    selectedNode,
    selectedNodeIds,
    editingNodeId,
    availableCapabilities,
    saving,
    submit,
    setError,
    setSaving,
    tableSelectionRef,
    setTableSelection,
    setSelectedNodeId,
    setSelectedNodeIds,
    setEditingNodeId,
    startTextEdit,
    setInspectorOpen,
    setSlideInspectorOpen,
    setDeckInspectorOpen,
  });

  // ---- Rich Text & Shape Formatting Helpers wired to CommandBar ----
  const changeBody = (apply: (body: NonNullable<typeof textBody>) => NonNullable<typeof textBody>) => {
    if (!editableNode || !slide || !canFormat || editingNodeId) return;
    if (textBody) {
      const next = apply(textBody);
      if (JSON.stringify(next) !== JSON.stringify(textBody)) void submitNodeAction(editableNode, "text.content", next);
      return;
    }
    const commands = fontCells.flatMap(cell => {
      const content = apply(cell.content);
      return JSON.stringify(content) === JSON.stringify(cell.content) ? [] : [{
        typeId: "presentation.setTableCellContent",
        payload: { type: "setTableCellContent", slideId: slide.slideId, nodeId: editableNode.id, row: cell.row, column: cell.column, content },
      }];
    });
    if (commands.length) void submit(commands);
  };

  const patchSelectedText = (patch: PresentationTextPatch) => {
    if (textTarget) return textTarget.applyStyle(patch);
    changeBody(body => patchPresentationTextRange(body, 0, [...body.text].length, patch));
  };

  const [boxLink, setBoxLink] = useState<{
    revision: number; slideId: string; nodeId: string; body: NonNullable<typeof textBody>;
  } | null>(null);
  function openWebLink() {
    if (textTarget) {
      if (!textTarget.editLink()) setNotice("请先选中要设置链接的文字");
      return;
    }
    if (textBody?.text && editableNode && !editingNodeId && slide && data && canFormat) {
      setBoxLink({ revision: data.revision, slideId: slide.slideId, nodeId: editableNode.id, body: textBody });
    } else if (!editingNodeId) links.open("web");
  }
  async function applyBoxLink(url?: string, tooltip?: string) {
    if (!boxLink || boxLink.nodeId !== editableNode?.id || !canFormat || readOnlyPage ||
        slide?.slideId !== boxLink.slideId || boxLink.revision !== offlineSession.readState().snapshot?.artifact.revision) {
      return "页面或权限已变化，请重新打开文字链接";
    }
    const { body } = boxLink;
    const link = url ? { url, ...(tooltip ? {tooltip} : {}) } : undefined;
    const next = patchPresentationTextRange(body, 0, [...body.text].length, { link });
    if (JSON.stringify(next) === JSON.stringify(body)) return null;
    return await submitNodeAction(editableNode, "text.content", next) ? null : "无法保存，请检查编辑权限";
  }

  const patchSelectedParagraph = (patch: Parameters<typeof patchPresentationParagraphRange>[3]) => {
    if (textTarget) return textTarget.applyParagraph(patch);
    changeBody(body => patchPresentationParagraphRange(body, 0, [...body.text].length, patch));
  };

  // setTableCellStyle replaces a whole style. Preserve each anchor's other
  // properties and submit the selection as a single undoable transaction.
  const patchCells = (patch: Partial<(typeof cells)[number]["style"]>) => {
    if (!editableTable || !editableNode || !slide) return;
    const commands = cells.flatMap(({ row, column, style }) => {
      const next = { ...style, ...patch };
      return JSON.stringify(style) === JSON.stringify(next) ? [] :
        [tableCellStyleCommand(slide.slideId, editableNode.id, [{ row, column }], next)];
    });
    if (commands.length) void submit(commands);
  };

  const handleShapeColor = (target: "fill" | "stroke", hex: string) => {
    const color = hexToColorRef(hex);
    if (target === "fill" && editableTable) return patchCells({ fill: { type: "solid", value: color } });
    if (!editableNode || !editableShape || !shapeStyle) return;
    const style = target === "fill" ? { ...shapeStyle, fill: { type: "solid", value: color } }
      : { ...shapeStyle, stroke: { color, width: shapeStyle.stroke?.width ?? 2 } };
    if (JSON.stringify(style) !== JSON.stringify(shapeStyle)) void submitNodeAction(editableNode, "shape.style", style);
  };

  const handleArrangeAction = useCallback(
    (action: "bringToFront" | "bringForward" | "sendBackward" | "sendToBack" | "group" | "ungroup" | "alignLeft" | "alignCenter" | "alignRight" | "alignTop" | "alignMiddle" | "alignBottom" | "distributeH" | "distributeV") => {
      if (selectedNodeIds.length > 1) {
        const map: Record<string, Parameters<typeof handleMultiSelectionAction>[0]> = {
          bringToFront: "selection.bringToFront",
          bringForward: "selection.bringForward",
          sendBackward: "selection.sendBackward",
          sendToBack: "selection.sendToBack",
          group: "selection.group",
          alignLeft: "selection.alignLeft",
          alignCenter: "selection.alignCenter",
          alignRight: "selection.alignRight",
          alignTop: "selection.alignTop",
          alignMiddle: "selection.alignMiddle",
          alignBottom: "selection.alignBottom",
          distributeH: "selection.distributeHorizontal",
          distributeV: "selection.distributeVertical",
        };
        const mapped = map[action];
        if (mapped) handleMultiSelectionAction(mapped);
      } else if (selectedNode) {
        const singleMap: Partial<Record<typeof action, Parameters<typeof handleNodeToolbarAction>[0]>> = {
          bringToFront: "node.bringToFront",
          bringForward: "node.bringForward",
          sendBackward: "node.sendBackward",
          sendToBack: "node.sendToBack",
          ungroup: "group.ungroup",
        };
        const mapped = singleMap[action];
        if (mapped) handleNodeToolbarAction(mapped);
      }
    },
    [handleMultiSelectionAction, handleNodeToolbarAction, selectedNode, selectedNodeIds.length],
  );

  // ---- Templates, Themes, Transitions, Animations, Footer, Find & Replace ----
  const currentThemePreset = useMemo(() => {
    const name = data?.deck.themeName ?? "";
    return PRESENTATION_THEMES.find((t) => t.name === name || t.id === name) ?? PRESENTATION_THEMES[0]!;
  }, [data?.deck.themeName]);

  const handleApplyDeckTemplate = useCallback(
    (templateId: DeckTemplateDescriptor["id"]) => {
      if (!pageSpec) return;
      const startIndex = data?.slides.length ?? 0;
      const { commands, firstSlideId } = buildDeckTemplateCommands(templateId, startIndex, pageSpec);
      void submit(commands, "local", firstSlideId).then((ok) => {
        if (ok) setNotice("已套用免费演示模板");
      });
    },
    [data?.slides.length, pageSpec, submit],
  );

  const handleCreateLayoutSlide = useCallback(
    (layoutId: SlideLayoutTemplateId) => {
      if (!pageSpec) return;
      const index = data?.slides.length ?? 0;
      const slideId = `slide-${crypto.randomUUID?.() ?? Date.now()}`;
      const commands = buildLayoutSlideCommands(slideId, `版式页 ${index + 1}`, index, layoutId, currentThemePreset, pageSpec);
      void submit(commands, "local", slideId).then((ok) => {
        if (ok) setNotice("已插入结构化版式页面");
      });
    },
    [currentThemePreset, data?.slides.length, pageSpec, submit],
  );

  const handleApplyTheme = useCallback(
    (preset: PresentationThemePreset, scope: "current" | "all") => {
      if (!fullDeck) return;
      const commands = buildApplyThemeCommands(fullDeck.slides, preset, scope, activeSlideId);
      void submit(commands).then((ok) => {
        if (ok) setNotice(`已应用主题「${preset.name}」${scope === "all" ? "（全部幻灯片）" : "（当前页）"}`);
      });
    },
    [activeSlideId, fullDeck, submit],
  );

  const handleUnifyFont = useCallback(
    (fontFamily: string) => {
      if (!fullDeck) return;
      const commands = buildUnifyFontCommands(fullDeck.slides, fontFamily);
      if (commands.length === 0) {
        setNotice("当前演示文稿暂无可修改的文本");
        return;
      }
      void submit(commands).then((ok) => {
        if (ok) setNotice(`已将未锁定的文本与表格字体统一为 ${fontFamily}`);
      });
    },
    [fullDeck, submit],
  );

  const handleApplyPageRatio = useCallback(
    (ratio: "wide" | "standard") => {
      if (!data) return;
      const dims = ratio === "wide" ? { width: 12_192_000, height: 6_858_000 } : { width: 9_144_000, height: 6_858_000 };
      const safeArea = (data.deck.pageSpec.safeArea as Parameters<typeof deckPageSpecCommand>[0]["safeArea"]) ?? null;
      void submit([deckPageSpecCommand({ ...dims, unit: data.deck.pageSpec.unit, safeArea })]).then((ok) => {
        if (ok) setNotice(`已切换幻灯片比例为 ${ratio === "wide" ? "16:9 宽屏" : "4:3 标准"}`);
      });
    },
    [data, submit],
  );

  const handleApplyTransition = useCallback(
    (transition: PresentationV5SlideTransition | null, allSlides = false) => {
      if (!slide || !data) return;
      if (allSlides) {
        void submit(buildBatchTransitionCommands(data.slides.map((s) => s.slideId), transition)).then((ok) => {
          if (ok) setNotice("已将页面切换效果应用到全部幻灯片");
        });
      } else {
        void submit([slideTransitionCommand(slide.slideId, transition)]).then(ok => {
          if (ok) setNotice(transition ? "已应用页面切换" : "已清除页面切换效果");
        });
      }
    },
    [data, slide, submit],
  );

  const handleQuickAnimation = useCallback(
    (preset: "appear" | "fade" | "flyIn" | "wipe") => {
      if (!slide || !selectedNodes.length || selectedNodes.some(node => node.locked)) return;
      const order = Date.now();
      const commands = selectedNodes.map((node, i) => upsertAnimationCommand(slide.slideId, {
        id: "anim-" + crypto.randomUUID(),
        orderKey: "anim-" + order + "-" + String(i).padStart(6, "0"),
        targetNodeId: node.id,
        preset,
        trigger: i === 0 ? "onClick" : "withPrevious",
        durationMs: 450,
        delayMs: 0,
      }));
      void submit(commands).then(ok => {
        if (ok) setNotice("已为 " + commands.length + " 个对象添加入场动画");
      });
    },
    [selectedNodes, slide, submit],
  );

  const handleReplaceAll = useCallback(
    (matches: readonly PresentationSearchMatch[], query: string, replacement: string, matchCase: boolean) => {
      const commands = buildReplacePresentationCommands(matches, query, replacement, matchCase);
      if (commands.length === 0) return;
      void submit(commands).then((ok) => {
        if (ok) setNotice(`已完成 ${commands.length} 处替换`);
      });
    },
    [submit],
  );

  // ---- Slide Operations by ID (for Thumbnails & Sorter) ----
  const duplicateSlideById = useCallback(
    (sourceId: string) => {
      if (!data) return;
      const idx = data.slides.findIndex((s) => s.slideId === sourceId);
      if (idx < 0) return;
      const srcSlide = fullDeck?.slides.find((s) => s.id === sourceId);
      const newId = `slide-${crypto.randomUUID?.() ?? Date.now()}`;
      const nodeIdMap = (srcSlide?.nodes ?? []).map((n) => ({ sourceId: n.id, targetId: `node-${crypto.randomUUID?.() ?? Math.random().toString(36).slice(2)}` }));
      const animIdMap = (srcSlide?.timeline.entries ?? []).map((e) => ({ sourceId: e.id, targetId: `anim-${crypto.randomUUID?.() ?? Math.random().toString(36).slice(2)}` }));
      void submit([
        duplicateSlideCommand(sourceId, newId, `ui-${Date.now()}-${newId}`, `${srcSlide?.name || "幻灯片"} 副本`, nodeIdMap, animIdMap, idx + 1),
      ], "local", newId);
    },
    [data, fullDeck?.slides, submit],
  );

  const moveSlideById = useCallback(
    (slideId: string, toIndex: number) => {
      if (!data || toIndex < 0 || toIndex >= data.slides.length) return;
      void submit([moveSlideCommand(slideId, toIndex)], "local", slideId);
    },
    [data, submit],
  );

  const deleteSlideById = useCallback(
    (slideId: string) => {
      if (!data || data.slides.length <= 1) return;
      const idx = data.slides.findIndex((s) => s.slideId === slideId);
      const fallback = data.slides[idx + 1]?.slideId ?? data.slides[idx - 1]?.slideId ?? null;
      void submit([deleteSlideCommand(slideId)], "local", fallback);
    },
    [data, submit],
  );

  // ---- File Menu Operations (Rename, New, Duplicate, Export, History) ----
  const commitTitleRename = useCallback(() => {
    const trimmed = docTitle.trim() || "未命名演示文稿";
    setDocTitle(trimmed);
    // A second blur may restore the original title while its first PATCH is
    // still pending. Compare with the last acknowledgement inside the queue.
    titleQueue.current = titleQueue.current.then(async () => {
      if (trimmed === savedTitle.current) return;
      try {
        const saved = await api.patch(id, { title: trimmed, expectedTitle: savedTitle.current });
        savedTitle.current = saved.title;
        setNotice("演示文稿标题已更新");
      } catch (reason) {
        setDocTitle(current => current === trimmed ? savedTitle.current : current);
        setError(message(reason));
      }
    });
  }, [docTitle, id, setError]);

  const createNewDeck = useCallback(async () => {
    try {
      const created = await api.create("presentation", "未命名演示文稿");
      onOpenArtifact?.(created.id, created.title, "presentation");
    } catch (reason) {
      setError(message(reason));
    }
  }, [onOpenArtifact, setError]);

  const copyRevision = useRevisionCopy(id, "presentation", onOpenArtifact);
  const duplicateDeck = useCallback(async () => {
    try {
      await copyRevision(await syncedRevision(offlineSession));
    } catch (reason) {
      setError(message(reason));
    }
  }, [copyRevision, offlineSession, setError]);

  const triggerExport = useCallback(async (format: "pptx" | "html" | "md") => {
    try {
      await syncedRevision(offlineSession);
    } catch {
      setNotice("最新更改尚未同步，请同步后再导出文件");
      return;
    }
    const url = api.exportPresentation(id, format);
    try {
      await downloadAuthenticatedFile(url, `${docTitle || "presentation"}.${format}`);
      setNotice(`正在导出 ${format.toUpperCase()} 文件…`);
    } catch (reason) {
      setError(message(reason));
    }
  }, [docTitle, id, offlineSession, setError]);

  const handleExportPng = useCallback(() => {
    if (!slide || !pageSpec) return;
    void exportSlideToPng(slide, pageSpec, id, `${docTitle || "slide"}-第${activeSlideIndex + 1}页`).then((ok) => {
      setNotice(ok ? "已导出当前幻灯片为高清 PNG 图片" : "导出图片失败");
    }).catch(() => setNotice("图片资源未能加载，未生成 PNG，请检查后重试"));
  }, [activeSlideIndex, docTitle, id, pageSpec, slide]);

  const showHistory = useCallback((nameCurrent: boolean) => {
    setNameRequest(n => nameCurrent ? n + 1 : 0);
    setInspectorOpen(false);
    setSlideInspectorOpen(false);
    setDeckInspectorOpen(false);
    setHistoryOpen(true);
  }, []);
  const openHistoryDrawer = useCallback(() => showHistory(false), [showHistory]);

  const restoreHistoryVersion = useCallback(async (version: number) => {
    if (!data) return;
    setHistoryBusy(true);
    try {
      await api.restoreSnapshot(id, version, data.revision);
      await refresh();
      setNotice(`已恢复到版本 #${version}`);
    } catch (reason) {
      setError(message(reason));
    } finally {
      setHistoryBusy(false);
    }
  }, [data, id, refresh, setError]);

  // ---- Studio Keyboard Shortcuts (window-level so Cmd+F/Cmd+Z/Escape always work) ----
  const studioKeyRef = useRef<(event: KeyboardEvent) => void>(() => {});
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => studioKeyRef.current(event);
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, []);

  studioKeyRef.current = (event: KeyboardEvent) => {
    if (event.defaultPrevented || event.isComposing || editingNodeId) return;
    if (event.key === "Escape") {
      if (sharing) { setSharing(false); return; }
      if (shortcutsOpen) { event.preventDefault(); setShortcutsOpen(false); return; }
      if (infoOpen) { event.preventDefault(); setInfoOpen(false); return; }
      if (findOpen) { event.preventDefault(); setFindOpen(false); return; }
      if (templatesOpen) { event.preventDefault(); setTemplatesOpen(false); return; }
      if (thumbMenu) { event.preventDefault(); setThumbMenu(null); return; }
      if (nodeCtxMenu) { event.preventDefault(); setNodeCtxMenu(null); return; }
    }
    if (footerOpen || templatesOpen || infoOpen || shortcutsOpen) return;
    const target = event.target instanceof HTMLElement ? event.target : null;
    if (target && (target.tagName === "INPUT" || target.tagName === "TEXTAREA" || target.tagName === "SELECT")) return;
    const mod = event.metaKey || event.ctrlKey;
    const lower = event.key.toLowerCase();
    if (mod && lower === "k" && slide && !readOnlyPage && !saving && !playback.launch &&
        !document.querySelector("dialog[open]") && availableCapabilities.has("presentation.insertNode")) {
      event.preventDefault();
      openWebLink();
      return;
    }
    if (mod && lower === "s") {
      event.preventDefault();
      setNotice("演示文稿已实时自动同步");
      return;
    }
    if (mod && event.key === "/") {
      event.preventDefault();
      setShortcutsOpen((open) => !open);
      return;
    }
    if (!readOnlyPage && event.key === "F2" && selectedNode?.kind.type === "text" && !selectedNode.locked) {
      event.preventDefault();
      startTextEdit(selectedNode.id);
      return;
    }
    if (mod && (lower === "z" || lower === "y")) {
      event.preventDefault();
      const redo = lower === "y" || event.shiftKey;
      if (!saving && (redo ? data?.history.canRedo : data?.history.canUndo)) void submitHistory(redo ? "redo" : "undo");
      return;
    }
    if (mod && lower === "f") {
      event.preventDefault();
      setFindOpen(true);
      return;
    }
    if (mod && lower === "d" && selectedNode) {
      event.preventDefault();
      handleNodeToolbarAction("node.duplicate");
      return;
    }
    if ((event.key === "Delete" || event.key === "Backspace") && selectedNode && !selectedNode.locked) {
      event.preventDefault();
      handleNodeToolbarAction("node.delete");
      return;
    }
    if (mod && lower === "b" && selectedNode?.kind.type === "text") {
      event.preventDefault();
      patchSelectedText({ bold: !(activeTextStyle?.bold ?? false) });
      return;
    }
    if (mod && lower === "i" && selectedNode?.kind.type === "text") {
      event.preventDefault();
      patchSelectedText({ italic: !(activeTextStyle?.italic ?? false) });
      return;
    }
    if (mod && lower === "u" && selectedNode?.kind.type === "text") {
      event.preventDefault();
      patchSelectedText({ underline: !(activeTextStyle?.underline ?? false) });
      return;
    }
    if (event.key === "F5" && slide) {
      event.preventDefault();
      playback.startSingle(0);
    }
  };

  const remotePresenceOnSlide = useMemo(() => remotePresence.filter((participant) => participant.slideId === slide?.slideId), [remotePresence, slide?.slideId]);

  // A single backing canvas cannot cover a text box with a higher shape.
  // Interleave graphics with DOM objects in paint order for mixed slides.
  const mixed = paintNodes.some(node => ["text", "image", "embed", "table", "audio", "video"].includes(node.kind.type));
  const stageNodes = useMemo(() => mixed
    ? nodesWithConnectorPreview(paintNodes, connectorPreview).map(node => ({ ...node, transform: effectiveTransform(node) }))
    : paintNodes, [mixed, paintNodes, connectorPreview, effectiveTransform]);

  useStudioSession(studio, offlineSession, {
    ready: Boolean(data && !offlineState.loading),
    editing: Boolean(editingNodeId),
  });

  const studioBlocked = !data || editingNodeId || saving || offlineState.loading || offlineState.pendingCount ||
    offlineState.offline || offlineState.conflicts || notesDraft !== (slide?.notes ?? "") ? "请先完成当前编辑并同步文件" : null;
  const locateStudioText = (target: string) => {
    setViewMode("normal");
    setShowNotesBar(true);
    openSlide(target);
  };
  const buildDeckAgentContext = useCallback(() => {
    const slideNumber = activeSlideIndex >= 0 ? activeSlideIndex + 1 : 1;
    const anchor = `slide-${slideNumber}`;
    const nodeTexts = (slide?.nodes ?? [])
      .map((node) => ("text" in node && typeof node.text === "string" ? node.text.trim() : ""))
      .filter(Boolean);
    const notes = typeof slide?.notes === "string" && slide.notes.trim() ? `\n[演讲者备注] ${slide.notes.trim()}` : "";
    const selectionText = (notes + "\n" + nodeTexts.join("\n")).trim() || undefined;
    return buildOfficeAgentContext({
      tenant: auth?.actor?.tenantCode ?? auth?.actor?.tenantId,
      format: "deck",
      artifactId: id,
      anchor,
      title: `${docTitle || "未命名演示文稿"} · 第 ${slideNumber} 页`,
      selectionText,
      prompt: `请协助优化演示文稿「${docTitle || "未命名演示文稿"}」第 ${slideNumber} 页的内容与结构：`,
      metadata: {
        slideId: slide?.slideId ?? activeSlideId,
        slideNumber,
        totalSlides: data?.slides.length ?? 0,
        selectedNodeId,
        revision: data?.revision,
      },
    });
  }, [activeSlideId, activeSlideIndex, auth?.actor?.tenantCode, auth?.actor?.tenantId, data?.revision, data?.slides.length, docTitle, id, selectedNodeId, slide]);

  if (playback.launch) return <PresentationPlayback artifactId={id} title={docTitle} launch={playback.launch} onExit={playback.exit}
    local={playback.launch.mode === "single" && data ? {
      revision: data.revision, deck: data.deck, outline: data.slides, slides: data.thumbnailSlides,
    } : undefined} />;

  const stageBg = slideBackgroundCss(slide?.background) ?? "#ffffff";
  const inspectorVisible = hasMultiSelectionSurface || (inspectorOpen && selectedNodeUi && selectedNode) || (slideInspectorOpen && slide) || deckInspectorOpen;

  return (
    <ArtifactInputDraftProvider artifactId={id} ownerId={offlineState.ownerId}>
      <SlideNavigation.Provider value={{ slides: data?.slides ?? [], index: activeSlideIndex, jump: openSlide }}>
      <main className="presentation-studio" aria-label="演示文稿编辑器">
        {printing.pages}
        {links.dialogs}
        {boxLink && <WebLinkDialog close={() => setBoxLink(null)}
          selection={{
            text: boxLink.body.text,
            link: presentationRangeStyle(boxLink.body, 0, [...boxLink.body.text].length).link,
            remove: boxLink.body.runs.some(run => run.style.link) ? () => applyBoxLink() : undefined,
          }}
          save={(url, _label, tooltip) => applyBoxLink(url, tooltip)}
        />}
        <input
          ref={imageInput}
          className="presentation-studio__file-input"
          type="file"
          accept="image/*"
          tabIndex={-1}
          aria-hidden="true"
          onChange={(event) => {
            const file = event.currentTarget.files?.[0];
            if (file) void insertImageFile(file);
          }}
        />

        <header className="presentation-studio__header">
          <button className="editor__topbar-icon-btn" type="button" onClick={onBack} aria-label="所有文件" title="返回文件列表"><HomeIcon /></button>
          <button className="editor__topbar-icon-btn" type="button" onClick={() => void createNewDeck()} aria-label="新建演示文稿" title="新建空白演示文稿"><PlusIcon /></button>
          <span className="editor__topbar-sep" aria-hidden="true" />
          <input
            className="ppt-header__title-input"
            aria-label="演示文稿标题"
            readOnly={role !== "owner"} value={docTitle}
            onChange={(event) => setDocTitle(event.target.value)}
            onBlur={() => void commitTitleRename()}
            onKeyDown={(event) => {
              if (event.key === "Enter") {
                if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
                event.preventDefault();
                event.currentTarget.blur();
              }
            }}
          />
          <div className="presentation-studio__status" aria-live="polite">
            <CheckCircleIcon className="editor__status-icon" />
            <span>{saving ? "正在保存…" : data ? `${offlineState.pendingCount ? "待同步" : offlineState.offline ? "离线副本" : capabilitiesLoaded ? "已同步" : "正在读取能力…"} · revision ${data.revision}` : "正在加载…"}</span>
          </div>
          {pageLock && <span className="ppt-page-lock" role="status" data-mine={pageLock.mine}>
            <span className="ppt-editor-avatar" aria-hidden>{Array.from(pageLock.displayName || pageLock.actorId)[0]?.toUpperCase()}</span>
            {pageLock.mine ? "你正在编辑此页" : (pageLock.displayName || pageLock.actorId) + " 正在编辑此页 · 只读"}
          </span>}
          <span className="editor__spacer" />
          <div className="editor__topbar-actions" role="group" aria-label="演示文稿快捷操作">
            <Popover
              open={fileMenuOpen}
              onOpenChange={setFileMenuOpen}
              placement="bottom-end"
              role="menu"
              content={
                <div className="pptr__menu ppt-filemenu" aria-label="演示文稿文件菜单">
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); void createNewDeck(); }}>新建演示文稿</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); void duplicateDeck(); }}>生成副本</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setTemplatesOpen(true); }}>免费 PPT 模板库…</button>
                  <hr />
                  <button type="button" role="menuitem" disabled={!slide} onClick={() => { setFileMenuOpen(false); triggerExport("pptx"); }}>导出 PowerPoint (.pptx)</button>
                  <button type="button" role="menuitem" disabled={!slide} onClick={() => { setFileMenuOpen(false); triggerExport("html"); }}>导出 HTML 讲义 (.html)</button>
                  <button type="button" role="menuitem" disabled={!slide} onClick={() => { setFileMenuOpen(false); triggerExport("md"); }}>导出 Markdown 大纲 (.md)</button>
                  <button type="button" role="menuitem" disabled={!slide} onClick={() => { setFileMenuOpen(false); handleExportPng(); }}>导出当前页图片 (.png)</button>
                  <button type="button" role="menuitem" disabled={!slide} onClick={() => { setFileMenuOpen(false); void printing.print().catch(reason => setError(message(reason))); }}>打印 / 另存 PDF</button>
                  <hr />
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); showHistory(true); }}>保存版本</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); openHistoryDrawer(); }}>历史版本</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setInfoOpen(true); }}>文稿信息</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setShortcutsOpen(true); }}>快捷键指南</button>
                </div>
              }
            >
              <button type="button" className="editor__topbar-icon-btn" aria-label="文件" title="文件与导出菜单">
                <HamburgerIcon />
              </button>
            </Popover>
            <button type="button" className="editor__topbar-icon-btn" onClick={openHistoryDrawer} aria-label="历史" title="历史版本">
              <ClockIcon />
            </button>
            {!studio && (
              <OfficeAgentButton context={buildDeckAgentContext} disabled={!!studioBlocked} onPrepared={() => setAskedStudio(Date.now())} />
            )}
            <ThemeSwitcher compact />
            <button type="button" className="editor__topbar-icon-btn" onClick={() => void refresh().catch((reason: unknown) => setError(message(reason)))} aria-label="刷新" title="刷新同步">
              <RefreshIcon />
            </button>
            <SceneReviewButton reviews={reviews} />
            {!studio && (
              <button type="button" className="editor__share-btn" aria-expanded={sharing}
                onClick={() => { setHistoryOpen(false); setSharing(value => !value); }}>分享</button>
            )}
            <button type="button" className="editor__share-btn" disabled={!slide || saving} onClick={() => playback.startSingle(0)}>
              ▶ 放映
            </button>
            {!studio && <EditorAccountBadge />}
          </div>
        </header>
        {!studio && !!data && auth?.actor?.apps.includes("studio") && <AgentProposalBanner
          key={JSON.stringify([id, auth.actor.tenantId, auth.actor.userId])}
          artifactId={id} revision={data?.revision ?? 0} askedAt={askedStudio} blocked={studioBlocked}
          textReview={{ format: "deck", locate: locateStudioText }}
          onSaved={async target => {
            await offlineSession.refresh();
            locateStudioText(target);
            setNotice("Studio 的备注已保存，可撤销");
          }}
        />}

        <SceneReviewPanel reviews={reviews} target="幻灯片" current={reviewPoint} revision={data?.revision ?? 0}
          synced={!saving && !offlineState.offline && !offlineState.pendingCount && !offlineState.conflicts}
          address={point => slideAddress(fullDeck?.slides ?? [], point)}
          locate={point => {
            if (point.slideId !== activeSlideId) openSlide(point.slideId);
            if (point.objectId) selectNodes(point.objectId);
            else clearNodeSelection();
          }} />
        {sharing && <DocumentSharePanel id={id}
          revision={saving || offlineState.offline || offlineState.pendingCount || offlineState.conflicts ? null : data?.revision ?? null} role={role} kind="演示文稿" onClose={() => setSharing(false)} />}
        <FloatingNoticeStack>
          <OfflineSyncPanel allowDraft={role === "owner"} session={offlineSession} embedded />
          {notice && (
            <FloatingToast tone="info" role="status" onClose={() => setNotice("")}>
              {notice}
            </FloatingToast>
          )}
          {error && !offlineState.error && (
            <FloatingToast tone="danger" role="alert" onClose={() => setError(null)}>
              {error}
            </FloatingToast>
          )}
        </FloatingNoticeStack>

        <PresentationCommandBar
          fontFamily={activeTextStyle.fontFamily ?? ""}
          fontSize={activeTextStyle?.fontSize ?? null}
          textBold={activeTextStyle?.bold ?? false}
          textItalic={activeTextStyle?.italic ?? false}
          textUnderline={activeTextStyle?.underline ?? false}
          textStrikethrough={activeTextStyle?.strikethrough ?? false}
          textColor={activeTextStyle.color ? colorRefInputValue(activeTextStyle.color) : null}
          fillColor={fill?.type === "solid" ? colorRefInputValue(fill.value) : null}
          strokeColor={stroke ? colorRefInputValue(stroke) : null}
          textAlign={cellStyle
            ? cells.every(c => c.style.horizontalAlign === cellStyle.horizontalAlign) ? cellStyle.horizontalAlign : null
            : paragraphs.every(p => p.alignment === alignment) ? alignment ?? null : null}
          textVerticalAlign={textTarget?.verticalAlign ?? (editableNode?.kind.type === "text" ? editableNode.kind.data.frame.verticalAlign : cells.every(c => c.style.verticalAlign === cellStyle?.verticalAlign) ? cellStyle?.verticalAlign ?? null : null)}
          textList={paragraphs.every(p => (p.list?.type ?? null) === listType) ? listType : null}
          editingText={Boolean(textTarget)}
          onLeaveFormat={textTarget?.commit}
          canSetFont={canFormat}
          canAlignText={editableTable || Boolean(textBody && canFormat)}
          canAlignFrame={editableTable || Boolean(textBody && availableCapabilities.has("presentation.setTextFrame"))}
          canStyleShape={editableShape || editableTable}
          canStroke={editableShape}
          canBringForward={Boolean(layerMoves.forward)}
          canSendBackward={Boolean(layerMoves.backward)}
          canUngroup={editableNode?.kind.type === "group" && availableCapabilities.has("presentation.ungroupNodes")}
          canDistribute={multiSelectionControls.some(c => c.action === "selection.distributeHorizontal")}
          canArrange={Boolean(editableNode && editableNode.kind.type !== "extension") || hasMultiSelectionSurface}
          hasSelection={selectedNodes.length > 0 && selectedNodes.every(node => !node.locked)}
          hasMultiSelection={selectedNodeIds.length > 1}
          activeSlideId={activeSlideId}
          currentTransition={slide?.transition ?? null}
          viewMode={viewMode}
          showRulers={showRulers}
          showGridlines={showGridlines}
          showNotes={showNotesBar}
          themeName={theme}
          themeLabel={themeLabel}
          darkTheme={darkTheme}
          zoom={zoom}
          onFontFamily={(fontFamily) => patchSelectedText({ fontFamily: fontFamily || null })}
          onFontSize={(fontSize) => patchSelectedText({ fontSize })}
          onStepFontSize={(delta) => patchSelectedText(stepPresentationSize(delta))}
          onToggleTextStyle={(field) => patchSelectedText({ [field]: !(activeTextStyle?.[field] ?? false) })}
          onTextColor={(hex) => patchSelectedText({ color: hexToColorRef(hex) })}
          onTextAlign={(alignment) => editableTable && alignment !== "justify" ? patchCells({ horizontalAlign: alignment }) : patchSelectedParagraph({ alignment })}
          onTextList={(listType) => patchSelectedParagraph({ list: listType === "bullet" ? { type: "bullet" } : listType === "ordered" ? { type: "ordered", startAt: 1 } : null })}
          onTextVerticalAlign={(verticalAlign) => {
            if (textTarget) return textTarget.alignFrame(verticalAlign);
            if (editableTable) return patchCells({ verticalAlign });
            if (editableNode?.kind.type === "text" && editableNode.kind.data.frame.verticalAlign !== verticalAlign) {
              void submitNodeAction(editableNode, "text.frame", { ...editableNode.kind.data.frame, verticalAlign });
            }
          }}
          onFillColor={(hex) => handleShapeColor("fill", hex)}
          onStrokeColor={(hex) => handleShapeColor("stroke", hex)}
          onArrange={handleArrangeAction}
          hasSlide={slide !== null}
          slideLocked={readOnlyPage}
          saving={!data || saving || links.uploading}
          canUndo={data?.history.canUndo ?? false}
          canRedo={data?.history.canRedo ?? false}
          availableCapabilities={allCapabilities}
          onUndo={() => void submitHistory("undo")}
          onRedo={() => void submitHistory("redo")}
          onCreateSlide={createSlide}
          onCreateLayoutSlide={handleCreateLayoutSlide}
          onDuplicateSlide={duplicateActiveSlide}
          onInsertText={createText}
          onInsertShape={createShape}
          onInsertConnector={createConnector}
          onInsertChart={createChart}
          onInsertTable={createTable}
          onInsertLink={kind => kind === "web" ? openWebLink() : links.open(kind)}
          onInsertImage={requestImageInsert}
          onInsertFooter={() => setFooterOpen(true)}
          onPlay={() => playback.startSingle(0)}
          onPlayFromCurrent={() => playback.startSingle(Math.max(0, activeSlideIndex))}
          onPresenter={() => playback.startPresenter(Math.max(0, activeSlideIndex))}
          exportHref={offlineState.offline || offlineState.pendingCount || offlineState.conflicts ? undefined : api.exportPptx(id)}
          onExportPptx={() => void triggerExport("pptx")}
          onOpenDeckInspector={() => { setHistoryOpen(false); openDeckInspector(); }}
          onOpenSlideInspector={() => { setHistoryOpen(false); openSlideInspector(); }}
          onApplyTheme={handleApplyTheme}
          onApplyPageRatio={handleApplyPageRatio}
          onUnifyFont={handleUnifyFont}
          onApplyTransition={handleApplyTransition}
          onQuickAnimation={handleQuickAnimation}
          onOpenTemplates={() => setTemplatesOpen(true)}
          onAddReview={() => reviewPoint && reviews.show({ kind: "new", point: reviewPoint })}
          onListReviews={() => reviews.show({ kind: "list" })}
          onOpenFindReplace={() => setFindOpen(true)}
          onOpenHistory={openHistoryDrawer}
          onOpenInfo={() => setInfoOpen(true)}
          onOpenShortcuts={() => setShortcutsOpen(true)}
          onExportHtml={() => triggerExport("html")}
          onExportMarkdown={() => triggerExport("md")}
          onExportPng={handleExportPng}
          onPrint={() => void printing.print().catch(reason => setError(message(reason)))}
          onViewModeChange={setViewMode}
          onToggleRulers={() => setShowRulers((v) => !v)}
          onToggleGridlines={() => setShowGridlines((v) => !v)}
          onToggleNotes={() => setShowNotesBar((v) => !v)}
          onToggleTheme={toggleTheme}
          onZoomChange={setZoom}
          onMoveSlideBackward={() => moveActiveSlide(-1)}
          onMoveSlideForward={() => moveActiveSlide(1)}
          onDeleteSlide={deleteActiveSlide}
          canMoveSlideBackward={activeSlideIndex > 0}
          canMoveSlideForward={activeSlideIndex >= 0 && activeSlideIndex < (data?.slides.length ?? 0) - 1}
        />

        {viewMode === "sorter" && data ? (
          <PresentationSlideSorter artifactId={id}
            deck={data.deck}
            slides={data.slides}
            localSlides={data.thumbnailSlides}
            activeSlideId={activeSlideId}
            busy={saving}
            onOpenSlide={(slideId) => {
              openSlide(slideId);
              setViewMode("normal");
            }}
            onCreateSlide={createSlide}
            onDuplicateSlide={duplicateSlideById}
            onMoveSlide={moveSlideById}
            onDeleteSlide={deleteSlideById}
          />
        ) : (
          <section className={`presentation-studio__workspace ${inspectorVisible ? "is-inspector-open" : ""}`}
            onFocusCapture={event => {
              if (!readOnlyPage && event.target.matches("textarea:not(.presentation-studio__text-editor), input:not([type=checkbox]):not([type=file])")) setField(activeSlideId);
            }}
            onBlurCapture={() => setField(null)}>
            <nav className="presentation-studio__navigator" aria-label="幻灯片列表">
              <div className="presentation-studio__navigator-title">
                <span>幻灯片</span>
                <span>{data?.slides.length ?? 0}</span>
              </div>
              <div className="presentation-studio__slide-list">
                {data && (
                  <PresentationThumbnailNavigator
                    artifactId={id}
                    deck={data.deck}
                    slides={data.slides}
                    activeSlideId={activeSlideId}
                    locks={slideLocks}
                    dirtySlideIds={thumbnailDirtyIds}
                    localSlides={data.thumbnailSlides}
                    onOpen={openSlide}
                    onContextMenu={(slideId, index, position) => setThumbMenu({ slideId, index, ...position })}
                    onReorderSlide={moveSlideById}
                  />
                )}
              </div>
            </nav>

            <section className="presentation-studio__canvas-area">
              <div className="presentation-studio__context-row">
                <span className="presentation-studio__active-slide-name">{slide?.name || "选择一张幻灯片"}</span>
                {hasMultiSelectionSurface ? (
                  <MultiNodeToolbar controls={multiSelectionControls} disabled={saving || readOnlyPage} onAction={handleMultiSelectionAction} />
                ) : selectedNode?.kind.type === "table" && selectedNodeUi && activeTableSelection ? (
                  <TableToolbar
                    node={selectedNode as PresentationTableNode}
                    selection={activeTableSelection}
                    disabled={saving || readOnlyPage}
                    availableCapabilities={availableCapabilities}
                    onAction={submitTableAction}
                    onOpenInspector={() => { setHistoryOpen(false); setInspectorOpen(true); }}
                  />
                ) : selectedNodeUi && selectedNode && (
                  <NodeToolbar
                    ui={selectedNodeUi}
                    locked={selectedNode.locked}
                    disabled={saving || readOnlyPage}
                    downloadUrl={selectedImageUrl || null}
                    onAction={handleNodeToolbarAction}
                    onOpenInspector={() => { setHistoryOpen(false); setInspectorOpen(true); }}
                  />
                )}
                {!selectedNode && slide && <SlideToolbar disabled={saving || readOnlyPage} availableCapabilities={availableCapabilities} onOpenInspector={() => { setHistoryOpen(false); openSlideInspector(); }} />}
                <span className="presentation-studio__toolbar-hint">
                  {readOnlyPage ? "此页编辑中，可查看、评论或切换到其他页" : selectedNode
                    ? selectedNodeUi?.toolbar.length ? "已选择对象 · 可在右侧检查器或右键菜单调整" : "此节点仅可读取；尚无可执行编辑能力"
                    : "拖动移动 · 右下角调整大小 · 双击编辑文字"}
                </span>
              </div>

              <div className="presentation-studio__stage-frame" ref={stageFrame}>
                {!data ? (
                  <div className="presentation-studio__empty-stage" role="status">
                    {error ? "无法加载演示文稿" : "正在加载演示文稿…"}
                  </div>
                ) : pageSpec && slide ? (
                  <div className={`ppt-stage-shell${showRulers ? " has-rulers" : ""}`}>
                    {showRulers && (
                      <>
                        <div className="ppt-ruler ppt-ruler--h" aria-hidden="true">
                          {Array.from({ length: 13 }, (_, i) => <span key={i}>{i * 10}</span>)}
                        </div>
                        <div className="ppt-ruler ppt-ruler--v" aria-hidden="true">
                          {Array.from({ length: 8 }, (_, i) => <span key={i}>{i * 10}</span>)}
                        </div>
                      </>
                    )}
                    <div
                      className={`presentation-studio__stage${showGridlines ? " has-gridlines" : ""}`}
                      tabIndex={0}
                      aria-label="幻灯片舞台"
                      style={{ width: stageWidth, height: stageHeight, background: stageBg }}
                      onPointerMove={(event) => { connectorPointerMove(event); pointerMove(event); recordPresenceCursor(event); }}
                      onPointerUp={(event) => { connectorPointerUp(event); pointerUp(); }}
                      onPointerCancel={() => { cancelConnectorPointer(); pointerUp(); }}
                      onPointerDown={(event) => { setNodeCtxMenu(null); stagePointerDown(event); }}
                      onContextMenu={(event) => {
                        const target = (event.target as HTMLElement).closest<HTMLElement>("[data-node-id]");
                        const nodeId = target?.dataset.nodeId;
                        const hit = nodeId ? renderedNodes.find((n) => n.id === nodeId) : null;
                        if (hit && !readOnlyPage) {
                          event.preventDefault();
                          selectNodes(hit.id, false);
                          setNodeCtxMenu({ node: hit, x: event.clientX, y: event.clientY });
                        }
                      }}
                      onKeyDown={keyboardNudge}
                      onKeyUp={keyboardNudgeCommit}
                    >
                      <PresentationCanvasLayer nodes={mixed ? [] : paintNodes} preview={preview} connectorPreview={connectorPreview} scale={scale} width={stageWidth} height={stageHeight} />
                      <PresentationSnapGuides guides={snapGuides} scale={scale} />
                      <PresentationConnectorOverlay
                        nodes={renderedNodes}
                        preview={preview}
                        connectorPreview={connectorPreview}
                        selectedNodeId={selectedNodeId}
                        scale={scale}
                        width={stageWidth}
                        height={stageHeight}
                        canEdit={availableCapabilities.has("presentation.setConnectorEndpoints") && !saving}
                        onSelect={selectNodes}
                        onEndpointPointerDown={connectorPointerDown}
                      />
                      <PresenceOverlay participants={remotePresenceOnSlide} nodes={renderedNodes} scale={scale} />
                      <div className="presentation-studio__dom-layer" aria-label="可编辑文本层">
                        {stageNodes.map(node => (
                        <Fragment key={node.id}>
                          {mixed && ["shape", "chart", "connector"].includes(node.kind.type) &&
                            <PlaybackNode node={node} allNodes={stageNodes} artifactId={id} reducedMotion
                              pageWidth={pageSpec.width} pageHeight={pageSpec.height} />}
                          {node.kind.type !== "connector" && <SlideNodeWithUi
                            artifactId={id}
                            revision={data.revision}
                            slide={slide}
                            node={node}
                            transform={effectiveTransform(node)}
                            scale={scale}
                            selectedNodeIds={selectedNodeIds}
                            tableSelection={node.kind.type === "table" && tableSelection?.nodeId === node.id ? tableSelection : null}
                            editing={node.id === editingNodeId}
                            availableCapabilities={availableCapabilities}
                            onSelect={(extend) => selectNodes(node.id, extend)}
                            onEdit={() => node.kind.type === "text" && !node.locked && startTextEdit(node.id)}
                            onPointerDown={pointerDown}
                            onTableCellSelect={(address, extend) => {
                              if (node.kind.type === "table") selectTableCell(node as PresentationTableNode, address, extend);
                            }}
                            onTextTarget={setFormatTarget}
                            onTextSave={saveText}
                            onTextCancel={() => setEditingNodeId(null)}
                          />}
                        </Fragment>
                        ))}
                      </div>
                    </div>
                  </div>
                ) : (
                  <div className="presentation-studio__empty-stage">
                    <p>此演示文稿还没有幻灯片。</p>
                    <div className="ppt-empty-actions">
                      <button type="button" className="ppt-btn ppt-btn--primary" disabled={saving || !availableCapabilities.has("presentation.createSlide")} onClick={createSlide}>创建空白幻灯片</button>
                      <button type="button" className="ppt-btn" disabled={saving || !availableCapabilities.has("presentation.createSlide")} onClick={() => setTemplatesOpen(true)}>使用免费模板库</button>
                    </div>
                  </div>
                )}
              </div>

              {showNotesBar && slide && allCapabilities.has("presentation.setSlideNotes") && (
                <div className="ppt-notes-bar">
                  <span className="ppt-notes-bar__label">备注</span>
                  <textarea
                    className="ppt-notes-bar__input"
                    aria-label="底部备注栏"
                    rows={2}
                    placeholder="点击添加演讲者备注（放映演讲者视图与 HTML 讲义可见）…"
                    value={notesDraft}
                    disabled={readOnlyPage || saving}
                    onChange={(event) => {
                      setNotesDraft(event.currentTarget.value);
                    }}
                    onBlur={() => {
                      const next = notesDraft.trim() ? notesDraft : null;
                      if (next !== (slide.notes ?? null)) submitSlideProperty(slideNotesCommand(slide.slideId, next));
                    }}
                  />
                </div>
              )}
            </section>

            <aside className={`presentation-studio__inspector ${inspectorVisible ? "is-open" : ""}`} aria-label="属性检查器">
              {hasMultiSelectionSurface ? (
                <MultiSelectionInspector
                  controls={multiSelectionControls}
                  disabled={saving || readOnlyPage}
                  onAction={handleMultiSelectionAction}
                  onClose={() => {
                    setSelectedNodeId(null);
                    setSelectedNodeIds([]);
                    setInspectorOpen(false);
                  }}
                />
              ) : inspectorOpen && selectedNodeUi && selectedNode && slide ? (
                <NodeInspector
                  ui={selectedNodeUi}
                  node={selectedNode}
                  slide={slide}
                  artifactId={id}
                  disabled={saving || readOnlyPage}
                  availableCapabilities={availableCapabilities}
                  onClose={() => setInspectorOpen(false)}
                  onReplaceImage={file => void insertImageFile(file, selectedNode)}
                  onAction={(action, value) => (selectedNode.kind.type === "table" ? submitTableAction(action, value) : submitNodeAction(selectedNode, action, value))}
                  tableSelection={activeTableSelection}
                  onTableSelectionChange={(selection) => {
                    tableSelectionRef.current = selection;
                    setTableSelection(selection);
                  }}
                  onAnimationUpsert={(animation) => void submit([upsertAnimationCommand(slide.slideId, animation)])}
                  onAnimationDelete={(animationId) => void submit([deleteAnimationCommand(slide.slideId, animationId)])}
                />
              ) : slideInspectorOpen && slide && data ? (
                <SlideInspector
                  slide={slide}
                  deck={data.deck}
                  selectedNodeId={selectedNode?.id ?? null}
                  disabled={saving || readOnlyPage}
                  availableCapabilities={availableCapabilities}
                  onClose={() => setSlideInspectorOpen(false)}
                  onNotesChange={(notes) => submitSlideProperty(slideNotesCommand(slide.slideId, notes))}
                  onBackgroundChange={(background) => submitSlideProperty(slideBackgroundCommand(slide.slideId, background))}
                  onLayoutChange={(layoutId) => submitSlideProperty(slideLayoutCommand(slide.slideId, layoutId))}
                  onTransitionChange={(transition) => submitSlideProperty(slideTransitionCommand(slide.slideId, transition))}
                  onAnimationUpsert={(animation) => void submit([upsertAnimationCommand(slide.slideId, animation)])}
                  onAnimationDelete={(animationId) => void submit([deleteAnimationCommand(slide.slideId, animationId)])}
                  onAnimationMove={(animationId, index) => void submit([moveAnimationCommand(slide.slideId, animationId, index)])}
                />
              ) : deckInspectorOpen && data ? (
                <DeckInspector
                  deck={data.deck}
                  disabled={saving || readOnlyPage}
                  availableCapabilities={availableCapabilities}
                  onClose={() => setDeckInspectorOpen(false)}
                  onPageSpecChange={(nextSpec) => void submit([deckPageSpecCommand(nextSpec)])}
                  onThemeChange={(nextTheme) => void submit([deckThemeCommand(nextTheme)])}
                  onCreateMaster={createMaster}
                  onUpdateMaster={updateMaster}
                  onDeleteMaster={deleteMaster}
                  onCreateLayout={createLayout}
                  onUpdateLayout={updateLayout}
                  onDeleteLayout={deleteLayout}
                />
              ) : (
                <div className="presentation-studio__inspector-empty">选择文本、形状、图片或组合对象以查看属性。</div>
              )}
            </aside>
          </section>
        )}

        {/* Bottom Status Bar */}
        <footer className="ppt-statusbar" aria-label="演示文稿状态栏">
          <span>{data && activeSlideIndex >= 0 ? `第 ${activeSlideIndex + 1} / ${data.slides.length} 张` : `${data?.slides.length ?? 0} 张幻灯片`}</span>
          <span>{data ? `主题：${data.deck.themeName || "默认"}` : ""}</span>
          <span className="ppt-statusbar__spacer" />
          <button type="button" className={`ppt-status-btn${showNotesBar ? " is-active" : ""}`} onClick={() => setShowNotesBar((v) => !v)}>备注</button>
          <button type="button" className={`ppt-status-btn${showRulers ? " is-active" : ""}`} onClick={() => setShowRulers((v) => !v)}>标尺</button>
          <button type="button" className={`ppt-status-btn${viewMode === "normal" ? " is-active" : ""}`} onClick={() => setViewMode("normal")}>普通</button>
          <button type="button" className={`ppt-status-btn${viewMode === "sorter" ? " is-active" : ""}`} onClick={() => setViewMode("sorter")}>浏览</button>
          <div className="ppt-zoom-ctrl" aria-label="画布缩放">
            <button type="button" aria-label="缩小画布" onClick={() => setZoom((z) => Math.max(50, (z === "fit" ? 100 : z) - 10))}>−</button>
            <button
              type="button"
              aria-label="适应窗口"
              onClick={() => {
                setZoom("fit");
                if (stageFrame.current) measureFitWidth(stageFrame.current.clientWidth, stageFrame.current.clientHeight);
              }}
            >
              {zoom === "fit" ? "适应" : `${zoom}%`}
            </button>
            <button type="button" aria-label="放大画布" onClick={() => setZoom((z) => Math.min(180, (z === "fit" ? 100 : z) + 10))}>＋</button>
          </div>
        </footer>

        {/* Right-click context menus */}
        {thumbMenu && data && (
          <>
            <div className="ppt-ctx__overlay" onPointerDown={() => setThumbMenu(null)} onContextMenu={(e) => { e.preventDefault(); setThumbMenu(null); }} />
            <div className="pptr__menu ppt-ctx__menu" role="menu" aria-label="幻灯片缩略图菜单" style={{ left: Math.min(thumbMenu.x, window.innerWidth - 180), top: Math.min(thumbMenu.y, window.innerHeight - 220) }}>
              <button type="button" role="menuitem" onClick={() => { createSlide(); setThumbMenu(null); }}>新建幻灯片</button>
              <button type="button" role="menuitem" onClick={() => { duplicateSlideById(thumbMenu.slideId); setThumbMenu(null); }}>复制幻灯片</button>
              <button type="button" role="menuitem" disabled={thumbnailLocked(thumbMenu.slideId) || thumbMenu.index <= 0} onClick={() => { moveSlideById(thumbMenu.slideId, thumbMenu.index - 1); setThumbMenu(null); }}>上移一页</button>
              <button type="button" role="menuitem" disabled={thumbnailLocked(thumbMenu.slideId) || thumbMenu.index >= data.slides.length - 1} onClick={() => { moveSlideById(thumbMenu.slideId, thumbMenu.index + 1); setThumbMenu(null); }}>下移一页</button>
              <hr />
              <button type="button" role="menuitem" disabled={thumbnailLocked(thumbMenu.slideId) || data.slides.length <= 1} onClick={() => { deleteSlideById(thumbMenu.slideId); setThumbMenu(null); }}>删除幻灯片</button>
            </div>
          </>
        )}

        {nodeCtxMenu && (
          <>
            <div className="ppt-ctx__overlay" onPointerDown={() => setNodeCtxMenu(null)} onContextMenu={(e) => { e.preventDefault(); setNodeCtxMenu(null); }} />
            <div className="pptr__menu ppt-ctx__menu" role="menu" aria-label="对象右键菜单" style={{ left: Math.min(nodeCtxMenu.x, window.innerWidth - 190), top: Math.min(nodeCtxMenu.y, window.innerHeight - 300) }}>
              <button type="button" role="menuitem" onClick={() => { handleNodeToolbarAction("node.duplicate"); setNodeCtxMenu(null); }}>复制副本</button>
              <button type="button" role="menuitem" onClick={() => { handleNodeToolbarAction("node.bringToFront"); setNodeCtxMenu(null); }}>置于顶层</button>
              <button type="button" role="menuitem" onClick={() => { handleNodeToolbarAction("node.bringForward"); setNodeCtxMenu(null); }}>上移一层</button>
              <button type="button" role="menuitem" onClick={() => { handleNodeToolbarAction("node.sendBackward"); setNodeCtxMenu(null); }}>下移一层</button>
              <button type="button" role="menuitem" onClick={() => { handleNodeToolbarAction("node.sendToBack"); setNodeCtxMenu(null); }}>置于底层</button>
              <hr />
              <button type="button" role="menuitem" onClick={() => { handleNodeToolbarAction("node.lock"); setNodeCtxMenu(null); }}>{nodeCtxMenu.node.locked ? "解除锁定" : "锁定对象"}</button>
              <button type="button" role="menuitem" onClick={() => { handleQuickAnimation("fade"); setNodeCtxMenu(null); }}>添加淡入动画</button>
              <button type="button" role="menuitem" onClick={() => { setHistoryOpen(false); setInspectorOpen(true); setNodeCtxMenu(null); }}>属性检查器</button>
              <hr />
              <button type="button" role="menuitem" disabled={nodeCtxMenu.node.locked} onClick={() => { handleNodeToolbarAction("node.delete"); setNodeCtxMenu(null); }}>删除对象</button>
            </div>
          </>
        )}

        {/* Modals & Drawers */}
        {footerOpen && data && slide && fullDeck && (
          <PresentationFooterDialog slides={fullDeck.slides} activeId={slide.slideId}
            pageSpec={data.deck.pageSpec} title={docTitle || "演示文稿"} revision={data.revision}
            locked={thumbnailLocked} busy={saving} submit={submit} close={() => setFooterOpen(false)}
            notify={setNotice} />
        )}
        {templatesOpen && (
          <PresentationTemplatesDialog
            busy={saving}
            onApplyDeckTemplate={handleApplyDeckTemplate}
            onApplySlideLayout={handleCreateLayoutSlide}
            onClose={() => setTemplatesOpen(false)}
          />
        )}

        {findOpen && (
          <PresentationFindReplaceDialog
            deck={fullDeck}
            busy={saving}
            onSelectMatch={(match) => {
              if (match.slideId !== activeSlideId) openSlide(match.slideId);
              setSelectedNodeId(match.nodeId);
              setSelectedNodeIds([match.nodeId]);
            }}
            onReplaceCurrent={(match, query, replacement, matchCase) => {
              const commands = buildReplacePresentationCommands([match], query, replacement, matchCase);
              if (commands.length === 0) return;
              void submit(commands).then((ok) => {
                if (ok) setNotice("已替换当前匹配");
              });
            }}
            onReplaceAll={handleReplaceAll}
            onClose={() => setFindOpen(false)}
          />
        )}

        {infoOpen && fullDeck && (
          <PresentationInfoDialog
            title={docTitle}
            revision={data?.revision ?? 0}
            deck={fullDeck}
            onClose={() => setInfoOpen(false)}
          />
        )}

        {shortcutsOpen && <PresentationShortcutsDialog onClose={() => setShortcutsOpen(false)} />}

        {historyOpen && (
          <PresentationHistoryDrawer
            key={nameRequest} kind="presentation" title={docTitle} nameRequest={nameRequest} onOpenArtifact={onOpenArtifact}
            id={id}
            revision={saving || offlineState.offline || offlineState.pendingCount || offlineState.conflicts ? null : data?.revision ?? null}
            busy={historyBusy}
            onRestore={(v) => void restoreHistoryVersion(v)}
            onClose={() => setHistoryOpen(false)}
          />
        )}
      </main>
      </SlideNavigation.Provider>
    </ArtifactInputDraftProvider>
  );
}

function message(reason: unknown) {
  return reason instanceof Error ? reason.message : String(reason);
}
