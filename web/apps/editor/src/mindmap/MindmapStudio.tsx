import { openArtifactEvents } from "../runtime/fileAccessUpdates.js";
import { AssetImage } from "../hooks/AssetImage.js";
import { OfficeAgentButton } from "../chrome/OfficeAgentButton.js";
import { downloadAuthenticatedFile, EditorAccountBadge, useOptionalAuth } from "../auth/index.js";
import { useStudioSession } from "../hooks/useStudioSession.js";
import { AgentProposalBanner } from "../chrome/AgentProposalBanner.js";
import { buildOfficeAgentContext } from "../runtime/agentContext.js";
import type { StudioConnection } from "../studioBridge.js";
import { SceneReviewButton, SceneReviewPanel, useTopicReviews } from "../reviews/SceneReviews.js";
import { DocumentSharePanel } from "../chrome/DocumentSharePanel.js";
import { useArtifactVisit } from "../hooks/useArtifactVisit.js";
import { webLink } from "@open-office/schema/artifact";
import {
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
  type CSSProperties,
  type DragEvent,
  type PointerEvent as ReactPointerEvent,
} from "react";
import type { MindmapProjection, PresentationPresenceParticipant } from "@open-office/schema/api";
import { updateMindmapProjection, type MindmapProjectionInvalidation } from "@open-office/mindmap-engine";
import type {
  ArtifactCommandEnvelope,
  InlineStylePatch,
  MindmapConnectorShape,
  MindmapConnectorStyle,
  MindmapEdge,
  MindmapLayoutKind,
  MindmapNode,
  MindmapNodeStyle,
  MindmapNodeSupplement,
  RichText,
  SnapshotEnvelope,
  TextRange,
} from "@open-office/schema/artifact";
import { Popover, ThemeSwitcher, useThemeRuntime } from "@open-office/ui";

import { syncedRevision, useRevisionCopy } from "../hooks/useRevisionCopy.js";
import { api, type ArtifactKind } from "../api.js";
import {
  CheckCircleIcon,
  HamburgerIcon,
  HomeIcon,
  PlusIcon,
  PresentIcon,
  StarIcon,
} from "../icons/index.js";
import { useArtifactCapabilities } from "../hooks/useArtifactCapabilities.js";
import { useOfflineArtifactSession } from "../hooks/useOfflineArtifactSession.js";
import { OfflineSyncPanel } from "../chrome/OfflineSyncPanel.js";
import { FloatingNoticeStack, FloatingToast } from "../chrome/FloatingNotice.js";
import { ArtifactInputDraftProvider, artifactInputDraftKeys } from "../runtime/artifactInputDrafts.js";
import { measureMindmapText } from "./measure-text.js";
import { MindmapSupplementDialog, supplementError, supplementTitles, type SupplementTool } from "./MindmapSupplementDialog.js";
import { MindmapRichTextEditor } from "./MindmapRichTextEditor.js";
import { formulasByNode, MindmapFormulaDialog, TopicFormula } from "./MindmapFormula.js";
import { MindmapAdvancedLayer, type MindmapAdvancedSelection } from "./MindmapAdvancedLayer.js";
import { MindmapOutlineView } from "./MindmapOutlineView.js";
import { LayoutMiniSvg, MindmapInspector } from "./MindmapInspector.js";
import {
  MindmapFindReplacePanel,
  MindmapHistoryDrawer,
  MindmapInfoDialog,
  MindmapPresentationBar,
  MindmapShortcutsDialog,
  MindmapTemplatesDialog,
} from "./MindmapDialogs.js";
import {
  MINDMAP_LAYOUT_CARDS,
  MINDMAP_THEMES,
  mindmapBranchColors,
  mindmapTheme,
  nodeThemeColors,
} from "./appearance.js";
import {
  buildMindmapTemplateCommands,
  buildStarterMindmapCommands,
  exportMindmapSvgToPng,
  printMindmap,
  parseMarkdownToMindmapCommands,
  type MindmapTemplateCategory,
  type MindmapTemplateDescriptor,
} from "./mindmapTemplates.js";
import { createMindmapSpatialIndex, intersects, queryMindmapViewport } from "./viewport-index.js";
import { MindmapProjectionScheduler, ProjectionCancelledError } from "./projection-scheduler.js";
import { parseMindmapPresence, parseMindmapRevisionNotice, type MindmapRevisionNotice } from "./collaboration-stream.js";
import {
  buildMindmapIndex,
  buildPasteCommands,
  createClipboardPayload,
  isDescendant,
  parseClipboardPayload,
  renameMindmapContent,
  selectionRoots,
  type MindmapCommandInput,
} from "./model.js";
import "./mindmap.css";

interface MindmapStudioProps {
  studio?: StudioConnection;
  id: string;
  title: string;
  importWarnings?: string[];
  role?: "owner" | "editor";
  onAccessChange?: () => void;
  onBack: () => void;
  onOpenArtifact?: (id: string, title: string, kind: ArtifactKind, warnings?: string[]) => void;
}

type ViewTheme = "light" | "dark" | "highContrast";
type DropPosition = "before" | "child" | "after";
interface DropTarget { id: string; position: DropPosition }
interface Point { x: number; y: number }
interface Marquee { start: Point; current: Point }
interface EdgeEndpointPreview { endpoint: "source" | "target"; targetNodeId: string | null; point: Point }

const ZOOM_PRESETS = [50, 75, 100, 125, 150, 200, 300] as const;

/**
 * Tencent Docs-aligned Mindmap Studio.
 * All persisted graph data flows exclusively through canonical `mindmap.*`
 * semantic commands and WASM layout projections; React holds only ephemeral
 * viewport camera, selection, mode toggles, and dialogs.
 */
export function MindmapStudio({ studio, id, title, role = "owner", importWarnings = [], onBack, onOpenArtifact, onAccessChange }: MindmapStudioProps) {
  const auth = useOptionalAuth();
  const { theme: appTheme } = useThemeRuntime();
  const darkAppTheme = appTheme.includes("dark");
  const softAppTheme = appTheme === "office-soft";
  const viewTheme: ViewTheme = darkAppTheme ? "dark" : "light";

  const { session: offlineSession, state: offlineState } = useOfflineArtifactSession(id, "mindmap", "mindmap-web");
  const { availableCapabilities: capabilities } = useArtifactCapabilities("mindmap");

  const viewportRef = useRef<HTMLDivElement>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);
  const importFileInputRef = useRef<HTMLInputElement>(null);
  const pendingFocus = useRef<string | null>(null);
  const projectionScheduler = useRef(new MindmapProjectionScheduler());
  const projectionRef = useRef<MindmapProjection | null>(null);
  const loadRequestId = useRef(0);
  const streamedRevision = useRef(0);
  const initialViewId = useRef<string | null>(null);
  const restoredDraftOwner = useRef<string | null>(null);

  // Core snapshot & projection state
  const [snapshot, setSnapshot] = useState<SnapshotEnvelope | null>(null);
  const [projection, setProjection] = useState<MindmapProjection | null>(null);
  const [zoom, setZoom] = useState(1);
  const [pan, setPan] = useState<Point>({ x: 80, y: 80 });
  const [selectedIds, setSelectedIds] = useState<string[]>([]);
  const [primaryId, setPrimaryId] = useState<string | null>(null);
  const [selectedEdgeId, setSelectedEdgeId] = useState<string | null>(null);
  const [selectedAdvanced, setSelectedAdvanced] = useState<MindmapAdvancedSelection | null>(null);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [canUndo, setCanUndo] = useState(false);
  const [canRedo, setCanRedo] = useState(false);
  const [busy, setBusy] = useState(true);
  const [askedStudio, setAskedStudio] = useState(0);
  const [error, setError] = useState<string | null>(null);
  const [notice, setNotice] = useState<string>("");
  const [importNotice, setImportNotice] = useState<string | null>(() =>
    importWarnings.length > 0 ? `导入完成，部分内容已兼容转换：${importWarnings.join("；")}` : null,
  );

  // Header metadata
  const [docTitle, setDocTitle] = useState(title || "未命名思维导图");
  const [starred, setStarred] = useState(false);
  useEffect(() => {
    if (title) setDocTitle(title);
  }, [title]);
  useEffect(() => {
    let active = true;
    void api.getMeta(id).then((meta) => {
      if (!active) return;
      setDocTitle(meta.title);
      setStarred(meta.starred);
    }).catch(() => undefined);
    return () => { active = false; };
  }, [id]);
  useEffect(() => {
    if (!notice) return;
    const t = window.setTimeout(() => setNotice(""), 3600);
    return () => window.clearTimeout(t);
  }, [notice]);

  // Tencent Docs layout & UI chrome state
  const [viewMode, setViewMode] = useState<"mind" | "outline">("mind");
  // Keep the editor mounted until compositionend and the pending blur commit finish.
  const [outlinePending, setOutlinePending] = useState(false);
  useEffect(() => {
    if (!outlinePending || editingId) return;
    setOutlinePending(false);
    setViewMode("outline");
  }, [editingId, outlinePending]);
  const [toolbarCollapsed, setToolbarCollapsed] = useState(false);
  const [inspectorOpen, setInspectorOpen] = useState(() => window.innerWidth > 1100);
  const [inspectorTab, setInspectorTab] = useState<"canvas" | "style">("style");
  const [customCanvasBg, setCanvasBg] = useState<string | null>(null);
  const [rainbowBranches, setRainbowBranches] = useState<boolean>(false);
  const fallbackClipboard = useRef({ id, text: "", localOnly: false });
  const [focusRootId, setFocusRootId] = useState<string | null>(null);

  // Format painter (`格式刷`): once or locked continuous mode
  const [formatPainter, setFormatPainter] = useState<{ style: MindmapNodeStyle; locked: boolean } | null>(null);

  // Popovers, dialogs, drawers & presentation
  const [fileMenuOpen, setFileMenuOpen] = useState(false);
  const [formulaTarget, setFormulaTarget] = useState<string | null>(null);
  const [supplementTool, setSupplementTool] = useState<{ tool: SupplementTool; id: string } | null>(null);
  const [insertMenuOpen, setInsertMenuOpen] = useState(false);
  const [layoutMenuOpen, setLayoutMenuOpen] = useState(false);
  const [themeMenuOpen, setThemeMenuOpen] = useState(false);
  const [themeCategory, setThemeCategory] = useState<"all" | "default" | "art" | "colorful">("all");
  const [levelMenuOpen, setLevelMenuOpen] = useState(false);
  const [minimapOpen, setMinimapOpen] = useState(false);
  const [zoomMenuOpen, setZoomMenuOpen] = useState(false);

  const [findOpen, setFindOpen] = useState(false);
  const [search, setSearch] = useState("");
  const [searchCursor, setSearchCursor] = useState(-1);
  const [templatesModal, setTemplatesModal] = useState<{ open: boolean; tab: MindmapTemplateCategory | "markdown" }>({ open: false, tab: "all" });
  const [presentIndex, setPresentIndex] = useState<number | null>(null);
  const [nameRequest, setNameRequest] = useState(0);
  const [sharing, setSharing] = useState(false);
  const [historyOpen, setHistoryOpen] = useState(false);
  const [historyBusy, setHistoryBusy] = useState(false);
  const [infoOpen, setInfoOpen] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);

  // Canvas interaction state
  const [dropTarget, setDropTarget] = useState<DropTarget | null>(null);
  const [contextMenu, setContextMenu] = useState<{ x: number; y: number; nodeId: string | null } | null>(null);
  const [marquee, setMarquee] = useState<Marquee | null>(null);
  const [edgeEndpointPreview, setEdgeEndpointPreview] = useState<EdgeEndpointPreview | null>(null);
  const edgeEndpointGesture = useRef<{ pointerId: number; endpoint: "source" | "target"; targetNodeId: string | null } | null>(null);
  const panGesture = useRef<{ pointerId: number; origin: Point; pan: Point } | null>(null);

  // Presence
  const presenceSessionId = useRef(`mindmap-${randomId()}`.replace(/[^A-Za-z0-9_-]/g, "_"));
  const presenceCursor = useRef<Point | undefined>(undefined);
  const lastPresenceAt = useRef(0);
  const [remotePresence, setRemotePresence] = useState<readonly PresentationPresenceParticipant[]>([]);
  const [viewportSize, setViewportSize] = useState({ width: 1200, height: 800 });

  const model = snapshot?.artifact.payload.kind === "mindmap" ? snapshot.artifact.payload.data : null;
  const revision = snapshot?.artifact.revision ?? 0;
  const reviews = useTopicReviews(id, revision, onAccessChange);
  useArtifactVisit(id, !!model);
  const index = useMemo(() => buildMindmapIndex(model), [model]);
  const branchColors = useMemo(() => mindmapBranchColors(model, rainbowBranches), [model, rainbowBranches]);
  const layoutById = useMemo(
    () => new Map((projection?.layout.nodes ?? []).map((node) => [node.id, node])),
    [projection],
  );
  const edgeById = useMemo(() => new Map((model?.edges ?? []).map((edge) => [edge.id, edge])), [model]);
  const selectedEdge = selectedEdgeId ? edgeById.get(selectedEdgeId) ?? null : null;
  const selectedAdvancedDeleteCapability = selectedAdvanced
    ? `mindmap.delete${selectedAdvanced.type === "summary" ? "Summary" : selectedAdvanced.type === "boundary" ? "Boundary" : "Formula"}`
    : null;
  const byTopic = useMemo(() => formulasByNode(model?.formulas ?? []), [model]);
  const toolNode = supplementTool && index.nodeById.get(supplementTool.id);
  const selected = primaryId ? index.nodeById.get(primaryId) ?? null : null;

  // Compute descendant counts so collapsed nodes show Tencent's exact child-count pill badge
  const descendantCountMap = useMemo(() => {
    const counts = new Map<string, number>();
    const compute = (nodeId: string): number => {
      if (counts.has(nodeId)) return counts.get(nodeId)!;
      const kids = index.children.get(nodeId) ?? [];
      let total = kids.length;
      for (const k of kids) total += compute(k.id);
      counts.set(nodeId, total);
      return total;
    };
    for (const n of model?.nodes ?? []) compute(n.id);
    return counts;
  }, [index.children, model?.nodes]);

  // Focus branch filter set
  const focusedNodeSet = useMemo(() => {
    if (!focusRootId || !index.nodeById.has(focusRootId)) return null;
    const set = new Set<string>();
    const walk = (nid: string) => {
      set.add(nid);
      for (const c of index.children.get(nid) ?? []) walk(c.id);
    };
    walk(focusRootId);
    return set;
  }, [focusRootId, index.children, index.nodeById]);

  // Ordered DFS list of nodes for Presentation Mode (演说模式)
  const presentationNodes = useMemo(() => {
    const out: MindmapNode[] = [];
    const walk = (nid: string) => {
      const n = index.nodeById.get(nid);
      if (!n) return;
      out.push(n);
      for (const c of index.children.get(nid) ?? []) walk(c.id);
    };
    if (model?.root) walk(model.root);
    return out;
  }, [index.children, index.nodeById, model?.root]);

  const branchNodes = useMemo(() => {
    const nodes = model?.nodes ?? [];
    return focusedNodeSet ? nodes.filter(node => focusedNodeSet.has(node.id)) : nodes;
  }, [model, focusedNodeSet]);

  const selectAllTopics = useCallback(() => {
    setSelectedEdgeId(null);
    setSelectedAdvanced(null);
    setSelectedIds(branchNodes.map(node => node.id));
    setPrimaryId(focusedNodeSet ? focusRootId : model?.root ?? null);
  }, [branchNodes, focusRootId, focusedNodeSet, model?.root]);

  const matches = useMemo(() => {
    const query = search.trim().toLocaleLowerCase();
    if (!query) return [];
    return branchNodes.filter(node => node.content?.text.toLocaleLowerCase().includes(query)).map(node => node.id);
  }, [branchNodes, search]);

  const spatialIndex = useMemo(
    () => (projection && projection.layout.nodes.length > 600 ? createMindmapSpatialIndex(projection) : null),
    [projection],
  );
  const viewportSlice = useMemo(() => {
    if (!spatialIndex) return null;
    const margin = 280;
    return queryMindmapViewport(spatialIndex, {
      x: -pan.x / zoom - margin,
      y: -pan.y / zoom - margin,
      width: viewportSize.width / zoom + margin * 2,
      height: viewportSize.height / zoom + margin * 2,
    });
  }, [pan, spatialIndex, viewportSize, zoom]);

  const renderedLayoutNodes = useMemo(() => {
    const nodes = projection?.layout.nodes ?? [];
    const forced = new Set([...selectedIds, ...(editingId ? [editingId] : []), ...(primaryId ? [primaryId] : [])]);
    return nodes.filter((node, idx) => {
      if (focusedNodeSet && !focusedNodeSet.has(node.id)) return false;
      return !viewportSlice || viewportSlice.nodeIndexes.has(idx) || forced.has(node.id);
    });
  }, [editingId, focusedNodeSet, primaryId, projection, selectedIds, viewportSlice]);

  const renderedRoutes = useMemo(
    () =>
      (projection?.edges.routes ?? []).filter((route, idx) => {
        if (focusedNodeSet) {
          if (route.edgeId) {
            const edge = edgeById.get(route.edgeId);
            if (!edge || !focusedNodeSet.has(edge.sourceId) || !focusedNodeSet.has(edge.targetId)) return false;
          } else if (!focusedNodeSet.has(route.parentId) || !focusedNodeSet.has(route.childId)) {
            return false;
          }
        }
        return !viewportSlice || viewportSlice.routeIndexes.has(idx) || route.edgeId === selectedEdgeId;
      }),
    [edgeById, focusedNodeSet, projection, selectedEdgeId, viewportSlice],
  );

  const renderedAdvanced = useMemo(
    () =>
      projection
        ? {
            summaries: projection.advanced.summaries.filter(
              (_, idx) => !viewportSlice || viewportSlice.summaryIndexes.has(idx) || (selectedAdvanced?.type === "summary" && projection.advanced.summaries[idx]?.summaryId === selectedAdvanced.id),
            ),
            boundaries: projection.advanced.boundaries.filter(
              (_, idx) => !viewportSlice || viewportSlice.boundaryIndexes.has(idx) || (selectedAdvanced?.type === "boundary" && projection.advanced.boundaries[idx]?.boundaryId === selectedAdvanced.id),
            ),
            formulas: [],
          }
        : { summaries: [], boundaries: [], formulas: [] },
    [projection, selectedAdvanced, viewportSlice],
  );

  // ---- Load & Projection Sync ----
  const load = useCallback(
    async (nextTheme: ViewTheme = viewTheme, noticeEvent?: MindmapRevisionNotice) => {
      const requestId = ++loadRequestId.current;
      try {
        setError(null);
        const current = offlineSession.readState();
        const nextSnapshot = current.snapshot;
        if (!nextSnapshot) return;
        const historyState = {
          canUndo: current.canUndo || current.canUndoPending,
          canRedo: current.canRedo || current.canRedoPending,
        };
        if (nextSnapshot.artifact.kind !== "mindmap" || nextSnapshot.artifact.payload.kind !== "mindmap") {
          throw new Error("这个文件不是思维导图");
        }
        const incremental = noticeEvent ? incrementalProjectionInvalidation(noticeEvent) : null;
        const nextProjection =
          incremental && projectionRef.current
            ? await updateMindmapProjection(projectionRef.current, nextSnapshot, incremental, nextTheme)
            : await projectionScheduler.current.project(
                nextSnapshot,
                nextTheme,
                await measureMindmapText(nextSnapshot.artifact.payload.data),
              );
        if (requestId !== loadRequestId.current) return;
        setSnapshot(nextSnapshot);
        streamedRevision.current = nextSnapshot.artifact.revision;
        setProjection(nextProjection);
        projectionRef.current = nextProjection;
        setCanUndo(historyState.canUndo);
        setCanRedo(historyState.canRedo);
        setSelectedIds((cur) =>
          cur.filter((nid) => nextSnapshot.artifact.payload.kind === "mindmap" && nextSnapshot.artifact.payload.data.nodes.some((n) => n.id === nid)),
        );
        setFormulaTarget(cur => cur && nextSnapshot.artifact.payload.kind === "mindmap" && nextSnapshot.artifact.payload.data.nodes.some(n => n.id === cur) ? cur : null);
        setSupplementTool(cur => cur && nextSnapshot.artifact.payload.kind === "mindmap" && nextSnapshot.artifact.payload.data.nodes.some(n => n.id === cur.id) ? cur : null);
        setPrimaryId((cur) =>
          cur && nextSnapshot.artifact.payload.kind === "mindmap" && nextSnapshot.artifact.payload.data.nodes.some((n) => n.id === cur) ? cur : null,
        );
        setSelectedEdgeId((cur) =>
          cur && nextSnapshot.artifact.payload.kind === "mindmap" && nextSnapshot.artifact.payload.data.edges.some((e) => e.id === cur) ? cur : null,
        );
        setSelectedAdvanced((cur) => {
          if (!cur || nextSnapshot.artifact.payload.kind !== "mindmap") return null;
          const data = nextSnapshot.artifact.payload.data;
          const exists =
            cur.type === "summary"
              ? data.summaries.some((item) => item.id === cur.id)
              : cur.type === "boundary"
                ? data.boundaries.some((item) => item.id === cur.id)
                : data.formulas.some((item) => item.id === cur.id);
          return exists ? cur : null;
        });
      } catch (reason) {
        if (reason instanceof ProjectionCancelledError || requestId !== loadRequestId.current) return;
        setError(errorMessage(reason));
      } finally {
        if (requestId === loadRequestId.current) setBusy(false);
      }
    },
    [offlineSession, viewTheme],
  );

  useEffect(() => {
    void load(viewTheme);
  }, [load, viewTheme, offlineState.snapshot, offlineState.canUndo, offlineState.canRedo, offlineState.canUndoPending, offlineState.canRedoPending]);

  useEffect(() => () => projectionScheduler.current.dispose(), []);

  const submit = useCallback(
    async (commands: MindmapCommandInput[], origin: ArtifactCommandEnvelope["origin"] = "local") => {
      if (!offlineSession.readState().snapshot || commands.length === 0) return false;
      setBusy(true);
      setError(null);
      try {
        const accepted = await offlineSession.submit(commands, origin === "undo" || origin === "redo" ? origin : "local");
        if (accepted) await load(viewTheme);
        return accepted;
      } catch (reason) {
        setError(errorMessage(reason));
        return false;
      } finally {
        setBusy(false);
      }
    },
    [offlineSession, load, viewTheme],
  );

  const history = useCallback(
    async (action: "undo" | "redo") => {
      setBusy(true);
      try {
        await offlineSession.submitHistory(action);
        await load(viewTheme);
      } catch (reason) {
        setError(errorMessage(reason));
      } finally {
        setBusy(false);
      }
    },
    [offlineSession, load, viewTheme],
  );

  // Restore unfinished rich-text draft if browser reloaded mid-edit
  useEffect(() => {
    if (!model || restoredDraftOwner.current === `${id}:${offlineState.ownerId}`) return;
    restoredDraftOwner.current = `${id}:${offlineState.ownerId}`;
    const keys = artifactInputDraftKeys(id, offlineState.ownerId);
    const target = model.nodes.find((node) => keys.includes(`mindmap:${node.id}`));
    if (target) {
      setSelectedIds([target.id]);
      setPrimaryId(target.id);
      setEditingId(target.id);
    }
  }, [model, id, offlineState.ownerId]);

  // ---- Viewport Camera & Focusing ----
  const focusNode = useCallback(
    (nodeId: string, zoomOverride?: number) => {
      const node = layoutById.get(nodeId);
      const viewport = viewportRef.current;
      if (!node || !viewport) return;
      const rect = viewport.getBoundingClientRect();
      const targetZoom = zoomOverride ?? zoom;
      if (zoomOverride !== undefined) setZoom(targetZoom);
      setPan({
        x: rect.width / 2 - (node.x + node.width / 2) * targetZoom,
        y: rect.height / 2 - (node.y + node.height / 2) * targetZoom,
      });
      setSelectedIds([nodeId]);
      setPrimaryId(nodeId);
      setSelectedEdgeId(null);
      setSelectedAdvanced(null);
    },
    [layoutById, zoom],
  );

  const fitView = useCallback(() => {
    const viewport = viewportRef.current;
    if (!viewport || !projection) return;
    const rect = viewport.getBoundingClientRect();
    const nodes = focusedNodeSet
      ? projection.layout.nodes.filter((n) => focusedNodeSet.has(n.id))
      : projection.layout.nodes;
    if (nodes.length === 0) {
      setZoom(1);
      setPan({ x: 80, y: 80 });
      return;
    }
    let minX = Infinity;
    let minY = Infinity;
    let maxX = -Infinity;
    let maxY = -Infinity;
    for (const n of nodes) {
      minX = Math.min(minX, n.x);
      minY = Math.min(minY, n.y);
      maxX = Math.max(maxX, n.x + n.width);
      maxY = Math.max(maxY, n.y + n.height);
    }
    const contentW = Math.max(120, maxX - minX);
    const contentH = Math.max(80, maxY - minY);
    const nextZoom = clamp(Math.min((rect.width - 96) / contentW, (rect.height - 96) / contentH), 0.3, 1.35);
    const cx = minX + contentW / 2;
    const cy = minY + contentH / 2;
    setZoom(nextZoom);
    setPan({
      x: rect.width / 2 - cx * nextZoom,
      y: rect.height / 2 - cy * nextZoom,
    });
  }, [focusedNodeSet, projection]);

  const centerRoot = useCallback(() => {
    if (!model?.root) return;
    setFocusRootId(null);
    focusNode(model.root);
    setNotice("已居中定位中心主题");
  }, [focusNode, model?.root]);

  useEffect(() => {
    const nodeId = pendingFocus.current;
    if (nodeId && viewMode === "mind" && layoutById.has(nodeId)) {
      pendingFocus.current = null;
      focusNode(nodeId);
    }
  }, [focusNode, layoutById, viewMode]);

  useEffect(() => {
    if (!projection || !model || initialViewId.current === id) return;
    initialViewId.current = id;
    const anchor = new URLSearchParams(window.location.hash.slice(1)).get("node");
    if (anchor && layoutById.has(anchor)) {
      focusNode(anchor);
      return;
    }
    if (model.root) {
      fitView();
      setSelectedIds([model.root]);
      setPrimaryId(model.root);
    }
  }, [fitView, focusNode, id, layoutById, model, projection]);

  const revealCommands = useCallback(
    (nodeId: string | null): MindmapCommandInput[] => {
      const commands: MindmapCommandInput[] = [];
      let node = nodeId ? index.nodeById.get(nodeId) : undefined;
      while (node) {
        if (node.collapsed) {
          commands.push({ typeId: "mindmap.setNodeCollapsed", payload: { type: "setNodeCollapsed", nodeId: node.id, collapsed: false } });
        }
        node = node.parentId ? index.nodeById.get(node.parentId) : undefined;
      }
      return commands;
    },
    [index],
  );

  // ---- Core Mindmap Structural Commands ----
  const selectNode = useCallback(
    (nodeId: string, additive = false) => {
      // If Format Painter is active, apply copied style immediately on click!
      if (formatPainter && !additive) {
        const target = index.nodeById.get(nodeId);
        if (target && !busy) {
          if (JSON.stringify(target.style) !== JSON.stringify(formatPainter.style)) {
            void submit([{
              typeId: "mindmap.setNodeStyle",
              payload: { type: "setNodeStyle", nodeId, style: formatPainter.style },
            }]).then(ok => { if (ok) setNotice("已应用格式刷样式"); });
          }
          if (!formatPainter.locked) setFormatPainter(null);
        }
      }
      const next = additive
        ? selectedIds.includes(nodeId) ? selectedIds.filter(v => v !== nodeId) : [...selectedIds, nodeId]
        : [nodeId];
      setSelectedIds(next);
      setPrimaryId(next.at(-1) ?? null);
      setSelectedEdgeId(null);
      setSelectedAdvanced(null);
      setContextMenu(null);
    },
    [busy, formatPainter, index.nodeById, selectedIds, submit],
  );

  const selectAdvanced = useCallback((selection: MindmapAdvancedSelection) => {
    setSelectedIds([]);
    setPrimaryId(null);
    setSelectedEdgeId(null);
    setSelectedAdvanced(selection);
    setInspectorOpen(true);
    setContextMenu(null);
  }, []);

  const addNode = useCallback(
    async (mode: "root" | "child" | "sibling", anchorId?: string, autoEdit = true) => {
      if (!model || busy) return;
      const anchor = anchorId ? index.nodeById.get(anchorId) : selected;
      const nodeId = randomId();
      let parentId: string | null = null;
      let insertionIndex = 0;
      if (!model.root) mode = "root";
      if (mode === "root") {
        if (model.root) return;
      } else if (mode === "child") {
        parentId = anchor?.id ?? model.root;
        if (!parentId) return;
        insertionIndex = index.children.get(parentId)?.length ?? 0;
      } else {
        if (!anchor || !anchor.parentId) return void addNode("child", anchor?.id, autoEdit);
        parentId = anchor.parentId;
        const siblings = index.children.get(parentId) ?? [];
        insertionIndex = Math.max(0, siblings.findIndex((node) => node.id === anchor.id) + 1);
      }
      const text = mode === "root" ? "中心主题" : mode === "child" ? "分支主题" : "同级主题";
      pendingFocus.current = nodeId;
      const ok = await submit([
        ...revealCommands(parentId),
        {
          typeId: "mindmap.addNode",
          payload: { type: "addNode", nodeId, parentId, content: richText(text), attrs: {}, index: insertionIndex },
        },
      ]);
      if (ok) {
        setSelectedIds([nodeId]);
        setPrimaryId(nodeId);
        if (autoEdit && viewMode === "mind") setEditingId(nodeId);
      } else {
        pendingFocus.current = null;
      }
    },
    [busy, index, model, revealCommands, selected, submit, viewMode],
  );

  /** Tencent Docs `添加上级主题 (⇧Tab)` — wraps selected non-root node with a new parent node! */
  const insertParentNode = useCallback(
    async (targetId?: string) => {
      if (!model || busy) return;
      const node = targetId ? index.nodeById.get(targetId) : selected;
      if (!node || !node.parentId) {
        setNotice("中心主题无法添加上级主题");
        return;
      }
      const siblings = index.children.get(node.parentId) ?? [];
      const idx = Math.max(0, siblings.findIndex((s) => s.id === node.id));
      const newParentId = randomId();
      pendingFocus.current = newParentId;
      const ok = await submit([
        {
          typeId: "mindmap.addNode",
          payload: {
            type: "addNode",
            nodeId: newParentId,
            parentId: node.parentId,
            content: richText("上级主题"),
            attrs: {},
            index: idx,
          },
        },
        {
          typeId: "mindmap.moveNode",
          payload: { type: "moveNode", nodeId: node.id, newParentId, index: 0 },
        },
      ]);
      if (ok) {
        setSelectedIds([newParentId]);
        setPrimaryId(newParentId);
        if (viewMode === "mind") setEditingId(newParentId);
      } else {
        pendingFocus.current = null;
      }
    },
    [busy, index.children, index.nodeById, model, selected, submit, viewMode],
  );

  const replaceNodeText = useCallback(
    async (nodeId: string, content: RichText) => {
      if (JSON.stringify(content) === JSON.stringify(index.nodeById.get(nodeId)?.content)) {
        setEditingId(null);
        return true;
      }
      const committed = await submit([
        {
          typeId: "mindmap.replaceNodeText",
          payload: { type: "replaceNodeText", nodeId, content },
        },
      ]);
      if (committed) setEditingId((cur) => (cur === nodeId ? null : cur));
      return committed;
    },
    [index, submit],
  );

  const renameNodePlain = useCallback(
    (nodeId: string, nextText: string) => {
      const node = index.nodeById.get(nodeId);
      if (!node) return;
      const content = renameMindmapContent(node.content, nextText);
      void replaceNodeText(nodeId, content);
    },
    [index.nodeById, replaceNodeText],
  );

  const patchNodeText = useCallback(
    async (nodeId: string, draft: RichText, range: TextRange, patch: InlineStylePatch) => {
      const current = index.nodeById.get(nodeId)?.content ?? null;
      const commands: MindmapCommandInput[] = [];
      if (JSON.stringify(draft) !== JSON.stringify(current)) {
        commands.push({ typeId: "mindmap.replaceNodeText", payload: { type: "replaceNodeText", nodeId, content: draft } });
      }
      commands.push({ typeId: "mindmap.patchNodeTextRange", payload: { type: "patchNodeTextRange", nodeId, range, patch } });
      return submit(commands);
    },
    [index, submit],
  );

  const deleteSelection = useCallback(
    async (explicitIds?: readonly string[]) => {
      if (!model || busy) return false;
      const roots = selectionRoots(explicitIds ?? selectedIds, index);
      if (roots.length === 0) return false;
      if (!await submit(roots.map(nodeId => ({
        typeId: "mindmap.deleteNode", payload: { type: "deleteNode", nodeId },
      })))) return false;
      if (focusRootId && roots.includes(focusRootId)) setFocusRootId(null);
      setSelectedIds([]);
      setPrimaryId(null);
      return true;
    },
    [busy, focusRootId, index, model, selectedIds, submit],
  );

  const copySelection = useCallback(
    async (cut = false) => {
      if (!model) return;
      const payload = createClipboardPayload(model, selectedIds, index);
      if (!payload) return;
      const text = JSON.stringify(payload);
      try {
        if (!navigator.clipboard?.writeText) throw new Error("剪贴板不可用");
        await navigator.clipboard.writeText(text);
      } catch {
        if (cut) {
          setNotice("无法写入剪贴板，原主题已保留");
          return;
        }
        fallbackClipboard.current = { id, text, localOnly: true };
        setNotice("已复制到当前导图，可在此处粘贴");
        return;
      }
      fallbackClipboard.current = { id, text, localOnly: false };
      if (cut) {
        // A permission prompt may outlive the selection or a remote update.
        if (offlineSession.readState().snapshot?.artifact.revision !== revision) {
          setNotice("导图已更改，仅复制了原主题");
          return;
        }
        if (!await deleteSelection(payload.roots)) return;
      }
      setNotice(`已${cut ? "剪切" : "复制"} ${payload.nodes.length} 个主题`);
    },
    [deleteSelection, id, index, model, offlineSession, revision, selectedIds],
  );

  const paste = useCallback(async () => {
    if (!model || busy) return;
    let text: string;
    try {
      const local = fallbackClipboard.current;
      text = local.id === id && local.localOnly ? local.text : await navigator.clipboard.readText();
    } catch {
      text = fallbackClipboard.current.id === id ? fallbackClipboard.current.text : "";
    }
    if (offlineSession.readState().snapshot?.artifact.revision !== revision) {
      setNotice("导图已更改，请重新选择粘贴位置");
      return;
    }
    const parentId = selected?.id ?? model.root;
    const payload = parseClipboardPayload(text);
    if (!payload) {
      if (!text.trim()) return setNotice("剪贴板里没有可粘贴的主题内容");
      if (/^\s*\{/.test(text) && text.includes('"open-office/mindmap-fragment"')) {
        return setNotice("剪贴板中的主题数据不完整，未粘贴");
      }
      const nodeId = randomId();
      const insertionIndex = parentId ? index.children.get(parentId)?.length ?? 0 : 0;
      pendingFocus.current = nodeId;
      if (await submit([
        ...revealCommands(parentId),
        { typeId: "mindmap.addNode", payload: { type: "addNode", nodeId, parentId, content: richText(text), attrs: {}, index: insertionIndex } },
      ])) {
        setSelectedIds([nodeId]);
        setPrimaryId(nodeId);
      } else pendingFocus.current = null;
      return;
    }
    const insertionIndex = parentId ? index.children.get(parentId)?.length ?? 0 : 0;
    const container = !parentId && payload.roots.length > 1 ? randomId() : null;
    const built = buildPasteCommands(payload, container ?? parentId, insertionIndex, randomId, randomId);
    if (container) built.commands.unshift({
      typeId: "mindmap.addNode",
      payload: { type: "addNode", nodeId: container, parentId: null, content: richText("中心主题"), attrs: {}, index: 0 },
    });
    pendingFocus.current = built.rootIds[0] ?? null;
    if (await submit([...revealCommands(parentId), ...built.commands])) {
      setSelectedIds(built.rootIds);
      setPrimaryId(built.rootIds[0] ?? null);
    } else {
      pendingFocus.current = null;
    }
  }, [busy, id, index.children, model, offlineSession, revision, revealCommands, selected, submit]);

  const duplicateSelectedBranch = useCallback(async () => {
    if (!model || busy || !selected?.parentId) return;
    const payload = createClipboardPayload(model, [selected.id], index);
    if (!payload) return;
    const siblings = index.children.get(selected.parentId) ?? [];
    const insertAt = Math.max(0, siblings.findIndex((s) => s.id === selected.id) + 1);
    const built = buildPasteCommands(payload, selected.parentId, insertAt, randomId, randomId);
    pendingFocus.current = built.rootIds[0] ?? null;
    if (await submit(built.commands)) {
      setSelectedIds(built.rootIds);
      setPrimaryId(built.rootIds[0] ?? null);
      setNotice("已复制主题副本");
    } else {
      pendingFocus.current = null;
    }
  }, [busy, index, model, selected, submit]);

  const siblings = selected?.parentId ? index.children.get(selected.parentId) ?? [] : [];
  const siblingIndex = siblings.findIndex(s => s.id === selected?.id);
  const moveSibling = useCallback(
    async (nodeId: string, direction: "up" | "down") => {
      if (busy) return;
      const node = index.nodeById.get(nodeId);
      if (!node?.parentId) return;
      const siblings = index.children.get(node.parentId) ?? [];
      const at = siblings.findIndex((s) => s.id === nodeId);
      const nextAt = direction === "up" ? at - 1 : at + 1;
      if (at < 0 || nextAt < 0 || nextAt >= siblings.length) return;
      await submit([
        {
          typeId: "mindmap.moveNode",
          payload: { type: "moveNode", nodeId, newParentId: node.parentId, index: nextAt },
        },
      ]);
    },
    [busy, index.children, index.nodeById, submit],
  );

  const outdentNode = useCallback(
    async (targetId?: string) => {
      const node = targetId ? index.nodeById.get(targetId) : selected;
      if (!node?.parentId) return;
      const parent = index.nodeById.get(node.parentId);
      if (!parent?.parentId) return;
      const grandSiblings = index.children.get(parent.parentId) ?? [];
      const at = grandSiblings.findIndex((item) => item.id === parent.id);
      await submit([
        {
          typeId: "mindmap.moveNode",
          payload: { type: "moveNode", nodeId: node.id, newParentId: parent.parentId, index: at + 1 },
        },
      ]);
    },
    [index.children, index.nodeById, selected, submit],
  );

  // ---- Advanced Structures: Relationship, Summary, Boundary, Formula ----
  const addRelationship = useCallback(async () => {
    if (!model || busy || !capabilities.has("mindmap.addEdge")) return;
    let sourceId: string | undefined;
    let targetId: string | undefined;
    if (selectedIds.length >= 2) {
      [sourceId, targetId] = selectedIds.slice(-2);
    } else if (selected && model.nodes.length >= 2) {
      sourceId = selected.id;
      const other = model.nodes.find((n) => n.id !== selected.id && n.id !== selected.parentId) ?? model.nodes.find((n) => n.id !== selected.id);
      targetId = other?.id;
    }
    if (!sourceId || !targetId) {
      setNotice("请先创建至少两个主题后再添加关联线");
      return;
    }
    const edgeId = randomId();
    if (
      await submit([
        {
          typeId: "mindmap.addEdge",
          payload: {
            type: "addEdge",
            edge: { id: edgeId, sourceId, targetId, label: richText("关联"), style: { ...model.settings.connector, dashed: true, color: "#722ed1" }, attrs: {} },
          },
        },
      ])
    ) {
      setSelectedIds([]);
      setPrimaryId(null);
      setSelectedEdgeId(edgeId);
      setSelectedAdvanced(null);
      setInspectorOpen(true);
      setNotice("已添加关联线，可在右侧调整起点/终点与标签");
    }
  }, [busy, capabilities, model, selected, selectedIds, submit]);

  const addSummary = useCallback(async () => {
    if (!model || busy || !capabilities.has("mindmap.addSummary")) return;
    const parentId = selected?.parentId;
    if (!parentId || selectedIds.some(id => index.nodeById.get(id)?.parentId !== parentId)) {
      setNotice("概要只能覆盖同一父主题下的同级主题");
      return;
    }
    const siblings = index.children.get(parentId) ?? [];
    const ids = new Set(selectedIds);
    const chosen = siblings.filter(node => ids.has(node.id));
    if (!chosen.length) return;
    const startNodeId = chosen[0]!.id;
    const endNodeId = chosen[chosen.length - 1]!.id;
    const entityId = randomId();
    if (
      await submit([
        { typeId: "mindmap.addSummary", payload: { type: "addSummary", summary: { id: entityId, startNodeId, endNodeId, content: richText("核心概要") } } },
      ])
    ) {
      selectAdvanced({ type: "summary", id: entityId });
      setNotice("已添加分支概要");
    }
  }, [busy, capabilities, index, model, selectAdvanced, selected, selectedIds, submit]);

  const addBoundary = useCallback(async () => {
    if (!selected || busy || !capabilities.has("mindmap.addBoundary")) return;
    const entityId = randomId();
    if (
      await submit([
        { typeId: "mindmap.addBoundary", payload: { type: "addBoundary", boundary: { id: entityId, rootNodeId: selected.id, label: richText("重点分组") } } },
      ])
    ) {
      selectAdvanced({ type: "boundary", id: entityId });
      setNotice("已添加子树外框");
    }
  }, [busy, capabilities, selectAdvanced, selected, submit]);

  const addFormula = useCallback(async (source: string, display: "inline" | "block") => {
    if (!formulaTarget || busy || !capabilities.has("mindmap.addFormula")) return false;
    const entityId = randomId();
    if (
      await submit([
        { typeId: "mindmap.addFormula", payload: { type: "addFormula", formula: { id: entityId, nodeId: formulaTarget, source, display } } },
      ])
    ) {
      selectAdvanced({ type: "formula", id: entityId });
      setFormulaTarget(null);
      setNotice("已插入 LaTeX 公式");
      return true;
    }
    return false;
  }, [busy, capabilities, selectAdvanced, formulaTarget, submit]);

  const updateAdvanced = useCallback(
    (patch: Record<string, unknown>) => {
      if (!selectedAdvanced || busy) return;
      const suffix = selectedAdvanced.type === "summary" ? "Summary" : selectedAdvanced.type === "boundary" ? "Boundary" : "Formula";
      if (!capabilities.has(`mindmap.update${suffix}`)) return;
      void submit([{ typeId: `mindmap.update${suffix}`, payload: { type: `update${suffix}`, [`${selectedAdvanced.type}Id`]: selectedAdvanced.id, ...patch } }]);
    },
    [busy, capabilities, selectedAdvanced, submit],
  );

  const deleteAdvanced = useCallback(async () => {
    if (!selectedAdvanced || busy || !selectedAdvancedDeleteCapability || !capabilities.has(selectedAdvancedDeleteCapability)) return;
    const suffix = selectedAdvanced.type === "summary" ? "Summary" : selectedAdvanced.type === "boundary" ? "Boundary" : "Formula";
    if (await submit([{ typeId: `mindmap.delete${suffix}`, payload: { type: `delete${suffix}`, [`${selectedAdvanced.type}Id`]: selectedAdvanced.id } }])) {
      setSelectedAdvanced(null);
    }
  }, [busy, capabilities, selectedAdvanced, selectedAdvancedDeleteCapability, submit]);

  const updateEdge = useCallback(
    (patch: { sourceId?: string; targetId?: string; label?: RichText | null }) => {
      if (!selectedEdge || busy || !capabilities.has("mindmap.updateEdge")) return;
      void submit([{ typeId: "mindmap.updateEdge", payload: { type: "updateEdge", edgeId: selectedEdge.id, ...patch } }]);
    },
    [busy, capabilities, selectedEdge, submit],
  );

  const setEdgeStyle = useCallback(
    (patch: Partial<MindmapConnectorStyle>) => {
      if (!selectedEdge || busy || !capabilities.has("mindmap.setEdgeStyle")) return;
      void submit([{ typeId: "mindmap.setEdgeStyle", payload: { type: "setEdgeStyle", edgeId: selectedEdge.id, style: { ...selectedEdge.style, ...patch } } }]);
    },
    [busy, capabilities, selectedEdge, submit],
  );

  const deleteSelectedEdge = useCallback(async () => {
    if (!selectedEdge || busy || !capabilities.has("mindmap.deleteEdge")) return;
    if (await submit([{ typeId: "mindmap.deleteEdge", payload: { type: "deleteEdge", edgeId: selectedEdge.id } }])) {
      setSelectedEdgeId(null);
    }
  }, [busy, capabilities, selectedEdge, submit]);

  const moveNode = useCallback(
    async (sourceId: string, target: DropTarget) => {
      const source = index.nodeById.get(sourceId);
      const destination = index.nodeById.get(target.id);
      if (!source || !destination || source.id === destination.id || source.parentId === null || isDescendant(index, source.id, destination.id)) return;
      let newParentId: string | null;
      let insertionIndex: number;
      if (target.position === "child") {
        newParentId = destination.id;
        insertionIndex = index.children.get(destination.id)?.length ?? 0;
      } else {
        newParentId = destination.parentId;
        if (!newParentId) return;
        const siblings = index.children.get(newParentId) ?? [];
        const targetIndex = siblings.findIndex((node) => node.id === destination.id);
        insertionIndex = targetIndex + (target.position === "after" ? 1 : 0);
      }
      await submit([{ typeId: "mindmap.moveNode", payload: { type: "moveNode", nodeId: sourceId, newParentId, index: insertionIndex } }]);
    },
    [index, submit],
  );

  // ---- Style, Settings, Collapse Levels & Supplements ----
  const setNodeStyle = useCallback(
    (patch: Partial<MindmapNodeStyle>) => {
      if (!selected || busy) return;
      const targets = selectedIds.length > 1 ? selectedIds.map((sid) => index.nodeById.get(sid)).filter((n): n is MindmapNode => Boolean(n)) : [selected];
      void submit(
        targets.map((n) => ({
          typeId: "mindmap.setNodeStyle",
          payload: { type: "setNodeStyle", nodeId: n.id, style: { ...n.style, ...patch } },
        })),
      );
    },
    [busy, index.nodeById, selected, selectedIds, submit],
  );

  const applyStyleToSiblings = useCallback(() => {
    if (!selected?.parentId || busy) return;
    const siblings = index.children.get(selected.parentId) ?? [];
    const cmds: MindmapCommandInput[] = siblings
      .filter((s) => s.id !== selected.id)
      .map((s) => ({
        typeId: "mindmap.setNodeStyle",
        payload: { type: "setNodeStyle", nodeId: s.id, style: JSON.parse(JSON.stringify(selected.style)) },
      }));
    if (cmds.length > 0) {
      void submit(cmds).then((ok) => {
        if (ok) setNotice(`已将样式同步到 ${cmds.length} 个同级主题`);
      });
    }
  }, [busy, index.children, selected, submit]);

  const resetAllNodeStyles = useCallback(() => {
    if (!model || busy) return;
    const cmds: MindmapCommandInput[] = model.nodes
      .filter((n) => n.style.fillColor || n.style.borderColor || n.style.textColor)
      .map((n) => ({
        typeId: "mindmap.setNodeStyle",
        payload: { type: "setNodeStyle", nodeId: n.id, style: { ...n.style, fillColor: null, borderColor: null, textColor: null } },
      }));
    if (cmds.length > 0) {
      void submit(cmds).then((ok) => {
        if (ok) setNotice("已恢复全部主题的默认配色");
      });
    }
  }, [busy, model, submit]);

  const saveSupplement = useCallback(
    async (nodeId: string, patch: Partial<MindmapNodeSupplement>) => {
      const current = offlineSession.readState().snapshot?.artifact.payload;
      const node = current?.kind === "mindmap" && current.data.nodes.find(n => n.id === nodeId);
      if (!node || busy || !capabilities.has("mindmap.setNodeSupplement")) return false;
      const error = supplementError(patch);
      if (error) { setNotice(error); return false; }
      // A stale input must not roll back another field changed during an upload or dialog.
      const previous = index.nodeById.get(nodeId)?.supplement;
      const fields = Object.keys(patch) as (keyof MindmapNodeSupplement)[];
      if (fields.some(key => JSON.stringify(previous?.[key]) !== JSON.stringify(node.supplement[key]))) {
        setNotice("主题内容已更新，请重新打开后再编辑");
        return false;
      }
      if (fields.every(key => key === "note" ? node.supplement.note?.text === patch.note?.text
        : JSON.stringify(node.supplement[key]) === JSON.stringify(patch[key]))) return true;
      return submit([{
        typeId: "mindmap.setNodeSupplement",
        payload: { type: "setNodeSupplement", nodeId, supplement: { ...node.supplement, ...patch } },
      }]);
    }, [busy, capabilities, index, offlineSession, submit],
  );
  const setNodeSupplement = useCallback((patch: Partial<MindmapNodeSupplement>) => {
    if (selected) void saveSupplement(selected.id, patch);
  }, [saveSupplement, selected]);

  const toggleNodeMarker = useCallback(
    (marker: string) => {
      if (!selected || busy) return;
      const cur = selected.supplement.markers;
      const next = cur.includes(marker) ? cur.filter((m) => m !== marker) : [...cur, marker];
      setNodeSupplement({ markers: next });
    },
    [busy, selected, setNodeSupplement],
  );

  const uploadNodeImage = useCallback(
    async (file: File) => {
      if (!selected || busy || !capabilities.has("mindmap.setNodeSupplement")) return;
      if (!file.type.startsWith("image/")) { setNotice("请选择图片文件"); return; }
      setBusy(true);
      try {
        const asset = await api.uploadAsset(id, file, file.name);
        if (await saveSupplement(selected.id, { image: { assetId: asset.assetId, alt: file.name, width: null, height: null } })) {
          setNotice(`已插入图片「${file.name}」`);
        }
      } catch (reason) {
        setError(errorMessage(reason));
      } finally {
        setBusy(false);
      }
    },
    [busy, capabilities, id, selected, saveSupplement],
  );

  const toggleWholeTextStyle = useCallback(
    (field: "bold" | "italic" | "underline" | "strikethrough") => {
      if (!selected?.content?.text || busy) return;
      const current = selected.content.runs[0]?.style[field] === true;
      void submit([
        {
          typeId: "mindmap.patchNodeTextRange",
          payload: { type: "patchNodeTextRange", nodeId: selected.id, range: { start: 0, end: [...selected.content.text].length }, patch: { [field]: !current } },
        },
      ]);
    },
    [busy, selected, submit],
  );

  const setWholeTextFont = useCallback(
    (fontFamily: string) => {
      if (!selected?.content?.text || busy) return;
      void submit([
        {
          typeId: "mindmap.patchNodeTextRange",
          payload: { type: "patchNodeTextRange", nodeId: selected.id, range: { start: 0, end: [...selected.content.text].length }, patch: { fontFamily } },
        },
      ]);
    },
    [busy, selected, submit],
  );

  const setWholeTextFontSize = useCallback(
    (fontSize: number) => {
      if (!selected?.content?.text || busy) return;
      void submit([
        {
          typeId: "mindmap.patchNodeTextRange",
          payload: { type: "patchNodeTextRange", nodeId: selected.id, range: { start: 0, end: [...selected.content.text].length }, patch: { fontSize } },
        },
      ]);
    },
    [busy, selected, submit],
  );

  const setLayout = useCallback(
    (layout: MindmapLayoutKind) => {
      if (!model || busy) return;
      setLayoutMenuOpen(false);
      void submit([{ typeId: "mindmap.setSettings", payload: { type: "setSettings", settings: { ...model.settings, layout } } }]);
    },
    [busy, model, submit],
  );

  const setMapTheme = useCallback(
    async (themeId: string) => {
      if (!model || busy) return;
      setThemeMenuOpen(false);
      setCanvasBg(null);
      if (themeId === (model.settings.themeId ?? "ocean")) return;
      await submit([{ typeId: "mindmap.setSettings", payload: { type: "setSettings", settings: { ...model.settings, themeId } } }]);
    },
    [busy, model, submit],
  );

  const setConnectorStyle = useCallback(
    (patch: Partial<MindmapConnectorStyle>) => {
      if (!model || busy) return;
      void submit([
        {
          typeId: "mindmap.setSettings",
          payload: { type: "setSettings", settings: { ...model.settings, connector: { ...model.settings.connector, ...patch } } },
        },
      ]);
    },
    [busy, model, submit],
  );

  const expandAll = useCallback(() => {
    if (!model || busy) return;
    const cmds: MindmapCommandInput[] = branchNodes
      .filter((n) => n.collapsed)
      .map((n) => ({ typeId: "mindmap.setNodeCollapsed", payload: { type: "setNodeCollapsed", nodeId: n.id, collapsed: false } }));
    if (cmds.length > 0) void submit(cmds);
    setLevelMenuOpen(false);
  }, [branchNodes, busy, model, submit]);

  const collapseToLevel = useCallback(
    (maxDepth: number) => {
      if (!model || busy) return;
      const cmds: MindmapCommandInput[] = [];
      const base = focusRootId ? index.depth.get(focusRootId) ?? 0 : 0;
      for (const node of branchNodes) {
        const depth = (index.depth.get(node.id) ?? 0) - base;
        const hasKids = (index.children.get(node.id)?.length ?? 0) > 0;
        if (!hasKids) continue;
        const shouldCollapse = depth >= maxDepth;
        if (node.collapsed !== shouldCollapse) {
          cmds.push({ typeId: "mindmap.setNodeCollapsed", payload: { type: "setNodeCollapsed", nodeId: node.id, collapsed: shouldCollapse } });
        }
      }
      if (cmds.length > 0) void submit(cmds);
      setLevelMenuOpen(false);
    },
    [branchNodes, busy, focusRootId, index.children, index.depth, model, submit],
  );

  // ---- Templates, Starter Map & Markdown-to-Mindmap ----
  const pendingFitRef = useRef(false);
  const showBranch = (nodeId: string | null) => {
    if (nodeId) {
      setSelectedIds([nodeId]);
      setPrimaryId(nodeId);
      setSelectedEdgeId(null);
      setSelectedAdvanced(null);
    }
    setContextMenu(null);
    if (focusRootId === nodeId) return fitView();
    pendingFitRef.current = true;
    setFocusRootId(nodeId);
  };
  useEffect(() => {
    if (!pendingFitRef.current || !projection || projection.layout.nodes.length === 0) return;
    pendingFitRef.current = false;
    const raf = window.requestAnimationFrame(() => fitView());
    return () => window.cancelAnimationFrame(raf);
  }, [fitView, projection]);

  const handleApplyStarter = useCallback(() => {
    if (!model || busy) return;
    const { commands, rootId } = buildStarterMindmapCommands(model.root);
    pendingFocus.current = rootId;
    void submit(commands).then((ok) => {
      if (ok) {
        pendingFitRef.current = true;
        setNotice("已初始化中心主题与默认分支");
      }
    });
  }, [busy, model, submit]);

  const handleApplyTemplate = useCallback(
    (templateId: MindmapTemplateDescriptor["id"]) => {
      if (!model || busy) return;
      const { commands, rootId } = buildMindmapTemplateCommands(templateId, model.root);
      pendingFocus.current = rootId;
      void submit(commands).then((ok) => {
        if (ok) {
          setFocusRootId(null);
          pendingFitRef.current = true;
          setNotice("已应用思维导图模板");
        }
      });
    },
    [busy, model, submit],
  );

  const handleImportMarkdown = useCallback(
    (markdown: string) => {
      if (!model || busy) return;
      const { commands, rootId, nodeCount } = parseMarkdownToMindmapCommands(markdown, model.root);
      if (commands.length === 0) {
        setNotice("未解析到有效标题或列表，请检查 Markdown 格式");
        return;
      }
      pendingFocus.current = rootId;
      void submit(commands).then((ok) => {
        if (ok) {
          setFocusRootId(null);
          pendingFitRef.current = true;
          setNotice(`已从 Markdown 生成 ${nodeCount} 个主题`);
        }
      });
    },
    [busy, model, submit],
  );

  // ---- Search & Replace ----
  const nextSearchMatch = useCallback(
    (delta: 1 | -1) => {
      if (busy || matches.length === 0) return;
      const next = searchCursor < 0 ? (delta === 1 ? 0 : matches.length - 1) : (searchCursor + delta + matches.length) % matches.length;
      setSearchCursor(next);
      const nodeId = matches[next]!;
      const commands = revealCommands(index.nodeById.get(nodeId)?.parentId ?? null);
      if (commands.length) {
        pendingFocus.current = nodeId;
        void submit(commands).then((ok) => { if (!ok) pendingFocus.current = null; });
      } else {
        focusNode(nodeId);
      }
    },
    [busy, focusNode, index.nodeById, matches, revealCommands, searchCursor, submit],
  );

  const replaceCurrentMatch = useCallback(
    (replacement: string) => {
      const q = search.trim();
      if (!q || matches.length === 0 || busy) return;
      const idx = searchCursor >= 0 && searchCursor < matches.length ? searchCursor : 0;
      const nodeId = matches[idx]!;
      const node = index.nodeById.get(nodeId);
      if (!node?.content?.text) return;
      const nextText = node.content.text.replace(new RegExp(escapeRegex(q), "i"), () => replacement);
      void replaceNodeText(nodeId, renameMindmapContent(node.content, nextText));
    },
    [busy, index.nodeById, matches, replaceNodeText, search, searchCursor],
  );

  const replaceAllMatches = useCallback(
    (replacement: string) => {
      const q = search.trim();
      if (!q || matches.length === 0 || busy) return;
      const re = new RegExp(escapeRegex(q), "gi");
      const cmds: MindmapCommandInput[] = [];
      for (const nid of matches) {
        const node = index.nodeById.get(nid);
        if (!node?.content?.text) continue;
        const nextText = node.content.text.replace(re, () => replacement);
        if (nextText !== node.content.text) {
          cmds.push({
            typeId: "mindmap.replaceNodeText",
            payload: { type: "replaceNodeText", nodeId: nid, content: renameMindmapContent(node.content, nextText) },
          });
        }
      }
      if (cmds.length > 0) {
        void submit(cmds).then((ok) => {
          if (ok) setNotice(`已替换 ${cmds.length} 个主题内容`);
        });
      }
    },
    [busy, index.nodeById, matches, search, submit],
  );

  useEffect(() => {
    setSearchCursor(-1);
  }, [search, matches.join("\u0000")]);

  // ---- Topbar File Actions (Rename, Star, New, Duplicate, Import, Export, History, Present) ----
  const commitTitleRename = useCallback(async () => {
    const trimmed = docTitle.trim() || "未命名思维导图";
    setDocTitle(trimmed);
    try {
      await api.patch(id, { title: trimmed });
      setNotice("标题已保存");
    } catch (reason) {
      setNotice(`重命名失败：${errorMessage(reason)}`);
    }
  }, [docTitle, id]);

  const toggleStar = useCallback(async () => {
    const next = !starred;
    setStarred(next);
    try {
      await api.patch(id, { starred: next });
    } catch {
      setStarred(!next);
    }
  }, [id, starred]);

  const createNewMindmap = useCallback(async () => {
    try {
      const created = await api.create("mindmap", "未命名思维导图");
      if (onOpenArtifact) onOpenArtifact(created.id, created.title, "mindmap");
      else window.location.assign(`/?doc=${encodeURIComponent(created.id)}`);
    } catch (reason) {
      setNotice(`新建思维导图失败：${errorMessage(reason)}`);
    }
  }, [onOpenArtifact]);

  const copyRevision = useRevisionCopy(id, "mindmap", onOpenArtifact);
  const duplicateMindmap = useCallback(async () => {
    try {
      await copyRevision(await syncedRevision(offlineSession));
    } catch (reason) {
      setNotice(`生成副本失败：${errorMessage(reason)}`);
    }
  }, [copyRevision, offlineSession]);

  const handleImportExternalFile = useCallback(
    async (file: File) => {
      try {
        const { artifact: meta, warnings } = await api.upload(file, "audit");
        if (onOpenArtifact) onOpenArtifact(meta.id, meta.title, meta.kind, warnings);
        else window.location.assign(`/?doc=${encodeURIComponent(meta.id)}`);
      } catch (reason) {
        setNotice(`导入文件失败：${errorMessage(reason)}`);
      }
    },
    [onOpenArtifact],
  );

  const triggerExport = useCallback(
    async (format: "print" | "png" | "svg" | "html" | "md" | "json" | "pdf-fit" | "pdf-tile") => {
      try {
        await syncedRevision(offlineSession);
      } catch {
        setNotice("最新更改尚未同步，请同步后再导出或打印");
        return;
      }
      if (format === "print") {
        try {
          await printMindmap(api.exportMindmap(id, "svg"), docTitle);
        } catch {
          setNotice("无法生成打印预览，请稍后再试");
        }
        return;
      }
      if (format === "png") {
        void exportMindmapSvgToPng(api.exportMindmap(id, "svg"), docTitle || "mindmap").then((ok) => {
          setNotice(ok ? "已导出高清 PNG 图片" : "导出 PNG 失败");
        });
        return;
      }
      const href =
        format === "pdf-fit"
          ? api.exportMindmap(id, "pdf", "fit")
          : format === "pdf-tile"
            ? api.exportMindmap(id, "pdf", "tile")
            : api.exportMindmap(id, format);
      const ext = format.startsWith("pdf") ? "pdf" : format === "json" ? "mindmap.json" : format;
      try {
        await downloadAuthenticatedFile(href, `${docTitle || "mindmap"}.${ext}`);
        setNotice(`正在导出 ${ext.toUpperCase()} 文件…`);
      } catch (reason) {
        setNotice(reason instanceof Error ? reason.message : "导出失败");
      }
    },
    [docTitle, id, offlineSession],
  );

  const showHistory = useCallback((nameCurrent: boolean) => {
    setNameRequest(n => nameCurrent ? n + 1 : 0);
    setInspectorOpen(false);
    setHistoryOpen(true);
  }, []);
  const openHistoryDrawer = useCallback(() => showHistory(false), [showHistory]);

  const restoreHistoryVersion = useCallback(
    async (version: number) => {
      setHistoryBusy(true);
      try {
        await api.restoreSnapshot(id, version, revision);
        await offlineSession.refresh();
        await load(viewTheme);
        setNotice(`已恢复到版本 #${version}`);
      } catch (reason) {
        setNotice(`恢复版本失败：${errorMessage(reason)}`);
      } finally {
        setHistoryBusy(false);
      }
    },
    [id, load, offlineSession, revision, viewTheme],
  );

  const startPresentation = useCallback(() => {
    if (presentationNodes.length === 0) {
      setNotice("请先创建主题后再开启演示模式");
      return;
    }
    setViewMode("mind");
    setEditingId(null);
    setInspectorOpen(false);
    setPresentIndex(0);
    focusNode(presentationNodes[0]!.id, 1.15);
  }, [focusNode, presentationNodes]);

  const stepPresentation = useCallback(
    (nextIdx: number) => {
      if (nextIdx < 0 || nextIdx >= presentationNodes.length) return;
      setPresentIndex(nextIdx);
      const target = presentationNodes[nextIdx]!;
      const reveal = revealCommands(target.parentId);
      if (reveal.length > 0) {
        pendingFocus.current = target.id;
        void submit(reveal);
      } else {
        focusNode(target.id, 1.15);
      }
    },
    [focusNode, presentationNodes, revealCommands, submit],
  );

  // ---- Navigation, ResizeObserver, Wheel Zoom, Presence & Shortcuts ----
  const navigateSelection = useCallback(
    (direction: "left" | "right" | "up" | "down") => {
      if (!selected) return;
      let next: MindmapNode | undefined;
      if (direction === "left" && selected.parentId) next = index.nodeById.get(selected.parentId);
      if (direction === "right") next = index.children.get(selected.id)?.[0];
      if (direction === "up" || direction === "down") {
        const siblings = selected.parentId ? index.children.get(selected.parentId) ?? [] : [selected];
        const at = siblings.findIndex((node) => node.id === selected.id);
        next = siblings[at + (direction === "up" ? -1 : 1)];
      }
      if (next && (!focusedNodeSet || focusedNodeSet.has(next.id))) focusNode(next.id);
    },
    [focusNode, focusedNodeSet, index, selected],
  );

  useEffect(() => {
    const viewport = viewportRef.current;
    if (!viewport) return;
    const update = () => setViewportSize({ width: viewport.clientWidth, height: viewport.clientHeight });
    update();
    const observer = new ResizeObserver(update);
    observer.observe(viewport);
    return () => observer.disconnect();
  }, [viewMode, inspectorOpen, !!projection]);

  useEffect(() => {
    const viewport = viewportRef.current;
    if (!viewport) return;
    const onWheel = (event: WheelEvent) => {
      if (!event.ctrlKey && !event.metaKey) return;
      event.preventDefault();
      const rect = viewport.getBoundingClientRect();
      const x = event.clientX - rect.left;
      const y = event.clientY - rect.top;
      const nextZoom = clamp(zoom * (event.deltaY > 0 ? 0.9 : 1.1), 0.25, 3);
      setPan({ x: x - ((x - pan.x) * nextZoom) / zoom, y: y - ((y - pan.y) * nextZoom) / zoom });
      setZoom(nextZoom);
    };
    viewport.addEventListener("wheel", onWheel, { passive: false });
    return () => viewport.removeEventListener("wheel", onWheel);
  }, [pan, zoom, viewMode, !!projection]);

  useEffect(() => {
    void api.updatePresence(id, presenceSessionId.current, {
      selectedNodeIds: selectedIds.slice(0, 100),
      ...(presenceCursor.current ? { cursor: presenceCursor.current } : {}),
    }).catch(() => undefined);
  }, [id, selectedIds]);

  useEffect(() => {
    if (!snapshot) return;
    streamedRevision.current = Math.max(streamedRevision.current, snapshot.artifact.revision);
    const source = openArtifactEvents(id, snapshot.artifact.revision);
    const onRevision = (event: MessageEvent<string>) => {
      const noticeEvent = parseMindmapRevisionNotice(event.data, id, streamedRevision.current);
      if (!noticeEvent) return;
      streamedRevision.current = noticeEvent.revision;
      void offlineSession.refresh().then(() => load(viewTheme, noticeEvent));
    };
    const onPresence = (event: MessageEvent<string>) => {
      const participants = parseMindmapPresence(event.data, id, presenceSessionId.current);
      if (participants) setRemotePresence(participants);
    };
    source.addEventListener("revision", onRevision as EventListener);
    source.addEventListener("presence", onPresence as EventListener);
    return () => source.close();
  }, [id, load, snapshot?.artifact.revision, viewTheme, offlineSession]);

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.defaultPrevented || event.isComposing) return;
      if (event.key === "Escape" && sharing) { setSharing(false); return; }
      if (event.key === "Escape") {
        if (templatesModal.open) { event.preventDefault(); setTemplatesModal((m) => ({ ...m, open: false })); return; }
        if (shortcutsOpen) { event.preventDefault(); setShortcutsOpen(false); return; }
        if (infoOpen) { event.preventDefault(); setInfoOpen(false); return; }
      }
      if (isTextTarget(event.target) || editingId || presentIndex !== null) return;
      if (event.key === "Escape") {
        if (contextMenu) { setContextMenu(null); return; }
        setFormatPainter(null);
        setFindOpen(false);
        return;
      }
      const mod = event.metaKey || event.ctrlKey;
      const lower = event.key.toLowerCase();
      if (!mod && event.target instanceof HTMLElement && event.target.closest("button, a, [role=menu], [role=dialog]")) return;

      if (mod && lower === "f") { event.preventDefault(); setFindOpen((v) => !v); return; }
      if (mod && lower === "h") { event.preventDefault(); setFindOpen(true); return; }
      if (mod && lower === "r") { event.preventDefault(); centerRoot(); return; }
      if (mod && event.key === "/") {
        event.preventDefault();
        if (selected && (index.children.get(selected.id)?.length ?? 0) > 0) {
          void submit([{ typeId: "mindmap.setNodeCollapsed", payload: { type: "setNodeCollapsed", nodeId: selected.id, collapsed: !selected.collapsed } }]);
        } else {
          setShortcutsOpen((v) => !v);
        }
        return;
      }
      if (mod && lower === "a") {
        event.preventDefault();
        selectAllTopics();
        return;
      }
      if (mod && lower === "c") { event.preventDefault(); void copySelection(false); return; }
      if (mod && (event.key === "=" || event.key === "+")) { event.preventDefault(); setZoom((z) => clamp(z + 0.15, 0.25, 3)); return; }
      if (mod && event.key === "-") { event.preventDefault(); setZoom((z) => clamp(z - 0.15, 0.25, 3)); return; }
      if (mod && event.key === "0") { event.preventDefault(); setZoom(1); return; }
      if (busy) return;
      if (mod && lower === "z") { event.preventDefault(); void history(event.shiftKey ? "redo" : "undo"); return; }
      if (mod && lower === "y") { event.preventDefault(); void history("redo"); return; }
      if (mod && lower === "x") { event.preventDefault(); void copySelection(true); return; }
      if (mod && lower === "v") { event.preventDefault(); void paste(); return; }
      if (mod && lower === "k" && selected && capabilities.has("mindmap.setNodeSupplement")) {
        event.preventDefault();
        setSupplementTool({ tool: "hyperlink", id: selected.id });
        return;
      }
      if (mod && lower === "d") { event.preventDefault(); void duplicateSelectedBranch(); return; }
      if (mod && lower === "b") { event.preventDefault(); toggleWholeTextStyle("bold"); return; }
      if (mod && lower === "i") { event.preventDefault(); toggleWholeTextStyle("italic"); return; }
      if (mod && lower === "u") { event.preventDefault(); toggleWholeTextStyle("underline"); return; }
      if (mod && event.altKey && /^[1-5]$/.test(event.key) && selected) {
        event.preventDefault();
        toggleNodeMarker(`P${event.key}`);
        return;
      }
      if (event.altKey && (event.key === "ArrowUp" || event.key === "ArrowDown") && selected?.parentId) {
        event.preventDefault();
        void moveSibling(selected.id, event.key === "ArrowUp" ? "up" : "down");
        return;
      }
      if (viewMode === "outline") return;
      if (event.key === "Tab") {
        event.preventDefault();
        void (event.shiftKey ? insertParentNode() : addNode("child"));
        return;
      }
      if (event.key === "Enter") { event.preventDefault(); void addNode("sibling"); return; }
      if (event.key === "Delete" || event.key === "Backspace") {
        event.preventDefault();
        void (selectedAdvanced ? deleteAdvanced() : selectedEdge ? deleteSelectedEdge() : deleteSelection());
        return;
      }
      if ((event.key === "F2" || event.key === " ") && selected && capabilities.has("mindmap.replaceNodeText")) {
        event.preventDefault();
        setEditingId(selected.id);
        return;
      }
      if (event.key.startsWith("Arrow")) {
        event.preventDefault();
        navigateSelection(event.key.slice(5).toLowerCase() as "left" | "right" | "up" | "down");
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [
    addNode,
    sharing,
    busy,
    capabilities,
    centerRoot,
    copySelection,
    deleteAdvanced,
    contextMenu,
    deleteSelectedEdge,
    deleteSelection,
    duplicateSelectedBranch,
    editingId,
    history,
    index.children,
    infoOpen,
    insertParentNode,
    selectAllTopics,
    moveSibling,
    navigateSelection,
    paste,
    presentIndex,
    selected,
    selectedAdvanced,
    selectedEdge,
    shortcutsOpen,
    submit,
    templatesModal.open,
    toggleNodeMarker,
    toggleWholeTextStyle,
    viewMode,
  ]);

  // ---- Canvas Pointer Gestures ----
  const viewportPointerDown = (event: ReactPointerEvent<HTMLDivElement>) => {
    if (event.button !== 0 || (event.target instanceof Element && event.target.closest(".mindmap-node, .mindmap-link-hit, .mindmap-advanced-layer, .mindmap-empty, .mm-find-popover, .mm-present-bar, .mm-focus-banner"))) {
      return;
    }
    setContextMenu(null);
    const rect = event.currentTarget.getBoundingClientRect();
    const point = { x: event.clientX - rect.left, y: event.clientY - rect.top };
    event.currentTarget.focus();
    event.currentTarget.setPointerCapture(event.pointerId);
    if (event.shiftKey) {
      setMarquee({ start: point, current: point });
    } else {
      panGesture.current = { pointerId: event.pointerId, origin: point, pan };
      setSelectedIds([]);
      setPrimaryId(null);
      setSelectedEdgeId(null);
      setSelectedAdvanced(null);
    }
  };

  const viewportPointerMove = (event: ReactPointerEvent<HTMLDivElement>) => {
    const rect = event.currentTarget.getBoundingClientRect();
    const point = { x: event.clientX - rect.left, y: event.clientY - rect.top };
    const endpointGesture = edgeEndpointGesture.current;
    if (endpointGesture && projection && selectedEdge) {
      const world = { x: (point.x - pan.x) / zoom, y: (point.y - pan.y) / zoom };
      const otherNodeId = endpointGesture.endpoint === "source" ? selectedEdge.targetId : selectedEdge.sourceId;
      const candidates = spatialIndex
        ? queryMindmapViewport(spatialIndex, { x: world.x - 12, y: world.y - 12, width: 24, height: 24 }).nodeIndexes
        : null;
      const targetNode = projection.layout.nodes.find(
        (node, idx) => (!candidates || candidates.has(idx)) && node.id !== otherNodeId && world.x >= node.x - 12 && world.x <= node.x + node.width + 12 && world.y >= node.y - 12 && world.y <= node.y + node.height + 12,
      );
      endpointGesture.targetNodeId = targetNode?.id ?? null;
      setEdgeEndpointPreview({ endpoint: endpointGesture.endpoint, targetNodeId: targetNode?.id ?? null, point: world });
      return;
    }
    if (marquee) setMarquee({ ...marquee, current: point });
    const gesture = panGesture.current;
    if (gesture?.pointerId === event.pointerId) {
      setPan({ x: gesture.pan.x + point.x - gesture.origin.x, y: gesture.pan.y + point.y - gesture.origin.y });
    }
  };

  const viewportPointerUp = (event: ReactPointerEvent<HTMLDivElement>) => {
    const endpointGesture = edgeEndpointGesture.current;
    if (endpointGesture?.pointerId === event.pointerId) {
      edgeEndpointGesture.current = null;
      setEdgeEndpointPreview(null);
      if (endpointGesture.targetNodeId) {
        if (endpointGesture.endpoint === "source") updateEdge({ sourceId: endpointGesture.targetNodeId });
        else updateEdge({ targetId: endpointGesture.targetNodeId });
      }
      return;
    }
    if (marquee && projection) {
      const box = normalizedRect(marquee.start, marquee.current);
      const worldBox = { x: (box.x - pan.x) / zoom, y: (box.y - pan.y) / zoom, width: box.width / zoom, height: box.height / zoom };
      const candidates = spatialIndex ? queryMindmapViewport(spatialIndex, worldBox).nodeIndexes : null;
      const ids = projection.layout.nodes
        .filter((node, idx) => (!candidates || candidates.has(idx)) && intersects(worldBox, node))
        .map((node) => node.id);
      setSelectedIds(ids);
      setPrimaryId(ids.at(-1) ?? null);
    }
    setMarquee(null);
    panGesture.current = null;
    if (event.currentTarget.hasPointerCapture(event.pointerId)) event.currentTarget.releasePointerCapture(event.pointerId);
  };

  useStudioSession(studio, offlineSession, {
    ready: Boolean(snapshot && !busy),
    editing: Boolean(editingId || outlinePending),
  });

  const studioBlocked = editingId || outlinePending ? "请先完成当前主题编辑" :
    busy || offlineState.offline || offlineState.pendingCount || offlineState.conflicts || offlineState.error
      ? "请先同步脑图再继续" : null;
  const locateTopic = (nodeId: string) => {
    // The narrow inspector overlays the canvas and would cover the located node.
    if (window.matchMedia("(max-width: 650px)").matches) setInspectorOpen(false);
    setFocusRootId(null);
    if (viewMode !== "mind") {
      pendingFocus.current = nodeId;
      setViewMode("mind");
    } else focusNode(nodeId);
  };
  const buildMindmapAgentContext = useCallback(() => {
    const targetNodeId = primaryId ?? selectedIds[0] ?? model?.root ?? "root";
    const node = index.nodeById.get(targetNodeId);
    const nodeText = node?.content?.text?.trim() ?? "";
    const children = index.children.get(targetNodeId) ?? [];
    const childTexts = children
      .map((child) => child.content?.text?.trim())
      .filter((t): t is string => Boolean(t));
    const lines = [nodeText, ...childTexts.map((t) => `- ${t}`)].filter(Boolean);
    const selectionText = lines.join("\n").slice(0, 1200) || undefined;
    return buildOfficeAgentContext({
      tenant: auth?.actor?.tenantCode ?? auth?.actor?.tenantId,
      format: "mindmap",
      artifactId: id,
      anchor: `node-${targetNodeId}`,
      title: `${docTitle || "未命名思维导图"}${nodeText ? ` · ${nodeText}` : ""}`,
      selectionText,
      prompt: `请基于思维导图「${docTitle || "未命名思维导图"}」的选中节点拓展分支或完善结构：`,
      metadata: {
        nodeId: targetNodeId,
        selectedCount: selectedIds.length,
        revision,
      },
    });
  }, [auth?.actor?.tenantCode, auth?.actor?.tenantId, docTitle, id, index.children, index.nodeById, model?.root, primaryId, revision, selectedIds]);

  if ((busy || offlineState.loading) && !snapshot) return <div className="mindmap-status">正在打开思维导图…</div>;
  if (!model || !projection) {
    return (
      <div className="mindmap-status">
        <p>{error ?? offlineState.error ?? "无法打开思维导图"}</p>
        <button type="button" onClick={() => { setBusy(true); void offlineSession.open().then(() => load(viewTheme)); }}>重试</button>
        <button type="button" onClick={onBack}>返回</button>
      </div>
    );
  }

  const activeThemePreset = mindmapTheme(model.settings.themeId);
  const presetBackground = (color: string) => {
    if (!["#ffffff", "#f6f8fc", "#f6f6f7"].includes(color)) return color;
    return darkAppTheme ? "#121214" : softAppTheme ? "#f1ede4" : "#f6f6f7";
  };
  const canvasBg = customCanvasBg ?? presetBackground(activeThemePreset.canvasBg);
  const filteredThemes = themeCategory === "all" ? MINDMAP_THEMES : MINDMAP_THEMES.filter((t) => t.category === themeCategory);
  const activeLayoutMeta = MINDMAP_LAYOUT_CARDS.find((c) => c.kind === model.settings.layout) ?? MINDMAP_LAYOUT_CARDS[0]!;
  const supplementItems = (nodeId?: string) => <>
    {(Object.keys(supplementTitles) as SupplementTool[]).map(tool =>
      <button type="button" role="menuitem" key={tool} disabled={busy || !nodeId || !capabilities.has("mindmap.setNodeSupplement")}
        onClick={() => {
          setInsertMenuOpen(false);
          setContextMenu(null);
          if (nodeId) setSupplementTool({ tool, id: nodeId });
        }}>{supplementTitles[tool]}</button>)}
    <button type="button" role="menuitem" disabled={busy || !nodeId || !capabilities.has("mindmap.setNodeSupplement")}
      onClick={() => { setInsertMenuOpen(false); setContextMenu(null); imageInputRef.current?.click(); }}>节点配图</button>
  </>;
  const zoomPercent = Math.round(zoom * 100);

  return (
    <ArtifactInputDraftProvider artifactId={id} ownerId={offlineState.ownerId}>
      <div className={`mindmap-studio mindmap-studio--${viewTheme}${formatPainter ? " is-painting" : ""}${presentIndex !== null ? " is-presenting" : ""}`} tabIndex={-1}>
        <input
          ref={imageInputRef}
          type="file"
          accept="image/*"
          className="sr-only"
          tabIndex={-1}
          aria-hidden="true"
          onChange={(e) => {
            const file = e.currentTarget.files?.[0];
            e.currentTarget.value = "";
            if (file) void uploadNodeImage(file);
          }}
        />
        <input
          ref={importFileInputRef}
          type="file"
          accept=".xmind,.mm,.md,.json,.opmm"
          className="sr-only"
          tabIndex={-1}
          aria-hidden="true"
          onChange={(e) => {
            const file = e.currentTarget.files?.[0];
            e.currentTarget.value = "";
            if (file) void handleImportExternalFile(file);
          }}
        />

        {/* ==================== Row 1: Unified 46px Top Header Bar ==================== */}
        {presentIndex === null && (
          <header className="mm-header">
            <button className="editor__topbar-icon-btn" type="button" onClick={onBack} aria-label="所有文件" title="返回文件列表">
              <HomeIcon />
            </button>
            <button className="editor__topbar-icon-btn" type="button" onClick={() => void createNewMindmap()} aria-label="新建思维导图" title="新建空白思维导图">
              <PlusIcon />
            </button>
            <span className="editor__topbar-sep" aria-hidden="true" />
            <input
              className="mm-header__title"
              aria-label="思维导图标题"
              readOnly={role !== "owner"} value={docTitle}
              onChange={(e) => setDocTitle(e.target.value)}
              onBlur={role === "owner" ? () => void commitTitleRename() : undefined}
              onKeyDown={(e) => {
                if (e.key === "Enter") { e.preventDefault(); e.currentTarget.blur(); }
              }}
            />
            <button
              type="button"
              className={`editor__star${starred ? " is-on" : ""}`}
              aria-label={starred ? "取消收藏" : "收藏"}
              title={starred ? "取消收藏" : "收藏"}
              disabled={role !== "owner"} onClick={() => void toggleStar()}
            >
              <StarIcon filled={starred} />
            </button>
            <span className="mm-header__status" aria-live="polite">
              <CheckCircleIcon className="editor__status-icon" />
              <span>
                {busy ? "正在保存…" : offlineState.pendingCount ? "待同步" : offlineState.offline ? "离线副本" : error ? "同步失败" : <>已同步<span className="mm-header__revision"> · revision {revision}</span></>}
              </span>
            </span>
            <span className="editor__spacer" />

            {remotePresence.length > 0 && (
              <div className="mindmap-presence-list" aria-label="在线协作者">
                {remotePresence.slice(0, 4).map((p, idx) => (
                  <span key={p.sessionId} style={{ "--presence-color": presenceColor(idx) } as CSSProperties} title={`${p.displayName} 在线`}>
                    {p.displayName.slice(0, 1).toUpperCase()}
                  </span>
                ))}
              </div>
            )}

            <div className="editor__topbar-actions" role="group" aria-label="思维导图快捷操作">
              <Popover
                open={fileMenuOpen}
                onOpenChange={setFileMenuOpen}
                placement="bottom-end"
                role="menu"
                content={
                  <div className="mm-file-menu" aria-label="思维导图文件菜单">
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); void createNewMindmap(); }}>新建空白思维导图</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); void duplicateMindmap(); }}>生成副本</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setTemplatesModal({ open: true, tab: "all" }); }}>免费模板库…</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setTemplatesModal({ open: true, tab: "markdown" }); }}>Markdown 转思维导图…</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); importFileInputRef.current?.click(); }}>导入本地导图 (.xmind / .mm / .md)</button>
                    <hr />
                    <div className="mm-file-menu__section">导出与打印（全部免费）</div>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); triggerExport("png"); }}>导出高清图片 (.png)</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); triggerExport("svg"); }}>导出矢量图 (.svg)</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); triggerExport("pdf-fit"); }}>导出单页 PDF (.pdf)</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); triggerExport("pdf-tile"); }}>导出分页 PDF (.pdf)</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); triggerExport("md"); }}>导出 Markdown 大纲 (.md)</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); triggerExport("html"); }}>导出网页与大纲 (.html)</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); triggerExport("json"); }}>导出完整数据 (.json)</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); void triggerExport("print"); }}>打印 / 另存 PDF</button>
                    <hr />
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setFindOpen(true); }}>查找与替换 (⌘F)</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); showHistory(true); }}>保存版本</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); openHistoryDrawer(); }}>历史版本</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setInfoOpen(true); }}>文档信息</button>
                    <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setShortcutsOpen(true); }}>键盘快捷键 (⌘/)</button>
                  </div>
                }
              >
                <button type="button" className="editor__topbar-icon-btn" aria-label="文件菜单" title="文件、导入与导出">
                  <HamburgerIcon />
                </button>
              </Popover>

              <button type="button" className="editor__topbar-icon-btn" onClick={startPresentation} aria-label="演说模式" title="开启思维导图演示">
                <PresentIcon />
              </button>

              {!studio && (
                <OfficeAgentButton context={buildMindmapAgentContext} disabled={!!studioBlocked}
                  onPrepared={() => setAskedStudio(Date.now())} />
              )}
              <ThemeSwitcher compact />
              <SceneReviewButton reviews={reviews} />

              {!studio && (
                <button
                  type="button"
                  className="editor__share-btn"
                  aria-expanded={sharing}
                  onClick={() => { setHistoryOpen(false); setSharing(value => !value); }}
                >
                  分享
                </button>
              )}
              {!studio && <EditorAccountBadge />}
            </div>
          </header>
        )}

        {!studio && presentIndex === null && auth?.actor?.apps.includes("studio") && <AgentProposalBanner
          key={JSON.stringify([id, auth.actor.tenantId, auth.actor.userId])}
          artifactId={id} revision={revision} askedAt={askedStudio} blocked={studioBlocked}
          locateTopic={locateTopic}
          onSaved={async nodeId => {
            await offlineSession.refresh();
            locateTopic(nodeId);
            setNotice("Studio 的脑图修改已保存，可撤销");
          }}
        />}
        <FloatingNoticeStack>
          <OfflineSyncPanel allowDraft={role === "owner"} session={offlineSession} embedded />
          {notice && (
            <FloatingToast tone="info" role="status" onClose={() => setNotice("")}>
              {notice}
            </FloatingToast>
          )}
          {importNotice && (
            <FloatingToast tone="warning" role="status" onClose={() => setImportNotice(null)}>
              {importNotice}
            </FloatingToast>
          )}
          {error && (
            <FloatingToast tone="danger" role="alert" onClose={() => setError(null)}>
              {error}
            </FloatingToast>
          )}
        </FloatingNoticeStack>

        {/* ==================== Row 2: Tencent Single-Line Horizontal Toolbar ==================== */}
        {presentIndex === null && !toolbarCollapsed && (
          <div className="mm-toolbar" role="toolbar" aria-label="思维导图工具栏">
            {/* View Mode Toggle: 大纲模式 / 思维导图 */}
            <button
              type="button"
              className={`mm-tool-btn mm-tool-btn--mode${viewMode === "outline" ? " is-active" : ""}`}
              aria-pressed={viewMode === "outline"}
              onClick={() => {
                if (editingId && viewMode === "mind") setOutlinePending(true);
                else setViewMode((m) => (m === "mind" ? "outline" : "mind"));
              }}
            >
              <svg viewBox="0 0 20 20" aria-hidden="true"><path d="M4 5.5h12M4 10h9M4 14.5h11" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" /></svg>
              <span>{viewMode === "outline" ? "思维导图" : "大纲模式"}</span>
            </button>

            <span className="mm-toolbar__sep" />

            <button type="button" className="mm-tool-btn" disabled={!selected}
              onClick={() => selected && reviews.show({ kind: "new", point: { topicId: selected.id } })}>
              <svg viewBox="0 0 20 20" aria-hidden><path d="M3 3h14v11H9l-5 3v-3H3ZM7 7h6m-6 3h4" fill="none" stroke="currentColor" strokeLinejoin="round" strokeWidth="1.5" /></svg>
              <span>添加评论</span>
            </button>
            {/* Undo / Redo / Format Painter */}
            <button type="button" className="mm-tool-btn mm-tool-btn--icon" aria-label="撤销" title="撤销 (⌘Z)" disabled={!canUndo || busy} onClick={() => void history("undo")}>
              <svg viewBox="0 0 20 20" aria-hidden="true"><path d="M7.5 6 4 9.5 7.5 13M4.5 9.5H12a3.5 3.5 0 1 1 0 7H9.5" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" /></svg>
            </button>
            <button type="button" className="mm-tool-btn mm-tool-btn--icon" aria-label="重做" title="重做 (⌘Y)" disabled={!canRedo || busy} onClick={() => void history("redo")}>
              <svg viewBox="0 0 20 20" aria-hidden="true"><path d="M12.5 6 16 9.5 12.5 13M15.5 9.5H8a3.5 3.5 0 1 0 0 7h2.5" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" /></svg>
            </button>
            <button
              type="button"
              className={`mm-tool-btn mm-tool-btn--icon${formatPainter ? " is-active" : ""}`}
              aria-label="格式刷"
              aria-pressed={Boolean(formatPainter)}
              title="格式刷（单击单次使用，双击锁定连续使用）"
              disabled={busy || !capabilities.has("mindmap.setNodeStyle") || (!selected && !formatPainter)}
              onClick={() => {
                if (formatPainter) {
                  setFormatPainter(null);
                  setNotice("已退出格式刷");
                } else if (selected) {
                  setFormatPainter({ style: JSON.parse(JSON.stringify(selected.style)), locked: false });
                  setNotice("格式刷已启用，点击目标主题应用样式");
                }
              }}
              onDoubleClick={() => {
                if (selected) {
                  setFormatPainter({ style: JSON.parse(JSON.stringify(selected.style)), locked: true });
                  setNotice("格式刷已锁定连续模式（按 Esc 退出）");
                }
              }}
            >
              <svg viewBox="0 0 20 20" aria-hidden="true"><path d="M4 4h11v4H4zM15 6h2v4h-6v6" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinejoin="round" /></svg>
            </button>

            <span className="mm-toolbar__sep" />

            {/* Insert Dropdown */}
            <Popover
              open={insertMenuOpen}
              onOpenChange={setInsertMenuOpen}
              placement="bottom-start"
              role="menu"
              content={
                <div className="mm-drop-menu" aria-label="插入节点内容菜单">
                  {supplementItems(selected?.id)}
                  <hr />
                  <button type="button" role="menuitem" disabled={busy || !selected || model.nodes.length < 2 || !capabilities.has("mindmap.addEdge")} onClick={() => { setInsertMenuOpen(false); void addRelationship(); }}>添加关联线</button>
                  <button type="button" role="menuitem" disabled={busy || !selected?.parentId || !capabilities.has("mindmap.addSummary")} onClick={() => { setInsertMenuOpen(false); void addSummary(); }}>添加概要</button>
                  <button type="button" role="menuitem" disabled={busy || !selected || !capabilities.has("mindmap.addBoundary")} onClick={() => { setInsertMenuOpen(false); void addBoundary(); }}>添加外框</button>
                  <button type="button" role="menuitem" disabled={busy || !selected || !capabilities.has("mindmap.addFormula")} onClick={() => { setInsertMenuOpen(false); if (selected) setFormulaTarget(selected.id); }}>插入 LaTeX 公式</button>
                </div>
              }
            >
              <button type="button" className="mm-tool-btn" aria-label="插入">
                <svg viewBox="0 0 20 20" aria-hidden="true"><circle cx="10" cy="10" r="7" fill="none" stroke="currentColor" strokeWidth="1.5" /><path d="M10 6.5v7M6.5 10h7" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" /></svg>
                <span>插入 ▾</span>
              </button>
            </Popover>

            {/* Core Node & Structure Creation Buttons */}
            <button type="button" className="mm-tool-btn" title="添加上级主题 (⇧Tab)" disabled={busy || !selected?.parentId} onClick={() => void insertParentNode()}>
              <span>上级主题</span>
            </button>
            <button type="button" className="mm-tool-btn" title={model.root ? "添加子主题 (Tab)" : "新建中心主题"} disabled={busy} onClick={() => void addNode(model.root ? "child" : "root")}>
              <span>{model.root ? "子主题" : "中心主题"}</span>
            </button>
            <button type="button" className="mm-tool-btn" title="添加同级主题 (Enter)" disabled={busy || !selected?.parentId} onClick={() => void addNode("sibling")}>
              <span>同级主题</span>
            </button>
            <button type="button" className="mm-tool-btn mm-tool-btn--compact" title="添加关联线" disabled={busy || !selected || model.nodes.length < 2 || !capabilities.has("mindmap.addEdge")} onClick={() => void addRelationship()}>
              <span>关联线</span>
            </button>
            <button type="button" className="mm-tool-btn mm-tool-btn--compact" title="添加分支概要" disabled={busy || !selected?.parentId || !capabilities.has("mindmap.addSummary")} onClick={() => void addSummary()}>
              <span>概要</span>
            </button>
            <button type="button" className="mm-tool-btn mm-tool-btn--compact" title="添加子树外框" disabled={busy || !selected || !capabilities.has("mindmap.addBoundary")} onClick={() => void addBoundary()}>
              <span>外框</span>
            </button>
            <button
              type="button"
              className="mm-tool-btn mm-tool-btn--icon is-danger"
              aria-label="删除"
              title="删除选中项 (Delete)"
              disabled={busy || (selectedIds.length === 0 && !selectedEdge && !selectedAdvanced)}
              onClick={() => void (selectedAdvanced ? deleteAdvanced() : selectedEdge ? deleteSelectedEdge() : deleteSelection())}
            >
              <svg viewBox="0 0 20 20" aria-hidden="true"><path d="M5 6h10M8 6V4.5h4V6M6.5 6l.7 9.5h5.6L13.5 6" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" /></svg>
            </button>

            <span className="mm-toolbar__sep" />

            {/* Structure Picker (结构 ▾) */}
            <Popover
              open={layoutMenuOpen}
              onOpenChange={setLayoutMenuOpen}
              placement="bottom-start"
              content={
                <div className="mm-layout-popover" aria-label="切换导图结构">
                  <div className="mm-popover-title">导图结构（全部免费）</div>
                  <div className="mm-layout-grid">
                    {MINDMAP_LAYOUT_CARDS.map((card) => (
                      <button
                        key={card.kind}
                        aria-pressed={model.settings.layout === card.kind}
                        type="button"
                        className={`mm-layout-card${model.settings.layout === card.kind ? " is-active" : ""}`}
                        onClick={() => setLayout(card.kind)}
                      >
                        <LayoutMiniSvg kind={card.kind} />
                        <span>{card.label}</span>
                      </button>
                    ))}
                  </div>
                </div>
              }
            >
              <button type="button" className="mm-tool-btn" aria-label="结构">
                <span>结构 · {activeLayoutMeta.label} ▾</span>
              </button>
            </Popover>

            {/* Theme Gallery (主题 ▾) */}
            <Popover
              open={themeMenuOpen}
              onOpenChange={setThemeMenuOpen}
              placement="bottom-start"
              content={
                <div className="mm-theme-popover" aria-label="主题风格库">
                  <div className="mm-popover-title">主题风格（16 套免费主题）</div>
                  <div className="mm-theme-cats">
                    {([["all", "全部"], ["default", "默认"], ["art", "艺术"], ["colorful", "多彩"]] as const).map(([cat, lbl]) => (
                      <button key={cat} type="button" aria-pressed={themeCategory === cat} className={themeCategory === cat ? "is-active" : ""} onClick={() => setThemeCategory(cat)}>
                        {lbl}
                      </button>
                    ))}
                  </div>
                  <div className="mm-theme-grid">
                    {filteredThemes.map((preset) => (
                      <button
                        key={preset.id}
                        aria-pressed={activeThemePreset.id === preset.id}
                        type="button"
                        className={`mm-theme-card${activeThemePreset.id === preset.id ? " is-active" : ""}`}
                        onClick={() => void setMapTheme(preset.id)}
                      >
                        <svg viewBox="0 0 120 56" style={{ background: presetBackground(preset.canvasBg) }} aria-hidden="true">
                          <path d="M40 28H60V14H72M60 28V42H72" fill="none" stroke={preset.branches[0]} strokeWidth="1.6" />
                          <rect x="8" y="20" width="32" height="16" rx="4" fill={preset.root} />
                          <rect x="72" y="8" width="38" height="12" rx="3" fill={preset.branches[0]} fillOpacity="0.16" stroke={preset.branches[0]} strokeWidth="1" />
                          <rect x="72" y="36" width="38" height="12" rx="3" fill={preset.branches[1] ?? preset.branches[0]} fillOpacity="0.16" stroke={preset.branches[1] ?? preset.branches[0]} strokeWidth="1" />
                        </svg>
                        <span>{preset.name}</span>
                      </button>
                    ))}
                  </div>
                </div>
              }
            >
              <button type="button" className="mm-tool-btn" aria-label="主题风格">
                <span>主题 ▾</span>
              </button>
            </Popover>

            {/* Format Inspector Toggle (格式) */}
            <button
              type="button"
              className={`mm-tool-btn${inspectorOpen ? " is-active" : ""}`}
              aria-pressed={inspectorOpen}
              onClick={() => {
                setHistoryOpen(false);
                setInspectorOpen((v) => !v);
              }}
            >
              <span>格式</span>
            </button>

            <span className="mm-toolbar__sep" />

            {/* Templates & Markdown to Mindmap */}
            <button type="button" className="mm-tool-btn" onClick={() => setTemplatesModal({ open: true, tab: "all" })}>
              <span>模板库</span>
            </button>
            <button type="button" className="mm-tool-btn" onClick={() => setTemplatesModal({ open: true, tab: "markdown" })}>
              <span>Markdown转导图</span>
            </button>

            <span className="mm-toolbar__spacer" />

            {/* Search & Replace + Collapse Toolbar */}
            <button
              type="button"
              className={`mm-tool-btn mm-tool-btn--icon${findOpen ? " is-active" : ""}`}
              aria-label="查找替换"
              title="查找与替换 (⌘F)"
              onClick={() => setFindOpen((v) => !v)}
            >
              <svg viewBox="0 0 20 20" aria-hidden="true"><circle cx="9" cy="9" r="5.5" fill="none" stroke="currentColor" strokeWidth="1.6" /><path d="m13.5 13.5 3 3" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" /></svg>
            </button>
            <button
              type="button"
              className="mm-tool-btn mm-tool-btn--icon"
              aria-label="收起工具栏"
              title="收起工具栏"
              onClick={() => setToolbarCollapsed(true)}
            >
              ⌃
            </button>
          </div>
        )}

        {presentIndex === null && toolbarCollapsed && (
          <div className="mm-toolbar-restore">
            <button type="button" onClick={() => setToolbarCollapsed(false)}>展开工具栏 ⌄</button>
          </div>
        )}

        {/* ==================== Main Workspace (Canvas OR Full Outline Mode + Right Inspector) ==================== */}
        <main className="mindmap-workspace">
          {viewMode === "outline" ? (
            <MindmapOutlineView
              model={model}
              index={index}
              branchColors={branchColors}
              selectedId={primaryId}
              busy={busy}
              onSelect={(nid) => { setSelectedIds([nid]); setPrimaryId(nid); }}
              onRename={renameNodePlain}
              onAddChild={(nid) => void addNode(nid ? "child" : "root", nid || undefined, false)}
              onAddSibling={(nid) => void addNode("sibling", nid, false)}
              onOutdent={(nid) => void outdentNode(nid)}
              onMoveSibling={(nid, dir) => void moveSibling(nid, dir)}
              onToggleCollapse={(nid) => {
                const n = index.nodeById.get(nid);
                if (n) void submit([{ typeId: "mindmap.setNodeCollapsed", payload: { type: "setNodeCollapsed", nodeId: nid, collapsed: !n.collapsed } }]);
              }}
              onDelete={(nid) => void deleteSelection([nid])}
              onSwitchToCanvas={() => setViewMode("mind")}
            />
          ) : (
            <div
              ref={viewportRef}
              className="mindmap-viewport"
              style={{ backgroundColor: canvasBg }}
              tabIndex={0}
              aria-label="脑图画布"
              onDoubleClick={(event) => {
                if (!model.root && event.target === event.currentTarget) handleApplyStarter();
              }}
              onPointerDown={viewportPointerDown}
              onPointerMove={viewportPointerMove}
              onPointerUp={viewportPointerUp}
              onPointerCancel={viewportPointerUp}
              onContextMenu={(event) => {
                if (event.target === event.currentTarget) {
                  event.preventDefault();
                  setContextMenu({ x: event.clientX, y: event.clientY, nodeId: null });
                }
              }}
              onMouseMove={(event) => {
                const now = performance.now();
                if (now - lastPresenceAt.current < 150) return;
                const rect = event.currentTarget.getBoundingClientRect();
                presenceCursor.current = { x: (event.clientX - rect.left - pan.x) / zoom, y: (event.clientY - rect.top - pan.y) / zoom };
                lastPresenceAt.current = now;
                void api.updatePresence(id, presenceSessionId.current, { selectedNodeIds: selectedIds.slice(0, 100), cursor: presenceCursor.current }).catch(() => undefined);
              }}
            >
              {/* Empty-Map Quick Start CTA */}
              {!model.root && (
                <div className="mindmap-empty" onPointerDown={(e) => e.stopPropagation()}>
                  <h1>从一个中心主题开始构建思路</h1>
                  <p>支持 8 种导图结构、大纲模式实时双向同步、Markdown 一键生成与多格式导出</p>
                  <div className="mindmap-empty__actions">
                    <button type="button" className="mm-btn--primary" disabled={busy} onClick={handleApplyStarter}>新建中心节点与分支</button>
                    <button type="button" onClick={() => setTemplatesModal({ open: true, tab: "all" })}>从免费模板开始</button>
                    <button type="button" onClick={() => setTemplatesModal({ open: true, tab: "markdown" })}>Markdown 转导图</button>
                  </div>
                </div>
              )}

              {/* Focus Branch Banner */}
              {focusRootId && index.nodeById.has(focusRootId) && (
                <div className="mm-focus-banner" onPointerDown={(e) => e.stopPropagation()}>
                  <span>当前仅展示分支：「{index.nodeById.get(focusRootId)?.content?.text || "未命名主题"}」</span>
                  <button type="button" onClick={() => { showBranch(null); }}>返回完整导图</button>
                </div>
              )}

              {/* Floating Find & Replace Popover */}
              {findOpen && (
                <MindmapFindReplacePanel
                  query={search}
                  onQueryChange={setSearch}
                  matchCount={matches.length}
                  currentIndex={searchCursor}
                  busy={busy}
                  onStep={nextSearchMatch}
                  onReplaceOne={replaceCurrentMatch}
                  onReplaceAll={replaceAllMatches}
                  onClose={() => { setFindOpen(false); setSearch(""); }}
                />
              )}

              <div
                className="mindmap-canvas"
                style={{ width: projection.layout.width, height: projection.layout.height, transform: `translate(${pan.x}px, ${pan.y}px) scale(${zoom})` }}
              >
                <svg className="mindmap-links" width={projection.layout.width} height={projection.layout.height} role="group" aria-label="脑图连线">
                  <MindmapAdvancedLayer visibleTopics={focusedNodeSet} model={model} projection={renderedAdvanced} selected={selectedAdvanced} onSelect={selectAdvanced} />
                  {renderedRoutes.map((route) => {
                    const edge = route.edgeId ? edgeById.get(route.edgeId) : null;
                    const connector = edge?.style ?? model.settings.connector;
                    const path = routePath(route.points, connector.shape);
                    if (!edge) {
                      return (
                        <path
                          key={`${route.parentId}:${route.childId}`}
                          className="mindmap-link"
                          d={path}
                          style={{
                            stroke: branchColors.get(route.childId) ?? activeThemePreset.root,
                            strokeWidth: connector.width,
                            strokeDasharray: connector.dashed ? "6 4" : undefined,
                          }}
                        />
                      );
                    }
                    const source = index.nodeById.get(edge.sourceId)?.content?.text || "未命名主题";
                    const target = index.nodeById.get(edge.targetId)?.content?.text || "未命名主题";
                    const middle = route.points[Math.floor(route.points.length / 2)] ?? route.points[0];
                    const first = route.points[0];
                    const last = route.points.at(-1);
                    const selectedRoute = selectedEdgeId === edge.id;
                    const selectRoute = () => {
                      setSelectedIds([]);
                      setPrimaryId(null);
                      setSelectedAdvanced(null);
                      setSelectedEdgeId(edge.id);
                      setInspectorOpen(true);
                    };
                    const previewAnchor = edgeEndpointPreview?.endpoint === "source" ? last : first;
                    return (
                      <g key={edge.id} className={selectedRoute ? "is-selected" : ""}>
                        <path
                          className="mindmap-link mindmap-link--explicit"
                          d={path}
                          style={{
                            stroke: connector.color ?? "#722ed1",
                            strokeWidth: connector.width,
                            strokeDasharray: connector.dashed ? "6 4" : undefined,
                          }}
                        />
                        <path
                          className="mindmap-link-hit"
                          d={path}
                          role="button"
                          tabIndex={0}
                          aria-label={`关联线：${source} 到 ${target}`}
                          aria-pressed={selectedRoute}
                          onClick={(event) => {
                            event.stopPropagation();
                            selectRoute();
                          }}
                          onKeyDown={(event) => {
                            if (event.key !== "Enter" && event.key !== " ") return;
                            event.preventDefault();
                            event.stopPropagation();
                            selectRoute();
                          }}
                        />
                        {edge.label?.text && middle && <text className="mindmap-link-label" x={middle.x} y={middle.y - 7}>{edge.label.text}</text>}
                        {selectedRoute && edgeEndpointPreview && previewAnchor && (
                          <line className="mindmap-link-preview" x1={previewAnchor.x} y1={previewAnchor.y} x2={edgeEndpointPreview.point.x} y2={edgeEndpointPreview.point.y} />
                        )}
                        {selectedRoute && capabilities.has("mindmap.updateEdge") && first && (
                          <circle
                            className="mindmap-link-endpoint"
                            cx={first.x}
                            cy={first.y}
                            r="7"
                            role="button"
                            tabIndex={0}
                            aria-label="拖动关联线起点"
                            onPointerDown={(event) => {
                              event.preventDefault();
                              event.stopPropagation();
                              edgeEndpointGesture.current = { pointerId: event.pointerId, endpoint: "source", targetNodeId: null };
                              event.currentTarget.setPointerCapture(event.pointerId);
                            }}
                          />
                        )}
                        {selectedRoute && capabilities.has("mindmap.updateEdge") && last && (
                          <circle
                            className="mindmap-link-endpoint"
                            cx={last.x}
                            cy={last.y}
                            r="7"
                            role="button"
                            tabIndex={0}
                            aria-label="拖动关联线终点"
                            onPointerDown={(event) => {
                              event.preventDefault();
                              event.stopPropagation();
                              edgeEndpointGesture.current = { pointerId: event.pointerId, endpoint: "target", targetNodeId: null };
                              event.currentTarget.setPointerCapture(event.pointerId);
                            }}
                          />
                        )}
                      </g>
                    );
                  })}
                </svg>

                {renderedLayoutNodes.map((layoutNode) => {
                  const node = index.nodeById.get(layoutNode.id);
                  if (!node) return null;
                  const selectedNode = selectedIds.includes(node.id);
                  const hint = dropTarget?.id === node.id ? `is-drop-${dropTarget.position}` : "";
                  const childCount = index.children.get(node.id)?.length ?? 0;
                  const hiddenDescendants = descendantCountMap.get(node.id) ?? 0;
                  const accent = branchColors.get(node.id) ?? activeThemePreset.root;

                  return (
                    <div
                      key={node.id}
                      data-node-id={node.id}
                      className={`mindmap-node mindmap-node--${node.style.shape} ${node.parentId === null ? "mindmap-node--root" : layoutNode.depth === 1 ? "mindmap-node--branch" : "mindmap-node--leaf"} ${selectedNode ? "is-selected" : ""} ${matches.includes(node.id) ? "is-match" : ""} ${edgeEndpointPreview?.targetNodeId === node.id ? "is-edge-target" : ""} ${hint}`}
                      style={{
                        ...nodeStyle(layoutNode, node.style, nodeThemeColors(layoutNode.depth, accent, viewTheme)),
                        "--node-accent": accent,
                        "--node-root": activeThemePreset.root,
                      } as CSSProperties}
                      draggable={!busy && editingId !== node.id}
                      onClick={(event) => {
                        event.stopPropagation();
                        selectNode(node.id, event.metaKey || event.ctrlKey || event.shiftKey);
                      }}
                      onDoubleClick={(event) => {
                        event.stopPropagation();
                        if (capabilities.has("mindmap.replaceNodeText")) setEditingId(node.id);
                      }}
                      onContextMenu={(event) => {
                        event.preventDefault();
                        event.stopPropagation();
                        // Opening a menu must never apply the format painter.
                        if (!selectedIds.includes(node.id)) setSelectedIds([node.id]);
                        setPrimaryId(node.id);
                        setSelectedEdgeId(null);
                        setSelectedAdvanced(null);
                        setContextMenu({ x: event.clientX, y: event.clientY, nodeId: node.id });
                      }}
                      onDragStart={(event) => {
                        event.dataTransfer.effectAllowed = "move";
                        event.dataTransfer.setData("application/x-open-office-mindmap-node", node.id);
                      }}
                      onDragOver={(event) => {
                        event.preventDefault();
                        setDropTarget({ id: node.id, position: dropPosition(event) });
                      }}
                      onDragLeave={(event) => {
                        if (!event.currentTarget.contains(event.relatedTarget as Node | null)) setDropTarget(null);
                      }}
                      onDrop={(event) => {
                        event.preventDefault();
                        const sourceId = event.dataTransfer.getData("application/x-open-office-mindmap-node");
                        const target = { id: node.id, position: dropPosition(event) };
                        setDropTarget(null);
                        void moveNode(sourceId, target);
                      }}
                    >
                      {editingId === node.id ? (
                        <MindmapRichTextEditor
                          nodeId={node.id}
                          content={node.content ?? richText("")}
                          disabled={busy || !capabilities.has("mindmap.replaceNodeText")}
                          patchDisabled={busy || !capabilities.has("mindmap.patchNodeTextRange")}
                          onCommit={(content) => replaceNodeText(node.id, content)}
                          onPatch={(draft, range, patch) => patchNodeText(node.id, draft, range, patch)}
                          onCancel={() => { setOutlinePending(false); setEditingId(null); }}
                        />
                      ) : (
                        <>
                          {node.supplement.image && (
                            <AssetImage className="mindmap-node__image" src={api.assetUrl(id, node.supplement.image.assetId)} alt={node.supplement.image.alt} />
                          )}
                          <div className="mindmap-node__line">
                            {node.supplement.markers.length > 0 && (
                              <span className="mindmap-node__markers">
                                {node.supplement.markers.map((marker) => (
                                  <em key={marker}>{marker}</em>
                                ))}
                              </span>
                            )}
                            <RichTextView node={node} />
                            {byTopic.get(node.id)?.map(formula => <TopicFormula key={formula.id} formula={formula}
                              selected={selectedAdvanced?.type === "formula" && selectedAdvanced.id === formula.id}
                              onSelect={() => selectAdvanced({ type: "formula", id: formula.id })} />)}
                            {(node.supplement.note?.text || node.supplement.hyperlink) && (
                              <span className="mindmap-node__badges">
                                {node.supplement.note?.text && <button type="button" className="mm-note-badge" aria-label="查看备注" title={node.supplement.note.text}
                                  onClick={event => { event.stopPropagation(); setSupplementTool({ tool: "note", id: node.id }); }}>📝</button>}
                                {node.supplement.hyperlink && webLink(node.supplement.hyperlink) && (
                                  <a href={node.supplement.hyperlink} target="_blank" rel="noreferrer" title={node.supplement.hyperlink} onClick={(e) => e.stopPropagation()}>↗</a>
                                )}
                              </span>
                            )}
                          </div>
                        </>
                      )}

                      {/* Tencent Iconic Blue `+` Quick-Add Child Handle */}
                      {editingId !== node.id && presentIndex === null && (
                        <button
                          type="button"
                          className="mindmap-node__quick-add"
                          aria-label="快捷添加子主题"
                          title="添加子主题 (Tab)"
                          disabled={busy}
                          onClick={(event) => {
                            event.stopPropagation();
                            void addNode("child", node.id);
                          }}
                        >
                          +
                        </button>
                      )}

                      {/* Collapse / Expand Pill with Hidden Child Count */}
                      {childCount > 0 && (
                        <button
                          type="button"
                          disabled={busy}
                          className={`mindmap-node__collapse${node.collapsed ? " is-collapsed" : ""}`}
                          title={node.collapsed ? `展开 ${hiddenDescendants} 个隐藏主题` : "收起分支 (⌘/)"}
                          aria-expanded={!node.collapsed}
                          aria-label={node.collapsed ? "展开分支" : "折叠分支"}
                          onClick={(event) => {
                            event.stopPropagation();
                            void submit([
                              { typeId: "mindmap.setNodeCollapsed", payload: { type: "setNodeCollapsed", nodeId: node.id, collapsed: !node.collapsed } },
                            ]);
                          }}
                        >
                          {node.collapsed ? hiddenDescendants : "−"}
                        </button>
                      )}
                    </div>
                  );
                })}
                <PresenceOverlay participants={remotePresence} layoutById={layoutById} />
              </div>

              {marquee && <div className="mindmap-marquee" style={rectStyle(normalizedRect(marquee.start, marquee.current))} />}

              {/* Presentation Control Bar */}
              {presentIndex !== null && (
                <MindmapPresentationBar
                  nodes={presentationNodes}
                  currentIndex={presentIndex}
                  onStep={stepPresentation}
                  onExit={() => setPresentIndex(null)}
                />
              )}
            </div>
          )}

          {/* Right Tencent `格式设置` Sidebar */}
          {inspectorOpen && presentIndex === null && (
            <MindmapInspector
              activeTab={inspectorTab}
              onTabChange={setInspectorTab}
              model={model}
              selected={selected}
              selectedEdge={selectedEdge}
              selectedAdvanced={selectedAdvanced}
              defaultColors={nodeThemeColors(
                selected ? index.depth.get(selected.id) ?? 0 : 0,
                (selected && branchColors.get(selected.id)) || activeThemePreset.root,
                viewTheme,
              )}
              capabilities={capabilities}
              disabled={busy}
              canvasBg={canvasBg}
              rainbowBranches={rainbowBranches}
              onCanvasBgChange={setCanvasBg}
              onRainbowBranchesChange={setRainbowBranches}
              onLayout={setLayout}
              onTheme={(tid) => void setMapTheme(tid)}
              onConnectorStyle={setConnectorStyle}
              onNodeStyle={setNodeStyle}
              onApplyStyleToSiblings={applyStyleToSiblings}
              onResetAllNodeStyles={resetAllNodeStyles}
              onExpandAll={expandAll}
              onCollapseToLevel={collapseToLevel}
              onSupplement={setNodeSupplement}
              onToggleMarker={toggleNodeMarker}
              onUploadImage={uploadNodeImage}
              onToggleTextStyle={toggleWholeTextStyle}
              onTextFontFamily={setWholeTextFont}
              onTextFontSize={setWholeTextFontSize}
              onUpdateEdge={updateEdge}
              onEdgeStyle={setEdgeStyle}
              onDeleteEdge={() => void deleteSelectedEdge()}
              onUpdateAdvanced={updateAdvanced}
              onDeleteAdvanced={() => void deleteAdvanced()}
              onClose={() => setInspectorOpen(false)}
            />
          )}
        </main>

        {/* ==================== Bottom Tencent Status & View Bar ==================== */}
        {presentIndex === null && (
          <footer className="mm-footer">
            <div className="mm-footer__left">
              <span className="mm-sheet-tab is-active">画布 1</span>
              <span className="mm-footer__hint">Tab 子主题 · Enter 同级主题 · ⇧Tab 上级主题 · Space 编辑</span>
            </div>

            <div className="mm-footer__right">
              <span className="mm-footer__count">
                主题: {model.nodes.length} 个（无上限）
                {selectedIds.length > 1 ? ` · 已选 ${selectedIds.length}` : ""}
              </span>

              <span className="mm-footer__sep" />

              {/* Minimap Popover */}
              <Popover
                open={minimapOpen}
                onOpenChange={setMinimapOpen}
                placement="top-end"
                content={
                  <div className="mm-minimap-card" aria-label="视图导航缩略图">
                    <div className="mm-minimap-card__head">
                      <span>视图导航</span>
                      <span>{model.nodes.length} 主题</span>
                    </div>
                    <MiniMap projection={projection} shape={model.settings.connector.shape} edges={edgeById} selectedIds={selectedIds} onFocus={(nid) => focusNode(nid)} />
                  </div>
                }
              >
                <button type="button" className={`mm-fbtn${minimapOpen ? " is-active" : ""}`} aria-label="视图导航" title="画布缩略图导航">
                  <svg viewBox="0 0 20 20" aria-hidden="true"><rect x="3" y="4" width="14" height="12" rx="2" fill="none" stroke="currentColor" strokeWidth="1.5" /><rect x="5.5" y="6.5" width="4" height="3.5" rx="0.8" fill="currentColor" opacity="0.7" /><rect x="11" y="10" width="3.5" height="3.5" rx="0.8" fill="none" stroke="currentColor" strokeWidth="1.3" /></svg>
                </button>
              </Popover>

              {/* Center Root (⌘R) */}
              <button type="button" className="mm-fbtn" aria-label="定位中心主题" title="居中定位中心主题 (⌘R)" onClick={centerRoot}>
                <svg viewBox="0 0 20 20" aria-hidden="true"><circle cx="10" cy="10" r="5" fill="none" stroke="currentColor" strokeWidth="1.5" /><circle cx="10" cy="10" r="1.6" fill="currentColor" /><path d="M10 2.5V5M10 15v2.5M2.5 10H5M15 10h2.5" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" /></svg>
              </button>

              {/* Expand / Collapse Levels */}
              <Popover
                open={levelMenuOpen}
                onOpenChange={setLevelMenuOpen}
                placement="top-end"
                role="menu"
                content={
                  <div className="mm-drop-menu" aria-label="展开与收起层级">
                    <button type="button" role="menuitem" onClick={() => collapseToLevel(0)}>收起全部主题</button>
                    <button type="button" role="menuitem" onClick={() => collapseToLevel(1)}>展开到 1 级主题</button>
                    <button type="button" role="menuitem" onClick={() => collapseToLevel(2)}>展开到 2 级主题</button>
                    <button type="button" role="menuitem" onClick={() => collapseToLevel(3)}>展开到 3 级主题</button>
                    <hr />
                    <button type="button" role="menuitem" onClick={expandAll}>展开全部主题</button>
                  </div>
                }
              >
                <button type="button" className="mm-fbtn" aria-label="展开层级" title="展开/收起主题层级">
                  <svg viewBox="0 0 20 20" aria-hidden="true"><path d="M4 5.5h12M7 10h9M10 14.5h6" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" /></svg>
                </button>
              </Popover>

              {/* Fit Screen */}
              <button type="button" className="mm-fbtn" aria-label="适合画布" title="适应屏幕" onClick={fitView}>
                <svg viewBox="0 0 20 20" aria-hidden="true"><path d="M4 7.5V4h3.5M12.5 4H16v3.5M16 12.5V16h-3.5M7.5 16H4v-3.5" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" /></svg>
              </button>

              <span className="mm-footer__sep" />

              {/* Zoom Controls */}
              <button type="button" className="mm-fbtn" aria-label="缩小" title="缩小 (⌘-)" disabled={zoom <= 0.25} onClick={() => setZoom((z) => clamp(z - 0.15, 0.25, 3))}>
                −
              </button>
              <Popover
                open={zoomMenuOpen}
                onOpenChange={setZoomMenuOpen}
                placement="top-end"
                role="menu"
                content={
                  <div className="mm-drop-menu" aria-label="缩放预设">
                    {ZOOM_PRESETS.map((pct) => (
                      <button
                        key={pct}
                        type="button"
                        role="menuitem"
                        className={zoomPercent === pct ? "is-active" : ""}
                        onClick={() => { setZoom(pct / 100); setZoomMenuOpen(false); }}
                      >
                        {pct}%
                      </button>
                    ))}
                    <hr />
                    <button type="button" role="menuitem" onClick={() => { fitView(); setZoomMenuOpen(false); }}>适合画布</button>
                  </div>
                }
              >
                <button type="button" className="mm-zoom-label" aria-label="缩放比例">{zoomPercent}%</button>
              </Popover>
              <button type="button" className="mm-fbtn" aria-label="放大" title="放大 (⌘+)" disabled={zoom >= 3} onClick={() => setZoom((z) => clamp(z + 0.15, 0.25, 3))}>
                +
              </button>
            </div>
          </footer>
        )}

        {/* ==================== Right-Click Context Menus (Node & Canvas) ==================== */}
        {contextMenu && (
          <>
            <div className="mm-ctx-overlay" onPointerDown={() => setContextMenu(null)} onContextMenu={(e) => { e.preventDefault(); setContextMenu(null); }} />
            <div
              className="mm-ctx-menu"
              role="menu"
              aria-label={contextMenu.nodeId ? "主题右键菜单" : "画布右键菜单"}
              style={{ left: Math.min(contextMenu.x, window.innerWidth - 210), top: Math.max(8, Math.min(contextMenu.y, window.innerHeight - 780)) }}
              onPointerDown={(e) => e.stopPropagation()}
            >
              {contextMenu.nodeId ? (
                <>
                  <button type="button" role="menuitem" disabled={busy} onClick={() => { setContextMenu(null); void addNode("child", contextMenu.nodeId!); }}>添加子主题 <span>Tab</span></button>
                  <button type="button" role="menuitem" disabled={busy || !selected?.parentId} onClick={() => { setContextMenu(null); void addNode("sibling", contextMenu.nodeId!); }}>添加同级主题 <span>Enter</span></button>
                  <button type="button" role="menuitem" disabled={busy || !selected?.parentId} onClick={() => { setContextMenu(null); void insertParentNode(contextMenu.nodeId!); }}>添加上级主题 <span>⇧Tab</span></button>
                  <button type="button" role="menuitem" disabled={busy || !capabilities.has("mindmap.replaceNodeText")} onClick={() => { const nid = contextMenu.nodeId!; setContextMenu(null); setEditingId(nid); }}>编辑文字 <span>F2</span></button>
                  <hr />
                  <button type="button" role="menuitem" disabled={busy || !capabilities.has("mindmap.deleteNode")} onClick={() => { setContextMenu(null); void copySelection(true); }}>剪切 <span>⌘X</span></button>
                  <button type="button" role="menuitem" onClick={() => { setContextMenu(null); void copySelection(false); }}>复制 <span>⌘C</span></button>
                  <button type="button" role="menuitem" disabled={busy} onClick={() => { setContextMenu(null); void paste(); }}>粘贴 <span>⌘V</span></button>
                  <button type="button" role="menuitem" disabled={busy || !selected?.parentId} onClick={() => { setContextMenu(null); void duplicateSelectedBranch(); }}>复制副本 <span>⌘D</span></button>
                  <hr />
                  <button type="button" role="menuitem" onClick={() => {
                    reviews.show({ kind: "new", point: { topicId: contextMenu.nodeId! } });
                    setContextMenu(null);
                  }}>添加评论</button>
                  {supplementItems(contextMenu.nodeId)}
                  <hr />
                  <button type="button" role="menuitem" disabled={busy || model.nodes.length < 2 || !capabilities.has("mindmap.addEdge")} onClick={() => { setContextMenu(null); void addRelationship(); }}>添加关联线</button>
                  <button type="button" role="menuitem" disabled={busy || !selected?.parentId || !capabilities.has("mindmap.addSummary")} onClick={() => { setContextMenu(null); void addSummary(); }}>添加概要</button>
                  <button type="button" role="menuitem" disabled={busy || !capabilities.has("mindmap.addBoundary")} onClick={() => { setContextMenu(null); void addBoundary(); }}>添加外框</button>
                  <button type="button" role="menuitem" disabled={busy || !capabilities.has("mindmap.addFormula")} onClick={() => { setContextMenu(null); setFormulaTarget(contextMenu.nodeId); }}>添加公式</button>
                  <hr />
                  <button type="button" role="menuitem" disabled={busy || !capabilities.has("mindmap.moveNode") || siblingIndex <= 0} onClick={() => { setContextMenu(null); void moveSibling(contextMenu.nodeId!, "up"); }}>上移同级 <span>⌥↑</span></button>
                  <button type="button" role="menuitem" disabled={busy || !capabilities.has("mindmap.moveNode") || siblingIndex < 0 || siblingIndex === siblings.length - 1} onClick={() => { setContextMenu(null); void moveSibling(contextMenu.nodeId!, "down"); }}>下移同级 <span>⌥↓</span></button>
                  <button type="button" role="menuitem" onClick={() => { showBranch(contextMenu.nodeId); }}>只看此分支</button>
                  <button type="button" role="menuitem" onClick={() => { setInspectorTab("style"); setInspectorOpen(true); setContextMenu(null); }}>设置格式</button>
                  <hr />
                  <button type="button" role="menuitem" className="is-danger" disabled={busy} onClick={() => { setContextMenu(null); void deleteSelection(); }}>删除主题 <span>Del</span></button>
                </>
              ) : (
                <>
                  <button type="button" role="menuitem" disabled={busy} onClick={() => { setContextMenu(null); void paste(); }}>粘贴 <span>⌘V</span></button>
                  <button type="button" role="menuitem" onClick={() => { selectAllTopics(); setContextMenu(null); }}>全选主题 <span>⌘A</span></button>
                  <hr />
                  <button type="button" role="menuitem" onClick={() => { setContextMenu(null); fitView(); }}>适合画布</button>
                  <button type="button" role="menuitem" onClick={() => { setContextMenu(null); centerRoot(); }}>定位中心主题 <span>⌘R</span></button>
                  <button type="button" role="menuitem" onClick={() => { setContextMenu(null); expandAll(); }}>展开全部主题</button>
                  <button type="button" role="menuitem" onClick={() => { setContextMenu(null); collapseToLevel(1); }}>收起到一级主题</button>
                  <hr />
                  <button type="button" role="menuitem" onClick={() => { setInspectorTab("canvas"); setInspectorOpen(true); setContextMenu(null); }}>画布格式设置</button>
                </>
              )}
            </div>
          </>
        )}

        {/* ==================== Modals & Side Drawers ==================== */}
        {formulaTarget && <MindmapFormulaDialog busy={busy} onAdd={addFormula} onClose={() => setFormulaTarget(null)} />}
        {supplementTool && toolNode && (
          <MindmapSupplementDialog key={toolNode.id + supplementTool.tool} tool={supplementTool.tool}
            node={toolNode} busy={busy} onClose={() => setSupplementTool(null)}
            onSave={patch => saveSupplement(toolNode.id, patch)} />
        )}
        {templatesModal.open && (
          <MindmapTemplatesDialog
            busy={busy}
            initialTab={templatesModal.tab}
            onApplyTemplate={handleApplyTemplate}
            onImportMarkdown={handleImportMarkdown}
            onClose={() => setTemplatesModal((prev) => ({ ...prev, open: false }))}
          />
        )}

        {presentIndex === null && <SceneReviewPanel reviews={reviews} target="主题" revision={revision}
          current={selected ? { topicId: selected.id } : undefined}
          synced={!editingId && !busy && !offlineState.offline && !offlineState.pendingCount && !offlineState.conflicts}
          address={({ topicId }) => {
            const node = index.nodeById.get(topicId);
            return node && (node.content?.text.trim() || "未命名主题");
          }}
          locate={({ topicId }) => {
            setViewMode("mind");
            setFocusRootId(null);
            let node = index.nodeById.get(topicId);
            while (node?.parentId && !layoutById.has(node.id)) node = index.nodeById.get(node.parentId);
            if (!node) return;
            if (node.id !== topicId) setNotice("该主题已收起，已定位到上级主题");
            const target = node.id;
            requestAnimationFrame(() => focusNode(target));
          }} />}
        {sharing && <DocumentSharePanel id={id}
          revision={editingId || busy || offlineState.offline || offlineState.pendingCount || offlineState.conflicts ? null : revision} role={role} kind="思维导图" onClose={() => setSharing(false)} />}
        {historyOpen && (
          <MindmapHistoryDrawer
            key={nameRequest} kind="mindmap" title={docTitle} nameRequest={nameRequest} onOpenArtifact={onOpenArtifact}
            id={id}
            revision={busy || offlineState.offline || offlineState.pendingCount || offlineState.conflicts ? null : revision}
            busy={historyBusy}
            onRestore={(v) => void restoreHistoryVersion(v)}
            onClose={() => setHistoryOpen(false)}
          />
        )}

        {infoOpen && (
          <MindmapInfoDialog title={docTitle} id={id} revision={revision} model={model} onClose={() => setInfoOpen(false)} />
        )}

        {shortcutsOpen && <MindmapShortcutsDialog onClose={() => setShortcutsOpen(false)} />}
      </div>
    </ArtifactInputDraftProvider>
  );
}

function PresenceOverlay({
  participants,
  layoutById,
}: {
  participants: readonly PresentationPresenceParticipant[];
  layoutById: Map<string, { id: string; depth: number; x: number; y: number; width: number; height: number }>;
}) {
  return (
    <div className="mindmap-presence-layer" aria-live="polite" aria-label="协作者状态">
      {participants.flatMap((participant, participantIndex) =>
        participant.selectedNodeIds.map((nodeId) => {
          const node = layoutById.get(nodeId);
          if (!node) return null;
          return (
            <div
              key={`${participant.sessionId}:${nodeId}`}
              className="mindmap-remote-selection"
              style={{ left: node.x - 4, top: node.y - 4, width: node.width + 8, height: node.height + 8, "--presence-color": presenceColor(participantIndex) } as CSSProperties}
              title={`${participant.displayName} 正在选择此主题`}
            />
          );
        }),
      )}
      {participants.map(
        (participant, participantIndex) =>
          participant.cursor && (
            <div
              key={`${participant.sessionId}:cursor`}
              className="mindmap-remote-cursor"
              style={{ left: participant.cursor.x, top: participant.cursor.y, "--presence-color": presenceColor(participantIndex) } as CSSProperties}
            >
              <span>{participant.displayName}</span>
            </div>
          ),
      )}
    </div>
  );
}

function RichTextView({ node }: { node: MindmapNode }) {
  const text = node.content?.text || "未命名主题";
  if (!node.content?.runs.length) return <span className="mindmap-node__text">{text}</span>;
  const characters = [...text];
  const whole = node.content.runs.length === 1 ? node.content.runs[0]?.style : null;
  return (
    <span
      className="mindmap-node__text"
      style={
        whole
          ? {
              fontFamily: whole.fontFamily ?? undefined,
              fontSize: whole.fontSize ?? undefined,
              fontWeight: whole.bold ? 700 : undefined,
              fontStyle: whole.italic ? "italic" : undefined,
              textDecoration: [whole.underline ? "underline" : "", whole.strikethrough ? "line-through" : ""].filter(Boolean).join(" ") || undefined,
            }
          : undefined
      }
    >
      {node.content.runs.map((run) => (
        <span
          key={run.start}
          style={{
            fontFamily: run.style.fontFamily ?? undefined,
            fontSize: run.style.fontSize ?? undefined,
            color: run.style.color ?? undefined,
            fontWeight: run.style.bold ? 700 : undefined,
            fontStyle: run.style.italic ? "italic" : undefined,
            textDecoration: [run.style.underline ? "underline" : "", run.style.strikethrough ? "line-through" : ""].filter(Boolean).join(" ") || undefined,
          }}
        >
          {characters.slice(run.start, run.end).join("")}
        </span>
      ))}
    </span>
  );
}

function MiniMap({
  projection,
  shape,
  edges,
  selectedIds,
  onFocus,
}: {
  projection: MindmapProjection;
  shape: MindmapConnectorShape;
  edges: ReadonlyMap<string, MindmapEdge>;
  selectedIds: string[];
  onFocus: (id: string) => void;
}) {
  const width = 200;
  const height = 124;
  const scale = Math.min(width / Math.max(projection.layout.width, 1), height / Math.max(projection.layout.height, 1));
  const nodeStride = Math.max(1, Math.ceil(projection.layout.nodes.length / 400));
  const routeStride = Math.max(1, Math.ceil(projection.edges.routes.length / 400));
  const nodes = projection.layout.nodes.filter((node, idx) => idx % nodeStride === 0 || selectedIds.includes(node.id));
  const routes = projection.edges.routes.filter((_, idx) => idx % routeStride === 0);
  return (
    <svg className="mindmap-minimap__svg" width={width} height={height} viewBox={`0 0 ${width} ${height}`} aria-label="脑图小地图">
      {routes.map((route) => (
        <path
          key={route.edgeId ?? `${route.parentId}:${route.childId}`}
          d={routePath(route.points, route.edgeId ? edges.get(route.edgeId)?.style.shape ?? shape : shape)}
          transform={`scale(${scale})`}
          vectorEffect="non-scaling-stroke"
          className="mindmap-minimap__link"
        />
      ))}
      {nodes.map((node) => (
        <rect
          key={node.id}
          x={node.x * scale}
          y={node.y * scale}
          width={Math.max(4, node.width * scale)}
          height={Math.max(3, node.height * scale)}
          rx={2}
          className={selectedIds.includes(node.id) ? "is-selected" : ""}
          onClick={() => onFocus(node.id)}
        />
      ))}
    </svg>
  );
}

function nodeStyle(
  layout: { x: number; y: number; width: number; height: number },
  style: MindmapNodeStyle,
  defaults: ReturnType<typeof nodeThemeColors>,
): CSSProperties {
  return {
    left: layout.x,
    top: layout.y,
    width: layout.width,
    minHeight: layout.height,
    background: style.fillColor ?? defaults.fillColor,
    borderColor: style.borderColor ?? defaults.borderColor,
    color: style.textColor ?? defaults.textColor,
    borderWidth: style.borderWidth,
    textAlign: style.textAlign === "start" ? "left" : style.textAlign === "end" ? "right" : "center",
  };
}

function routePath(points: Point[], shape: MindmapConnectorShape): string {
  if (points.length < 2) return "";
  const start = points[0]!;
  const end = points.at(-1)!;
  if (shape === "straight") return `M ${start.x} ${start.y} L ${end.x} ${end.y}`;
  if (shape === "curve" && points.length === 4) {
    const first = points[1]!, second = points[2]!;
    return `M ${start.x} ${start.y} C ${first.x} ${first.y}, ${second.x} ${second.y}, ${end.x} ${end.y}`;
  }
  return `M ${points.map((pt) => `${pt.x} ${pt.y}`).join(" L ")}`;
}

function dropPosition(event: DragEvent<HTMLElement>): DropPosition {
  const rect = event.currentTarget.getBoundingClientRect();
  const ratio = (event.clientY - rect.top) / rect.height;
  return ratio < 0.28 ? "before" : ratio > 0.72 ? "after" : "child";
}

function richText(text: string): RichText { return { text, runs: [] }; }
function randomId() { return globalThis.crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(16).slice(2)}`; }
function clamp(value: number, min: number, max: number) { return Math.min(max, Math.max(min, value)); }
function isTextTarget(target: EventTarget | null) { return target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement || target instanceof HTMLSelectElement || (target instanceof HTMLElement && target.isContentEditable); }
function errorMessage(reason: unknown) { return reason instanceof Error ? reason.message : "操作失败"; }
function normalizedRect(a: Point, b: Point) { return { x: Math.min(a.x, b.x), y: Math.min(a.y, b.y), width: Math.abs(a.x - b.x), height: Math.abs(a.y - b.y) }; }
function rectStyle(rect: { x: number; y: number; width: number; height: number }): CSSProperties { return { left: rect.x, top: rect.y, width: rect.width, height: rect.height }; }
function presenceColor(idx: number) { return ["#e5484d", "#8e4ec6", "#0d9b8a", "#d97706", "#2563eb"][idx % 5]; }
function escapeRegex(value: string) { return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); }

function incrementalProjectionInvalidation(notice: MindmapRevisionNotice): MindmapProjectionInvalidation | null {
  if (notice.structureChanged || notice.changedEntities.length === 0) return null;
  const changedEntities = notice.changedEntities.map((key) => {
    const separator = key.indexOf("\u001f");
    return separator > 0 ? { entityType: key.slice(0, separator), entityId: key.slice(separator + 1) } : null;
  });
  if (changedEntities.some((entity) => !entity || !["mindmap.edge", "mindmap.summary", "mindmap.boundary"].includes(entity.entityType))) {
    return null;
  }
  return { changedEntities: changedEntities as Array<{ entityType: string; entityId: string }>, changedContainers: [], structureChanged: false };
}
