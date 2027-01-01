import { startFileDownload } from "../interaction/fileDownload.js";
import { AgentProposalBanner } from "../chrome/AgentProposalBanner.js";
import { OfficeAgentButton } from "../chrome/OfficeAgentButton.js";
import { authFetch, EditorAccountBadge, useOptionalAuth } from "../auth/index.js";
import { useStudioSession } from "../hooks/useStudioSession.js";
import { buildOfficeAgentContext } from "../runtime/agentContext.js";
import type { StudioConnection } from "../studioBridge.js";
import {PdfReader} from "../pdf/PdfReader.js";
import {diagramFrame} from "@open-office/schema/artifact";
import {paperFirst} from "./diagram.js";
import {WhiteboardDiagram} from "./WhiteboardDiagram.js";
import { useArtifactVisit } from "../hooks/useArtifactVisit.js";
import { useArtifactTitleInput } from "../interaction/useArtifactTitleInput.js";
import { gridStep, useWhiteboardView, zoomAt } from "./whiteboardView.js";
import {
  forwardRef,
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ButtonHTMLAttributes,
  type CSSProperties,
  type PointerEvent as ReactPointerEvent,
} from "react";
import { WhiteboardPresentation } from "./WhiteboardPresentation.js";
import { WhiteboardFrameDialog, type FrameSize } from "./WhiteboardFrameDialog.js";
import { duplicateOffset, frameSelection, layoutGroups, moveCommand, movementBlocked, translatedAttrs, translateGroup } from "./whiteboardFrameSelection.js";
import { branchRoots, topicParents, withBranches } from "./WhiteboardTopics.js";
import { isWhiteboardCard, isWhiteboardTopic, type TopicPlacement, type WhiteboardCard, type SceneElement } from "@open-office/schema/artifact";
import type { SemanticCommandInput } from "@open-office/sdk";
import { Popover, ThemeSwitcher, useThemeRuntime } from "@open-office/ui";

import { syncedRevision, useRevisionCopy } from "../hooks/useRevisionCopy.js";
import { api, randomId, type ArtifactKind } from "../api.js";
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
import { artifactInputDraftKeys, useArtifactInputDraft } from "../runtime/artifactInputDrafts.js";
import { OfflineSyncPanel } from "../chrome/OfflineSyncPanel.js";
import { FloatingNoticeStack, FloatingToast } from "../chrome/FloatingNotice.js";
import {
  CANVAS_BG_COLORS,
  CANVAS_GRID_OPTIONS,
  computeElementsBounds,
  FRAME_PRESETS,
  isLocked,
  PEN_COLORS,
  resolveConnectorEndpoints,
  resizeElement,
  type ResizeHandle,
  SHAPE_PRESETS,
  STICKER_PACKS,
  STICKY_COLORS,
  strAttr,
  layerTargets,
  type LayerDirection,
  type LayerTargets,
  type Camera,
  type ConnectorRouting,
  type PathPoint,
  type ShapePreset,
  type Transform,
  type WhiteboardShapeKind,
  type WhiteboardTool,
} from "./whiteboardTypes.js";
import {
  buildWhiteboardTemplateCommands,
  exportWhiteboardSvgToPng,
  parseMermaidToWhiteboardCommands,
  type WhiteboardTemplateCategory,
  type WhiteboardTemplateDescriptor,
} from "./whiteboardTemplates.js";
import {
  WhiteboardElementItem,
  WhiteboardVectorLayer,
} from "./WhiteboardElements.js";
import { WhiteboardShapeLibrary } from "./WhiteboardShapeLibrary.js";
import { cardBounds, CardDialog, CardTargets, type CardDialogState } from "./WhiteboardCards.js";
import { WhiteboardPropertyBar } from "./WhiteboardPropertyBar.js";
import {
  WhiteboardFindPanel,
  WhiteboardFramesDrawer,
  WhiteboardHistoryDrawer,
  WhiteboardInfoDialog,
  WhiteboardShortcutsDialog,
  WhiteboardTemplatesDialog,
} from "./WhiteboardDialogs.js";
import { DocumentSharePanel } from "../chrome/DocumentSharePanel.js";
import { useWhiteboardReviews, WhiteboardReviews } from "./WhiteboardReviews.js";
import { useWhiteboardClipboard } from "./useWhiteboardClipboard.js";
import {
  beginPaletteDrag, defaultPlacement, drawPlacement, imageSize, paletteMime, PlacementPreview, shapeDrawHint, shapeStyle,
  type PaletteItem, type Placement,
} from "./whiteboardPlacement.js";
import "./whiteboard.css";

interface WhiteboardStudioProps {
  studio?: StudioConnection;
  role?: "owner" | "editor";
  previewKey?: string;
  onAccessChange?: () => void;
  id: string;
  title: string;
  onBack: () => void;
  onOpenArtifact?: (id: string, title: string, kind: ArtifactKind) => void;
}

const ZOOM_PRESETS = [25, 50, 75, 100, 125, 150, 200, 300] as const;

// Formatting never transfers object identity, content, asset references or lock state.
const styleKeys = new Set([
  "fill", "headerFill", "stroke", "strokeWidth", "strokeStyle", "borderRadius", "opacity",
  "color", "fontFamily", "fontSize", "bold", "italic", "underline", "strikethrough",
  "align", "verticalAlign", "highlight", "startArrow", "endArrow", "routing",
]);

function copyableStyle(element: SceneElement) {
  return Object.fromEntries(Object.entries(element.attrs).filter(([key]) => styleKeys.has(key)));
}

type EraseGesture = {
  kind: "erase";
  pointerId: number;
  hits: Set<string>;
  last?: PathPoint;
};

type DragGesture =
  | EraseGesture
  | { kind: "shape"; pointerId: number; start: PathPoint; current: PathPoint; preset: ShapePreset }
  | {
      kind: "pan";
      pointerId: number;
      startClientX: number;
      startClientY: number;
      startCamera: Camera;
    }
  | {
      kind: "move";
      pointerId: number;
      startClientX: number;
      startClientY: number;
      origins: Map<string, Transform>;
      captured: boolean;
    }
  | {
      kind: "resize";
      pointerId: number;
      elementId: string;
      handle: ResizeHandle;
      startClientX: number;
      startClientY: number;
      origin: Transform;
    }
  | {
      kind: "marquee";
      pointerId: number;
      startWorldX: number;
      startWorldY: number;
    }
  | {
      kind: "draw";
      pointerId: number;
      points: PathPoint[];
    }
  | {
      kind: "connect";
      pointerId: number;
      fromElementId: string | null;
      x1: number;
      y1: number;
      x2: number;
      y2: number;
    };

/**
 * Tencent Docs-aligned Infinite Whiteboard Studio.
 * All persisted state lives in canonical `WhiteboardModel` snapshots updated
 * solely through `whiteboard.*` semantic commands; local React state holds only
 * ephemeral gesture previews, selection, and UI preferences.
 */
export function WhiteboardStudio({ studio, id, title, onBack, onOpenArtifact, role = "owner", onAccessChange, previewKey }: WhiteboardStudioProps) {
  const auth = useOptionalAuth();
  const [askedStudio, setAskedStudio] = useState(0);
  const { theme } = useThemeRuntime();
  const darkTheme = theme.includes("dark");
  const softTheme = theme === "office-soft";
  const { session, state } = useOfflineArtifactSession(id, "whiteboard", "whiteboard-web");
  const model = state.snapshot?.artifact.payload.kind === "whiteboard" ? state.snapshot.artifact.payload.data : null;
  const revision = state.snapshot?.artifact.revision ?? 0;
  useArtifactVisit(id, !studio && !!model);
  const saving = state.saving;
  const [sharing, setSharing] = useState(false);
  const reviews = useWhiteboardReviews(id, true, onAccessChange);
  const viewer = reviews.page?.viewer;
  const openReviews = reviews.page?.threads.filter(t => t.state === "open").length ?? 0;
  const { availableCapabilities, capabilitiesLoaded, capabilitiesError } = useArtifactCapabilities("whiteboard");
  const can = useCallback((typeId: string) => availableCapabilities.has(typeId), [availableCapabilities]);

  // Title, star, and transient toast notice
  const [notice, setNotice] = useState("");
  const { value: docTitle, input: titleInput, acceptInitialTitle } = useArtifactTitleInput(
    id, title, "未命名白板", role !== "owner", () => setNotice("白板标题已保存"),
    message => setNotice("重命名失败，" + message),
  );
  const [starred, setStarred] = useState(false);
  const [starBusy, setStarBusy] = useState(false);
  const starChanged = useRef(false);
  useEffect(() => {
    let active = true;
    if (role !== "owner") return;
    void api.getMeta(id).then((meta) => {
      if (!active) return;
      acceptInitialTitle(meta.title);
      if (!starChanged.current) setStarred(meta.starred);
    }).catch(() => undefined);
    return () => { active = false; };
  }, [id, role, acceptInitialTitle]);
  useEffect(() => {
    if (!notice) return;
    const t = window.setTimeout(() => setNotice(""), 3600);
    return () => window.clearTimeout(t);
  }, [notice]);

  // Camera (smooth local viewport synced with model.camera)
  const [camera, setCamera] = useState<Camera>({ x: 0, y: 0, scale: 1 });
  const [dockCollapsed,setDockCollapsed]=useState(false);
  const cameraInitialized = useRef(false);
  useEffect(() => {
    if (model && !cameraInitialized.current) {
      cameraInitialized.current = true;
      setCamera({ ...model.camera });
    }
  }, [model]);

  // Active tools & drawing options
  const [tool, setTool] = useState<WhiteboardTool>("select");
  const [spacePressed, setSpacePressed] = useState(false);
  const [activeShape, setActiveShape] = useState<WhiteboardShapeKind>("roundedRect");
  const [activeStickyColor, setActiveStickyColor] = useState<string>(STICKY_COLORS[0].hex);
  const [activeConnectorRouting, setActiveConnectorRouting] = useState<ConnectorRouting>("curved");
  const [penColor, setPenColor] = useState<string>(PEN_COLORS[0]);
  const [penWidth, setPenWidth] = useState<number>(3);
  const [penMode, setPenMode] = useState<"pen" | "highlighter">("pen");

  // Canvas visual prefs
  const { gridKind, canvasBg, wheelMode, changeView } = useWhiteboardView(id);

  // Selection, editing, clipboard & style painter
  const [selectedIds, setSelectedIds] = useState<string[]>([]);
  const [editingId, setEditingId] = useState<string | null>(null);
  const pendingEditIdRef = useRef<string | null>(null);
  const [inlineDraft, setEditDraft] = useState("");
  const [clipboardElements, setClipboardElements] = useState<SceneElement[]>([]);
  const [copiedStyle, setCopiedStyle] = useState<Record<string, unknown> | null>(null);

  // Gesture previews
  const studioRef = useRef<HTMLElement>(null);
  const canvasRef = useRef<HTMLDivElement>(null);
  const [moreOpen, setMoreOpen] = useState(false);
  const [cardDialog, setCardDialog] = useState<CardDialogState | null>(null);
  const fileInput = useRef<HTMLInputElement>(null);
  const imageInputRef = useRef<HTMLInputElement>(null);
  const gestureRef = useRef<DragGesture | null>(null);
  const suppressCtxMenuRef = useRef(false);
  const paletteItem = useRef<PaletteItem | null>(null);
  const [placement, setPlacement] = useState<Placement | null>(null);
  const [uploading, setUploading] = useState(false);
  const [previewMap, setPreviewMap] = useState<Map<string, Transform>>(new Map());
  const [snapGuides, setSnapGuides] = useState<{ x?: number; y?: number }>({});
  const [marquee, setMarquee] = useState<{ x: number; y: number; width: number; height: number } | null>(null);
  const [erasePreview, setErasePreview] = useState<ReadonlySet<string> | undefined>();
  const [draftPath, setDraftPath] = useState<{ points: PathPoint[]; stroke: string; strokeWidth: number; opacity: number } | null>(null);
  const [draftConnector, setDraftConnector] = useState<{ x1: number; y1: number; x2: number; y2: number; routing: ConnectorRouting; stroke: string } | null>(null);

  // Popovers, Drawers, Modals, Context Menu, Frame Presentation
  const [fileMenuOpen, setFileMenuOpen] = useState(false);
  const [frameDialog, setFrameDialog] = useState(false);
  const [frameSize, setFrameSize] = useState<FrameSize>({ width: 880, height: 560 });
  const [framePoint, setFramePoint] = useState<PathPoint | null>(null);
  const [frameMenuOpen, setFrameMenuOpen] = useState(false);
  const [stickyMenuOpen, setStickyMenuOpen] = useState(false);
  const [shapeMenuOpen, setShapeMenuOpen] = useState(false);
  const [connectorMenuOpen, setConnectorMenuOpen] = useState(false);
  const [penMenuOpen, setPenMenuOpen] = useState(false);
  const [stickerMenuOpen, setStickerMenuOpen] = useState(false);
  const [minimapOpen, setMinimapOpen] = useState(false);
  const [zoomMenuOpen, setZoomMenuOpen] = useState(false);

  const [templatesModal, setTemplatesModal] = useState<{ open: boolean; tab: WhiteboardTemplateCategory | "mermaid" }>({ open: false, tab: "all" });
  const [findOpen, setFindOpen] = useState(false);
  const [framesDrawerOpen, setFramesDrawerOpen] = useState(false);
  const [presentFrameId, setPresentFrameId] = useState<string | null>(null);
  const [nameRequest, setNameRequest] = useState(0);
  const [historyOpen, setHistoryOpen] = useState(false);
  const [historyBusy, setHistoryBusy] = useState(false);
  const [infoOpen, setInfoOpen] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);
  const [ctxMenu, setCtxMenu] = useState<{ x: number; y: number; elementId: string | null } | null>(null);

  const menuRef = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    const menu = menuRef.current;
    if (!menu || !ctxMenu) return;
    const position = () => {
      const { width, height } = menu.getBoundingClientRect();
      menu.style.left = Math.max(6, Math.min(ctxMenu.x, window.innerWidth - width - 6)) + "px";
      menu.style.top = Math.max(6, Math.min(ctxMenu.y, window.innerHeight - height - 6)) + "px";
    };
    position();
    const observer = new ResizeObserver(position);
    observer.observe(menu);
    window.addEventListener("resize", position);
    return () => {
      observer.disconnect();
      window.removeEventListener("resize", position);
    };
  }, [ctxMenu]);

  const elements = model?.elements ?? [];
  const elementsById = useMemo(() => new Map(elements.map((el) => [el.id, el])), [elements]);
  const editedElement = editingId ? elementsById.get(editingId) : undefined;
  const textTarget = editedElement?.typeId === "whiteboard.text" ? editedElement : undefined;
  const textDraft = useArtifactInputDraft<string>(
    `whiteboard.text:${textTarget?.id ?? ""}`, textTarget ? strAttr(textTarget, "text", "") : "",
    (value): value is string => typeof value === "string",
    textTarget ? { artifactId: id, ownerId: state.ownerId } : undefined,
  );
  const editDraft = textTarget ? textDraft.value : inlineDraft;
  const restoredDraftOwner = useRef<string | null>(null);
  useEffect(() => {
    const owner = JSON.stringify([id, state.ownerId]);
    if (!model || restoredDraftOwner.current === owner) return;
    restoredDraftOwner.current = owner;
    const keys = new Set(artifactInputDraftKeys(id, state.ownerId));
    const target = model.elements.find(el => el.typeId === "whiteboard.text" && !isLocked(el) && keys.has(`whiteboard.text:${el.id}`));
    if (target) {
      setSelectedIds([target.id]);
      setEditingId(target.id);
    }
  }, [model, id, state.ownerId]);
  const cancelInlineEdit = () => {
    if (textTarget) textDraft.clear();
    setEditingId(null);
  };
  const selectedIdSet = useMemo(() => new Set(selectedIds), [selectedIds]);
  const selectedElements = useMemo(
    () => selectedIds.map((sid) => elementsById.get(sid)).filter((el): el is SceneElement => Boolean(el)),
    [elementsById, selectedIds],
  );
  const parents = useMemo(() => topicParents(elements), [elements]);
  const selectionTree = useMemo(() => withBranches(selectedElements, elementsById), [selectedElements, elementsById]);
  const transferItems = useMemo(() => frameSelection(selectedElements, elementsById, parents), [selectedElements, elementsById, parents]);
  const groups = useMemo(() => layoutGroups(selectedElements, elementsById, parents), [selectedElements, elementsById, parents]);
  const cutBlocked = transferItems.some(isLocked);
  const parentLocked = selectedElements.some(el => parents.get(el.id)?.attrs.locked);
  const branchLocked = parentLocked || selectionTree.some(el => isWhiteboardTopic(el) && isLocked(el));
  const reorderTargets = useMemo<LayerTargets>(
    () => !saving && can("whiteboard.reorderElement") ? layerTargets(elements, selectedElements) : {},
    [can, elements, saving, selectedElements],
  );
  const styleBlocked = selectedElements.some(el => isWhiteboardCard(el) || isWhiteboardTopic(el));
  const allLocked = selectedElements.every(isLocked);
  const frames = useMemo(() => elements.filter((el) => el.typeId === "whiteboard.frame"), [elements]);

  // Prune stale selection IDs if elements were deleted/undone
  useEffect(() => {
    setSelectedIds((prev) => {
      const next = prev.filter((sid) => elementsById.has(sid));
      return next.length === prev.length ? prev : next;
    });
    if (pendingEditIdRef.current && elementsById.has(pendingEditIdRef.current)) {
      pendingEditIdRef.current = null;
    }
    if (editingId && editingId !== pendingEditIdRef.current && !elementsById.has(editingId)) {
      setEditingId(null);
    }
  }, [editingId, elementsById]);

  const screenToWorld = useCallback(
    (clientX: number, clientY: number): { x: number; y: number } => {
      const rect = canvasRef.current?.getBoundingClientRect();
      const sx = clientX - (rect?.left ?? 0);
      const sy = clientY - (rect?.top ?? 0);
      return {
        x: (sx - camera.x) / camera.scale,
        y: (sy - camera.y) / camera.scale,
      };
    },
    [camera.scale, camera.x, camera.y],
  );

  const viewportCenterWorld = useCallback((): { x: number; y: number } => {
    const rect = canvasRef.current?.getBoundingClientRect();
    const w = rect?.width ?? 1200;
    const h = rect?.height ?? 720;
    return {
      x: (w / 2 - camera.x) / camera.scale,
      y: (h / 2 - camera.y) / camera.scale,
    };
  }, [camera.scale, camera.x, camera.y]);

  const submitCommands = useCallback(
    async (commands: SemanticCommandInput[]): Promise<boolean> => {
      if (commands.length === 0) return true;
      return session.submit(commands);
    },
    [session],
  );

  const zoomAroundPoint = useCallback((nextScaleRaw: number, screenX?: number, screenY?: number) => {
    const rect = canvasRef.current?.getBoundingClientRect();
    const cx = screenX ?? (rect ? rect.width / 2 : 600);
    const cy = screenY ?? (rect ? rect.height / 2 : 360);
    setCamera(prev => zoomAt(prev, nextScaleRaw, cx, cy));
  }, []);

  const fitBoundsToViewport = useCallback((bounds: { minX: number; minY: number; width: number; height: number }, padding = 72) => {
    const rect = canvasRef.current?.getBoundingClientRect();
    const width = rect?.width ?? 1200, height = rect?.height ?? 720;
    const inset = Math.min(padding, width / 4, height / 4);
    const nextScale = Math.max(0.15, Math.min(1.6,
      (width - 2 * inset) / Math.max(1, bounds.width),
      (height - 2 * inset) / Math.max(1, bounds.height)));
    const cx = bounds.minX + bounds.width / 2;
    const cy = bounds.minY + bounds.height / 2;
    const nextCam: Camera = {
      scale: nextScale,
      x: (rect?.width ?? 1200) / 2 - cx * nextScale,
      y: (rect?.height ?? 720) / 2 - cy * nextScale,
    };
    setCamera(nextCam);
  }, []);

  const openedPage = useRef(false);
  useEffect(()=>{
    if(!model || openedPage.current)return;
    openedPage.current=true;
    const first=model.elements.find(el=>diagramFrame(el)?.kind==="page")?.transform;
    if(first)fitBoundsToViewport({minX:first.x,minY:first.y,width:first.width,height:first.height},100);
  },[model,fitBoundsToViewport]);

  const fitAll = useCallback(() => {
    const b = computeElementsBounds(elements);
    if (!b) {
      setCamera({ x: 0, y: 0, scale: 1 });
      return;
    }
    fitBoundsToViewport(b, 96);
  }, [elements, fitBoundsToViewport]);

  const zoomToElement = useCallback(
    (elementId: string) => {
      const el = elementsById.get(elementId);
      if (!el) return;
      fitBoundsToViewport(
        {
          minX: el.transform.x,
          minY: el.transform.y,
          width: Math.max(120, el.transform.width),
          height: Math.max(80, el.transform.height),
        },
        diagramFrame(el) ? 156 : 110,
      );
      setSelectedIds([elementId]);
    },
    [elementsById, fitBoundsToViewport],
  );

  // ---- Element Creation Helpers ----
  const addElementAt = useCallback(
    async (
      typeId: string,
      width: number,
      height: number,
      attrs: Record<string, unknown>,
      worldCenter?: { x: number; y: number },
      autoEdit = false,
    ) => {
      if (!model || !can("whiteboard.addElement")) return null;
      const center = worldCenter ?? viewportCenterWorld();
      let author = viewer?.userId;
      if (typeId === "whiteboard.sticky" && !author && !state.offline) {
        try { author = (await api.whiteboardReviews(id)).viewer.userId; }
        catch { /* Offline creation cannot assert an unknown author's identity. */ }
      }
      const stagger = (model.elements.length % 5) * 14;
      const element: SceneElement = {
        id: crypto.randomUUID?.() ?? `wb-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        typeId,
        transform: {
          x: Math.round(center.x - width / 2 + (worldCenter ? 0 : stagger)),
          y: Math.round(center.y - height / 2 + (worldCenter ? 0 : stagger)),
          width,
          height,
          rotation: 0,
        },
        attrs: typeId === "whiteboard.sticky" && author
          ? { ...attrs, author, showAuthor: true }
          : attrs,
        children: [],
      };
      const index = model.elements.length;
      const ok = await submitCommands([{ typeId: "whiteboard.addElement", payload: { type: "addElement", element, index } }]);
      if (ok) {
        setSelectedIds([element.id]);
        if (autoEdit) {
          pendingEditIdRef.current = element.id;
          setEditingId(element.id);
          setEditDraft(strAttr(element, typeId === "whiteboard.frame" ? "title" : "text", ""));
        }
        return element.id;
      }
      return null;
    },
    [can, model, submitCommands, viewportCenterWorld, viewer, state.offline],
  );

  const createFramePreset = useCallback(
    (width: number, height: number, labelPrefix = "分区") => {
      const names = new Set(frames.map(frame => strAttr(frame, "title")));
      let index = frames.length + 1;
      while (names.has(`${labelPrefix} ${index}`)) index++;
      const title = `${labelPrefix} ${index}`;
      // Only automatic placement uses the free space beyond the scene.
      // Custom dimensions and pointer placement preserve the chosen coordinates.
      const occupied = computeElementsBounds(elements);
      const center = occupied ? { x: occupied.maxX + 80 + width / 2, y: occupied.minY + height / 2 } : viewportCenterWorld();
      void addElementAt(
        "whiteboard.frame",
        width,
        height,
        { title, fill: "#ffffff", stroke: "#cbd5e1" },
        center,
        false,
      ).then((createdId) => {
        if (createdId) {
          if (occupied) fitBoundsToViewport({
            minX: center.x - width / 2, minY: center.y - height / 2, width, height,
          });
          setTool("select");
          setNotice(`已新建「${title}」`);
        }
      });
    },
    [addElementAt, elements, frames, viewportCenterWorld, fitBoundsToViewport],
  );

  const placeItem = (item: PaletteItem, bounds?: Placement, edit = false) => {
    setPlacement(null);
    setShapeMenuOpen(false);
    setStickerMenuOpen(false);
    setTool("select");
    const center = bounds && { x: bounds.x + bounds.width / 2, y: bounds.y + bounds.height / 2 };
    if ("emoji" in item) {
      void addElementAt("whiteboard.sticker", 76, 76, { emoji: item.emoji }, center);
    } else {
      const { preset } = item;
      setActiveShape(preset.kind);
      void addElementAt("whiteboard.shape", bounds?.width ?? preset.defaultWidth, bounds?.height ?? preset.defaultHeight,
        { shape: preset.kind, text: "", ...shapeStyle, fontSize: 15, color: "#1d2129" }, center, edit);
    }
  };

  const insertFiles = async (files: File[], center?: PathPoint, mode: "image" | "file" | "drop" = "image") => {
    if (!files.length || !model || !can("whiteboard.addElement")) return;
    if (uploading) { setNotice("文件正在上传，请稍后再试"); return; }
    const asImage = (file: File) => mode === "image" || (mode === "drop" && file.type.startsWith("image/"));
    const imagesOnly = files.every(asImage);
    const origin = center ?? viewportCenterWorld();
    const uploadedIds: string[] = [];
    setUploading(true);
    try {
      const invalid = files.find(file => !file.size || file.size > 32 * 1024 * 1024);
      if (invalid) throw new Error(invalid.name + (invalid.size ? " 超过 32 MB" : " 是空文件"));
      const sizes = await Promise.all(files.map(file => asImage(file) ? imageSize(file) : null));
      // Reserve image bounds before positioning attachments, regardless of drop order.
      let imageIndex = 0;
      const images = sizes.map(size => {
        if (!size) return null;
        const offset = imageIndex++ * 24;
        return { x: Math.round(origin.x - size.width / 2) + offset, y: Math.round(origin.y - size.height / 2) + offset,
          ...size, rotation: 0 };
      });
      const occupied: Pick<SceneElement, "typeId" | "transform">[] = center ? [] : [...model.elements];
      for (const transform of images) if (transform) occupied.push({ typeId: "whiteboard.image", transform });
      const created: SceneElement[] = [];
      for (const [index, file] of files.entries()) {
        const transform = images[index];
        const uploaded = await api.uploadAsset(id, file, file.name);
        if (uploaded.artifactId !== id) throw new Error("资源归属不匹配");
        uploadedIds.push(uploaded.assetId);
        if (transform) {
          created.push({
            id: randomId(), typeId: "whiteboard.image", children: [], transform,
            attrs: { assetId: uploaded.assetId, alt: uploaded.fileName, borderRadius: 10, opacity: 1 },
          });
        } else {
          const bounds = cardBounds(occupied, origin);
          occupied.push({ typeId: "whiteboard.attachment", transform: bounds });
          created.push({
            id: randomId(), typeId: "whiteboard.attachment", children: [], transform: bounds,
            attrs: { assetId: uploaded.assetId, fileName: uploaded.fileName, size: uploaded.size },
          });
        }
      }
      const current = session.readState().snapshot?.artifact;
      if (current?.artifactId !== id || current.payload.kind !== "whiteboard") throw new Error("白板已关闭");
      const start = current.payload.data.elements.length;
      const commands = created.map((element, offset) => ({
        typeId: "whiteboard.addElement", payload: { type: "addElement", element, index: start + offset },
      }));
      if (!await submitCommands(commands)) throw new Error("无法保存，请检查编辑权限或同步状态");
      uploadedIds.length = 0;
      setSelectedIds(created.map(el => el.id));
      setTool("select");
      setNotice(imagesOnly ? (files.length === 1 ? "已插入图片" : `已插入 ${files.length} 张图片`) : `已插入 ${files.length} 个文件`);
    } catch (reason) {
      setNotice(`插入${imagesOnly ? "图片" : "文件"}失败：${reason instanceof Error ? reason.message : String(reason)}`);
      // Never remove resources after local acceptance, even if the network acknowledgement is pending.
      await Promise.allSettled(uploadedIds.map(assetId => api.deleteAsset(id, assetId)));
    } finally {
      setUploading(false);
    }
  };

  const saveCard = async (item: WhiteboardCard) => {
    const editing = cardDialog?.mode === "link" && cardDialog.editing;
    if (editing) {
      const current = elementsById.get(editing.id);
      if (!current || isLocked(current) || current.typeId !== "whiteboard.link" ||
          current.attrs.href !== editing.attrs.href || current.attrs.title !== editing.attrs.title) return false;
      return submitCommands([{ typeId: "whiteboard.updateElement", payload: {
        type: "updateElement", elementId: current.id, attrs: { ...current.attrs, ...item.attrs },
      } }]);
    }
    const bounds = cardBounds(elements, viewportCenterWorld());
    const result = await addElementAt(item.typeId, bounds.width, bounds.height, item.attrs,
      { x: bounds.x + bounds.width / 2, y: bounds.y + bounds.height / 2 });
    if (result) setTool("select");
    return !!result;
  };

  // ---- Text Editing Commit ----
  const startEditingElement = useCallback((el: SceneElement) => {
    if (isLocked(el)) return;
    setEditingId(el.id);
    setEditDraft(strAttr(el, el.typeId === "whiteboard.frame" ? "title" : "text", ""));
  }, []);

  const insertingTopic = useRef(false);
  const insertTopic = async (placement: TopicPlacement) => {
    if (insertingTopic.current || !model || !can("whiteboard.insertTopic")) return;
    if (placement.type === "sibling" && parents.get(placement.anchor)?.attrs.locked) {
      setNotice("请先解锁父节点，再添加同级节点");
      return;
    }
    const elementId = randomId();
    const commands: SemanticCommandInput[] = [];
    if (editingId && placement.type !== "root" && placement.anchor === editingId) {
      const edited = elementsById.get(editingId);
      if (!edited || !isWhiteboardTopic(edited) || isLocked(edited)) return;
      if (editDraft !== edited.attrs.text) commands.push({
        typeId: "whiteboard.updateElement",
        payload: { type: "updateElement", elementId: edited.id, attrs: { ...edited.attrs, text: editDraft } },
      });
    }
    commands.push({ typeId: "whiteboard.insertTopic", payload: { type: "insertTopic", elementId, placement } });
    insertingTopic.current = true;
    try {
      if (!await submitCommands(commands)) return;
      const payload = session.readState().snapshot?.artifact.payload;
      const created = payload?.kind === "whiteboard" && payload.data.elements.find(el => el.id === elementId);
      if (!created || !isWhiteboardTopic(created)) return;
      setTool("select");
      setSelectedIds([elementId]);
      pendingEditIdRef.current = elementId;
      setEditingId(elementId);
      setEditDraft(created.attrs.text);
      const rect = canvasRef.current?.getBoundingClientRect();
      if (rect) setCamera(prev => {
        const t = created.transform;
        const dx = t.x * prev.scale + prev.x;
        const dy = t.y * prev.scale + prev.y;
        const x = Math.max(74, Math.min(dx, rect.width - t.width * prev.scale - 20));
        const y = Math.max(76, Math.min(dy, rect.height - t.height * prev.scale - 60));
        return x === dx && y === dy ? prev : { ...prev, x: prev.x + x - dx, y: prev.y + y - dy };
      });
    } finally { insertingTopic.current = false; }
  };

  const commitInlineEdit = useCallback(async () => {
    if (!editingId || insertingTopic.current) return;
    const el = elementsById.get(editingId);
    if (textTarget && (textDraft.conflicted || isLocked(textTarget))) return;
    setEditingId(null);
    if (!el) return;
    const field = el.typeId === "whiteboard.frame" ? "title" : "text";
    const currentVal = strAttr(el, field, "");
    if (editDraft === currentVal) {
      if (textTarget) textDraft.clearIf(editDraft);
      return;
    }
    const accepted = await submitCommands([
      {
        typeId: "whiteboard.updateElement",
        payload: { type: "updateElement", elementId: el.id, attrs: { ...el.attrs, [field]: editDraft } },
      },
    ]);
    if (accepted && textTarget) textDraft.clearIf(editDraft);
  }, [editDraft, editingId, elementsById, submitCommands, textTarget, textDraft.conflicted, textDraft.clearIf]);

  const updateTableCell = useCallback(
    (el: SceneElement, row: number, col: number, value: string) => {
      const cells = Array.isArray(el.attrs.cells)
        ? (el.attrs.cells as string[][]).map((r) => [...r])
        : [["", ""]];
      while (cells.length <= row) cells.push([]);
      cells[row]![col] = value;
      void submitCommands([
        {
          typeId: "whiteboard.updateElement",
          payload: { type: "updateElement", elementId: el.id, attrs: { ...el.attrs, cells } },
        },
      ]);
    },
    [submitCommands],
  );

  // ---- Selection Mutations (Patch, Reorder, Align, Distribute, Duplicate, Delete, Lock) ----
  const patchSelectedAttrs = useCallback(
    (patch: Record<string, unknown>) => {
      if (selectedElements.length === 0 || !can("whiteboard.updateElement")) return;
      const toggleLock = typeof patch.locked === "boolean" && Object.keys(patch).length === 1;
      const cmds: SemanticCommandInput[] = selectedElements
        .filter((el) => !isLocked(el) || toggleLock)
        .map((el) => ({
          typeId: "whiteboard.updateElement",
          payload: { type: "updateElement", elementId: el.id, attrs: { ...el.attrs, ...patch } },
        }));
      void submitCommands(cmds);
    },
    [can, selectedElements, submitCommands],
  );

  const toggleLockSelected = useCallback(() => {
    if (selectedElements.length === 0) return;
    const nextLocked = !selectedElements.every(isLocked);
    patchSelectedAttrs({ locked: nextLocked });
    setNotice(nextLocked ? "已锁定选中对象" : "已解除锁定");
  }, [patchSelectedAttrs, selectedElements]);

  const reorderFrame = (frame: SceneElement, targetIndex: number) => {
    const target = frames[targetIndex];
    if (!target || target === frame || isLocked(frame) || !can("whiteboard.reorderElement")) return;
    const index = elements.findIndex(item => item.id === target.id);
    void submitCommands([{ typeId: "whiteboard.reorderElement", payload: { type: "reorderElement", elementId: frame.id, index } }]);
  };

  const reorderSelected = (dir: LayerDirection) => {
    const index = reorderTargets[dir];
    if (index === undefined) return;
    const elementId = selectedElements[0].id;
    void submitCommands([{ typeId: "whiteboard.reorderElement", payload: { type: "reorderElement", elementId, index } }]);
  };

  const duplicateElements = useCallback(
    async (sourceList: readonly SceneElement[], offset = 28) => {
      if (!model || sourceList.length === 0 || !can("whiteboard.addElement")) return;
      const idMap = new Map<string, string>();
      sourceList.forEach((el, idx) => {
        idMap.set(el.id, crypto.randomUUID?.() ?? `dup-${Date.now()}-${idx}`);
      });
      const cmds: SemanticCommandInput[] = [];
      const newIds: string[] = [];
      const copiedParents = topicParents(sourceList);
      const { dx, dy } = duplicateOffset(sourceList, model.elements, offset);
      const copies: SceneElement[] = [];
      const copyingFrame = sourceList.some(item => item.typeId === "whiteboard.frame");
      sourceList.forEach((src, idx) => {
        const cloned: SceneElement = { ...src, attrs: translatedAttrs(src, dx, dy) };
        cloned.id = idMap.get(src.id)!;
        cloned.children = isWhiteboardTopic(src) ? src.children.map(id => idMap.get(id)!) : [];
        cloned.transform = { ...src.transform, x: src.transform.x + dx, y: src.transform.y + dy };
        if (typeof cloned.attrs.fromElementId === "string" && idMap.has(cloned.attrs.fromElementId)) {
          cloned.attrs.fromElementId = idMap.get(cloned.attrs.fromElementId)!;
        }
        if (typeof cloned.attrs.toElementId === "string" && idMap.has(cloned.attrs.toElementId)) {
          cloned.attrs.toElementId = idMap.get(cloned.attrs.toElementId)!;
        }
        if (src.typeId === "whiteboard.sticky" && viewer) cloned.attrs.author = viewer.userId;
        cloned.attrs.locked = false;
        copies.push(cloned);
        if (copyingFrame ? src.typeId === "whiteboard.frame" : !copiedParents.has(src.id)) newIds.push(cloned.id);
        cmds.push({
          typeId: "whiteboard.addElement",
          payload: { type: "addElement", element: cloned, index: model.elements.length + idx },
        });
      });
      if (await submitCommands(cmds)) {
        setSelectedIds(newIds);
        if (copyingFrame) fitBoundsToViewport(computeElementsBounds(copies)!, 104);
      }
    },
    [can, model, submitCommands, viewer, fitBoundsToViewport],
  );

  const deleteElementsById = useCallback(
    async (ids: readonly string[]) => {
      if (!can("whiteboard.deleteElement")) return;
      const tree = withBranches(ids.map(eid => elementsById.get(eid)).filter((el): el is SceneElement => !!el), elementsById);
      if (tree.some(el => isWhiteboardTopic(el) && (isLocked(el) || parents.get(el.id)?.attrs.locked))) {
        setNotice("请先解锁脑图分支中的节点及其父节点");
        return;
      }
      const targets = branchRoots(tree).filter(el => !isLocked(el));
      if (targets.length === 0) return;
      const cmds: SemanticCommandInput[] = targets.map((el) => ({
        typeId: "whiteboard.deleteElement",
        payload: { type: "deleteElement", elementId: el.id },
      }));
      if (await submitCommands(cmds)) {
        const removed = new Set(tree.filter(el => !isLocked(el)).map(t => t.id));
        setSelectedIds((prev) => prev.filter((sid) => !removed.has(sid)));
        if (editingId && removed.has(editingId)) setEditingId(null);
      }
    },
    [can, editingId, elementsById, parents, submitCommands],
  );

  const copyObjects = (cut: boolean) => {
    setClipboardElements(transferItems);
    if (cut) void deleteElementsById(transferItems.map(el => el.id));
    else setNotice(`已复制 ${transferItems.length} 个对象`);
  };

  const transfersBlocked = !model || !!cardDialog || frameDialog || sharing || templatesModal.open || shortcutsOpen || infoOpen || historyOpen ||
    presentFrameId !== null || !!editingId || !!state.conflicts;
  const copyFromMenu = useWhiteboardClipboard({
    blocked: transfersBlocked, cutBlocked: branchLocked || cutBlocked, selected: transferItems, copied: clipboardElements,
    copy: copyObjects, paste: () => void duplicateElements(clipboardElements, 32), insertImages: insertFiles,
  });

  const alignSelectedMulti = useCallback(
    (axis: "left" | "centerH" | "right" | "top" | "centerV" | "bottom") => {
      const unlocked = [...groups.keys()];
      if (unlocked.length < 2) return;
      const minX = Math.min(...unlocked.map((e) => e.transform.x));
      const maxX = Math.max(...unlocked.map((e) => e.transform.x + e.transform.width));
      const minY = Math.min(...unlocked.map((e) => e.transform.y));
      const maxY = Math.max(...unlocked.map((e) => e.transform.y + e.transform.height));
      const midX = (minX + maxX) / 2;
      const midY = (minY + maxY) / 2;
      const cmds: SemanticCommandInput[] = unlocked.flatMap((el) => {
        const t = { ...el.transform };
        if (axis === "left") t.x = minX;
        else if (axis === "right") t.x = maxX - t.width;
        else if (axis === "centerH") t.x = midX - t.width / 2;
        else if (axis === "top") t.y = minY;
        else if (axis === "bottom") t.y = maxY - t.height;
        else if (axis === "centerV") t.y = midY - t.height / 2;
        return translateGroup(groups.get(el)!, t.x - el.transform.x, t.y - el.transform.y);
      });
      void submitCommands(cmds);
    },
    [groups, submitCommands],
  );

  const distributeSelectedMulti = useCallback(
    (axis: "horizontal" | "vertical") => {
      const unlocked = [...groups.keys()];
      if (unlocked.length < 3) return;
      const sorted = [...unlocked].sort((a, b) =>
        axis === "horizontal" ? a.transform.x - b.transform.x : a.transform.y - b.transform.y,
      );
      const first = sorted[0]!;
      const last = sorted[sorted.length - 1]!;
      const totalSpan =
        axis === "horizontal"
          ? last.transform.x + last.transform.width - first.transform.x
          : last.transform.y + last.transform.height - first.transform.y;
      const totalSize = sorted.reduce(
        (sum, el) => sum + (axis === "horizontal" ? el.transform.width : el.transform.height),
        0,
      );
      const gap = (totalSpan - totalSize) / (sorted.length - 1);
      let cursor = axis === "horizontal" ? first.transform.x : first.transform.y;
      const cmds: SemanticCommandInput[] = sorted.flatMap((el) => {
        const t = { ...el.transform };
        if (axis === "horizontal") {
          t.x = Math.round(cursor);
          cursor += t.width + gap;
        } else {
          t.y = Math.round(cursor);
          cursor += t.height + gap;
        }
        return translateGroup(groups.get(el)!, t.x - el.transform.x, t.y - el.transform.y);
      });
      void submitCommands(cmds);
    },
    [groups, submitCommands],
  );

  const swapConnectorEnds = useCallback(() => {
    if (selectedElements.length !== 1) return;
    const el = selectedElements[0]!;
    if (el.typeId !== "whiteboard.connector" || isLocked(el)) return;
    patchSelectedAttrs({
      fromElementId: el.attrs.toElementId ?? null,
      toElementId: el.attrs.fromElementId ?? null,
      x1: el.attrs.x2,
      y1: el.attrs.y2,
      x2: el.attrs.x1,
      y2: el.attrs.y1,
    });
  }, [patchSelectedAttrs, selectedElements]);

  // ---- Templates & Mermaid Import ----
  const handleInsertTemplate = useCallback(
    (templateId: WhiteboardTemplateDescriptor["id"]) => {
      if (!model) return;
      const existingBounds = computeElementsBounds(model.elements);
      const center = viewportCenterWorld();
      const originX = existingBounds ? Math.round(existingBounds.maxX + 80) : Math.round(center.x - 420);
      const originY = existingBounds ? Math.round(existingBounds.minY) : Math.round(center.y - 240);
      const { commands, createdIds } = buildWhiteboardTemplateCommands(
        templateId,
        model.elements.length,
        originX,
        originY,
      );
      void submitCommands(commands).then((ok) => {
        if (ok) {
          const first = createdIds[0];
          setSelectedIds(createdIds.slice(0, 1));
          if (templateId === "mindmap-branch" && first) {
            const rect = canvasRef.current?.getBoundingClientRect();
            if (rect && (existingBounds || rect.width < 920)) {
              fitBoundsToViewport({ minX: originX, minY: originY, width: 760, height: 440 }, 84);
            }
          }
          setTool("select");
          setNotice("已将模板内容块插入画布");
        }
      });
    },
    [model, submitCommands, viewportCenterWorld, fitBoundsToViewport],
  );

  const handleImportMermaid = useCallback(
    async (source: string) => {
      if (!model) throw new Error("白板尚未加载");
      const existingBounds = computeElementsBounds(model.elements);
      const center = viewportCenterWorld();
      const originX = existingBounds ? Math.round(existingBounds.maxX + 80) : Math.round(center.x - 320);
      const originY = existingBounds ? Math.round(existingBounds.minY) : Math.round(center.y - 160);
      const { commands, nodeCount, edgeCount } = parseMermaidToWhiteboardCommands(
        source,
        model.elements.length,
        originX,
        originY,
      );
      if (!await submitCommands(commands)) throw new Error("白板未能保存，已保留 Mermaid 代码");
      setTool("select");
      setNotice(`已从 Mermaid 生成 ${nodeCount} 个节点与 ${edgeCount} 条连线`);
    },
    [model, submitCommands, viewportCenterWorld],
  );

  // ---- Topbar File Operations ----
  const toggleStar = async () => {
    if (role !== "owner" || starBusy) return;
    starChanged.current = true;
    setStarBusy(true);
    try {
      const saved = await api.patch(id, { starred: !starred });
      setStarred(saved.starred);
    } catch {
      setNotice("收藏状态未保存，请重试");
    } finally {
      setStarBusy(false);
    }
  };

  const createNewWhiteboard = useCallback(async () => {
    try {
      const created = await api.create("whiteboard", "未命名白板");
      if (onOpenArtifact) onOpenArtifact(created.id, created.title, "whiteboard");
      else window.location.assign(`/?doc=${encodeURIComponent(created.id)}`);
    } catch (reason) {
      setNotice(`新建白板失败：${reason instanceof Error ? reason.message : String(reason)}`);
    }
  }, [onOpenArtifact]);

  const copyRevision = useRevisionCopy(id, "whiteboard", onOpenArtifact);
  const duplicateWhiteboard = useCallback(async () => {
    try {
      await copyRevision(await syncedRevision(session));
    } catch (reason) {
      setNotice(`生成副本失败：${reason instanceof Error ? reason.message : String(reason)}`);
    }
  }, [copyRevision, session]);

  const triggerExport = useCallback(
    async (format: "svg" | "html" | "json" | "png" | "pdf", frameId?: string) => {
      if (uploading) { setNotice("文件仍在上传，请稍后再导出"); return; }
      try {
        await session.retry();
        const current = session.readState();
        if (!current.committedSnapshot || current.pendingCount || current.saving || current.offline || current.conflicts ||
            current.committedSnapshot.artifact.revision !== current.snapshot?.artifact.revision) {
          setNotice("白板更改尚未同步，请同步后再导出");
          return;
        }
        const url = api.exportWhiteboard(id, format === "png" ? "svg" : format);
        const pageUrl = url + "?version=" + current.committedSnapshot.artifact.revision + (frameId ? "&pageId=" + encodeURIComponent(frameId) : "");
        if (format === "png") {
          if (frameId) {
            const { payload, revision } = current.committedSnapshot.artifact;
            const frame = payload.kind === "whiteboard" && payload.data.elements.find(el => el.id === frameId && el.typeId === "whiteboard.frame");
            if (!frame) { setNotice("该分区已不存在"); return; }
            const name = strAttr(frame, "title").trim() || "分区";
            const ok = diagramFrame(frame)?.kind==="page" ? await exportWhiteboardSvgToPng(pageUrl,name)
              : await exportWhiteboardSvgToPng(url + "?version=" + revision, name, frame.transform);
            setNotice(ok ? "已生成分区图片" : "生成分区图片失败，请检查分区尺寸和图片资源");
            return;
          }
          const ok = await exportWhiteboardSvgToPng(url, docTitle || "whiteboard");
          setNotice(ok ? "已导出高清 PNG 图片" : "导出 PNG 失败，请检查图片资源");
          return;
        }
        const response = await authFetch(frameId || format==="pdf" ? pageUrl : url);
        if (!response.ok) throw new Error((await response.json().catch(() => null))?.error || "读取白板失败");
        const a = document.createElement("a");
        const href = URL.createObjectURL(await response.blob());
        a.href = href;
        a.download = `${docTitle || "whiteboard"}.${format === "json" ? "whiteboard.json" : format}`;
        startFileDownload(a);
        window.setTimeout(() => URL.revokeObjectURL(href), 2000);
        setNotice(`已导出 ${format.toUpperCase()} 文件`);
      } catch (error) {
        setNotice(`导出失败：${error instanceof Error ? error.message : String(error)}`);
      }
    },
    [docTitle, id, session, uploading],
  );

  const showHistory = useCallback((nameCurrent: boolean) => {
    setNameRequest(n => nameCurrent ? n + 1 : 0);
    setFramesDrawerOpen(false);
    setHistoryOpen(true);
  }, []);
  const openHistoryDrawer = useCallback(() => showHistory(false), [showHistory]);

  const restoreHistoryVersion = useCallback(
    async (version: number) => {
      setHistoryBusy(true);
      try {
        await api.restoreSnapshot(id, version, revision);
        await session.refresh();
        setNotice(`已恢复到版本 #${version}`);
      } catch (reason) {
        setNotice(`恢复版本失败：${reason instanceof Error ? reason.message : String(reason)}`);
      } finally {
        setHistoryBusy(false);
      }
    },
    [id, revision, session],
  );

  const startFramePresentation = useCallback(
    (startIndex = 0) => {
      if (frames.length === 0) {
        setFramesDrawerOpen(true);
        setNotice("请先创建至少一个分区（快捷键 F）以开启分区演示");
        return;
      }
      const target = frames[startIndex] ?? frames[0]!;
      setEditingId(null);
      setCtxMenu(null);
      setSpacePressed(false);
      setPresentFrameId(target.id);
    },
    [frames],
  );

  // ---- Canvas Pointer Interactions ----
  const findElementAtWorld = useCallback(
    (wx: number, wy: number): SceneElement | null => {
      for (let i = elements.length - 1; i >= 0; i -= 1) {
        const el = elements[i]!;
        if (el.typeId === "whiteboard.connector" || el.typeId === "whiteboard.frame") continue;
        if (
          wx >= el.transform.x &&
          wx <= el.transform.x + el.transform.width &&
          wy >= el.transform.y &&
          wy <= el.transform.y + el.transform.height
        ) {
          return el;
        }
      }
      return null;
    },
    [elements],
  );

  const startComment = () => {
    if (!viewer?.canComment) {
      reviews.show({ kind: "list" });
      return;
    }
    cancelGesture();
    reviews.show(null);
    setSelectedIds([]);
    setTool("comment");
    setNotice("单击画布放置评论");
  };

  // Sample the visible SVG hit paths in screen space, including the gaps
  // between pointer events. The snapshot decides what can actually be erased.
  const collectStrokes = (gesture: EraseGesture, event: ReactPointerEvent<HTMLDivElement>) => {
    const start = gesture.last ?? { x: event.clientX, y: event.clientY };
    const dx = event.clientX - start.x, dy = event.clientY - start.y;
    const stride = Math.max(1, Math.min(6, 6 * camera.scale));
    const steps = Math.max(1, Math.min(4096, Math.ceil(Math.hypot(dx, dy) / stride)));
    const count = gesture.hits.size;
    for (let i = 1; i <= steps; i++) {
      const hit = document.elementFromPoint(start.x + dx * i / steps, start.y + dy * i / steps);
      const path = hit?.closest(".wb-path-group[data-element-id]");
      if (!path || !event.currentTarget.contains(path)) continue;
      const element = elementsById.get(path.getAttribute("data-element-id")!);
      if (element?.typeId === "whiteboard.path" && !isLocked(element)) gesture.hits.add(element.id);
    }
    gesture.last = { x: event.clientX, y: event.clientY };
    if (gesture.hits.size !== count) setErasePreview(new Set(gesture.hits));
  };

  const handleCanvasPointerDown = (event: ReactPointerEvent<HTMLDivElement>) => {
    suppressCtxMenuRef.current = false;
    if (event.button === 2 && gestureRef.current?.kind === "shape") {
      event.preventDefault();
      suppressCtxMenuRef.current = true;
      cancelGesture();
      return;
    }
    setCtxMenu(null);
    if (editingId) void commitInlineEdit();
    const isMiddle = event.button === 1;
    if (isMiddle || tool === "hand" || spacePressed) {
      event.preventDefault();
      event.currentTarget.setPointerCapture(event.pointerId);
      gestureRef.current = {
        kind: "pan",
        pointerId: event.pointerId,
        startClientX: event.clientX,
        startClientY: event.clientY,
        startCamera: { ...camera },
      };
      return;
    }
    if (event.button !== 0) return;

    const world = screenToWorld(event.clientX, event.clientY);

    if (tool === "topic") {
      event.preventDefault();
      void insertTopic({ type: "root", x: Math.round(world.x), y: Math.round(world.y) });
      return;
    }

    if (tool === "eraser") {
      if (gestureRef.current || !event.isPrimary || !can("whiteboard.deleteElement")) return;
      event.preventDefault();
      event.currentTarget.setPointerCapture(event.pointerId);
      setSelectedIds([]);
      const erase: EraseGesture = { kind: "erase", pointerId: event.pointerId, hits: new Set() };
      gestureRef.current = erase;
      collectStrokes(erase, event);
      return;
    }

    if (tool === "pen") {
      event.currentTarget.setPointerCapture(event.pointerId);
      const strokeOpacity = penMode === "highlighter" ? 0.38 : 1;
      const width = penMode === "highlighter" ? Math.max(14, penWidth * 3) : penWidth;
      gestureRef.current = { kind: "draw", pointerId: event.pointerId, points: [world] };
      setDraftPath({ points: [world], stroke: penColor, strokeWidth: width, opacity: strokeOpacity });
      return;
    }

    if (tool === "connector") {
      event.currentTarget.setPointerCapture(event.pointerId);
      const hit = findElementAtWorld(world.x, world.y);
      const sx = hit ? hit.transform.x + hit.transform.width / 2 : world.x;
      const sy = hit ? hit.transform.y + hit.transform.height / 2 : world.y;
      gestureRef.current = { kind: "connect", pointerId: event.pointerId, fromElementId: hit?.id ?? null, x1: sx, y1: sy, x2: world.x, y2: world.y };
      setDraftConnector({ x1: sx, y1: sy, x2: world.x, y2: world.y, routing: activeConnectorRouting, stroke: "#4e5969" });
      return;
    }

    if (tool === "sticky") {
      event.preventDefault();
      void addElementAt("whiteboard.sticky", 200, 170, { text: "", fill: activeStickyColor, color: "#1d2129", fontSize: 15 }, world, true);
      setTool("select");
      return;
    }

    if (tool === "text") {
      event.preventDefault();
      void addElementAt("whiteboard.text", 240, 64, { text: "", fontSize: 18, color: "#1d2129", align: "left" }, world, true);
      setTool("select");
      return;
    }

    if (tool === "shape") {
      if (shapeMenuOpen || gestureRef.current || !event.isPrimary || !can("whiteboard.addElement")) return;
      event.preventDefault();
      event.currentTarget.setPointerCapture(event.pointerId);
      const preset = SHAPE_PRESETS.find(p => p.kind === activeShape) ?? SHAPE_PRESETS[0]!;
      gestureRef.current = { kind: "shape", pointerId: event.pointerId, start: world, current: world, preset };
      return;
    }

    if (tool === "frame" || tool === "customFrame") {
      event.preventDefault();
      void addElementAt(
        "whiteboard.frame",
        tool === "customFrame" ? frameSize.width : 880,
        tool === "customFrame" ? frameSize.height : 560,
        { title: `分区 ${frames.length + 1}`, fill: "#ffffff", stroke: "#cbd5e1" },
        world,
        false,
      );
      setTool("select");
      return;
    }

    if (tool === "comment") {
      event.preventDefault();
      reviews.show(viewer?.canComment ? { kind: "new", point: world } : { kind: "list" });
      setNotice("");
      setTool("select");
      return;
    }

    if (tool === "select") {
      if (!event.shiftKey) setSelectedIds([]);
      event.currentTarget.setPointerCapture(event.pointerId);
      gestureRef.current = { kind: "marquee", pointerId: event.pointerId, startWorldX: world.x, startWorldY: world.y };
      setMarquee({ x: world.x, y: world.y, width: 0, height: 0 });
    }
  };

  const handleElementPointerDown = (event: ReactPointerEvent<HTMLDivElement>, el: SceneElement) => {
    setCtxMenu(null);
    if (event.button === 1 || tool === "hand" || spacePressed) return; // Let canvas pan handle it
    if (event.target instanceof HTMLElement && event.target.closest("textarea, input, button")) {
      event.stopPropagation();
      return;
    }

    if (tool === "connector") {
      if (el.typeId === "whiteboard.frame" || event.button !== 0) return;
      event.stopPropagation();
      canvasRef.current?.setPointerCapture(event.pointerId);
      const sx = el.transform.x + el.transform.width / 2;
      const sy = el.transform.y + el.transform.height / 2;
      gestureRef.current = { kind: "connect", pointerId: event.pointerId, fromElementId: el.id, x1: sx, y1: sy, x2: sx, y2: sy };
      setDraftConnector({ x1: sx, y1: sy, x2: sx, y2: sy, routing: activeConnectorRouting, stroke: "#4e5969" });
      return;
    }

    if (tool !== "select") return;
    event.stopPropagation();
    if (event.button !== 0) return;

    // Double-click directly opens inline editing without capturing pointer into a move gesture
    if (event.detail >= 2) {
      setSelectedIds([el.id]);
      if (
        isWhiteboardTopic(el) ||
        el.typeId === "whiteboard.sticky" ||
        el.typeId === "whiteboard.shape" ||
        el.typeId === "whiteboard.text" ||
        el.typeId === "whiteboard.comment" ||
        el.typeId === "whiteboard.frame"
      ) {
        startEditingElement(el);
      }
      return;
    }

    let nextSelected: string[];
    if (event.shiftKey) {
      nextSelected = selectedIdSet.has(el.id) ? selectedIds.filter((s) => s !== el.id) : [...selectedIds, el.id];
    } else if (selectedIdSet.has(el.id)) {
      nextSelected = selectedIds;
    } else {
      nextSelected = [el.id];
    }
    setSelectedIds(nextSelected);

    if (isLocked(el) || !can("whiteboard.updateElement")) return;
    const origins = new Map<string, Transform>();
    const moving = frameSelection(nextSelected.map(id => elementsById.get(id)).filter((el): el is SceneElement => !!el), elementsById, parents);
    if (movementBlocked(moving)) {
      if (moving.some(item => item.typeId === "whiteboard.frame")) setNotice("分区内有锁定对象，解锁后可整体移动或剪切");
      return;
    }
    for (const target of moving) {
      if (!isLocked(target)) origins.set(target.id, { ...target.transform });
    }
    if (origins.size === 0) return;
    // Defer setPointerCapture until the pointer moves >= 3px so native clicks
    // and double-clicks always land directly on the child element.
    gestureRef.current = {
      kind: "move",
      pointerId: event.pointerId,
      startClientX: event.clientX,
      startClientY: event.clientY,
      origins,
      captured: false,
    };
  };

  const handleResizePointerDown = (event: ReactPointerEvent<HTMLButtonElement>, el: SceneElement, handle: ResizeHandle) => {
    event.stopPropagation();
    if (event.button !== 0 || isLocked(el) || !can("whiteboard.updateElement")) return;
    canvasRef.current?.setPointerCapture(event.pointerId);
    gestureRef.current = {
      kind: "resize",
      pointerId: event.pointerId,
      elementId: el.id,
      handle,
      startClientX: event.clientX,
      startClientY: event.clientY,
      origin: { ...el.transform },
    };
  };

  const handleCanvasPointerMove = (event: ReactPointerEvent<HTMLDivElement>) => {
    const g = gestureRef.current;
    if (!g && tool === "customFrame") {
      setFramePoint(screenToWorld(event.clientX, event.clientY));
      return;
    }
    if (!g || g.pointerId !== event.pointerId) return;

    if (g.kind === "erase") {
      collectStrokes(g, event);
      return;
    }
    if (g.kind === "shape") {
      if (event.button === 2 || (event.buttons & 2) !== 0) {
        suppressCtxMenuRef.current = true;
        cancelGesture();
        return;
      }
      g.current = screenToWorld(event.clientX, event.clientY);
      setPlacement(drawPlacement(g.preset, g.start, g.current, camera.scale, event.shiftKey));
      return;
    }

    if (g.kind === "pan") {
      setCamera({
        ...g.startCamera,
        x: g.startCamera.x + (event.clientX - g.startClientX),
        y: g.startCamera.y + (event.clientY - g.startClientY),
      });
      return;
    }

    if (g.kind === "move") {
      if (!g.captured) {
        if (Math.hypot(event.clientX - g.startClientX, event.clientY - g.startClientY) < 3) {
          return;
        }
        g.captured = true;
        try {
          canvasRef.current?.setPointerCapture(event.pointerId);
        } catch {
          // Ignore if pointer already released.
        }
      }
      let dx = (event.clientX - g.startClientX) / camera.scale;
      let dy = (event.clientY - g.startClientY) / camera.scale;
      const guides: { x?: number; y?: number } = {};
      if (g.origins.size === 1) {
        const [[movedId, orig]] = [...g.origins.entries()];
        const rawX = orig.x + dx;
        const rawY = orig.y + dy;
        const threshold = 6 / camera.scale;
        for (const other of elements) {
          if (other.id === movedId || other.typeId === "whiteboard.connector") continue;
          if (Math.abs(rawX - other.transform.x) < threshold) {
            dx = other.transform.x - orig.x;
            guides.x = other.transform.x;
          } else if (Math.abs(rawX + orig.width / 2 - (other.transform.x + other.transform.width / 2)) < threshold) {
            const center = other.transform.x + other.transform.width / 2;
            dx = center - orig.width / 2 - orig.x;
            guides.x = center;
          }
          if (Math.abs(rawY - other.transform.y) < threshold) {
            dy = other.transform.y - orig.y;
            guides.y = other.transform.y;
          } else if (Math.abs(rawY + orig.height / 2 - (other.transform.y + other.transform.height / 2)) < threshold) {
            const center = other.transform.y + other.transform.height / 2;
            dy = center - orig.height / 2 - orig.y;
            guides.y = center;
          }
        }
      }
      setSnapGuides(guides);
      const next = new Map<string, Transform>();
      for (const [eid, orig] of g.origins.entries()) {
        next.set(eid, { ...orig, x: orig.x + Math.round(dx), y: orig.y + Math.round(dy) });
      }
      setPreviewMap(next);
      return;
    }

    if (g.kind === "resize") {
      const dx = (event.clientX - g.startClientX) / camera.scale;
      const dy = (event.clientY - g.startClientY) / camera.scale;
      const preview = resizeElement(g.origin, g.handle, dx, dy, event.shiftKey);
      setPreviewMap(new Map([[g.elementId, preview]]));
      return;
    }

    if (g.kind === "marquee") {
      const world = screenToWorld(event.clientX, event.clientY);
      const x = Math.min(g.startWorldX, world.x);
      const y = Math.min(g.startWorldY, world.y);
      const width = Math.abs(world.x - g.startWorldX);
      const height = Math.abs(world.y - g.startWorldY);
      setMarquee({ x, y, width, height });
      return;
    }

    if (g.kind === "draw") {
      const world = screenToWorld(event.clientX, event.clientY);
      const prev = g.points[g.points.length - 1];
      if (!prev || Math.hypot(world.x - prev.x, world.y - prev.y) >= 2.5) {
        g.points.push(world);
        setDraftPath((cur) => (cur ? { ...cur, points: [...g.points] } : null));
      }
      return;
    }

    if (g.kind === "connect") {
      const world = screenToWorld(event.clientX, event.clientY);
      g.x2 = world.x;
      g.y2 = world.y;
      setDraftConnector((cur) => (cur ? { ...cur, x2: world.x, y2: world.y } : null));
    }
  };

  const cancelGesture = () => {
    const gesture = gestureRef.current;
    if (!gesture) return;
    gestureRef.current = null;
    if (canvasRef.current?.hasPointerCapture(gesture.pointerId)) canvasRef.current.releasePointerCapture(gesture.pointerId);
    setPreviewMap(new Map());
    setSnapGuides({});
    setMarquee(null);
    setPlacement(null);
    setDraftPath(null);
    setErasePreview(undefined);
    setDraftConnector(null);
  };

  const switchTool = (nextTool: WhiteboardTool) => {
    cancelGesture();
    setTool(nextTool);
  };

  const enterShapeTool = (kind?: WhiteboardShapeKind) => {
    suppressCtxMenuRef.current = false;
    cancelGesture();
    if (editingId) void commitInlineEdit();
    setCtxMenu(null);
    setShapeMenuOpen(false);
    setSelectedIds([]);
    if (kind) setActiveShape(kind);
    setTool("shape");
    studioRef.current?.focus({ preventScroll: true });
  };

  const handleCanvasPointerUp = (event: ReactPointerEvent<HTMLDivElement>) => {
    const g = gestureRef.current;
    if (!g || g.pointerId !== event.pointerId) return;
    gestureRef.current = null;
    if (event.currentTarget.hasPointerCapture(event.pointerId)) {
      event.currentTarget.releasePointerCapture(event.pointerId);
    }

    if (g.kind === "erase") {
      collectStrokes(g, event);
      setErasePreview(undefined);
      const ids = [...g.hits].filter(id => elementsById.get(id)?.typeId === "whiteboard.path");
      if (ids.length) void deleteElementsById(ids);
      return;
    }
    if (g.kind === "shape") {
      const bounds = drawPlacement(g.preset, g.start, screenToWorld(event.clientX, event.clientY), camera.scale, event.shiftKey);
      const item = { preset: g.preset };
      placeItem(item, bounds ?? defaultPlacement(item, g.start), !bounds);
      return;
    }

    if (g.kind === "move") {
      const updates = new Map(previewMap);
      setPreviewMap(new Map());
      setSnapGuides({});
      if (updates.size === 0) return;
      const cmds: SemanticCommandInput[] = [];
      for (const [eid, nextTransform] of updates.entries()) {
        const orig = g.origins.get(eid);
        if (orig && (orig.x !== nextTransform.x || orig.y !== nextTransform.y)) {
          const el = elementsById.get(eid);
          if (!el || isLocked(el)) return;
          cmds.push(moveCommand(el, nextTransform));
        }
      }
      if (cmds.length > 0) void submitCommands(cmds);
      return;
    }

    if (g.kind === "resize") {
      setPreviewMap(new Map());
      const dx = (event.clientX - g.startClientX) / camera.scale;
      const dy = (event.clientY - g.startClientY) / camera.scale;
      if (!dx && !dy) return;
      const nextTransform = resizeElement(g.origin, g.handle, dx, dy, event.shiftKey);
      if (nextTransform.width !== g.origin.width || nextTransform.height !== g.origin.height) {
        void submitCommands([
          { typeId: "whiteboard.updateElement", payload: { type: "updateElement", elementId: g.elementId, transform: nextTransform } },
        ]);
      }
      return;
    }

    if (g.kind === "marquee") {
      const box = marquee;
      setMarquee(null);
      if (!box || (box.width < 6 && box.height < 6)) return;
      const hits = elements
        .filter((el) => {
          if (el.typeId === "whiteboard.frame") return false;
          const x0 = el.transform.x;
          const y0 = el.transform.y;
          const x1 = x0 + Math.max(20, el.transform.width);
          const y1 = y0 + Math.max(20, el.transform.height);
          return x1 >= box.x && x0 <= box.x + box.width && y1 >= box.y && y0 <= box.y + box.height;
        })
        .map((el) => el.id);
      setSelectedIds(hits);
      return;
    }

    if (g.kind === "draw") {
      const pts = g.points;
      const style = draftPath;
      setDraftPath(null);
      if (!model || !style || pts.length < 2) return;
      const xs = pts.map((p) => p.x);
      const ys = pts.map((p) => p.y);
      const minX = Math.min(...xs);
      const minY = Math.min(...ys);
      const maxX = Math.max(...xs);
      const maxY = Math.max(...ys);
      const localPoints = pts.map((p) => ({ x: Math.round((p.x - minX) * 10) / 10, y: Math.round((p.y - minY) * 10) / 10 }));
      const element: SceneElement = {
        id: crypto.randomUUID?.() ?? `path-${Date.now()}`,
        typeId: "whiteboard.path",
        transform: { x: Math.round(minX), y: Math.round(minY), width: Math.max(12, Math.round(maxX - minX)), height: Math.max(12, Math.round(maxY - minY)), rotation: 0 },
        attrs: { points: localPoints, stroke: style.stroke, strokeWidth: style.strokeWidth, opacity: style.opacity, tool: penMode },
        children: [],
      };
      void submitCommands([{ typeId: "whiteboard.addElement", payload: { type: "addElement", element, index: model.elements.length } }]);
      return;
    }

    if (g.kind === "connect") {
      setDraftConnector(null);
      if (!model) return;
      const dist = Math.hypot(g.x2 - g.x1, g.y2 - g.y1);
      if (dist < 14) return;
      const targetHit = findElementAtWorld(g.x2, g.y2);
      const toElementId = targetHit && targetHit.id !== g.fromElementId ? targetHit.id : null;
      const x1 = Math.round(g.x1);
      const y1 = Math.round(g.y1);
      const x2 = Math.round(targetHit ? targetHit.transform.x + targetHit.transform.width / 2 : g.x2);
      const y2 = Math.round(targetHit ? targetHit.transform.y + targetHit.transform.height / 2 : g.y2);
      const element: SceneElement = {
        id: crypto.randomUUID?.() ?? `conn-${Date.now()}`,
        typeId: "whiteboard.connector",
        transform: { x: Math.min(x1, x2), y: Math.min(y1, y2), width: Math.max(12, Math.abs(x2 - x1)), height: Math.max(12, Math.abs(y2 - y1)), rotation: 0 },
        attrs: {
          fromElementId: g.fromElementId,
          toElementId,
          x1,
          y1,
          x2,
          y2,
          routing: activeConnectorRouting,
          stroke: "#4e5969",
          strokeWidth: 2,
          strokeStyle: "solid",
          startArrow: "none",
          endArrow: "arrow",
          label: "",
        },
        children: [],
      };
      void submitCommands([{ typeId: "whiteboard.addElement", payload: { type: "addElement", element, index: model.elements.length } }]).then((ok) => {
        if (ok) {
          setSelectedIds([element.id]);
          setTool("select");
        }
      });
    }
  };

  const canvasVisible = Boolean(model && capabilitiesLoaded && presentFrameId === null);
  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvasVisible || !canvas) return;
    // React delegates wheel events passively. A non-passive canvas listener lets
    // trackpad pinch zoom the board without also zooming the browser page.
    const wheel = (event: WheelEvent) => {
      if (event.target instanceof Element && event.target.closest("textarea, input, select, [contenteditable=true], .wb-find-wrap")) return;
      event.preventDefault();
      const rect = canvas.getBoundingClientRect();
      const unit = event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? rect.height : 1;
      const dx = event.deltaX * unit, dy = event.deltaY * unit;
      if (event.ctrlKey || event.metaKey || wheelMode === "zoom") {
        if (!dy) return;
        const factor = Math.exp(-Math.max(-240, Math.min(240, dy)) / 1200);
        const x = event.clientX - rect.left, y = event.clientY - rect.top;
        setCamera(prev => zoomAt(prev, prev.scale * factor, x, y));
      } else {
        setCamera(prev => ({ ...prev, x: prev.x - dx, y: prev.y - dy }));
      }
    };
    canvas.addEventListener("wheel", wheel, { passive: false });
    return () => canvas.removeEventListener("wheel", wheel);
  }, [canvasVisible, wheelMode]);

  // ---- Keyboard Shortcuts ----
  const keyHandlerRef = useRef<(event: KeyboardEvent) => void>(() => {});
  const shiftPreviewRef = useRef<(shiftKey: boolean) => void>(() => {});
  shiftPreviewRef.current = (shiftKey: boolean) => {
    const g = gestureRef.current;
    if (g?.kind === "shape") {
      setPlacement(drawPlacement(g.preset, g.start, g.current, camera.scale, shiftKey));
    }
  };
  useEffect(() => {
    if (presentFrameId !== null) return;
    const down = (e: KeyboardEvent) => {
      if (e.code === "Space" && !(e.target instanceof HTMLElement && e.target.closest("input, textarea, select"))) {
        setSpacePressed(true);
      }
      if (e.key === "Shift" && !e.repeat) shiftPreviewRef.current(true);
      keyHandlerRef.current(e);
    };
    const up = (e: KeyboardEvent) => {
      if (e.code === "Space") setSpacePressed(false);
      if (e.key === "Shift") shiftPreviewRef.current(false);
    };
    window.addEventListener("keydown", down);
    window.addEventListener("keyup", up);
    return () => {
      window.removeEventListener("keydown", down);
      window.removeEventListener("keyup", up);
    };
  }, [presentFrameId]);

  keyHandlerRef.current = (event: KeyboardEvent) => {
    if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return;
    if (!model || model.elements[0]?.typeId==="whiteboard.pdf" || !capabilitiesLoaded || presentFrameId !== null || cardDialog || frameDialog) return;
    if (sharing) {
      if (event.key === "Escape") setSharing(false);
      return;
    }
    if (event.key === "Escape") {
      if (gestureRef.current) { event.preventDefault(); cancelGesture(); return; }
      if (templatesModal.open) { event.preventDefault(); setTemplatesModal((m) => ({ ...m, open: false })); return; }
      if (shortcutsOpen) { event.preventDefault(); setShortcutsOpen(false); return; }
      if (infoOpen) { event.preventDefault(); setInfoOpen(false); return; }
      if (reviews.view) { event.preventDefault(); reviews.show(null); return; }
      if (findOpen) { event.preventDefault(); setFindOpen(false); return; }
    }
    const target = event.target instanceof HTMLElement ? event.target : null;
    // Listbox options handle Enter themselves, including font download retries.
    if (target?.closest("input, textarea, select, a, [role=listbox]")) return;
    if (templatesModal.open || shortcutsOpen || infoOpen) return;

    const mod = event.metaKey || event.ctrlKey;
    const lower = event.key.toLowerCase();

    if (mod && lower === "k") {
      event.preventDefault();
      const active = selectedElements.length === 1 ? selectedElements[0] : undefined;
      const editing = active && isWhiteboardCard(active) && active.typeId === "whiteboard.link" && !isLocked(active) ? active : undefined;
      setCardDialog({ mode: "link", editing });
      return;
    }
    if (mod && lower === "s") {
      event.preventDefault();
      setNotice("白板内容已实时自动同步");
      return;
    }
    if (mod && event.key === "/") {
      event.preventDefault();
      setShortcutsOpen((v) => !v);
      return;
    }
    if (mod && lower === "f") {
      event.preventDefault();
      setFindOpen((v) => !v);
      return;
    }
    if (mod && (lower === "z" || lower === "y")) {
      event.preventDefault();
      const redo = lower === "y" || event.shiftKey;
      void session.submitHistory(redo ? "redo" : "undo");
      return;
    }
    if (mod && lower === "a") {
      event.preventDefault();
      setSelectedIds(elements.map((e) => e.id));
      return;
    }
    // Plain copy, cut and paste must reach the browser's ClipboardEvents.
    if (mod && event.altKey && ["c", "v"].includes(lower) && styleBlocked) { event.preventDefault(); return; }
    if (mod && event.altKey && lower === "c" && selectedElements.length === 1) {
      event.preventDefault();
      setCopiedStyle(copyableStyle(selectedElements[0]!));
      setNotice("已复制对象样式");
      return;
    }
    if (mod && event.altKey && lower === "v") {
      event.preventDefault();
      if (copiedStyle && !allLocked) {
        patchSelectedAttrs(copiedStyle);
        setNotice("已粘贴样式");
      }
      return;
    }
    if (mod && lower === "d" && selectedElements.length > 0) {
      event.preventDefault();
      void duplicateElements(transferItems, 28);
      return;
    }
    if (mod && event.shiftKey && lower === "l" && selectedElements.length > 0) {
      event.preventDefault();
      toggleLockSelected();
      return;
    }
    if (mod && event.key === "0") {
      event.preventDefault();
      zoomAroundPoint(1);
      return;
    }
    if (mod && (event.key === "=" || event.key === "+")) {
      event.preventDefault();
      zoomAroundPoint(camera.scale + 0.15);
      return;
    }
    if (mod && event.key === "-") {
      event.preventDefault();
      zoomAroundPoint(camera.scale - 0.15);
      return;
    }
    const topic = selectedElements.length === 1 ? selectedElements[0] : undefined;
    if (topic && isWhiteboardTopic(topic) && !event.shiftKey && !mod && !event.altKey &&
        !target?.closest("button, [role=dialog], [role=menu]") && ["Enter", "Tab", "F2"].includes(event.key)) {
      if (isLocked(topic)) return;
      event.preventDefault();
      if (event.repeat) return;
      if (event.key === "F2") startEditingElement(topic);
      else void insertTopic({ type: event.key === "Tab" ? "child" : "sibling", anchor: topic.id });
      return;
    }
    if ((event.key === "Enter" || event.key === "F2") && selectedElements.length === 1) {
      const targetEl = selectedElements[0]!;
      if (
        targetEl.typeId === "whiteboard.sticky" ||
        targetEl.typeId === "whiteboard.shape" ||
        targetEl.typeId === "whiteboard.text" ||
        targetEl.typeId === "whiteboard.comment" ||
        targetEl.typeId === "whiteboard.frame"
      ) {
        event.preventDefault();
        startEditingElement(targetEl);
        return;
      }
    }
    if ((event.key === "Delete" || event.key === "Backspace") && selectedIds.length > 0) {
      event.preventDefault();
      void deleteElementsById(selectedIds);
      return;
    }
    if (event.key === "Escape") {
      setSelectedIds([]);
      setTool("select");
      setCtxMenu(null);
      return;
    }

    // Arrow key nudge
    if (["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(event.key) && selectedElements.length > 0) {
      event.preventDefault();
      if (movementBlocked(transferItems)) {
        setNotice("选区内有锁定对象，解锁后可整体移动");
        return;
      }
      const step = event.shiftKey ? 16 : 4;
      const dx = event.key === "ArrowLeft" ? -step : event.key === "ArrowRight" ? step : 0;
      const dy = event.key === "ArrowUp" ? -step : event.key === "ArrowDown" ? step : 0;
      const cmds = transferItems.filter(el => !isLocked(el))
        .map(el => moveCommand(el, { ...el.transform, x: el.transform.x + dx, y: el.transform.y + dy }));
      void submitCommands(cmds);
      return;
    }

    // Single-letter Tencent Docs tool shortcuts
    if (!mod && !event.altKey) {
      if (lower === "v") switchTool("select");
      else if (lower === "h") switchTool("hand");
      else if (lower === "f") switchTool("frame");
      else if (lower === "t") switchTool("text");
      else if (lower === "n") switchTool("sticky");
      else if (lower === "s") enterShapeTool();
      else if (lower === "r") enterShapeTool("rectangle");
      else if (lower === "o") enterShapeTool("ellipse");
      else if (lower === "l") switchTool("connector");
      else if (lower === "p") switchTool("pen");
      else if (lower === "e") switchTool("eraser");
      else if (lower === "c") startComment();
      else if (lower === "i") imageInputRef.current?.click();
      else if (lower === "m") setTemplatesModal({ open: true, tab: "all" });
    }
  };

  const activeShapePreset = useMemo(
    () => SHAPE_PRESETS.find((p) => p.kind === activeShape) ?? SHAPE_PRESETS[0]!,
    [activeShape],
  );

  // Screen position for floating Context Property Bar above selection
  const propertyBarPos = useMemo(() => {
    if (selectedElements.length === 0 || presentFrameId !== null || tool === "eraser" || tool === "pen" || tool === "shape") return null;
    const rect = canvasRef.current?.getBoundingClientRect();
    let minX = Infinity;
    let maxX = -Infinity;
    let minY = Infinity;
    for (const el of selectedElements) {
      if (el.typeId === "whiteboard.connector") {
        const pts = resolveConnectorEndpoints(el, elementsById, previewMap);
        minX = Math.min(minX, pts.x1, pts.x2);
        maxX = Math.max(maxX, pts.x1, pts.x2);
        minY = Math.min(minY, pts.y1, pts.y2);
      } else {
        const t = previewMap.get(el.id) ?? el.transform;
        minX = Math.min(minX, t.x);
        maxX = Math.max(maxX, t.x + Math.max(40, t.width));
        minY = Math.min(minY, t.y);
      }
    }
    const screenCx = (rect?.left ?? 0) + camera.x + ((minX + maxX) / 2) * camera.scale;
    const objectTop = (rect?.top ?? 0) + camera.y + minY * camera.scale;
    // A frame title is outside the border. Keep it reachable on the second click
    // when selecting the frame makes the property bar appear.
    const frame = selectedElements.length === 1 && selectedElements[0]?.typeId === "whiteboard.frame";
    const top = objectTop - 54 - (frame ? 32 * camera.scale : 0);
    const reserved = frames.some(el=>el.attrs.diagram) ? (rect?.top??0) + (window.innerWidth <= 1100 ? 100 : 62) : 60;
    const screenTop = Math.max(reserved,frame && top < reserved ? objectTop + 14 : top);
    return { left: screenCx, top: screenTop };
  }, [camera.scale, camera.x, camera.y, elementsById, frames, presentFrameId, previewMap, selectedElements, tool]);

  const zoomPercent = Math.round(camera.scale * 100);
  const canUndo = !saving && (state.canUndoPending || (can("whiteboard.history") && state.canUndo));
  const canRedo = !saving && (state.canRedoPending || (can("whiteboard.history") && state.canRedo));
  const effectiveBg = canvasBg ?? (darkTheme ? "#121214" : softTheme ? "#f1ede4" : "#f6f6f7");

  // Separate frames so frames always render under other interactive elements
  const foregroundElements = useMemo(
    () => elements.filter((el) => el.typeId !== "whiteboard.frame" && el.typeId !== "whiteboard.connector" && el.typeId !== "whiteboard.path"),
    [elements],
  );

  // Minimap bounds calculation
  const minimapBounds = useMemo(() => {
    const b = computeElementsBounds(elements);
    return b ?? { minX: -400, minY: -300, maxX: 800, maxY: 600, width: 1200, height: 900 };
  }, [elements]);

  useStudioSession(studio, session, {
    ready: Boolean(model && !state.loading),
    editing: Boolean(editingId),
  });

  const studioBlocked = editingId || saving || state.offline || state.pendingCount || state.conflicts || state.loading ? "请先完成当前编辑并同步文件" : null;
  const locateStudioText = (target: string) => {
    zoomToElement(target);
  };
  const buildWhiteboardAgentContext = useCallback(() => {
    const selectedElements = (model?.elements ?? []).filter((el) => selectedIds.includes(el.id));
    const primary = selectedElements[0] ?? model?.elements[0] ?? null;
    const anchor = primary ? `obj-${primary.id}` : undefined;
    const summaryLines = (selectedElements.length > 0 ? selectedElements : (model?.elements ?? []).slice(0, 8))
      .map((el) => {
        const text = strAttr(el, el.typeId === "whiteboard.frame" ? "title" : "text", "").trim();
        const kindName = el.typeId.replace(/^whiteboard\./, "");
        return text ? `[${kindName}] ${text}` : `[${kindName}] ${el.id}`;
      });
    const selectionText = summaryLines.join("\n") || undefined;
    return buildOfficeAgentContext({
      tenant: auth?.actor?.tenantCode ?? auth?.actor?.tenantId,
      format: "whiteboard",
      artifactId: id,
      anchor,
      title: `${docTitle || "未命名白板"}${primary ? ` · ${primary.typeId.replace(/^whiteboard\./, "")}` : ""}`,
      selectionText,
      prompt: `请基于白板「${docTitle || "未命名白板"}」中选中的图形/便签协助整理或延展方案：`,
      metadata: {
        objectId: primary?.id,
        objectType: primary && !isLocked(primary) ? primary.typeId : undefined,
        selectedIds,
        elementCount: model?.elements.length ?? 0,
        revision,
      },
    });
  }, [auth?.actor?.tenantCode, auth?.actor?.tenantId, docTitle, id, model?.elements, revision, selectedIds]);

  if (!model || !capabilitiesLoaded) return (
    <main className="wb-studio" aria-label="白板编辑器" aria-busy={state.loading || !capabilitiesLoaded}>
      <header className="wb-header">
        <button type="button" onClick={onBack}>返回文件列表</button>
        <strong>{docTitle}</strong>
      </header>
      {state.error && !model
        ? <div className="wb-loading" role="alert">{state.error} <button type="button" onClick={() => void session.open()}>重新加载</button></div>
        : <div className="wb-loading" role="status">正在加载无限画布…</div>}
    </main>
  );

  if (elements[0]?.typeId==="whiteboard.pdf") return <PdfReader key={previewKey} previewOnly={!!previewKey} id={id} role={role} title={docTitle} onBack={onBack}
    reviews={reviews} pages={Number(elements[0].attrs.pages)} onAccessChange={onAccessChange}/>;
  if (presentFrameId !== null) return <WhiteboardPresentation id={id} elements={elements} frames={frames}
    start={presentFrameId} exit={() => setPresentFrameId(null)} />;

  return (
    <CardTargets elements={elements}>
    <main
      ref={studioRef}
      className="wb-studio"
      aria-label="白板编辑器"
      tabIndex={-1}
    >
      <input type="file" hidden multiple ref={fileInput} aria-label="白板本地文件" onChange={event => {
        const files = Array.from(event.currentTarget.files ?? []);
        event.currentTarget.value = "";
        void insertFiles(files, undefined, "file");
      }} />
      <input
        ref={imageInputRef}
        type="file"
        accept="image/*"
        multiple
        className="sr-only"
        tabIndex={-1}
        aria-hidden="true"
        onChange={(event) => {
          const files = Array.from(event.currentTarget.files ?? []);
          event.currentTarget.value = "";
          void insertFiles(files);
        }}
      />

      {/* ==================== Unified 46px Top Header Bar ==================== */}
        <header className="wb-header">
          <button
            className="editor__topbar-icon-btn"
            type="button"
            onClick={() => {
              void commitInlineEdit().then(() => onBack());
            }}
            aria-label="所有文件"
            title="返回文件列表"
          >
            <HomeIcon />
          </button>
          <button
            className="editor__topbar-icon-btn"
            type="button"
            onClick={() => void createNewWhiteboard()}
            aria-label="新建白板"
            title="新建空白白板"
          >
            <PlusIcon />
          </button>
          <span className="editor__topbar-sep" aria-hidden="true" />
          <input
            className="wb-header__title"
            aria-label="白板标题"
            {...titleInput}
          />
          <button
            type="button"
            className={`editor__star${starred ? " is-on" : ""}`}
            aria-label={starred ? "取消收藏" : "收藏"}
            title={starred ? "取消收藏" : "收藏"}
            disabled={role !== "owner" || starBusy}
            aria-pressed={starred}
            onClick={() => void toggleStar()}
          >
            <StarIcon filled={starred} />
          </button>
          <span className="wb-header__status" aria-live="polite">
            <CheckCircleIcon className="editor__status-icon" />
            <span>
              {saving ? "正在保存…" : state.pendingCount ? "待同步" : state.offline ? "离线副本" : model && capabilitiesLoaded ? `已同步 · revision ${revision}` : "加载中…"}
            </span>
          </span>
          <span className="editor__spacer" />

          <div className="editor__topbar-actions" role="group" aria-label="白板快捷操作">
            <Popover
              open={fileMenuOpen}
              onOpenChange={setFileMenuOpen}
              placement="bottom-end"
              role="menu"
              content={
                <div className="wb-file-menu" aria-label="白板文件菜单">
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); void createNewWhiteboard(); }}>新建空白白板</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); void duplicateWhiteboard(); }}>生成副本</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setTemplatesModal({ open: true, tab: "all" }); }}>免费模板与内容块 (M)</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setTemplatesModal({ open: true, tab: "mermaid" }); }}>导入 Mermaid 图表…</button>
                  <hr />
                  <div className="wb-file-menu__section">导出与打印</div>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); triggerExport("png"); }}>导出高清图片 (.png)</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); triggerExport("svg"); }}>导出矢量图 (.svg)</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); triggerExport("html"); }}>导出网页讲义 (.html)</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); triggerExport("json"); }}>导出白板数据 (.json)</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); window.print(); }}>打印 / 另存 PDF</button>
                  <hr />
                  <div className="wb-file-menu__section">画布网格</div>
                  <div className="wb-file-menu__chips">
                    {CANVAS_GRID_OPTIONS.map((opt) => (
                      <button
                        key={opt.id}
                        type="button"
                        className={gridKind === opt.id ? "is-active" : ""}
                        aria-pressed={gridKind === opt.id}
                        onClick={() => changeView({ gridKind: opt.id })}
                      >
                        {opt.label}
                      </button>
                    ))}
                  </div>
                  <div className="wb-file-menu__section">画布底色</div>
                  <div className="wb-file-menu__chips">
                    <button
                      type="button"
                      aria-pressed={canvasBg === null}
                      className={canvasBg === null ? "is-active" : ""}
                      onClick={() => changeView({ canvasBg: null })}
                    >
                      跟随应用配色
                    </button>
                  </div>
                  <div className="wb-file-menu__swatches">
                    {CANVAS_BG_COLORS.map((bg) => (
                      <button
                        key={bg.id}
                        type="button"
                        title={bg.label}
                        aria-label={`画布颜色 ${bg.label}`}
                        className={`wb-swatch${canvasBg === bg.value ? " is-active" : ""}`}
                        style={{ background: bg.value }}
                        aria-pressed={canvasBg === bg.value}
                        onClick={() => changeView({ canvasBg: bg.value })}
                      />
                    ))}
                  </div>
                  <hr />
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); changeView({ wheelMode: wheelMode === "pan" ? "zoom" : "pan" }); }}>
                    鼠标滚轮：{wheelMode === "pan" ? "滚动画布（点击切缩放）" : "缩放画布（点击切滚动）"}
                  </button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setFindOpen(true); }}>查找画布内容 (⌘F)</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); showHistory(true); }}>保存版本</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); openHistoryDrawer(); }}>历史版本</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setInfoOpen(true); }}>文档信息</button>
                  <button type="button" role="menuitem" onClick={() => { setFileMenuOpen(false); setShortcutsOpen(true); }}>快捷键指南 (⌘/)</button>
                </div>
              }
            >
              <button type="button" className="editor__topbar-icon-btn" aria-label="文件菜单" title="文件与画布设置">
                <HamburgerIcon />
              </button>
            </Popover>

            <button type="button" className="wb-reviews-toggle" aria-label="白板评论列表"
              title="查看全部评论" aria-expanded={!!reviews.view} onClick={() => {
                setSelectedIds([]);
                setSharing(false);
                setTool("select");
                reviews.show(reviews.view ? null : { kind: "list" });
              }}>
              <svg viewBox="0 0 20 20" width="17" height="17" aria-hidden="true" fill="none" stroke="currentColor" strokeWidth="1.5">
                <path d="M5 15 2 18V5a2 2 0 0 1 2-2h12a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5Z" />
                <path d="M6 7h8M6 11h5" />
              </svg>
              评论{openReviews > 0 && <span>{openReviews}</span>}
            </button>

            <button
              type="button"
              className="editor__topbar-icon-btn"
              onClick={() => startFramePresentation(0)}
              aria-label="分区演示"
              title="分区演示模式"
            >
              <PresentIcon />
            </button>

            {!studio && (
              <OfficeAgentButton context={buildWhiteboardAgentContext} disabled={!!studioBlocked} onPrepared={() => setAskedStudio(Date.now())} />
            )}

            <ThemeSwitcher compact />

            {!studio && (
              <button
                type="button"
                className="editor__share-btn"
                aria-expanded={sharing}
                onClick={() => {
                  reviews.show(null);
                  setSharing(value => !value);
                }}
              >
                分享
              </button>
            )}
            {!studio && <EditorAccountBadge />}
          </div>
        </header>
        {!studio && !previewKey && auth?.actor?.apps.includes("studio") && <AgentProposalBanner
          key={JSON.stringify([id, auth.actor.tenantId, auth.actor.userId])}
          artifactId={id} revision={revision} askedAt={askedStudio} blocked={studioBlocked}
          textReview={{ format: "whiteboard", locate: locateStudioText }}
          onSaved={async target => {
            await session.refresh();
            locateStudioText(target);
            setNotice("Studio 的文字修改已保存，可撤销");
          }}
        />}

      {sharing && <DocumentSharePanel id={id}
          revision={editingId || saving || state.offline || state.pendingCount || state.conflicts ? null : revision} role={role} kind="白板" onClose={() => setSharing(false)} />}
      <FloatingNoticeStack>
        <OfflineSyncPanel allowDraft={role === "owner"} session={session} embedded />
        {textTarget && textDraft.warning && <FloatingToast tone="warning" role="alert">{textDraft.warning}</FloatingToast>}
        {textTarget && textDraft.conflicted && (
          <FloatingToast tone="warning" role="alert">
            这段文字已被修改，本机草稿仍保留。
            <button type="button" onClick={cancelInlineEdit}>采用远端文字</button>
            <button type="button" disabled={isLocked(textTarget)} onClick={textDraft.acceptRemoteBaseline}>继续编辑草稿</button>
          </FloatingToast>
        )}
        {notice && (
          <FloatingToast tone="info" role="status" onClose={() => setNotice("")}>
            {notice}
          </FloatingToast>
        )}
        {capabilitiesError && !availableCapabilities.size && (
          <FloatingToast tone="warning" role="alert">
            读取白板能力目录失败：{capabilitiesError}
          </FloatingToast>
        )}
      </FloatingNoticeStack>

      {/* ==================== Infinite Whiteboard Canvas ==================== */}
      <div
        ref={canvasRef}
        className={`wb-canvas wb-canvas--grid-${gridKind} wb-cursor--${spacePressed || tool === "hand" ? "grab" : tool}`}
        aria-label="白板画布"
        style={{
          backgroundColor: effectiveBg,
          "--wb-cam-x": `${camera.x}px`,
          "--wb-cam-y": `${camera.y}px`,
          "--wb-grid-step": `${gridStep(camera.scale)}px`,
        } as CSSProperties}
        onDragOver={event => {
          const item = paletteItem.current;
          const files = event.dataTransfer.types.includes("Files");
          if (!files && !item) return;
          event.preventDefault();
          if (transfersBlocked) { event.dataTransfer.dropEffect = "none"; return; }
          event.dataTransfer.dropEffect = "copy";
          if (item) setPlacement(defaultPlacement(item, screenToWorld(event.clientX, event.clientY)));
        }}
        onDragLeave={event => {
          if (!(event.relatedTarget instanceof Node) || !event.currentTarget.contains(event.relatedTarget)) setPlacement(null);
        }}
        onDrop={event => {
          event.preventDefault();
          const item = paletteItem.current;
          paletteItem.current = null;
          setPlacement(null);
          if (transfersBlocked) return;
          const center = screenToWorld(event.clientX, event.clientY);
          if (item && event.dataTransfer.types.includes(paletteMime)) placeItem(item, defaultPlacement(item, center));
          else {
            void insertFiles(Array.from(event.dataTransfer.files), center, "drop");
          }
        }}
        onPointerDown={handleCanvasPointerDown}
        onPointerMove={handleCanvasPointerMove}
        onPointerUp={handleCanvasPointerUp}
        onPointerCancel={event => {
          if (gestureRef.current?.pointerId === event.pointerId) cancelGesture();
        }}
        onDoubleClick={(event) => {
          if (tool !== "select" || event.target !== event.currentTarget) return;
          const world = screenToWorld(event.clientX, event.clientY);
          if (findElementAtWorld(world.x, world.y) !== null) return;
          void addElementAt("whiteboard.text", 240, 64, { text: "", fontSize: 18, color: "#1d2129", align: "left" }, world, true);
        }}
        onContextMenu={(event) => {
          if (suppressCtxMenuRef.current) {
            suppressCtxMenuRef.current = false;
            event.preventDefault();
            return;
          }
          if (gestureRef.current?.kind === "shape") {
            event.preventDefault();
            cancelGesture();
            return;
          }
          if (tool === "shape") {
            event.preventDefault();
            setTool("select");
            return;
          }
          if (event.target === event.currentTarget) {
            event.preventDefault();
            setCtxMenu({ x: event.clientX, y: event.clientY, elementId: null });
          }
        }}
      >
        {uploading && <div className="wb-loading" role="status">正在上传文件…</div>}
        {tool === "shape" && <div className="wb-topic-hint" role="status">{shapeDrawHint(activeShapePreset, placement)}</div>}
        {tool === "customFrame" && <div className="wb-topic-hint" role="status">{frameSize.width} × {frameSize.height} · 单击放置分区，Esc 取消</div>}
        {tool === "topic" && <div className="wb-topic-hint" role="status">单击画布创建中心主题 · Tab 添加子节点 · Enter 添加同级节点</div>}

        {!historyOpen && (
          <WhiteboardReviews reviews={reviews} camera={camera} revision={revision} start={startComment}
            synced={!!model && !saving && !state.offline && !state.pendingCount && !state.conflicts}
            locate={point => {
              const bounds = canvasRef.current?.getBoundingClientRect();
              if (!bounds) return;
              setSelectedIds([]);
              setTool("select");
              setCamera(prev => ({
                ...prev, x: Math.max(80, (bounds.width - 352) / 2) - point.x * prev.scale,
                y: bounds.height / 2 - point.y * prev.scale,
              }));
            }} />
        )}
        {/* World-space Scene Layer */}
        <div
          className="wb-scene"
          style={{ transform: `translate(${camera.x}px, ${camera.y}px) scale(${camera.scale})` }}
        >
          {tool === "customFrame" && framePoint && <div className="wb-frame-preview" aria-hidden="true"
            style={{ left: Math.round(framePoint.x - frameSize.width / 2), top: Math.round(framePoint.y - frameSize.height / 2), ...frameSize }} />}
          {/* Layer 1: Frames (Sections) */}
          {frames.slice().sort(paperFirst).map((el) => (
            <WhiteboardElementItem
              key={el.id}
              element={el}
              transform={previewMap.get(el.id) ?? el.transform}
              selected={selectedIdSet.has(el.id)}
              editing={editingId === el.id}
              darkTheme={darkTheme}
              softTheme={softTheme}
              assetUrl={(aid) => api.assetUrl(id, aid)}
              draftText={editDraft}
              onDraftTextChange={textTarget ? textDraft.update : setEditDraft}
              onCommitText={() => void commitInlineEdit()}
              onCancelText={cancelInlineEdit}
              onStartEdit={() => startEditingElement(el)}
              onTableCellChange={(r, c, v) => updateTableCell(el, r, c, v)}
              onPointerDown={(e) => handleElementPointerDown(e, el)}
              onResizePointerDown={(e, h) => handleResizePointerDown(e, el, h)}
              onContextMenu={(e) => {
                e.preventDefault();
                e.stopPropagation();
                setSelectedIds([el.id]);
                setCtxMenu({ x: e.clientX, y: e.clientY, elementId: el.id });
              }}
              onToggleCommentResolve={() => undefined}
            />
          ))}

          {/* Layer 2: Vector Connectors & Freehand Paths */}
          <WhiteboardVectorLayer
            elements={elements}
            elementsById={elementsById}
            previewMap={previewMap}
            selectedIds={selectedIdSet}
            selectable={tool === "select" && !spacePressed}
            erasePreview={erasePreview}
            darkTheme={darkTheme}
            draftPath={draftPath}
            draftConnector={draftConnector}
            onSelectConnector={(eid, shift) =>
              setSelectedIds((prev) => (shift ? (prev.includes(eid) ? prev.filter((s) => s !== eid) : [...prev, eid]) : [eid]))
            }
            onSelectPath={(eid, shift) =>
              setSelectedIds((prev) => (shift ? (prev.includes(eid) ? prev.filter((s) => s !== eid) : [...prev, eid]) : [eid]))
            }
          />

          {/* Layer 3: Foreground Elements (Stickies, Shapes, Texts, Images, Stickers, Tables, Comments) */}
          {foregroundElements.map((el) => (
            <WhiteboardElementItem
              topicRoot={!parents.has(el.id)}
              onExtendTopic={type => void insertTopic({ type, anchor: el.id })}
              key={el.id}
              element={el}
              transform={previewMap.get(el.id) ?? el.transform}
              selected={selectedIdSet.has(el.id)}
              editing={editingId === el.id}
              darkTheme={darkTheme}
              softTheme={softTheme}
              assetUrl={(aid) => api.assetUrl(id, aid)}
              draftText={editDraft}
              onDraftTextChange={textTarget ? textDraft.update : setEditDraft}
              onCommitText={() => void commitInlineEdit()}
              onCancelText={cancelInlineEdit}
              onStartEdit={() => startEditingElement(el)}
              onTableCellChange={(r, c, v) => updateTableCell(el, r, c, v)}
              onPointerDown={(e) => handleElementPointerDown(e, el)}
              onResizePointerDown={(e, h) => handleResizePointerDown(e, el, h)}
              onContextMenu={(e) => {
                e.preventDefault();
                e.stopPropagation();
                if (!selectedIdSet.has(el.id)) setSelectedIds([el.id]);
                setCtxMenu({ x: e.clientX, y: e.clientY, elementId: el.id });
              }}
              onToggleCommentResolve={() => {
                const nextText = editingId === el.id ? editDraft : strAttr(el, "text", "");
                if (editingId === el.id) setEditingId(null);
                void submitCommands([
                  {
                    typeId: "whiteboard.updateElement",
                    payload: {
                      type: "updateElement",
                      elementId: el.id,
                      attrs: { ...el.attrs, text: nextText, resolved: !el.attrs.resolved },
                    },
                  },
                ]);
              }}
            />
          ))}

          {placement && <PlacementPreview placement={placement} />}

          {/* Smart Snap Alignment Guides */}
          {snapGuides.x !== undefined && (
            <div className="wb-snap-line wb-snap-line--v" style={{ left: snapGuides.x }} aria-hidden="true" />
          )}
          {snapGuides.y !== undefined && (
            <div className="wb-snap-line wb-snap-line--h" style={{ top: snapGuides.y }} aria-hidden="true" />
          )}

          {/* Marquee Selection Box */}
          {marquee && (
            <div
              className="wb-marquee"
              style={{ left: marquee.x, top: marquee.y, width: marquee.width, height: marquee.height }}
              aria-hidden="true"
            />
          )}
        </div>

        {/* Empty-Canvas Quick Start Hint (non-blocking, disappears as soon as user adds anything) */}
        {model && elements.length === 0 && !reviews.view && !openReviews && tool === "select" && !spacePressed && (
          <div className="wb-empty-cta" onPointerDown={(e) => e.stopPropagation()}>
            <strong>空白无限画布 · 双击任意位置输入文字，或从左侧选择工具</strong>
            <div className="wb-empty-cta__btns">
              <button type="button" onClick={() => setTemplatesModal({ open: true, tab: "all" })}>
                浏览免费模板库 (M)
              </button>
              <button type="button" onClick={() => handleInsertTemplate("flowchart")}>
                一键插入流程图
              </button>
              <button type="button" onClick={() => handleInsertTemplate("swot")}>
                一键插入 SWOT 分析
              </button>
              <button type="button" onClick={() => setTemplatesModal({ open: true, tab: "mermaid" })}>
                导入 Mermaid 图表
              </button>
            </div>
          </div>
        )}

        {/* ==================== Top-Left Floating Pill (页面 / 模板快捷入口) ==================== */}
          <div className="wb-top-left-pill" onPointerDown={(e) => e.stopPropagation()}>
            <button
              type="button"
              onClick={() => setTemplatesModal({ open: true, tab: "all" })}
              title="打开内容块与免费模板库 (M)"
            >
              <span>🧩</span>
              <span>模板与内容块</span>
            </button>
            <WhiteboardDiagram elements={elements} byId={elementsById} parents={parents} selected={selectedIds[0]}
              revision={revision} create={can("whiteboard.addElement")} update={can("whiteboard.updateElement")}
              submit={submitCommands} locate={zoomToElement} download={triggerExport} notice={setNotice}/>
            <button type="button" aria-label={dockCollapsed?"展开绘制工具栏":"收起绘制工具栏"}
              title={dockCollapsed?"展开绘制工具栏":"收起绘制工具栏"} onClick={()=>setDockCollapsed(!dockCollapsed)}>
              {dockCollapsed?"»":"«"}
            </button>
            <span className="wb-top-left-pill__count">{elements.length} 项</span>
          </div>

        {/* ==================== Left Floating Vertical Tool Dock (Tencent Docs Layout) ==================== */}
          <aside style={dockCollapsed?{display:"none"}:undefined} className="wb-dock" role="toolbar" aria-label="白板绘制工具栏" onPointerDown={(e) => e.stopPropagation()}>
            <DockButton active={tool === "select"} label="指针选择 (V)" onClick={() => switchTool("select")}>
              <svg viewBox="0 0 20 20"><path d="M5 3.5 15.5 10 10.5 11.4 8.5 16.5Z" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinejoin="round" /></svg>
            </DockButton>
            <DockButton active={tool === "hand"} label="抓手拖动 (H)" onClick={() => switchTool("hand")}>
              <svg viewBox="0 0 20 20"><path d="M7 10V5.5a1 1 0 1 1 2 0V9m0-4.5a1 1 0 1 1 2 0V9m0-3.5a1 1 0 1 1 2 0V10m0-2.5a1 1 0 1 1 2 0v4.5a5 5 0 0 1-5 5H9a4 4 0 0 1-3.5-2.1L4 12a1.1 1.1 0 0 1 1.8-1.2L7 12" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" /></svg>
            </DockButton>

            <span className="wb-dock__sep" />

            {/* Frame / Section */}
            <Popover
              open={frameMenuOpen}
              onOpenChange={setFrameMenuOpen}
              placement="right-start"
              content={
                <div className="wb-menu-list" role="menu" aria-label="分区尺寸预设">
                  <div className="wb-popover-title">新建演示分区 (F)</div>
                  {FRAME_PRESETS.map((fp) => (
                    <button
                      key={fp.id}
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        setFrameMenuOpen(false);
                        createFramePreset(fp.width, fp.height);
                      }}
                    >
                      {fp.label}
                    </button>
                  ))}
                  <button type="button" role="menuitem" onClick={() => {
                    setFrameMenuOpen(false); switchTool("select"); setFrameDialog(true);
                  }}>自定义尺寸…</button>
                </div>
              }
            >
              <DockButton active={tool === "frame"} label="分区 (F)" onClick={() => switchTool("frame")}>
                <svg viewBox="0 0 20 20"><path d="M6 3v14M14 3v14M3 6h14M3 14h14" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" /></svg>
              </DockButton>
            </Popover>

            {/* Text */}
            <DockButton active={tool === "text"} label="文本 (T)" onClick={() => switchTool("text")}>
              <svg viewBox="0 0 20 20"><path d="M4.5 5.5V4h11v1.5M10 4v12M7.5 16h5" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" /></svg>
            </DockButton>

            {/* Sticky Note */}
            <Popover
              open={stickyMenuOpen}
              onOpenChange={setStickyMenuOpen}
              placement="right-start"
              content={
                <div className="wb-popover-panel" aria-label="选择便签颜色">
                  <div className="wb-popover-title">便签颜色 (N)</div>
                  <div className="wb-swatch-row">
                    {STICKY_COLORS.map((c) => (
                      <button
                        key={c.hex}
                        type="button"
                        title={c.label}
                        aria-label={`便签颜色 ${c.label}`}
                        className={`wb-swatch${activeStickyColor === c.hex ? " is-active" : ""}`}
                        style={{ background: c.hex }}
                        onClick={() => {
                          setActiveStickyColor(c.hex);
                          setStickyMenuOpen(false);
                          void addElementAt("whiteboard.sticky", 200, 170, { text: "", fill: c.hex, color: "#1d2129", fontSize: 15 }, undefined, true);
                          switchTool("select");
                        }}
                      />
                    ))}
                  </div>
                </div>
              }
            >
              <DockButton active={tool === "sticky"} label="便签 (N)" onClick={() => switchTool("sticky")}>
                <svg viewBox="0 0 20 20"><path d="M4 4h12v8l-4 4H4Z" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinejoin="round" /><path d="M12 16v-4h4" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinejoin="round" /></svg>
              </DockButton>
            </Popover>

            {/* Shapes */}
            <Popover
              open={shapeMenuOpen}
              onOpenChange={setShapeMenuOpen}
              placement="right-start"
              content={
                <WhiteboardShapeLibrary
                  active={activeShape}
                  onDragItem={preset => {
                    paletteItem.current = preset ? { preset } : null;
                    if (!preset) setPlacement(null);
                  }}
                  onChoose={preset => enterShapeTool(preset.kind)}
                />
              }
            >
              <DockButton active={tool === "shape" || shapeMenuOpen} label="图形 (S)">
                <svg viewBox="0 0 20 20"><circle cx="7.5" cy="7.5" r="3.5" fill="none" stroke="currentColor" strokeWidth="1.5" /><rect x="9.5" y="9.5" width="7" height="7" rx="1.2" fill="none" stroke="currentColor" strokeWidth="1.5" /></svg>
              </DockButton>
            </Popover>

            {/* Connector */}
            <Popover
              open={connectorMenuOpen}
              onOpenChange={setConnectorMenuOpen}
              placement="right-start"
              content={
                <div className="wb-menu-list" role="menu" aria-label="连线类型">
                  <div className="wb-popover-title">连线样式 (L)</div>
                  {([["curved", "曲线箭头"], ["elbow", "折线箭头"], ["straight", "直线箭头"]] as Array<[ConnectorRouting, string]>).map(([mode, lbl]) => (
                    <button
                      key={mode}
                      type="button"
                      role="menuitem"
                      className={activeConnectorRouting === mode ? "is-active" : ""}
                      onClick={() => {
                        setActiveConnectorRouting(mode);
                        switchTool("connector");
                        setConnectorMenuOpen(false);
                      }}
                    >
                      {lbl}
                    </button>
                  ))}
                </div>
              }
            >
              <DockButton active={tool === "connector"} label="连线 (L)" onClick={() => switchTool("connector")}>
                <svg viewBox="0 0 20 20"><path d="M4 16 15.5 4.5M10.5 4.5h5v5" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" /></svg>
              </DockButton>
            </Popover>

            {/* Freehand Pen / Highlighter */}
            <Popover
              open={penMenuOpen}
              onOpenChange={setPenMenuOpen}
              placement="right-start"
              content={
                <div className="wb-popover-panel" aria-label="画笔设置">
                  <div className="wb-popover-title">自由画笔 (P)</div>
                  <div className="wb-pen-modes">
                    <button type="button" className={penMode === "pen" ? "is-active" : ""} onClick={() => { setPenMode("pen"); switchTool("pen"); }}>马克笔</button>
                    <button type="button" className={penMode === "highlighter" ? "is-active" : ""} onClick={() => { setPenMode("highlighter"); switchTool("pen"); }}>荧光笔</button>
                  </div>
                  <label className="wb-pen-slider">
                    <span>粗细 {penWidth}px</span>
                    <input type="range" min={2} max={16} value={penWidth} onChange={(e) => setPenWidth(Number(e.target.value))} />
                  </label>
                  <div className="wb-swatch-row">
                    {PEN_COLORS.map((hex) => (
                      <button
                        key={hex}
                        type="button"
                        aria-label={`画笔颜色 ${hex}`}
                        className={`wb-swatch${penColor === hex ? " is-active" : ""}`}
                        style={{ background: hex }}
                        onClick={() => {
                          setPenColor(hex);
                          switchTool("pen");
                          setPenMenuOpen(false);
                        }}
                      />
                    ))}
                  </div>
                </div>
              }
            >
              <DockButton active={tool === "pen"} label="马克笔 (P)" onClick={() => switchTool("pen")}>
                <svg viewBox="0 0 20 20"><path d="m13.5 3.5 3 3-8.5 8.5-4 1 1-4 8.5-8.5Z" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinejoin="round" /></svg>
              </DockButton>
            </Popover>

            {/* Eraser */}
            <DockButton active={tool === "eraser"} label="橡皮擦 (E)" onClick={() => switchTool("eraser")}>
              <svg viewBox="0 0 20 20"><path d="m4 13 7-7 5 5-5 5H6.5L4 13Z" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinejoin="round" /><path d="M9.5 16H17" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" /></svg>
            </DockButton>

            <DockButton label="脑图" active={tool === "topic"} disabled={!can("whiteboard.insertTopic")}
              onClick={() => { setSelectedIds([]); switchTool("topic"); }}>
              <svg viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinejoin="round">
                <rect x="1.75" y="7.25" width="6" height="5.5" rx="1.5" />
                <path d="M8 10h2m3-5h-1a2 2 0 0 0-2 2v6a2 2 0 0 0 2 2h1" />
                <rect x="13" y="3" width="5.25" height="4" rx="1" /><rect x="13" y="13" width="5.25" height="4" rx="1" />
              </svg>
            </DockButton>

            {/* Comment */}
            <DockButton active={tool === "comment"} label="添加评论 (C)" disabled={viewer?.canComment === false} onClick={startComment}>
              <svg viewBox="0 0 20 20"><path d="M3.5 4.5h13v9.5H8.5L5 17v-3H3.5Z" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinejoin="round" /><path d="M7 8.5h6M7 11h4" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" /></svg>
            </DockButton>

            <span className="wb-dock__sep" />

            {/* Stickers & Icons */}
            <Popover
              open={stickerMenuOpen}
              onOpenChange={setStickerMenuOpen}
              placement="right-start"
              content={
                <div className="wb-popover-panel wb-popover-panel--stickers" aria-label="贴纸与图标">
                  {STICKER_PACKS.map((pack) => (
                    <div key={pack.label} className="wb-sticker-group">
                      <div className="wb-popover-title">{pack.label}</div>
                      <div className="wb-sticker-grid">
                        {pack.items.map((emoji) => (
                          <button
                            key={emoji}
                            type="button"
                            draggable
                            onDragStart={event => {
                              paletteItem.current = { emoji };
                              beginPaletteDrag(event, emoji);
                            }}
                            onDragEnd={() => { paletteItem.current = null; setPlacement(null); }}
                            onClick={() => placeItem({ emoji })}
                          >
                            {emoji}
                          </button>
                        ))}
                      </div>
                    </div>
                  ))}
                </div>
              }
            >
              <DockButton active={stickerMenuOpen} label="贴纸与图标">
                <svg viewBox="0 0 20 20"><circle cx="10" cy="10" r="7" fill="none" stroke="currentColor" strokeWidth="1.6" /><circle cx="7.6" cy="8.4" r="0.9" fill="currentColor" /><circle cx="12.4" cy="8.4" r="0.9" fill="currentColor" /><path d="M7 12.2c.8 1.3 2 1.8 3 1.8s2.2-.5 3-1.8" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" /></svg>
              </DockButton>
            </Popover>

            {/* Upload Image */}
            <DockButton active={false} label="插入图片 (I)" onClick={() => imageInputRef.current?.click()}>
              <svg viewBox="0 0 20 20"><rect x="3" y="4" width="14" height="12" rx="1.8" fill="none" stroke="currentColor" strokeWidth="1.6" /><circle cx="7" cy="8" r="1.2" fill="currentColor" /><path d="m3.5 14 4-4 2.8 2.4 2.4-2.1 3.8 3.7" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" /></svg>
            </DockButton>

            {/* Content Blocks / Templates / Mermaid */}
            <DockButton active={templatesModal.open} label="内容块与模板 (M)" onClick={() => setTemplatesModal({ open: true, tab: "all" })}>
              <svg viewBox="0 0 20 20"><circle cx="10" cy="10" r="7" fill="none" stroke="currentColor" strokeWidth="1.6" /><path d="M10 6.5v7M6.5 10h7" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" /></svg>
            </DockButton>
            <Popover open={moreOpen} onOpenChange={setMoreOpen} placement="right-end" role="menu"
              content={<div className="wb-menu-list" aria-label="白板更多工具">
                <button type="button" role="menuitem" onClick={() => { setMoreOpen(false); setCardDialog({ mode: "link" }); }}>
                  链接卡片<span>⌘ / Ctrl K</span>
                </button>
                <button type="button" role="menuitem" onClick={() => { setMoreOpen(false); setCardDialog({ mode: "artifact" }); }}>
                  在线文档
                </button>
                <button type="button" role="menuitem" disabled={uploading} onClick={() => { setMoreOpen(false); fileInput.current?.click(); }}>
                  上传本地文件
                </button>
              </div>}>
              <DockButton label="更多工具" active={moreOpen || !!cardDialog}>
                <svg viewBox="0 0 20 20" fill="currentColor"><circle cx="4" cy="10" r="1.6"/><circle cx="10" cy="10" r="1.6"/><circle cx="16" cy="10" r="1.6"/></svg>
              </DockButton>
            </Popover>
          </aside>

        {/* ==================== Context Floating Property Bar ==================== */}
        {propertyBarPos && (
          <WhiteboardPropertyBar
            selectedElements={selectedElements}
            screenPosition={propertyBarPos}
            busy={saving}
            branchLocked={branchLocked}
            layoutCount={groups.size}
            parentLocked={parentLocked}
            onTopic={action => {
              const topic = selectedElements[0];
              if (!topic || !isWhiteboardTopic(topic) || isLocked(topic)) return;
              if (action === "edit") startEditingElement(topic);
              else void insertTopic({ type: action, anchor: topic.id });
            }}
            onEditLink={editing => setCardDialog({ mode: "link", editing })}
            onPatchAttrs={patchSelectedAttrs}
            reorderTargets={reorderTargets}
            onReorder={reorderSelected}
            onDuplicate={() => void duplicateElements(transferItems)}
            onDelete={() => void deleteElementsById(selectedIds)}
            onToggleLock={toggleLockSelected}
            onAlignMulti={alignSelectedMulti}
            onDistributeMulti={distributeSelectedMulti}
            onExportFrame={frameId => void triggerExport("png", frameId)}
            onPresentFrame={(fid) => {
              const idx = frames.findIndex((f) => f.id === fid);
              startFramePresentation(idx >= 0 ? idx : 0);
            }}
            onZoomToElement={zoomToElement}
            onSwapConnectorEnds={swapConnectorEnds}
            assetUrl={(aid) => api.assetUrl(id, aid)}
          />
        )}

        {/* ==================== Find Bar ==================== */}
        {findOpen && (
          <div className="wb-find-wrap" onPointerDown={(e) => e.stopPropagation()}>
            <WhiteboardFindPanel
              elements={elements}
              onLocate={(eid) => zoomToElement(eid)}
              onClose={() => setFindOpen(false)}
            />
          </div>
        )}

        {/* ==================== Bottom-Left Frames Button & Drawer ==================== */}
          <div className="wb-bottom-left" onPointerDown={(e) => e.stopPropagation()}>
            <button
              type="button"
              className={`wb-float-btn${framesDrawerOpen ? " is-active" : ""}`}
              aria-label="分区管理"
              aria-pressed={framesDrawerOpen}
              title="分区管理与演示"
              onClick={() => {
                setHistoryOpen(false);
                setFramesDrawerOpen((v) => !v);
              }}
            >
              <svg viewBox="0 0 20 20"><path d="M6 3v14M14 3v14M3 6h14M3 14h14" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" /></svg>
              <span>分区 {frames.length > 0 ? `(${frames.length})` : ""}</span>
            </button>
          </div>

        {framesDrawerOpen && (
          <div onPointerDown={(e) => e.stopPropagation()}>
            <WhiteboardFramesDrawer
              frames={frames}
              activeFrameId={selectedIds[0] ?? null}
              busy={saving}
              onSelectFrame={(fid) => zoomToElement(fid)}
              onCreateFrame={() => createFramePreset(1280, 720)}
              onReorder={reorderFrame}
              canReorder={can("whiteboard.reorderElement")}
              onStartPresent={(startIdx) => {
                setFramesDrawerOpen(false);
                startFramePresentation(startIdx);
              }}
              onClose={() => setFramesDrawerOpen(false)}
            />
          </div>
        )}

        {/* ==================== Bottom-Right Floating Controls Pill (Tencent Exact Layout) ==================== */}
          <div className="wb-bottom-right" role="toolbar" aria-label="画布视图与历史控制" onPointerDown={(e) => e.stopPropagation()}>
            <button
              type="button"
              aria-label="撤销"
              title="撤销 (⌘Z)"
              disabled={!canUndo}
              onClick={() => void session.submitHistory("undo")}
            >
              <svg viewBox="0 0 20 20" aria-hidden="true"><path d="M7.5 6 4 9.5 7.5 13M4.5 9.5H12a3.5 3.5 0 1 1 0 7H9.5" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" /></svg>
            </button>
            <button
              type="button"
              aria-label="重做"
              title="重做 (⌘Y)"
              disabled={!canRedo}
              onClick={() => void session.submitHistory("redo")}
            >
              <svg viewBox="0 0 20 20" aria-hidden="true"><path d="M12.5 6 16 9.5 12.5 13M15.5 9.5H8a3.5 3.5 0 1 0 0 7h2.5" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" /></svg>
            </button>
            <span className="wb-bottom-right__sep" />
            <Popover
              open={minimapOpen}
              onOpenChange={setMinimapOpen}
              placement="top-end"
              content={
                <div className="wb-minimap" aria-label="画布缩略导航">
                  <div className="wb-minimap__head">
                    <span>视图导航</span>
                    <span>{elements.length} 对象</span>
                  </div>
                  <svg
                    className="wb-minimap__svg"
                    viewBox={`${minimapBounds.minX - 60} ${minimapBounds.minY - 60} ${minimapBounds.width + 120} ${minimapBounds.height + 120}`}
                    onClick={(event) => {
                      const svg = event.currentTarget;
                      // The minimap preserves the scene aspect ratio, leaving margins
                      // on one axis. Include those margins in the inverse transform.
                      const screen = svg.getScreenCTM();
                      if (!screen) return;
                      const { x: wx, y: wy } = new DOMPoint(event.clientX, event.clientY).matrixTransform(screen.inverse());
                      const canvasRect = canvasRef.current?.getBoundingClientRect();
                      setCamera((prev) => ({
                        ...prev,
                        x: (canvasRect?.width ?? 1200) / 2 - wx * prev.scale,
                        y: (canvasRect?.height ?? 720) / 2 - wy * prev.scale,
                      }));
                    }}
                  >
                    {elements.map((el) => (
                      <rect
                        key={el.id}
                        x={el.transform.x}
                        y={el.transform.y}
                        width={Math.max(24, el.transform.width)}
                        height={Math.max(18, el.transform.height)}
                        rx={6}
                        fill={
                          el.typeId === "whiteboard.frame"
                            ? "var(--oo-color-accent-soft)"
                            : el.typeId === "whiteboard.sticky"
                              ? strAttr(el, "fill", "#fff3a8")
                              : "var(--oo-color-border-strong)"
                        }
                        stroke="var(--oo-color-accent)"
                        strokeWidth={4}
                      />
                    ))}
                  </svg>
                </div>
              }
            >
              <button type="button" aria-label="视图导航" title="缩略图导航" className={minimapOpen ? "is-active" : ""}>
                <svg viewBox="0 0 20 20" aria-hidden="true"><rect x="3" y="4" width="14" height="12" rx="2" fill="none" stroke="currentColor" strokeWidth="1.5" /><rect x="5.5" y="6.5" width="4" height="3.5" rx="0.8" fill="currentColor" opacity="0.7" /><rect x="11" y="10" width="3.5" height="3.5" rx="0.8" fill="none" stroke="currentColor" strokeWidth="1.3" /></svg>
              </button>
            </Popover>
            <button type="button" aria-label="适应屏幕" title="缩放适应全部内容" onClick={fitAll}>
              <svg viewBox="0 0 20 20" aria-hidden="true"><path d="M4 7.5V4h3.5M12.5 4H16v3.5M16 12.5V16h-3.5M7.5 16H4v-3.5" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" /><circle cx="10" cy="10" r="1.6" fill="currentColor" /></svg>
            </button>
            <span className="wb-bottom-right__sep" />
            <button type="button" aria-label="缩小画布" title="缩小 (⌘-)" onClick={() => zoomAroundPoint(camera.scale - 0.15)}>
              −
            </button>
            <Popover
              open={zoomMenuOpen}
              onOpenChange={setZoomMenuOpen}
              placement="top-end"
              content={
                <div className="wb-menu-list" role="menu" aria-label="缩放比例预设">
                  {ZOOM_PRESETS.map((pct) => (
                    <button
                      key={pct}
                      type="button"
                      role="menuitem"
                      className={zoomPercent === pct ? "is-active" : ""}
                      onClick={() => {
                        zoomAroundPoint(pct / 100);
                        setZoomMenuOpen(false);
                      }}
                    >
                      {pct}%
                    </button>
                  ))}
                  <hr />
                  <button type="button" role="menuitem" onClick={() => { fitAll(); setZoomMenuOpen(false); }}>适应全部内容</button>
                  <button type="button" role="menuitem" onClick={() => { setCamera({ x: 0, y: 0, scale: 1 }); setZoomMenuOpen(false); }}>重置 100%</button>
                </div>
              }
            >
              <button type="button" className="wb-zoom-label" aria-label="画布缩放比例" title="选择缩放比例">
                {zoomPercent}%
              </button>
            </Popover>
            <button type="button" aria-label="放大画布" title="放大 (⌘+)" onClick={() => zoomAroundPoint(camera.scale + 0.15)}>
              +
            </button>
          </div>

      </div>

      {/* ==================== Right-Click Context Menu ==================== */}
      {ctxMenu && (
        <>
          <div
            className="wb-ctx-overlay"
            onPointerDown={() => setCtxMenu(null)}
            onContextMenu={(e) => { e.preventDefault(); setCtxMenu(null); }}
          />
          <div
            className="wb-ctx-menu"
            role="menu"
            aria-label="画布右键菜单"
            ref={menuRef}
            onPointerDown={(e) => e.stopPropagation()}
          >
            {ctxMenu.elementId && elementsById.get(ctxMenu.elementId)?.typeId === "whiteboard.frame" &&
              <button type="button" role="menuitem" onClick={() => {
                const frameId = ctxMenu.elementId;
                setCtxMenu(null);
                if (frameId) void triggerExport("png", frameId);
              }}>生成分区图片</button>}
            <button type="button" role="menuitem" disabled={selectedElements.length === 0 || cutBlocked || branchLocked} onClick={() => { copyFromMenu(true); setCtxMenu(null); }}>
              剪切 <span>⌘X</span>
            </button>
            <button type="button" role="menuitem" disabled={selectedElements.length === 0} onClick={() => { copyFromMenu(false); setCtxMenu(null); }}>
              复制 <span>⌘C</span>
            </button>
            <button type="button" role="menuitem" disabled={clipboardElements.length === 0} onClick={() => { void duplicateElements(clipboardElements, 32); setCtxMenu(null); }}>
              粘贴 <span>⌘V</span>
            </button>
            <button type="button" role="menuitem" disabled={selectedElements.length === 0} onClick={() => { void duplicateElements(transferItems, 28); setCtxMenu(null); }}>
              复制副本 <span>⌘D</span>
            </button>
            <hr />
            <button type="button" role="menuitem" disabled={reorderTargets.front === undefined} onClick={() => { reorderSelected("front"); setCtxMenu(null); }}>移到顶层</button>
            <button type="button" role="menuitem" disabled={reorderTargets.forward === undefined} onClick={() => { reorderSelected("forward"); setCtxMenu(null); }}>上移一层</button>
            <button type="button" role="menuitem" disabled={reorderTargets.backward === undefined} onClick={() => { reorderSelected("backward"); setCtxMenu(null); }}>下移一层</button>
            <button type="button" role="menuitem" disabled={reorderTargets.back === undefined} onClick={() => { reorderSelected("back"); setCtxMenu(null); }}>移到底层</button>
            <hr />
            <button type="button" role="menuitem" disabled={selectedElements.length !== 1 || styleBlocked} onClick={() => { setCopiedStyle(copyableStyle(selectedElements[0]!)); setNotice("已复制样式"); setCtxMenu(null); }}>
              复制样式 <span>⌘⌥C</span>
            </button>
            <button type="button" role="menuitem" disabled={!copiedStyle || allLocked || styleBlocked} onClick={() => {
              if (copiedStyle) {
                patchSelectedAttrs(copiedStyle);
                setNotice("已粘贴样式");
              }
              setCtxMenu(null);
            }}>
              粘贴样式 <span>⌘⌥V</span>
            </button>
            <button type="button" role="menuitem" disabled={selectedElements.length === 0} onClick={() => { toggleLockSelected(); setCtxMenu(null); }}>
              {allLocked ? "解除锁定" : "锁定对象"} <span>⌘⇧L</span>
            </button>
            <hr />
            <button type="button" role="menuitem" className="is-danger" disabled={allLocked || branchLocked} onClick={() => { void deleteElementsById(selectedIds); setCtxMenu(null); }}>
              删除 <span>Del</span>
            </button>
          </div>
        </>
      )}

      {/* ==================== Modals & Side Drawers ==================== */}
      {frameDialog && <WhiteboardFrameDialog initial={frameSize} close={() => setFrameDialog(false)}
        place={size => {
          setFrameDialog(false); setFrameSize(size); setFramePoint(null); setSelectedIds([]); setTool("customFrame");
        }} />}
      {cardDialog && <CardDialog boardId={id} state={cardDialog} close={() => setCardDialog(null)} save={saveCard} />}
      {templatesModal.open && (
        <WhiteboardTemplatesDialog
          busy={saving}
          initialTab={templatesModal.tab}
          onInsertTemplate={handleInsertTemplate}
          onImportMermaid={handleImportMermaid}
          onClose={() => setTemplatesModal((prev) => ({ ...prev, open: false }))}
        />
      )}

      {historyOpen && (
        <WhiteboardHistoryDrawer
          key={nameRequest} kind="whiteboard" title={docTitle} nameRequest={nameRequest} onOpenArtifact={onOpenArtifact}
          id={id}
          revision={saving || state.offline || state.pendingCount || state.conflicts ? null : revision}
          busy={historyBusy}
          onRestore={(v) => void restoreHistoryVersion(v)}
          onClose={() => setHistoryOpen(false)}
        />
      )}

      {infoOpen && model && (
        <WhiteboardInfoDialog
          title={docTitle}
          id={id}
          revision={revision}
          model={model}
          commentCount={reviews.page?.threads.length}
          onClose={() => setInfoOpen(false)}
        />
      )}

      {shortcutsOpen && <WhiteboardShortcutsDialog onClose={() => setShortcutsOpen(false)} />}
    </main>
    </CardTargets>
  );
}

interface DockButtonProps extends ButtonHTMLAttributes<HTMLButtonElement> {
  active: boolean;
  label: string;
}

const DockButton = forwardRef<HTMLButtonElement, DockButtonProps>(function DockButton(
  { active, label, className, children, ...rest },
  ref,
) {
  return (
    <button
      ref={ref}
      type="button"
      className={["wb-dock__btn", active ? "is-active" : "", className].filter(Boolean).join(" ")}
      aria-label={label}
      aria-pressed={active}
      title={label}
      {...rest}
    >
      {children}
    </button>
  );
});
