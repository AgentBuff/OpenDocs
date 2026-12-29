/**
 * 首页工作台：雕塑感不规则悬浮外壳 + 可切换纵向/横向导航 + 4 列 KPI 概览 + 卡片/表格双视图 + ⌘K 命令面板 + 悬浮工具箱抽屉。
 *
 * 首页统一管理 Artifact；新建入口可以创建各领域资源，尚未接入专用编辑器的类型会明确提示，
 * 不伪装成可编辑的 Word 文档。
 */

import {newPage} from "./whiteboard/diagram.js";
import { renameSheetCommand } from "@open-office/spreadsheet-ui";
import { smartCommands } from "./spreadsheet/smartTable.js";
import { useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from "react";
import { directoryExpired, subscribeDirectory } from "./runtime/directoryAccess.js";
import { Select, THEME_OPTIONS, ThemeSwitcher, useDismissableLayer, useThemeRuntime } from "@open-office/ui";

import { FolderDialog, FolderPanel, useDirectory, type FolderAction } from "./WorkspaceFolders.js";
import { WorkspaceInbox } from "./WorkspaceInbox.js";
import { WorkspaceSpaces } from "./WorkspaceSpaces.js";
import { WorkspaceSearch } from "./WorkspaceSearch.js";
import {
  downloadAuthenticatedFile,
  formatTenantLabel,
  formatTenantTypeBadge,
  getCurrentActorId,
  useOptionalAuth,
} from "./auth/index.js";
import { api, type ArtifactKind, type ArtifactMeta } from "./api.js";
import { buildContentTemplateCommands, type ContentTemplateDescriptor } from "./toolbar/contentTemplates.js";
import { buildSpreadsheetTemplateCommands, type SpreadsheetTemplateDescriptor } from "./spreadsheet/spreadsheetDataTools.js";
import { buildDeckTemplateCommands, type DeckTemplateDescriptor } from "./presentation/presentationTemplates.js";
import { deleteSlideCommand } from "./presentation/commands.js";
import {
  buildWhiteboardTemplateCommands,
  type WhiteboardTemplateDescriptor,
} from "./whiteboard/whiteboardTemplates.js";
import {
  buildMindmapTemplateCommands,
  buildStarterMindmapCommands,
  type MindmapTemplateDescriptor,
} from "./mindmap/mindmapTemplates.js";
import {
  ArtifactIcon,
  BrandMark,
  ChevronDownIcon,
  ClockIcon,
  CloseIcon,
  DocIcon,
  DownloadIcon,
  FolderIcon,
  GridViewIcon,
  LayoutSwitchIcon,
  ListViewIcon,
  SignOutIcon,
  ToolboxIcon,
  PencilIcon,
  PlusIcon,
  RefreshIcon,
  SearchIcon,
  SettingsIcon,
  SidebarRailIcon,
  SparkIcon,
  StarIcon,
  StorageIcon,
  TrashIcon,
  UploadIcon,
} from "./icons/index.js";
import { FloatingNoticeStack, FloatingToast } from "./chrome/FloatingNotice.js";

const formatSize = (bytes: number) => {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
};

/** 今天的显示成时分，更早的显示成月-日 时:分——和常见网盘一致。 */
function formatTime(iso: string): string {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return "—";
  const now = new Date();
  const sameDay =
    date.getFullYear() === now.getFullYear() &&
    date.getMonth() === now.getMonth() &&
    date.getDate() === now.getDate();

  const pad = (n: number) => String(n).padStart(2, "0");
  const time = `${pad(date.getHours())}:${pad(date.getMinutes())}`;
  return sameDay ? time : `${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${time}`;
}

function localMidnight() {
  const now = new Date();
  return new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
}

function useLocalDay() {
  const [today, setToday] = useState(localMidnight);
  useEffect(() => {
    const tomorrow = new Date(today);
    tomorrow.setDate(tomorrow.getDate() + 1);
    const timer = window.setTimeout(() => setToday(localMidnight()), Math.max(1, tomorrow.getTime() - Date.now()));
    return () => window.clearTimeout(timer);
  }, [today]);
  return today;
}

function readStorage<T extends string>(key: string, fallback: T, valid: readonly T[]): T {
  try {
    const raw = window.localStorage.getItem(key);
    if (raw && (valid as readonly string[]).includes(raw)) return raw as T;
  } catch {
    // Ignore restricted storage environments.
  }
  return fallback;
}

function writeStorage(key: string, value: string): void {
  try {
    window.localStorage.setItem(key, value);
  } catch {
    // Ignore restricted storage environments.
  }
}

type ScopeTab = "all" | "recent" | "starred" | "folders" | "spaces";
type KindFilter = "all" | ArtifactKind;
type SortKey = "updatedAt" | "title" | "size";
type ViewMode = "table" | "card";
type NavLayoutMode = "side" | "top";

const CREATE_OPTIONS: readonly {
  kind: ArtifactKind;
  label: string;
  shortLabel: string;
  description: string;
  group: "professional" | "creative";
}[] = [
  { kind: "document", label: "文字文档", shortLabel: "文档", description: "文档、代码与表格", group: "professional" },
  { kind: "spreadsheet", label: "电子表格", shortLabel: "表格", description: "数据统计与公式", group: "professional" },
  { kind: "presentation", label: "演示文稿", shortLabel: "幻灯片", description: "演示文稿与提案", group: "professional" },
  { kind: "mindmap", label: "思维导图", shortLabel: "导图", description: "思路梳理与结构", group: "creative" },
  { kind: "whiteboard", label: "智能白板", shortLabel: "白板", description: "自由绘制与协作", group: "creative" },
];

const KIND_SEARCH = Object.fromEntries(
  CREATE_OPTIONS.map(({ kind, label, shortLabel }) => [kind, `${label} ${shortLabel} ${kind}`]),
);

const KIND_LABEL: Record<ArtifactKind, string> = Object.fromEntries(
  CREATE_OPTIONS.map(({ kind, label }) => [kind, label]),
) as Record<ArtifactKind, string>;

const KIND_SHORT: Record<ArtifactKind, string> = Object.fromEntries(
  CREATE_OPTIONS.map(({ kind, shortLabel }) => [kind, shortLabel]),
) as Record<ArtifactKind, string>;

const HOME_TEMPLATES: readonly (
  | { id: string; kind: "document"; templateId: ContentTemplateDescriptor["id"]; label: string; description: string }
  | { id: string; kind: "spreadsheet"; templateId: SpreadsheetTemplateDescriptor["id"]; label: string; description: string }
  | { id: string; kind: "presentation"; templateId: DeckTemplateDescriptor["id"]; label: string; description: string }
  | { id: string; kind: "whiteboard"; templateId: WhiteboardTemplateDescriptor["id"]; label: string; description: string }
  | { id: string; kind: "mindmap"; templateId: MindmapTemplateDescriptor["id"]; label: string; description: string }
)[] = [
  { id: "tpl-meeting", kind: "document", templateId: "meeting-notes", label: "会议纪要", description: "议题记录、参会表与行动待办" },
  { id: "tpl-workplan", kind: "document", templateId: "work-plan", label: "工作计划", description: "核心目标高亮块与阶段排期" },
  { id: "tpl-sales", kind: "spreadsheet", templateId: "sales", label: "销售业绩看板", description: "含 SUM/AVERAGE/SUMIFS 实时公式" },
  { id: "tpl-project", kind: "spreadsheet", templateId: "project", label: "项目进度跟踪表", description: "含状态下拉验证、复选框与完成率" },
  { id: "tpl-bizppt", kind: "presentation", templateId: "business-report", label: "商业汇报演示", description: "5 页完整方案：封面 + 目录 + 图表" },
  { id: "tpl-launchppt", kind: "presentation", templateId: "product-launch", label: "产品发布路演", description: "5 页暗夜极客风演示文稿" },
  { id: "tpl-wbflow", kind: "whiteboard", templateId: "flowchart", label: "业务流程图白板", description: "含开始、条件菱形判断、分支连线与分区" },
  { id: "tpl-wbswot", kind: "whiteboard", templateId: "swot", label: "SWOT 分析画布", description: "四象限战略分析框架与彩色便利贴集群" },
  { id: "tpl-mmplan", kind: "mindmap", templateId: "product-plan", label: "产品规划脑图", description: "经典左右分布思维导图与优先级图标" },
  { id: "tpl-mmokr", kind: "mindmap", templateId: "okr-tree", label: "季度 OKR 拆解", description: "逻辑图拆解目标 O、KR 与任务进度" },
];

function artifactDownloadExt(doc: ArtifactMeta): string {
  switch (doc.kind) {
    case "document": return "docx";
    case "spreadsheet": return "xlsx";
    case "presentation": return "pptx";
    case "whiteboard": return "svg";
    case "mindmap": return "svg";
  }
}

function artifactDownloadUrl(doc: ArtifactMeta): string {
  switch (doc.kind) {
    case "document": return api.exportDocument(doc.id, "docx");
    case "spreadsheet": return api.exportSpreadsheet(doc.id, "xlsx");
    case "presentation": return api.exportPresentation(doc.id, "pptx");
    case "whiteboard": return api.exportWhiteboard(doc.id, "originalOrSvg");
    case "mindmap": return api.exportMindmap(doc.id, "svg");
  }
}

interface Props {
  onOpen: (id: string, title: string, kind: ArtifactKind, warnings?: string[]) => void;
}

interface CommandEntry {
  id: string;
  label: string;
  meta: string;
  badge: string;
  kind?: ArtifactKind;
  run: () => void;
}

export function Home(props: Props) {
  const locked = useSyncExternalStore(subscribeDirectory, directoryExpired);
  if (locked) return null;
  return <WorkspaceContents {...props} />;
}

function WorkspaceContents({ onOpen }: Props) {
  const auth = useOptionalAuth();
  const actor = auth?.actor ?? null;
  const { theme, setTheme } = useThemeRuntime();
  const [flatFiles, setDocuments] = useState<ArtifactMeta[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [scope, setScope] = useState<ScopeTab>(() => new URLSearchParams(location.search).has("space") ? "spaces" : new URLSearchParams(location.search).has("folder") ? "folders" : "all");
  const [folder, setFolder] = useState<string | null>(() => {
    const id = new URLSearchParams(location.search).get("folder");
    return id && id !== "root" ? id : null;
  });
  const [folderAction, setFolderAction] = useState<FolderAction>();
  const [directoryRevision, setDirectoryRevision] = useState(0);
  const inSpaces = scope === "spaces";
  const inFolders = scope === "folders";
  const currentFolder = inFolders ? folder : null;
  const directory = useDirectory(inFolders || folderAction?.type === "file", directoryRevision);
  const documents = inFolders ? directory.artifacts : flatFiles;
  const folderAvailable = !inFolders || (directory.ready && (!folder || directory.index.has(folder)));
  useEffect(() => {
    const url = new URL(location.href);
    if (!inSpaces) { url.searchParams.delete("space"); url.searchParams.delete("spaceFolder"); }
    if (inFolders) url.searchParams.set("folder", folder ?? "root");
    else url.searchParams.delete("folder");
    history.replaceState(history.state, "", url);
  }, [inFolders, folder, inSpaces]);
  const [kindFilter, setKindFilter] = useState<KindFilter>("all");
  const [keyword, setKeyword] = useState("");
  const [searchOpen, setSearchOpen] = useState(false);
  const [modifiedDays, setModifiedDays] = useState(0);
  const today = useLocalDay();
  const [sort, setSort] = useState<{ key: SortKey; desc: boolean }>({
    key: "updatedAt",
    desc: true,
  });
  const [viewMode, setViewMode] = useState<ViewMode>(() =>
    readStorage("open-office.home-view", "table", ["table", "card"] as const),
  );
  const [navLayout, setNavLayout] = useState<NavLayoutMode>(() =>
    readStorage("open-office.nav-layout", "side", ["side", "top"] as const),
  );
  const [sidebarCollapsed, setSidebarCollapsed] = useState<boolean>(
    () => readStorage("open-office.sidebar-collapsed", "0", ["0", "1"] as const) === "1",
  );
  const [foldedGroups, setFoldedGroups] = useState<Record<string, boolean>>({});
  const [toolboxOpen, setToolboxOpen] = useState(false);
  const [accountMenuOpen, setAccountMenuOpen] = useState(false);
  const logoutDialog = useRef<HTMLDialogElement>(null);
  const [renaming, setRenaming] = useState<string | null>(null);
  const [createMenuOpen, setCreateMenuOpen] = useState(false);
  const [createTab, setCreateTab] = useState<"office" | "templates">("office");
  const [importMode, setImportMode] = useState<"audit" | "strict">(() =>
    readStorage("open-office.import-mode", "audit", ["audit", "strict"] as const),
  );
  const [commandOpen, setCommandOpen] = useState(false);
  const [commandQuery, setCommandQuery] = useState("");
  const [commandIndex, setCommandIndex] = useState(0);
  const fileInput = useRef<HTMLInputElement>(null);
  const commandInputRef = useRef<HTMLInputElement>(null);
  const updateImportMode = useCallback((mode: "audit" | "strict") => {
    setImportMode(mode);
    writeStorage("open-office.import-mode", mode);
  }, []);

  const refresh = useCallback(async () => {
    try {
      if (inFolders) setDirectoryRevision(n => n + 1);
      else setDocuments(await api.listArtifacts());
      setError(null);
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    }
  }, [inFolders]);

  useEffect(() => {
    if (!inFolders) void refresh();
  }, [inFolders, refresh]);

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent) => {
      if (searchOpen || folderAction || document.querySelector("dialog[open]")) return;
      if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "k") {
        event.preventDefault();
        setCommandOpen((open) => !open);
        setCommandQuery("");
        setCommandIndex(0);
      } else if (event.key === "Escape" && commandOpen) {
        setCommandOpen(false);
      } else if (event.key === "Escape" && accountMenuOpen) {
        setAccountMenuOpen(false);
      } else if (event.key === "Escape" && toolboxOpen) {
        setToolboxOpen(false);
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [accountMenuOpen, commandOpen, searchOpen, folderAction, toolboxOpen]);

  useEffect(() => {
    if (commandOpen) {
      window.setTimeout(() => commandInputRef.current?.focus(), 0);
    }
  }, [commandOpen]);

  const createMenuRef = useRef<HTMLDivElement>(null);
  useDismissableLayer({
    enabled: createMenuOpen,
    rootRef: createMenuRef,
    onDismiss: () => setCreateMenuOpen(false),
  });

  const topAccountRef = useRef<HTMLDivElement>(null);
  useDismissableLayer({
    enabled: accountMenuOpen,
    rootRef: topAccountRef,
    onDismiss: () => setAccountMenuOpen(false),
  });

  const renderAccountPopover = () => (
    <div
      className="account-popover"
      role="dialog"
      aria-label="工作区设置"
    >
      {actor && auth && (
        <div className="account-popover__head">
          <div className="account-popover__identity">
            <strong>{actor.displayName}</strong>
            <small>
              @{actor.username} · {formatTenantTypeBadge(actor)} {formatTenantLabel(actor)}
            </small>
          </div>
          <button type="button" className="account-signout" onClick={() => {
            topAccountRef.current?.querySelector("button")?.focus();
            setAccountMenuOpen(false);
            logoutDialog.current?.showModal();
          }}>
            <SignOutIcon />退出登录
          </button>
        </div>
      )}

      {actor && auth && (
        <div className="account-popover__section">
          <a
            className="account-popover__action"
            href={auth.config.coreConsoleUrl}
            target="_blank"
            rel="noopener noreferrer"
            onClick={() => setAccountMenuOpen(false)}
          >
            <span>AgentBuff Core 控制台</span>
            <span aria-hidden="true">↗</span>
          </a>
        </div>
      )}

      <div className="account-popover__section">
        <span className="account-popover__label">工作区设置</span>
        <label className="account-popover__field">
          <span className="account-popover__field-title">导入策略</span>
          <Select
            size="sm"
            aria-label="导入策略"
            value={importMode}
            disabled={busy}
            onChange={(event) => updateImportMode(event.target.value as "audit" | "strict")}
          >
            <option value="audit">兼容导入并报告降级</option>
            <option value="strict">有损内容直接拒绝</option>
          </Select>
          <span className="account-popover__hint">
            {importMode === "audit"
              ? "兼容导入保留内容，并在存在格式差异时弹出提示"
              : "严格校验模式，遇到未支持特性时阻止导入"}
          </span>
        </label>
      </div>

      <div className="account-popover__section">
        <span className="account-popover__label">界面偏好</span>
        <div className="account-popover__pref-block">
          <span className="account-popover__field-title">外观主题</span>
          <div className="account-popover__seg account-popover__seg--themes" role="group" aria-label="外观主题">
            {THEME_OPTIONS.map((opt) => (
              <button
                key={opt.id}
                type="button"
                className={theme === opt.id ? "is-active" : ""}
                aria-pressed={theme === opt.id}
                onClick={() => setTheme(opt.id)}
              >
                <span
                  className="account-popover__swatch"
                  aria-hidden="true"
                  style={{ backgroundColor: opt.swatch, borderColor: opt.swatchBorder }}
                />
                <span>{opt.label}</span>
              </button>
            ))}
          </div>
        </div>
        <div className="account-popover__pref-row">
          <span>导航布局</span>
          <div className="account-popover__seg" role="group" aria-label="导航布局">
            <button
              type="button"
              className={navLayout === "side" ? "is-active" : ""}
              onClick={() => {
                if (navLayout !== "side") {
                  setAccountMenuOpen(false);
                  toggleNavLayout();
                }
              }}
            >
              左侧栏
            </button>
            <button
              type="button"
              className={navLayout === "top" ? "is-active" : ""}
              onClick={() => {
                if (navLayout !== "top") {
                  setAccountMenuOpen(false);
                  toggleNavLayout();
                }
              }}
            >
              顶部栏
            </button>
          </div>
        </div>
        <div className="account-popover__pref-row">
          <span>默认视图</span>
          <div className="account-popover__seg" role="group" aria-label="默认视图">
            <button
              type="button"
              className={viewMode === "table" ? "is-active" : ""}
              onClick={() => updateViewMode("table")}
            >
              表格
            </button>
            <button
              type="button"
              className={viewMode === "card" ? "is-active" : ""}
              onClick={() => updateViewMode("card")}
            >
              卡片
            </button>
          </div>
        </div>
      </div>

      <div className="account-popover__foot">
        <button
          type="button"
          className="account-popover__action"
          onClick={() => {
            setAccountMenuOpen(false);
            setToolboxOpen(true);
          }}
        >
          <ToolboxIcon />
          <span>工作区工具箱与存储概览</span>
        </button>
      </div>
    </div>
  );

  const run = useCallback(
    async (action: () => Promise<void>) => {
      setBusy(true);
      try {
        await action();
        await refresh();
        setError(null);
      } catch (e) {
        setError(e instanceof Error ? e.message : String(e));
      } finally {
        setBusy(false);
      }
    },
    [refresh],
  );

  const openArtifact = useCallback(
    (doc: ArtifactMeta) => {
      onOpen(doc.id, doc.title, doc.kind);
    },
    [onOpen],
  );

  const handleCreate = useCallback(
    (kind: ArtifactKind = "document") => {
      setCreateMenuOpen(false);
      void run(async () => {
        const meta = await api.create(kind, undefined, undefined, currentFolder ?? undefined);
        if (kind === "mindmap") {
          const snapshot = await api.getArtifact(meta.id);
          const { commands } = buildStarterMindmapCommands(null);
          await api.submitTransaction(meta.id, {
            protocolVersion: 1,
            transactionId: crypto.randomUUID?.() ?? `init-${Date.now()}`,
            intentId: `init-${meta.id}`,
            artifactId: meta.id,
            actorId: getCurrentActorId(),
            baseRevision: snapshot.artifact.revision,
            origin: "local",
            commands: commands.map((cmd, idx) => ({ commandId: `init-${idx}`, typeId: cmd.typeId, payload: cmd.payload })),
          });
        }
        onOpen(meta.id, meta.title, kind);
      });
    },
    [onOpen, run, currentFolder],
  );

  const handleCreateFromTemplate = useCallback(
    (template: (typeof HOME_TEMPLATES)[number]) => {
      setCreateMenuOpen(false);
      void run(async () => {
        const transactionId = crypto.randomUUID?.() ?? `tpl-${Date.now()}`;
        const meta = await api.create(template.kind, template.label, { templateId: template.id, transactionId }, currentFolder ?? undefined);
        const snapshot = await api.getArtifact(meta.id);
        let commands: Array<{ commandId: string; typeId: string; payload: unknown }> = [];
        if (template.kind === "document" && snapshot.artifact.payload.kind === "document") {
          const initialRootId = snapshot.artifact.payload.data.root[0];
          const built = buildContentTemplateCommands(template.templateId, null, 0);
          commands = built.commands.map((cmd, idx) => ({
            commandId: `tpl-${idx}`,
            typeId: `document.${cmd.type}`,
            payload: cmd,
          }));
          if (initialRootId && commands.length > 0) {
            commands.push({
              commandId: "tpl-del-init",
              typeId: "document.deleteBlock",
              payload: { type: "deleteBlock", blockId: initialRootId },
            });
          }
        } else if (template.kind === "spreadsheet" && snapshot.artifact.payload.kind === "spreadsheet") {
          const sheetId = snapshot.artifact.payload.data.sheets[0]?.id;
          if (sheetId) {
            commands = buildSpreadsheetTemplateCommands(sheetId, template.templateId).map((cmd, idx) => ({
              commandId: `tpl-${idx}`,
              typeId: cmd.typeId,
              payload: cmd.payload,
            }));
          }
        } else if (template.kind === "presentation" && snapshot.artifact.payload.kind === "presentation") {
          const initialSlides = snapshot.artifact.payload.data.slides.map((s) => s.id);
          const built = buildDeckTemplateCommands(template.templateId, 0, snapshot.artifact.payload.data.pageSpec);
          const allCmds = [...built.commands, ...initialSlides.map((sid) => deleteSlideCommand(sid))];
          commands = allCmds.map((cmd, idx) => ({
            commandId: `tpl-${idx}`,
            typeId: cmd.typeId,
            payload: cmd.payload,
          }));
        } else if (template.kind === "whiteboard" && snapshot.artifact.payload.kind === "whiteboard") {
          const built = buildWhiteboardTemplateCommands(template.templateId, 0, 120, 100);
          commands = built.commands.map((cmd, idx) => ({
            commandId: `tpl-${idx}`,
            typeId: cmd.typeId,
            payload: cmd.payload,
          }));
        } else if (template.kind === "mindmap" && snapshot.artifact.payload.kind === "mindmap") {
          const built = buildMindmapTemplateCommands(template.templateId, snapshot.artifact.payload.data.root);
          commands = built.commands.map((cmd, idx) => ({
            commandId: `tpl-${idx}`,
            typeId: cmd.typeId,
            payload: cmd.payload,
          }));
        }
        if (commands.length > 0) {
          await api.submitTransaction(meta.id, {
            protocolVersion: 1,
            transactionId,
            intentId: `tpl-${meta.id}`,
            artifactId: meta.id,
            actorId: getCurrentActorId(),
            baseRevision: snapshot.artifact.revision,
            origin: "local",
            commands,
          });
        }
        onOpen(meta.id, meta.title, template.kind);
      });
    },
    [onOpen, run, currentFolder],
  );

  const handleUpload = useCallback(
    (file: File) => {
      void run(async () => {
        const { artifact: meta, warnings } = await api.upload(file, importMode, currentFolder ?? undefined);
        onOpen(meta.id, meta.title, meta.kind, warnings);
      }).finally(() => {
        // 清空输入框，否则重复选择同一个文件不会触发 change。
        if (fileInput.current) fileInput.current.value = "";
      });
    },
    [importMode, onOpen, run, currentFolder],
  );

  const toggleStar = useCallback(
    (doc: ArtifactMeta) => {
      void run(() => api.patch(doc.id, { starred: !doc.starred }).then(() => undefined));
    },
    [run],
  );

  const rename = useCallback(
    (doc: ArtifactMeta, title: string) => {
      setRenaming(null);
      if (!title.trim() || title === doc.title) return;
      void run(() => api.patch(doc.id, { title }).then(() => undefined));
    },
    [run],
  );

  const remove = useCallback(
    (doc: ArtifactMeta) => {
      void run(() => api.remove(doc.id));
    },
    [run],
  );

  const updateViewMode = (mode: ViewMode) => {
    setViewMode(mode);
    writeStorage("open-office.home-view", mode);
  };

  const toggleNavLayout = useCallback(() => {
    setNavLayout((current) => {
      const next: NavLayoutMode = current === "side" ? "top" : "side";
      writeStorage("open-office.nav-layout", next);
      return next;
    });
  }, []);

  const toggleSidebarCollapsed = () => {
    setSidebarCollapsed((current) => {
      const next = !current;
      writeStorage("open-office.sidebar-collapsed", next ? "1" : "0");
      return next;
    });
  };

  const toggleGroupFold = (key: string) => {
    setFoldedGroups((prev) => ({ ...prev, [key]: !prev[key] }));
  };

  const kindCounts = useMemo(() => {
    const counts: Record<ArtifactKind, number> = {
      document: 0,
      spreadsheet: 0,
      presentation: 0,
      mindmap: 0,
      whiteboard: 0,
    };
    for (const doc of documents) {
      counts[doc.kind] = (counts[doc.kind] ?? 0) + 1;
    }
    return counts;
  }, [documents]);

  const starredCount = useMemo(() => documents.filter((d) => d.starred).length, [documents]);
  const tomorrow = useMemo(() => {
    const date = new Date(today);
    return date.setDate(date.getDate() + 1);
  }, [today]);
  const todayCount = useMemo(() => documents.filter((d) => {
    const time = Date.parse(d.updatedAt);
    return time >= today && time < tomorrow;
  }).length, [documents, today, tomorrow]);
  const totalSize = useMemo(() => documents.reduce((sum, doc) => sum + doc.size, 0), [documents]);

  const starredRate = documents.length ? Math.round((starredCount / documents.length) * 100) : 0;

  const latestDoc = useMemo(() => {
    if (documents.length === 0) return null;
    return [...documents].sort((a, b) => Date.parse(b.updatedAt) - Date.parse(a.updatedAt))[0];
  }, [documents]);

  const dominantKind = useMemo(() => {
    const entries = (Object.entries(kindCounts) as [ArtifactKind, number][]).sort((a, b) => b[1] - a[1]);
    return entries[0]?.[1] > 0 ? entries[0][0] : "document";
  }, [kindCounts]);

  const activeKindTotal = useMemo(
    () => (Object.values(kindCounts) as number[]).filter((count) => count > 0).length,
    [kindCounts],
  );

  const visible = useMemo(() => {
    const terms = keyword.trim().toLowerCase().split(/\s+/).filter(Boolean);
    const start = new Date(today);
    start.setDate(start.getDate() + 1 - modifiedDays);
    const filtered = documents.filter((doc) => {
      if (inFolders && (!folderAvailable || (directory.locations.get(doc.id) ?? null) !== folder)) return false;
      if (scope === "starred" && !doc.starred) return false;
      if (kindFilter !== "all" && doc.kind !== kindFilter) return false;
      if (modifiedDays) {
        const modified = Date.parse(doc.updatedAt);
        if (!(modified >= start.getTime() && modified < tomorrow)) return false;
      }
      if (!terms.length) return true;
      const haystack = `${doc.title} ${KIND_SEARCH[doc.kind]} ${doc.id}`.toLowerCase();
      return terms.every((term) => haystack.includes(term));
    });

    // Choose the most recently modified matches before ordering the visible rows.
    const newestFirst = (a: ArtifactMeta, b: ArtifactMeta) => Date.parse(b.updatedAt) - Date.parse(a.updatedAt);
    const matches = scope === "recent" ? filtered.sort(newestFirst).slice(0, 18) : filtered;
    const direction = sort.desc ? -1 : 1;
    return matches.sort((a, b) => {
      switch (sort.key) {
        case "title":
          return a.title.localeCompare(b.title, "zh-CN") * direction;
        case "size":
          return (a.size - b.size) * direction;
        default:
          return newestFirst(b, a) * direction;
      }
    });
  }, [documents, keyword, kindFilter, modifiedDays, scope, sort, today, tomorrow, directory, folderAvailable, folder, inFolders]);

  const sortBy = (key: SortKey) =>
    setSort((current) =>
      current.key === key ? { key, desc: !current.desc } : { key, desc: true },
    );

  const sortMark = (key: SortKey) => (sort.key === key ? (sort.desc ? " ↓" : " ↑") : "");

  const currentSectionTitle = useMemo(() => {
    if (scope === "spaces") return "共享空间";
    if (scope === "folders") return "个人文件夹";
    if (kindFilter !== "all") return KIND_LABEL[kindFilter];
    if (scope === "starred") return "我的收藏";
    if (scope === "recent") return "最近更新";
    return "工作台文档";
  }, [kindFilter, scope]);

  const currentSectionDesc = useMemo(() => {
    if (scope === "spaces") return "与成员共同整理和编辑文件，按文件夹分配权限。";
    if (scope === "folders") return "按目录整理文件，新建和导入的内容将保存在当前位置。";
    if (kindFilter !== "all") {
      const opt = CREATE_OPTIONS.find((item) => item.kind === kindFilter);
      return `${opt?.description ?? ""}，共 ${kindCounts[kindFilter]} 个${KIND_LABEL[kindFilter]}，点击即可进入在线编辑。`;
    }
    if (scope === "starred") return "置顶收藏的核心资料与高频文档，随时一键直达继续协作。";
    if (scope === "recent") return "显示符合筛选条件的最近 18 个文件，排序只改变显示顺序。";
    return "统一管理文字文档、电子表格、演示文稿、思维导图与智能白板，点击即可在线编辑与导出。";
  }, [kindCounts, kindFilter, scope]);

  const breadcrumbTrail = useMemo(() => {
    const trail = ["首页", "工作台"];
    if (kindFilter !== "all") trail.push(KIND_LABEL[kindFilter]);
    else if (scope === "starred") trail.push("我的收藏");
    else if (scope === "recent") trail.push("最近更新");
    else if (scope === "spaces") trail.push("共享空间");
    else if (scope === "folders") trail.push("个人文件夹");
    else trail.push("全部文件");
    return trail;
  }, [kindFilter, scope]);

  const commandEntries = useMemo<CommandEntry[]>(() => {
    const q = commandQuery.trim().toLowerCase();
    const docHits: CommandEntry[] = documents
      .filter((doc) => !q || `${doc.title} ${KIND_SEARCH[doc.kind]} ${doc.id}`.toLowerCase().includes(q))
      .slice(0, 8)
      .map((doc) => ({
        id: `doc:${doc.id}`,
        label: doc.title,
        meta: `${KIND_LABEL[doc.kind]} · ${formatTime(doc.updatedAt)}`,
        badge: KIND_SHORT[doc.kind],
        kind: doc.kind,
        run: () => {
          setCommandOpen(false);
          openArtifact(doc);
        },
      }));

    const quickActions: CommandEntry[] = [
      ...CREATE_OPTIONS.map((opt) => ({
        id: `create:${opt.kind}`,
        label: `新建${opt.label}`,
        meta: opt.description,
        badge: "新建",
        kind: opt.kind,
        run: () => {
          setCommandOpen(false);
          handleCreate(opt.kind);
        },
      })),
      {
        id: "action:upload",
        label: "上传导入本地文件",
        meta: ".pdf / .doc / .docx / .xlsx / .pptx / .md / mindmap",
        badge: "导入",
        run: () => {
          setCommandOpen(false);
          fileInput.current?.click();
        },
      },
      {
        id: "action:layout",
        label: navLayout === "side" ? "切换为顶部横向导航" : "切换为左侧纵向导航",
        meta: "导航布局",
        badge: "布局",
        run: () => {
          setCommandOpen(false);
          toggleNavLayout();
        },
      },
      ...THEME_OPTIONS.map((opt) => ({
        id: `action:theme:${opt.id}`,
        label: `切换至${opt.label}主题`,
        meta: theme === opt.id ? "当前主题" : opt.description,
        badge: "主题",
        run: () => {
          setCommandOpen(false);
          setTheme(opt.id);
        },
      })),
    ].filter((entry) => !q || `${entry.label} ${entry.meta} ${entry.badge}`.toLowerCase().includes(q));

    return [...docHits, ...quickActions];
  }, [commandQuery, documents, handleCreate, navLayout, openArtifact, setTheme, theme, toggleNavLayout]);

  const safeCommandIndex = Math.min(commandIndex, Math.max(0, commandEntries.length - 1));

  const visitFolder = (id: string | null) => {
    setScope("folders");
    setFolder(id);
    setKindFilter("all");
    setModifiedDays(0);
    setKeyword("");
  };

  const selectAllOverview = () => {
    setScope("all");
    setKindFilter("all");
  };

  const selectScope = (next: ScopeTab) => {
    setScope(next);
    setKindFilter("all");
  };

  const selectKind = (kind: ArtifactKind) => {
    setScope("all");
    setKindFilter((current) => (current === kind ? "all" : kind));
  };

  const shellClassName = [
    "home",
    navLayout === "top" ? "home--top-nav" : "home--side-nav",
    navLayout === "side" && sidebarCollapsed ? "is-collapsed" : "",
  ]
    .filter(Boolean)
    .join(" ");

  return (
    <div className={shellClassName}>
      {actor && auth && (
        <dialog ref={logoutDialog} className="office-signout" aria-labelledby="office-signout-title">
          <h2 id="office-signout-title">退出登录</h2>
          <p>
            当前账号为 <strong>{actor.displayName}</strong>（{formatTenantLabel(actor)}）。
            退出将通过 AgentBuff Core 终止统一单点登录会话，请确认未保存的更改已提交。
          </p>
          <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
            <button
              className="btn btn--primary"
              type="button"
              onClick={() => {
                logoutDialog.current?.close();
                auth.logout();
              }}
            >
              退出统一登录
            </button>
            <button className="btn btn--ghost" type="button" onClick={() => logoutDialog.current?.close()}>
              取消
            </button>
          </div>
        </dialog>
      )}
      {/* 全局隐藏文件选择器，供侧栏、顶栏、新建菜单和工具箱共用 */}
      <input
        ref={fileInput}
        type="file"
        accept=".pdf,.doc,.docx,.xlsx,.pptx,.mindmap.json,.whiteboard.json,.json,.md,.opmm,.mm,.xmind"
        hidden
        disabled={busy}
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) handleUpload(file);
        }}
      />

      {/* ==================== 左侧雕塑感不规则导航栏 ==================== */}
      {navLayout === "side" && (
        <aside className="sidebar" aria-label="主导航">
          <div className="sidebar__head">
            <div className="sidebar__brand-island">
              <button
                type="button"
                className="sidebar__brand"
                onClick={selectAllOverview}
                title="回到工作台全部文件"
              >
                <BrandMark className="sidebar__logo-svg" />
                {!sidebarCollapsed && (
                  <span className="sidebar__wordmark">
                    <span className="sidebar__name">
                      AgentBuff <em>Office</em>
                    </span>
                  </span>
                )}
              </button>
              {!sidebarCollapsed && (
                <button
                  type="button"
                  className="sidebar__brand-collapse"
                  onClick={toggleSidebarCollapsed}
                  aria-label="收起左侧菜单"
                  title="收起左侧菜单"
                >
                  <SidebarRailIcon collapsed={false} />
                </button>
              )}
            </div>
          </div>

          <nav className="sidebar__nav">
            {/* 独立置顶概览 Hero 胶囊，打破传统直筒列表 */}
            <div className="sidebar__hero-slot">
              <button
                type="button"
                className={`sidebar__link sidebar__link--hero${scope === "all" && kindFilter === "all" ? " is-active" : ""}`}
                onClick={selectAllOverview}
                title="工作台概览"
              >
                <span className="sidebar__icon-wrap">
                  <FolderIcon />
                </span>
                {!sidebarCollapsed && (
                  <>
                    <span className="sidebar__text">工作台概览</span>
                    <span className="sidebar__hero-dot" aria-hidden="true" />
                  </>
                )}
              </button>
            </div>

            {/* 分组 1：工作台视图 */}
            <div
              className={`sidebar__group${foldedGroups.workspace ? " is-folded" : ""}${scope !== "all" && kindFilter === "all" ? " has-active" : ""}`}
            >
              {!sidebarCollapsed ? (
                <button
                  type="button"
                  className="sidebar__group-toggle"
                  onClick={() => toggleGroupFold("workspace")}
                >
                  <span className="sidebar__group-label">工作</span>
                  <span className="sidebar__group-line" aria-hidden="true" />
                  <ChevronDownIcon className="sidebar__chevron" />
                </button>
              ) : (
                <div className="sidebar__divider-compact" />
              )}
              {(!foldedGroups.workspace || sidebarCollapsed) && (
                <div className="sidebar__group-items">
                  <button
                    type="button"
                    className={`sidebar__link${scope === "recent" && kindFilter === "all" ? " is-active" : ""}`}
                    onClick={() => selectScope("recent")}
                    title="最近更新"
                  >
                    <span className="sidebar__icon-wrap">
                      <ClockIcon />
                    </span>
                    {!sidebarCollapsed && (
                      <>
                        <span className="sidebar__text">最近更新</span>
                        <span className="sidebar__count">{Math.min(documents.length, 18)}</span>
                      </>
                    )}
                  </button>
                  <button
                    type="button"
                    className={`sidebar__link${scope === "starred" && kindFilter === "all" ? " is-active" : ""}`}
                    onClick={() => selectScope("starred")}
                    title="我的收藏"
                  >
                    <span className="sidebar__icon-wrap">
                      <StarIcon filled={scope === "starred"} />
                    </span>
                    {!sidebarCollapsed && (
                      <>
                        <span className="sidebar__text">我的收藏</span>
                        <span className="sidebar__count">{starredCount}</span>
                      </>
                    )}
                  </button>
                </div>
              )}
            </div>

            {/* 分组 2：按文档形态筛选 */}
            <div
              className={`sidebar__group${foldedGroups.kinds ? " is-folded" : ""}${kindFilter !== "all" ? " has-active" : ""}`}
            >
              {!sidebarCollapsed ? (
                <button
                  type="button"
                  className="sidebar__group-toggle"
                  onClick={() => toggleGroupFold("kinds")}
                >
                  <span className="sidebar__group-label">文档形态</span>
                  <span className="sidebar__group-line" aria-hidden="true" />
                  <ChevronDownIcon className="sidebar__chevron" />
                </button>
              ) : (
                <div className="sidebar__divider-compact" />
              )}
              {(!foldedGroups.kinds || sidebarCollapsed) && (
                <div className="sidebar__group-items">
                  {CREATE_OPTIONS.map((option) => (
                    <button
                      key={option.kind}
                      type="button"
                      className={`sidebar__link${kindFilter === option.kind ? " is-active" : ""}`}
                      onClick={() => selectKind(option.kind)}
                      title={option.label}
                    >
                      <span className={`sidebar__icon-wrap sidebar__icon-wrap--${option.kind}`}>
                        <ArtifactIcon kind={option.kind} />
                      </span>
                      {!sidebarCollapsed && (
                        <>
                          <span className="sidebar__text">{option.label}</span>
                          <span className="sidebar__count">{kindCounts[option.kind]}</span>
                        </>
                      )}
                    </button>
                  ))}
                </div>
              )}
            </div>

          </nav>
        </aside>
      )}

      {/* ==================== 右侧 Inset 悬浮主舞台 ==================== */}
      <div className="stage-wrap">
        <div className="stage">
          {/* 分段悬浮岛顶栏 */}
          <header className={`stage-topbar${navLayout === "top" ? " is-top-nav" : ""}`}>
            <div className="topbar-left-group">
              {navLayout === "top" && (
                <button
                  type="button"
                  className="topbar-island topbar-brand-island"
                  onClick={selectAllOverview}
                  title="回到全部文件"
                >
                  <BrandMark className="topbar-brand-svg" />
                  <span className="sidebar__name">
                    AgentBuff <em>Office</em>
                  </span>
                </button>
              )}

              <div className="topbar-island topbar-context-island">
                {navLayout === "side" && sidebarCollapsed && (
                  <>
                    <button
                      type="button"
                      className="sidebar-rail-toggle"
                      onClick={toggleSidebarCollapsed}
                      aria-label="展开左侧菜单"
                      title="展开左侧菜单"
                    >
                      <SidebarRailIcon collapsed />
                    </button>
                    <span className="island-sep" aria-hidden="true" />
                  </>
                )}
                <nav className="topbar-breadcrumb" aria-label="面包屑">
                  {breadcrumbTrail.map((crumb, idx) => (
                    <span key={crumb} className="topbar-breadcrumb__item">
                      {idx > 0 && <span className="topbar-breadcrumb__sep">/</span>}
                      <span className={idx === breadcrumbTrail.length - 1 ? "is-current" : ""}>
                        {crumb}
                      </span>
                    </span>
                  ))}
                </nav>
              </div>
            </div>

            {/* 顶部横向导航模式：严格水平居中的悬浮菜单岛 */}
            {navLayout === "top" && (
              <nav className="topbar-island top-mega-nav" aria-label="顶部横向导航">
                <button
                  type="button"
                  className={`top-nav-item${scope === "all" && kindFilter === "all" ? " is-active" : ""}`}
                  onClick={selectAllOverview}
                >
                  <FolderIcon />
                  <span>全部</span>
                </button>
                <button
                  type="button"
                  className={`top-nav-item${scope === "starred" && kindFilter === "all" ? " is-active" : ""}`}
                  onClick={() => selectScope("starred")}
                >
                  <StarIcon filled={scope === "starred"} />
                  <span>收藏</span>
                </button>
                {CREATE_OPTIONS.map((option) => (
                  <button
                    key={option.kind}
                    type="button"
                    className={`top-nav-item${kindFilter === option.kind ? " is-active" : ""}`}
                    onClick={() => selectKind(option.kind)}
                  >
                    <ArtifactIcon kind={option.kind} />
                    <span>{option.shortLabel}</span>
                  </button>
                ))}
              </nav>
            )}

            {/* 右侧工具岛：⌘K 命令面板 + 刷新 / 主题 / 布局切换 / 工具箱 */}
            <div className="topbar-actions">
              <button
                type="button"
                className="command-trigger"
                onClick={() => {
                  setCommandOpen(true);
                  setCommandQuery("");
                  setCommandIndex(0);
                }}
                aria-label="打开命令搜索面板"
              >
                <SearchIcon className="command-search-icon" />
                <span className="command-placeholder">搜索或命令...</span>
                <span className="command-kbd" aria-hidden="true">
                  <kbd>⌘</kbd>
                  <kbd>K</kbd>
                </span>
              </button>

              <div className="topbar-island topbar-tools-pod">
                <WorkspaceInbox />
                <button
                  type="button"
                  className="tool-pod-btn"
                  onClick={() => void refresh()}
                  disabled={busy}
                  aria-label="刷新文件列表"
                  title="刷新文件列表"
                >
                  <RefreshIcon />
                </button>
                <ThemeSwitcher
                  className="home-theme-switcher"
                  align="end"
                  placement="bottom"
                />
                <span className="pod-sep" aria-hidden="true" />
                <button
                  type="button"
                  className="tool-pod-btn tool-pod-btn--accent"
                  onClick={toggleNavLayout}
                  aria-label={navLayout === "side" ? "切换为顶部横向导航" : "切换为左侧纵向导航"}
                  title={navLayout === "side" ? "切换为顶部横向导航" : "切换为左侧纵向导航"}
                >
                  <LayoutSwitchIcon mode={navLayout} />
                </button>
                <button
                  type="button"
                  className={`tool-pod-btn${toolboxOpen ? " is-active" : ""}`}
                  onClick={() => setToolboxOpen((open) => !open)}
                  aria-pressed={toolboxOpen}
                  aria-label={toolboxOpen ? "收起工具箱" : "打开工具箱"}
                  title={toolboxOpen ? "收起工具箱" : "打开工具箱"}
                >
                  <ToolboxIcon />
                </button>
              </div>

              {actor && auth && (
                <a
                  className="topbar-tenant-pill"
                  href={auth.config.coreConsoleUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                  title="打开 AgentBuff Core 控制台管理租户与账号"
                >
                  <span className="topbar-tenant-pill__dot" aria-hidden="true" />
                  <span>{formatTenantLabel(actor)}</span>
                  <span className="topbar-tenant-pill__tag">{formatTenantTypeBadge(actor)}</span>
                </a>
              )}

              <div className="topbar-account" ref={topAccountRef}>
                <button
                  type="button"
                  className={`topbar-avatar-btn${accountMenuOpen ? " is-open" : ""}`}
                  onClick={() => setAccountMenuOpen(open => !open)}
                  aria-expanded={accountMenuOpen}
                  aria-haspopup="dialog"
                  aria-label={actor ? "账号菜单，" + actor.displayName : "工作区设置"}
                  title={actor ? `${actor.displayName} · 工作区设置与退出登录` : "工作区设置与导入配置"}
                >
                  {actor ? (
                    <>
                      <span className="dock-avatar" aria-hidden="true">
                        {Array.from(actor.displayName || actor.username)[0]}
                        <span className="dock-online-dot" />
                      </span>
                      <ChevronDownIcon className="topbar-account-caret" />
                    </>
                  ) : (
                    <SettingsIcon className="topbar-settings-icon" />
                  )}
                </button>
                {accountMenuOpen && renderAccountPopover()}
              </div>
            </div>
          </header>

          {/* 主内容滚动区 */}
          <main className="stage-main">
            {/* 页面主标题与操作区 */}
            <div className="page-head">
              <div>
                <h1 className="page-title">{currentSectionTitle}</h1>
                <p className="page-desc">{currentSectionDesc}</p>
              </div>
              {!inSpaces && <div className="head-actions">
                <button
                  type="button"
                  className="btn"
                  disabled={busy}
                  onClick={() => fileInput.current?.click()}
                >
                  <UploadIcon />
                  导入文件
                </button>

                <div className="create-menu" ref={createMenuRef}>
                  <button
                    type="button"
                    className="btn btn--primary"
                    onClick={() => setCreateMenuOpen((open) => !open)}
                    disabled={busy}
                    aria-expanded={createMenuOpen}
                  >
                    <PlusIcon />
                    新建文件
                    <ChevronDownIcon className="create-menu__chevron" />
                  </button>

                  {createMenuOpen && (
                    <div className="create-menu__popover" role="dialog" aria-label="新建文件类型">
                      <div className="create-menu__tabs" role="tablist" aria-label="创建类型">
                        <button
                          className={`create-menu__tab${createTab === "office" ? " is-active" : ""}`}
                          type="button"
                          role="tab"
                          aria-selected={createTab === "office"}
                          aria-controls="create-menu-office-panel"
                          onClick={() => setCreateTab("office")}
                        >
                          在线文档
                        </button>
                        <button
                          className={`create-menu__tab${createTab === "templates" ? " is-active" : ""}`}
                          type="button"
                          role="tab"
                          aria-selected={createTab === "templates"}
                          aria-controls="create-menu-templates-panel"
                          onClick={() => setCreateTab("templates")}
                        >
                          模板新建
                        </button>
                      </div>
                      {createTab === "office" ? (
                        <div id="create-menu-office-panel" role="tabpanel" aria-label="在线文档">
                          <div className="create-menu__section-label">专业文档</div>
                          <div className="create-menu__grid">
                            {CREATE_OPTIONS.filter((option) => option.group === "professional").map(
                              (option) => (
                                <button
                                  key={option.kind}
                                  className="create-menu__item"
                                  type="button"
                                  role="menuitem"
                                  onClick={() => handleCreate(option.kind)}
                                  disabled={busy}
                                >
                                  <span
                                    className={`create-menu__icon create-menu__icon--${option.kind}`}
                                  >
                                    <ArtifactIcon kind={option.kind} />
                                  </span>
                                  <span className="create-menu__copy">
                                    <strong>{option.shortLabel}</strong>
                                    <small>{option.description}</small>
                                  </span>
                                </button>
                              ),
                            )}
                          </div>
                          <div className="create-menu__section-label">创新协作</div>
                          <div className="create-menu__grid">
                            {CREATE_OPTIONS.filter((option) => option.group === "creative").map(
                              (option) => (
                                <button
                                  key={option.kind}
                                  className="create-menu__item"
                                  type="button"
                                  role="menuitem"
                                  onClick={() => handleCreate(option.kind)}
                                  disabled={busy}
                                >
                                  <span
                                    className={`create-menu__icon create-menu__icon--${option.kind}`}
                                  >
                                    <ArtifactIcon kind={option.kind} />
                                  </span>
                                  <span className="create-menu__copy">
                                    <strong>{option.shortLabel}</strong>
                                    <small>{option.description}</small>
                                  </span>
                                </button>
                              ),
                            )}
                            <button className="create-menu__item" type="button" role="menuitem" disabled={busy} onClick={() => {
                              setCreateMenuOpen(false);
                              void run(async () => {
                                const file = await api.create("whiteboard", "未命名流程图", undefined, currentFolder ?? undefined);
                                await api.submitTransaction(file.id, {
                                  protocolVersion: 1, transactionId: crypto.randomUUID(), intentId: "diagram-" + file.id,
                                  actorId: getCurrentActorId(), artifactId: file.id, baseRevision: file.version, origin: "local",
                                  commands: [{commandId:"page", typeId:"whiteboard.addElement",
                                    payload:{type:"addElement",element:newPage(),index:0}}],
                                });
                                onOpen(file.id, file.title, file.kind);
                              });
                            }}>
                              <span className="create-menu__icon create-menu__icon--whiteboard">
                                <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" aria-hidden="true">
                                  <path d="M12 2l6 4-6 4-6-4Z M12 10v3H5v3m7-3h7v3"/><rect x="1" y="16" width="8" height="5" rx="1"/><rect x="15" y="16" width="8" height="5" rx="1"/>
                                </svg>
                              </span>
                              <span className="create-menu__copy"><strong>流程图</strong><small>绘制流程与泳道图</small></span>
                            </button>
                            <button className="create-menu__item" type="button" role="menuitem" disabled={busy} onClick={() => {
                              setCreateMenuOpen(false);
                              void run(async () => {
                                const file = await api.create("spreadsheet", "未命名智能表", undefined, currentFolder ?? undefined);
                                const {artifact} = await api.getArtifact(file.id);
                                if (artifact.payload.kind !== "spreadsheet" || !artifact.payload.data.sheets[0]) throw new Error("工作簿初始化失败");
                                const seed = artifact.payload.data.sheets[0];
                                await api.submitTransaction(file.id, {
                                  protocolVersion: 1, transactionId: crypto.randomUUID(), intentId: "smart-" + file.id,
                                  actorId: getCurrentActorId(), artifactId: file.id, baseRevision: artifact.revision, origin: "local",
                                  commands: [renameSheetCommand(seed.id, "智能表1"), ...smartCommands(seed.id)].map((cmd,i)=>({...cmd,commandId:"smart-"+i})),
                                });
                                onOpen(file.id, file.title, file.kind);
                              });
                            }}>
                              <span className="create-menu__icon create-menu__icon--spreadsheet">
                                <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.7" aria-hidden="true">
                                  <rect x="3" y="4" width="18" height="16" rx="3"/><path d="M3 9h18M9 9v11m3-7h6m-6 3h4"/>
                                </svg>
                              </span>
                              <span className="create-menu__copy"><strong>智能表</strong><small>多视图管理记录</small></span>
                            </button>
                            <button className="create-menu__item" type="button" role="menuitem" disabled={busy} onClick={() => {
                              setCreateMenuOpen(false);
                              void run(async () => {
                                const file = await api.create("spreadsheet", "未命名收集表", undefined, currentFolder ?? undefined);
                                const url = new URL(window.location.href);
                                url.searchParams.set("collect", file.id);
                                history.replaceState(null, "", url);
                                onOpen(file.id, file.title, file.kind);
                              });
                            }}>
                              <span className="create-menu__icon create-menu__icon--spreadsheet">
                                <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" aria-hidden="true">
                                  <rect x="4" y="3" width="16" height="18" rx="3"/><path d="M8 8h8m-8 4h8m-8 4h4"/>
                                </svg>
                              </span>
                              <span className="create-menu__copy"><strong>收集表</strong><small>出题与答卷统计</small></span>
                            </button>
                          </div>
                          <div className="create-menu__divider" />
                          <button className="create-menu__upload-row" type="button" role="menuitem" disabled={busy || !folderAvailable}
                            onClick={() => { setCreateMenuOpen(false); setFolderAction({ type: "create" }); }}>
                            <span className="create-menu__icon"><FolderIcon /></span>
                            <span className="create-menu__copy"><strong>新建文件夹</strong><small>按项目整理个人文件</small></span>
                          </button>
                          <button
                            className="create-menu__upload-row"
                            type="button"
                            role="menuitem"
                            onClick={() => {
                              setCreateMenuOpen(false);
                              fileInput.current?.click();
                            }}
                            disabled={busy}
                          >
                            <span className="create-menu__icon create-menu__icon--upload">
                              <UploadIcon />
                            </span>
                            <span className="create-menu__copy">
                              <strong>上传导入本地文件</strong>
                              <small>支持 .pdf / .doc / .docx / .xlsx / .pptx / .md / Mindmap</small>
                            </span>
                          </button>
                        </div>
                      ) : (
                        <div
                          id="create-menu-templates-panel"
                          role="tabpanel"
                          aria-label="模板新建"
                        >
                          <div className="create-menu__section-label">精选免费模板</div>
                          <div className="create-menu__grid create-menu__grid--two">
                            {HOME_TEMPLATES.map((tpl) => (
                              <button
                                key={tpl.id}
                                className="create-menu__item"
                                type="button"
                                role="menuitem"
                                onClick={() => handleCreateFromTemplate(tpl)}
                                disabled={busy}
                              >
                                <span className={`create-menu__icon create-menu__icon--${tpl.kind}`}>
                                  <ArtifactIcon kind={tpl.kind} />
                                </span>
                                <span className="create-menu__copy">
                                  <strong>{tpl.label}</strong>
                                  <small>{tpl.description}</small>
                                </span>
                              </button>
                            ))}
                          </div>
                        </div>
                      )}
                    </div>
                  )}
                </div>
              </div>}
            </div>

            {/* 悬浮非对称模式切换条 */}
            <div className="home-mode-bar">
              <div className="mode-tab-rail" role="tablist" aria-label="视图范围">
                <button
                  type="button"
                  role="tab"
                  aria-selected={scope === "all"}
                  className={scope === "all" ? "is-active" : ""}
                  onClick={() => setScope("all")}
                >
                  <FolderIcon />
                  <span>全部文件</span>
                  <span className="tab-count">{documents.length}</span>
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={scope === "recent"}
                  className={scope === "recent" ? "is-active" : ""}
                  onClick={() => setScope("recent")}
                >
                  <ClockIcon />
                  <span>最近</span>
                  <span className="tab-count">{Math.min(documents.length, 18)}</span>
                </button>
                <button
                  type="button"
                  role="tab"
                  aria-selected={scope === "starred"}
                  className={scope === "starred" ? "is-active" : ""}
                  onClick={() => setScope("starred")}
                >
                  <StarIcon filled={scope === "starred"} />
                  <span>收藏</span>
                  <span className="tab-count">{starredCount}</span>
                </button>
                <button type="button" role="tab" aria-selected={inFolders} className={inFolders ? "is-active" : ""}
                  onClick={() => visitFolder(null)}>
                  <FolderIcon /><span>文件夹</span>
                </button>
                <button type="button" role="tab" aria-selected={inSpaces} className={inSpaces ? "is-active" : ""}
                  onClick={() => selectScope("spaces")}>
                  <StorageIcon /><span>共享空间</span>
                </button>
              </div>

              {!inSpaces && <div className="mode-summary-pill">
                <span>
                  文档 <b>{kindCounts.document}</b>
                </span>
                <i aria-hidden="true" />
                <span>
                  表格 <b>{kindCounts.spreadsheet}</b>
                </span>
                <i aria-hidden="true" />
                <span>
                  幻灯片 <b>{kindCounts.presentation}</b>
                </span>
                <i aria-hidden="true" />
                <span>
                  导图/白板 <b>{kindCounts.mindmap + kindCounts.whiteboard}</b>
                </span>
              </div>}
            </div>

            {inSpaces ? <WorkspaceSpaces labels={KIND_LABEL} documents={flatFiles} onFilesChanged={refresh} mode={importMode} /> : <>
            {/* 4 列雕塑感非对称 KPI 概览条 */}
            {!inFolders && <section className="home-kpi-strip" aria-label="工作区概览指标">
              <article className="kpi-tile kpi-tile--primary">
                <div className="kpi-top">
                  <span className="kpi-label">文件总数</span>
                  <span className="kpi-icon">
                    <DocIcon />
                  </span>
                </div>
                <div className="kpi-value-row">
                  <strong>{documents.length}</strong>
                  <span className="kpi-unit">份</span>
                </div>
                <p className="kpi-foot">覆盖 {activeKindTotal || 1} 类文档形态</p>
              </article>

              <article className="kpi-tile kpi-tile--success">
                <div className="kpi-top">
                  <span className="kpi-label">已收藏置顶</span>
                  <span className="kpi-icon">
                    <StarIcon filled />
                  </span>
                </div>
                <div className="kpi-value-row">
                  <strong>{starredCount}</strong>
                  <span className="kpi-rate-chip">{starredRate}%</span>
                </div>
                <p className={`kpi-foot${starredCount > 0 ? " is-ok" : ""}`}>
                  {starredCount > 0 ? "星标重要文档随时直达" : "点击星标即可置顶常用文件"}
                </p>
              </article>

              <article className="kpi-tile kpi-tile--amber">
                <div className="kpi-top">
                  <span className="kpi-label">今日活跃</span>
                  <span className="kpi-icon">
                    <ClockIcon />
                  </span>
                </div>
                <div className="kpi-value-row">
                  <strong>{todayCount}</strong>
                  <span className="kpi-unit">份更新</span>
                </div>
                <p className="kpi-foot">
                  {latestDoc ? `最近修改 ${formatTime(latestDoc.updatedAt)}` : "暂无修改记录"}
                </p>
              </article>

              <article className="kpi-tile kpi-tile--violet">
                <div className="kpi-top">
                  <span className="kpi-label">空间占用</span>
                  <span className="kpi-icon">
                    <StorageIcon />
                  </span>
                </div>
                <div className="kpi-value-row">
                  <strong className="kpi-value-compact">{formatSize(totalSize)}</strong>
                </div>
                <p className="kpi-foot">主力类型 · {KIND_LABEL[dominantKind]}</p>
              </article>
            </section>}

            {/* 全宽单行筛选工具栏 */}
            <div className="home-toolbar">
              <div className="home-search-wrap">
                <SearchIcon className="home-search-icon" />
                <input
                  className="search"
                  type="search"
                  aria-label="搜索文件"
                  placeholder="名称、类型或标识，回车搜正文"
                  onKeyDown={event => {
                    if (event.key === "Enter" && !event.nativeEvent.isComposing && event.nativeEvent.keyCode !== 229) setSearchOpen(true);
                  }}
                  value={keyword}
                  onChange={(e) => setKeyword(e.target.value)}
                />
              </div>

              <button type="button" className="btn" aria-haspopup="dialog" onClick={() => setSearchOpen(true)}>高级搜索</button>

              <Select
                inline
                size="sm"
                className="toolbar-select"
                aria-label="按类型筛选"
                value={kindFilter}
                onChange={(e) => setKindFilter(e.target.value as KindFilter)}
              >
                <option value="all">类型：全部</option>
                {CREATE_OPTIONS.map((opt) => (
                  <option key={opt.kind} value={opt.kind}>
                    {opt.label} ({kindCounts[opt.kind]})
                  </option>
                ))}
              </Select>

              <Select
                inline
                size="sm"
                className="toolbar-select"
                aria-label="按修改时间筛选"
                value={modifiedDays}
                onChange={(e) => setModifiedDays(Number(e.target.value))}
              >
                <option value="0">修改时间：不限</option>
                <option value="1">今天</option>
                <option value="7">近 7 天</option>
                <option value="30">近 30 天</option>
              </Select>

              <Select
                inline
                size="sm"
                className="toolbar-select"
                aria-label="排序方式"
                value={sort.key}
                onChange={(e) => setSort({ key: e.target.value as SortKey, desc: true })}
              >
                <option value="updatedAt">排序：最近修改</option>
                <option value="title">排序：文件名称</option>
                <option value="size">排序：文件大小</option>
              </Select>

              <div className="home-toolbar__right">
                <span className="toolbar-count">共 {visible.length} 个</span>
                <div className="view-toggle" role="group" aria-label="视图切换">
                  <button
                    type="button"
                    className={`view-toggle__btn${viewMode === "card" ? " is-active" : ""}`}
                    aria-pressed={viewMode === "card"}
                    onClick={() => updateViewMode("card")}
                  >
                    <GridViewIcon />
                    <span>卡片</span>
                  </button>
                  <button
                    type="button"
                    className={`view-toggle__btn${viewMode === "table" ? " is-active" : ""}`}
                    aria-pressed={viewMode === "table"}
                    onClick={() => updateViewMode("table")}
                  >
                    <ListViewIcon />
                    <span>表格</span>
                  </button>
                </div>
              </div>
            </div>

            {inFolders && <FolderPanel current={folder} directory={directory} keyword={keyword} busy={busy}
              onVisit={visitFolder} onAction={setFolderAction} />}

            {error && (
              <FloatingNoticeStack>
                <FloatingToast tone="danger" role="alert" onClose={() => setError(null)}>
                  {error}
                </FloatingToast>
              </FloatingNoticeStack>
            )}

            {/* 空状态 */}
            {inFolders && !folderAvailable ? null : visible.length === 0 ? (
              <div className="empty-card">
                <span className="empty-card__icon">
                  <DocIcon />
                </span>
                {inFolders && !keyword && kindFilter === "all" && !modifiedDays ? (
                  <p className="empty-card__title">当前目录没有文件</p>
                ) : documents.length === 0 ? (
                  <>
                    <p className="empty-card__title">还没有文件</p>
                    <p className="empty-card__hint">
                      从下方新建第一份在线文档，或直接上传本地 Office、Mindmap JSON 与 Markdown 文件。
                    </p>
                    <div className="empty-card__actions">
                      <button
                        type="button"
                        className="btn btn--primary"
                        onClick={() => handleCreate("document")}
                        disabled={busy}
                      >
                        <PlusIcon /> 新建文字文档
                      </button>
                      <button
                        type="button"
                        className="btn"
                        onClick={() => fileInput.current?.click()}
                        disabled={busy}
                      >
                        <UploadIcon /> 上传文件
                      </button>
                    </div>
                  </>
                ) : (
                  <>
                    <p className="empty-card__title">没有匹配的文件</p>
                    <p className="empty-card__hint">
                      试试清空搜索词或重置筛选条件，即可查看全部 {documents.length} 份文件。
                    </p>
                    <div className="empty-card__actions">
                      <button
                        type="button"
                        className="btn"
                        onClick={() => {
                          setKeyword("");
                          setModifiedDays(0);
                          setKindFilter("all");
                          if (!inFolders) setScope("all");
                        }}
                      >
                        重置筛选
                      </button>
                    </div>
                  </>
                )}
              </div>
            ) : viewMode === "card" ? (
              /* ==================== 雕塑感非对称卡片视图 ==================== */
              <section className="doc-card-grid" aria-label="文件卡片列表">
                {visible.map((doc) => (
                  <article
                    key={doc.id}
                    className={`doc-card doc-card--${doc.kind}`}
                    onClick={() => openArtifact(doc)}
                  >
                    <div className="doc-card__head">
                      <span className={`row__kind row__kind--${doc.kind} doc-card__badge`} aria-hidden="true">
                        <ArtifactIcon kind={doc.kind} />
                      </span>
                      <div className="doc-card__identity">
                        <div className="doc-card__title-row">
                          {renaming === doc.id ? (
                            <input
                              className="row__rename"
                              defaultValue={doc.title}
                              autoFocus
                              onClick={(e) => e.stopPropagation()}
                              onBlur={(e) => rename(doc, e.target.value)}
                              onKeyDown={(e) => {
                                if (e.key === "Enter") e.currentTarget.blur();
                                if (e.key === "Escape") setRenaming(null);
                              }}
                            />
                          ) : (
                            <h3 title={doc.title}>{doc.title}</h3>
                          )}
                          <span className={`status-pill status-pill--${doc.kind}`}>
                            {KIND_SHORT[doc.kind]}
                          </span>
                        </div>
                        <div className="doc-card__sub-row">
                          <code className="doc-card__id">{doc.id.slice(0, 14)}</code>
                          <button
                            type="button"
                            className={`row__star${doc.starred ? " is-on" : ""}`}
                            title={doc.starred ? "取消收藏" : "收藏"}
                            aria-label={doc.starred ? "取消收藏" : "收藏"}
                            onClick={(e) => {
                              e.stopPropagation();
                              toggleStar(doc);
                            }}
                          >
                            <StarIcon filled={doc.starred} />
                          </button>
                        </div>
                      </div>
                    </div>

                    <div className="doc-card__meta">
                      <div className="doc-card__meta-line">
                        <span className="doc-card__meta-kind">{KIND_LABEL[doc.kind]}</span>
                        <span className="doc-card__meta-owner">所有者 · 我</span>
                      </div>
                      <div className="doc-card__meta-line is-bottom">
                        <span className="doc-card__meta-size">{formatSize(doc.size)}</span>
                        <span className="doc-card__meta-time">更新 {formatTime(doc.updatedAt)}</span>
                      </div>
                    </div>

                    <footer className="doc-card__foot" onClick={(e) => e.stopPropagation()}>
                      <button
                        type="button"
                        className="doc-card__open-link"
                        onClick={() => openArtifact(doc)}
                      >
                        在线编辑
                      </button>
                      <div className="doc-card__foot-right">
                        <button type="button" className="btn btn--ghost btn--sm" title="移动到" aria-label="移动到"
                          onClick={() => setFolderAction({ type: "file", file: doc })}><FolderIcon /></button>
                        <button
                          type="button"
                          className="btn btn--ghost btn--sm"
                          onClick={() => setRenaming(doc.id)}
                          title="重命名"
                        >
                          <PencilIcon /> 重命名
                        </button>
                        <button
                          type="button"
                          className="btn btn--ghost btn--sm"
                          title="导出下载"
                          onClick={() =>
                            void downloadAuthenticatedFile(
                              artifactDownloadUrl(doc),
                              `${doc.title || "document"}.${artifactDownloadExt(doc)}`,
                            ).catch((e) => setError(e instanceof Error ? e.message : String(e)))
                          }
                        >
                          <DownloadIcon />
                        </button>
                        <button
                          type="button"
                          className="btn btn--ghost btn--sm btn--danger"
                          onClick={() => remove(doc)}
                          title="删除"
                        >
                          <TrashIcon />
                        </button>
                      </div>
                    </footer>
                  </article>
                ))}
              </section>
            ) : (
              /* ==================== 精雕数据表格视图 ==================== */
              <div className="table-panel">
                <div className="table__head">
                  <button
                    type="button"
                    className="table__col table__col--name"
                    onClick={() => sortBy("title")}
                  >
                    名称{sortMark("title")}
                  </button>
                  <span className="table__col table__col--kind">类型</span>
                  <span className="table__col table__col--owner">所有者</span>
                  <button
                    type="button"
                    className="table__col table__col--time"
                    onClick={() => sortBy("updatedAt")}
                  >
                    最近修改{sortMark("updatedAt")}
                  </button>
                  <button
                    type="button"
                    className="table__col table__col--size"
                    onClick={() => sortBy("size")}
                  >
                    大小{sortMark("size")}
                  </button>
                  <span className="table__col table__col--actions-head">操作</span>
                </div>

                <ul className="table__body">
                  {visible.map((doc) => (
                    <li
                      key={doc.id}
                      className={`row row--${doc.kind}`}
                      onClick={() => openArtifact(doc)}
                    >
                      <div className="table__col table__col--name">
                        <span className={`row__kind row__kind--${doc.kind}`} aria-hidden="true">
                          <ArtifactIcon kind={doc.kind} />
                        </span>
                        {renaming === doc.id ? (
                          <input
                            className="row__rename"
                            defaultValue={doc.title}
                            autoFocus
                            onClick={(e) => e.stopPropagation()}
                            onBlur={(e) => rename(doc, e.target.value)}
                            onKeyDown={(e) => {
                              if (e.key === "Enter") e.currentTarget.blur();
                              if (e.key === "Escape") setRenaming(null);
                            }}
                          />
                        ) : (
                          <span className="row__title-wrap">
                            <span className="row__title" title={doc.title}>
                              {doc.title}
                            </span>
                            <code className="row__id">{doc.id.slice(0, 12)}</code>
                          </span>
                        )}
                        <button
                          type="button"
                          className={`row__star${doc.starred ? " is-on" : ""}`}
                          title={doc.starred ? "取消收藏" : "收藏"}
                          aria-label={doc.starred ? "取消收藏" : "收藏"}
                          onClick={(e) => {
                            e.stopPropagation();
                            toggleStar(doc);
                          }}
                        >
                          <StarIcon filled={doc.starred} />
                        </button>
                      </div>

                      <span className="table__col table__col--kind">
                        <span className={`status-pill status-pill--${doc.kind}`}>
                          {KIND_SHORT[doc.kind]}
                        </span>
                      </span>

                      <span className="table__col table__col--owner">我</span>

                      <span className="table__col table__col--time">
                        {formatTime(doc.updatedAt)}
                      </span>

                      <span className="table__col table__col--size">
                        <code className="size-chip">{formatSize(doc.size)}</code>
                      </span>

                      <span
                        className="table__col table__col--actions"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <button type="button" className="table-action-btn" onClick={() => setFolderAction({ type: "file", file: doc })}>移动到</button>
                        <button
                          type="button"
                          className="table-action-btn"
                          onClick={() => setRenaming(doc.id)}
                        >
                          重命名
                        </button>
                        <button
                          type="button"
                          className="table-action-btn"
                          onClick={() =>
                            void downloadAuthenticatedFile(
                              artifactDownloadUrl(doc),
                              `${doc.title || "document"}.${artifactDownloadExt(doc)}`,
                            ).catch((e) => setError(e instanceof Error ? e.message : String(e)))
                          }
                        >
                          下载
                        </button>
                        <button
                          type="button"
                          className="table-action-btn table-action-btn--danger"
                          onClick={() => remove(doc)}
                        >
                          删除
                        </button>
                      </span>
                    </li>
                  ))}
                </ul>
              </div>
            )}
            </>}
          </main>
        </div>
      </div>

      {folderAction && <FolderDialog action={folderAction} mode={importMode} current={currentFolder} directory={directory}
        onClose={() => setFolderAction(undefined)} onDone={target => {
          setFolderAction(undefined);
          if (target !== undefined) visitFolder(target);
          void refresh();
        }} />}
      {searchOpen && <WorkspaceSearch keyword={keyword} kind={kindFilter} modifiedDays={modifiedDays}
        labels={KIND_LABEL} templates={HOME_TEMPLATES} onClose={() => setSearchOpen(false)} />}

      {/* ==================== 悬浮非对称工具箱抽屉 ==================== */}
      {toolboxOpen && (
        <>
          <div
            className="toolbox-backdrop"
            aria-hidden="true"
            onClick={() => setToolboxOpen(false)}
          />
          <aside className="toolbox" aria-label="快捷工具箱">
            <header className="toolbox__head">
              <div>
                <strong>工作区工具箱</strong>
                <small>快捷新建、类型分布与存储概览</small>
              </div>
              <button
                type="button"
                className="toolbox__close"
                onClick={() => setToolboxOpen(false)}
                aria-label="收起工具箱"
              >
                <CloseIcon />
              </button>
            </header>

            <div className="toolbox__body">
              <p className="toolbox__group">快速创建</p>
              <div className="toolbox__grid">
                {CREATE_OPTIONS.map((opt) => (
                  <button
                    key={opt.kind}
                    type="button"
                    className="tool"
                    onClick={() => {
                      setToolboxOpen(false);
                      handleCreate(opt.kind);
                    }}
                    disabled={busy}
                  >
                    <span className={`tool__icon row__kind--${opt.kind}`}>
                      <ArtifactIcon kind={opt.kind} />
                    </span>
                    <span>新建{opt.shortLabel}</span>
                  </button>
                ))}
                <button
                  type="button"
                  className="tool"
                  onClick={() => {
                    setToolboxOpen(false);
                    fileInput.current?.click();
                  }}
                  disabled={busy}
                >
                  <span className="tool__icon tool__icon--upload">
                    <UploadIcon />
                  </span>
                  <span>导入文件</span>
                </button>
              </div>

              <p className="toolbox__group">类型分布</p>
              <div className="toolbox__dist">
                {CREATE_OPTIONS.map((opt) => {
                  const count = kindCounts[opt.kind];
                  const pct = documents.length ? Math.round((count / documents.length) * 100) : 0;
                  return (
                    <div key={opt.kind} className="toolbox__dist-row">
                      <div className="toolbox__dist-meta">
                        <span>{opt.label}</span>
                        <b>{count}</b>
                      </div>
                      <div className="toolbox__dist-bar">
                        <i
                          className={`toolbox__dist-fill toolbox__dist-fill--${opt.kind}`}
                          style={{ width: `${Math.max(pct, count > 0 ? 6 : 0)}%` }}
                        />
                      </div>
                    </div>
                  );
                })}
              </div>

              <p className="toolbox__group">概览</p>
              <dl className="toolbox__stats">
                <div>
                  <dt>文件总数</dt>
                  <dd>{documents.length}</dd>
                </div>
                <div>
                  <dt>已收藏</dt>
                  <dd>{starredCount}</dd>
                </div>
                <div>
                  <dt>占用空间</dt>
                  <dd>{formatSize(totalSize)}</dd>
                </div>
              </dl>

              <p className="toolbox__note">
                新建入口已统一支持文字文档、电子表格、演示文稿、思维导图与智能白板；随时按{" "}
                <kbd>⌘K</kbd> 可快速检索文件或切换布局与主题。
              </p>
            </div>
          </aside>
        </>
      )}

      {/* ==================== ⌘K 雕塑感命令面板 ==================== */}
      {commandOpen && (
        <div
          className="command-backdrop"
          role="presentation"
          onMouseDown={(e) => {
            if (e.target === e.currentTarget) setCommandOpen(false);
          }}
        >
          <section className="command-panel" role="dialog" aria-modal="true" aria-label="快捷命令搜索">
            <div className="command-head">
              <SearchIcon />
              <input
                ref={commandInputRef}
                className="command-input"
                type="text"
                placeholder="输入文件名、新建类型或操作命令..."
                value={commandQuery}
                onChange={(e) => {
                  setCommandQuery(e.target.value);
                  setCommandIndex(0);
                }}
                onKeyDown={(e) => {
                  if (e.key === "ArrowDown") {
                    e.preventDefault();
                    setCommandIndex((i) => Math.min(i + 1, Math.max(0, commandEntries.length - 1)));
                  } else if (e.key === "ArrowUp") {
                    e.preventDefault();
                    setCommandIndex((i) => Math.max(i - 1, 0));
                  } else if (e.key === "Enter" && commandEntries[safeCommandIndex]) {
                    e.preventDefault();
                    commandEntries[safeCommandIndex].run();
                  } else if (e.key === "Escape") {
                    e.preventDefault();
                    setCommandOpen(false);
                  }
                }}
              />
              <button
                type="button"
                className="command-esc"
                onClick={() => setCommandOpen(false)}
              >
                ESC
              </button>
            </div>

            <div className="command-list">
              {commandEntries.length === 0 ? (
                <div className="command-empty">没有找到匹配的文件或快捷命令</div>
              ) : (
                commandEntries.map((entry, idx) => (
                  <button
                    key={entry.id}
                    type="button"
                    className={`command-item${idx === safeCommandIndex ? " is-selected" : ""}`}
                    onMouseEnter={() => setCommandIndex(idx)}
                    onClick={entry.run}
                  >
                    <span
                      className={`command-item-icon${entry.kind ? ` row__kind--${entry.kind}` : ""}`}
                    >
                      {entry.kind ? <ArtifactIcon kind={entry.kind} /> : <SparkIcon />}
                    </span>
                    <span className="command-item-label">{entry.label}</span>
                    <span className="command-item-meta">{entry.meta}</span>
                  </button>
                ))
              )}
            </div>
          </section>
        </div>
      )}
    </div>
  );
}
