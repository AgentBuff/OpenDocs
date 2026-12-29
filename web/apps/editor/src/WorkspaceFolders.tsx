import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { WorkspaceDirectory, WorkspaceFolder } from "@open-office/schema/api";
import { api, ApiRequestError, type ArtifactMeta } from "./api.js";
import { FolderIcon, PlusIcon, UploadIcon } from "./icons/index.js";
import "./styles/workspace-folders.css";

type ImportSource = { fileListOnly?: boolean; rootName: string; folders: string[]; files: { path: string; read(): Promise<File> }[] };
type FolderHandle = { name: string; kind: "directory"; values(): AsyncIterable<Pick<FileSystemFileHandle, "name" | "kind" | "getFile"> | FolderHandle> };
type PickerWindow = Window & { showDirectoryPicker?: () => Promise<FolderHandle> };

// Drag entries can arrive in multiple batches. Only an empty batch means EOF.
function draggedFolder(dir: FileSystemDirectoryEntry): FolderHandle {
  return {
    name: dir.name, kind: "directory",
    async *values() {
      const reader = dir.createReader();
      while (true) {
        const batch = await new Promise<FileSystemEntry[]>((resolve, reject) => reader.readEntries(resolve, reject));
        if (!batch.length) return;
        for (const entry of batch) {
          if (entry.isDirectory) yield draggedFolder(entry as FileSystemDirectoryEntry);
          else if (entry.isFile) yield {
            name: entry.name, kind: "file" as const,
            getFile: () => new Promise<File>((resolve, reject) => (entry as FileSystemFileEntry).file(resolve, reject)),
          };
          else throw new Error("无法识别拖入的文件");
        }
      }
    },
  };
}

// Keep empty directories and defer opening files until confirmation.
async function scanFolder(root: FolderHandle, signal: AbortSignal): Promise<ImportSource> {
  const source: ImportSource = { rootName: root.name, folders: [], files: [] };
  const stack = [{ folder: root, path: root.name }];
  while (stack.length) {
    signal.throwIfAborted();
    const { folder, path } = stack.pop()!;
    for await (const entry of folder.values()) {
      signal.throwIfAborted();
      const child = path + "/" + entry.name;
      if (entry.kind === "directory") {
        source.folders.push(child);
        stack.push({ folder: entry, path: child });
      } else source.files.push({ path: child, read: () => entry.getFile() });
    }
  }
  return source;
}

type Folder = WorkspaceFolder;
type FolderId = string | null;
export type FolderAction =
  | { type: "create" }
  | { type: "rename" | "move" | "remove"; folder: Folder }
  | { type: "file"; file: ArtifactMeta }
  | ({ type: "import" } & ImportSource);

function pathTo(index: Map<string, Folder>, id: FolderId) {
  const path: Folder[] = [];
  while (id !== null) {
    const folder = index.get(id);
    if (!folder) break;
    path.push(folder);
    id = folder.parentId;
  }
  return path.reverse();
}

export function useDirectory(enabled: boolean, revision: number) {
  const [result, setResult] = useState<WorkspaceDirectory>();
  const [error, setError] = useState("");
  useEffect(() => {
    let stale = false;
    setError("");
    setResult(undefined);
    if (!enabled) return;
    api.directory().then(data => {
      if (!stale) setResult(data);
    }).catch(() => {
      if (!stale) setError("无法读取文件夹，请检查网络后刷新文件列表。");
    });
    return () => { stale = true; };
  }, [enabled, revision]);
  return useMemo(() => {
    const folders = result?.folders ?? [];
    const index = new Map(folders.map(f => [f.id, f]));
    const locations = new Map(result?.placements.map(p => [p.artifactId, p.folderId]));
    const counts = new Map<string, number>();
    for (const id of [...folders.map(f => f.parentId), ...locations.values()]) {
      if (id) counts.set(id, (counts.get(id) ?? 0) + 1);
    }
    return { artifacts: result?.artifacts ?? [], index, folders, locations, counts, error, ready: !!result };
  }, [result, error]);
}

interface PanelProps {
  directory: ReturnType<typeof useDirectory>;
  current: FolderId;
  onVisit(id: FolderId): void;
  onAction(action: FolderAction): void;
  keyword: string;
  busy: boolean;
}

export function FolderPanel({ directory, current, onVisit, onAction, keyword, busy }: PanelProps) {
  const [popup, setPopup] = useState<{ folder: Folder; left: number; top: number }>();
  const menu = useRef<HTMLDivElement>(null);
  const trigger = useRef<HTMLElement | null>(null);
  const picker = useRef<HTMLInputElement>(null);
  const [scanning, setScanning] = useState(false);
  const [scanError, setScanError] = useState("");
  const controller = useRef<AbortController | null>(null);
  useLayoutEffect(() => {
    setScanning(false);
    setScanError("");
    return () => controller.current?.abort();
  }, [current]);
  async function pick(dropped?: FolderHandle) {
    if (busy || scanning) return;
    setScanError("");
    const browser = window as PickerWindow;
    if (!dropped && !browser.showDirectoryPicker) return picker.current?.click();
    const scan = new AbortController();
    controller.current = scan;
    setScanning(true);
    try {
      const source = await scanFolder(dropped ?? await browser.showDirectoryPicker!(), scan.signal);
      if (!scan.signal.aborted) onAction({ type: "import", ...source });
    } catch (error) {
      if (!scan.signal.aborted && !(error instanceof DOMException && error.name === "AbortError"))
        setScanError("无法读取目录，请检查文件夹权限，或使用普通导入（不含空目录）。");
    } finally {
      if (!scan.signal.aborted) setScanning(false);
    }
  }
  const path = pathTo(directory.index, current);
  const terms = keyword.trim().toLowerCase().split(/\s+/);
  const children = directory.folders.filter(f => f.parentId === current && terms.every(term => f.name.toLowerCase().includes(term)));
  useLayoutEffect(() => {
    if (!popup) return;
    const node = menu.current!;
    node.querySelector("button")?.focus({ preventScroll: true });
    const outside = (event: Event) => { if (!node.contains(event.target as Node)) setPopup(undefined); };
    const close = () => setPopup(undefined);
    document.addEventListener("pointerdown", outside);
    document.addEventListener("focusin", outside);
    window.addEventListener("resize", close);
    document.addEventListener("scroll", close, true);
    return () => {
      document.removeEventListener("pointerdown", outside);
      document.removeEventListener("focusin", outside);
      window.removeEventListener("resize", close);
      document.removeEventListener("scroll", close, true);
    };
  }, [popup]);

  const showMenu = (folder: Folder, button: HTMLElement, x: number, y: number) => {
    trigger.current = button;
    setPopup({ folder, left: Math.max(8, Math.min(innerWidth - 172, x)), top: Math.max(8, Math.min(innerHeight - 148, y)) });
  };
  const dismiss = () => { setPopup(undefined); trigger.current?.focus({ preventScroll: true }); };
  const available = directory.ready && (!current || directory.index.has(current));
  return (
    <section className="workspace-folders" aria-label="个人文件夹"
      onDragOver={event => {
        if (!event.dataTransfer.types.includes("Files")) return;
        event.preventDefault();
        event.dataTransfer.dropEffect = available && !busy && !scanning ? "copy" : "none";
      }}
      onDrop={event => {
        if (!event.dataTransfer.types.includes("Files")) return;
        event.preventDefault();
        event.stopPropagation();
        if (!available || busy || scanning) return;
        const items = Array.from(event.dataTransfer.items).filter(item => item.kind === "file");
        const entry = items.length === 1 ? items[0]?.webkitGetAsEntry?.() : null;
        if (!entry?.isDirectory) {
          setScanError("请一次拖入一个文件夹，或使用导入文件夹按钮。");
          return;
        }
        void pick(draggedFolder(entry as FileSystemDirectoryEntry));
      }}>
      <header>
        <nav aria-label="文件夹路径">
          <button type="button" onClick={() => onVisit(null)}>我的文件夹</button>
          {path.map(f => <span key={f.id}> / <button type="button" onClick={() => onVisit(f.id)}>{f.name}</button></span>)}
        </nav>
        <div>
          <input type="file" hidden multiple {...{ webkitdirectory: "" }} ref={picker} onChange={event => {
            const files = Array.from(event.target.files ?? []);
            event.target.value = "";
            if (!files.length) setScanError("未读取到文件。空文件夹请尝试拖入。");
            if (files.length) onAction({ type: "import", fileListOnly: true, rootName: files[0].webkitRelativePath.split("/")[0],
              folders: [], files: files.map(file => ({ path: file.webkitRelativePath, read: async () => file })) });
          }} />
          <button type="button" className="btn" disabled={!available || busy || scanning} onClick={() => void pick()}><UploadIcon />{scanning ? "正在读取…" : "导入文件夹"}</button>
          {scanning && <button type="button" className="btn" onClick={() => {
            controller.current?.abort();
            setScanning(false);
          }}>取消读取</button>}
          <button type="button" className="btn" disabled={!available || busy || scanning} onClick={() => onAction({ type: "create" })}><PlusIcon />新建文件夹</button>
        </div>
      </header>
      {available && typeof DataTransferItem !== "undefined" && typeof DataTransferItem.prototype.webkitGetAsEntry === "function" &&
        <small>也可拖入一个文件夹，保留空目录。</small>}
      {scanError && <p role="alert">{scanError} <button className="btn" disabled={!available || busy} onClick={() => picker.current?.click()}>普通导入</button></p>}
      {!available ? <p role="status">{directory.error || (directory.ready ? "当前文件夹已不存在，请返回我的文件夹。" : "正在读取文件夹…")}</p> :
        children.length > 0 && <div className="folder-grid">
          {children.map(f => <div key={f.id} className="folder-tile" onContextMenu={event => {
            event.preventDefault();
            showMenu(f, event.currentTarget.querySelector("button")!, event.clientX, event.clientY);
          }}>
            <button type="button" aria-label={"打开文件夹 " + f.name} onClick={() => onVisit(f.id)}>
              <FolderIcon /><span><strong title={f.name}>{f.name}</strong><small>{directory.counts.get(f.id) ?? 0} 项</small></span>
            </button>
            <button type="button" aria-label={"管理文件夹 " + f.name} aria-haspopup="menu" aria-expanded={popup?.folder.id === f.id}
              onClick={event => {
                const box = event.currentTarget.getBoundingClientRect();
                showMenu(f, event.currentTarget, box.right - 160, box.bottom + 4);
              }}>•••</button>
          </div>)}
        </div>}
      {popup && <div ref={menu} className="folder-menu" role="menu" aria-label="文件夹操作" style={{ left: popup.left, top: popup.top }}
        onKeyDown={event => {
          if (event.key === "Escape") { event.preventDefault(); dismiss(); }
          if (event.key === "ArrowDown" || event.key === "ArrowUp") {
            event.preventDefault();
            const options = Array.from(event.currentTarget.querySelectorAll("button"));
            const shift = event.key === "ArrowDown" ? 1 : -1;
            options[(options.indexOf(document.activeElement as HTMLButtonElement) + shift + options.length) % options.length]?.focus();
          }
        }}>
        {(["rename","move","remove"] as const).map(type => <button key={type} type="button" role="menuitem" onClick={() => {
          dismiss();
          onAction({ type, folder: popup.folder });
        }}>{type === "rename" ? "重命名" : type === "move" ? "移动到" : "删除文件夹"}</button>)}
      </div>}
    </section>
  );
}

type ImportSummary = { success: number; messages: string[]; root: string };
async function importTree({ rootName, folders, files }: ImportSource, parentId: FolderId, mode: "audit" | "strict", progress: (n: number) => void) {
  const invalid = (path: string) => !path.startsWith(rootName + "/") ||
    path.split("/").some(part => !part || part === "." || part === "..");
  if (!rootName || rootName.includes("/") || rootName === "." || rootName === ".." ||
      folders.some(invalid) || files.some(file => invalid(file.path))) {
    throw new Error("无法读取文件夹层级，请重新选择文件夹。");
  }
  // A duplicate top-level name fails before uploading anything. Never merge
  // into a pre-existing tree or flatten a child into its parent on failure.
  const root = await api.createFolder(rootName, parentId);
  const paths = new Map([[rootName, root.id]]);
  const summary: ImportSummary = { success: 0, messages: [], root: root.id };
  const failed = new Set<string>();
  async function ensure(parts: string[]) {
    let id = root.id;
    for (let depth = 1; depth < parts.length; depth++) {
      const key = parts.slice(0, depth + 1).join("/");
      let child = paths.get(key);
      if (failed.has(key)) throw new Error("上级目录未成功创建");
      if (!child) {
        failed.add(key);
        child = (await api.createFolder(parts[depth]!, id)).id;
        paths.set(key, child);
        failed.delete(key);
      }
      id = child;
    }
    return id;
  }
  for (const path of folders) {
    try { await ensure(path.split("/")); }
    catch (error) { summary.messages.push(path + " · 创建目录失败，" + (error instanceof Error ? error.message : String(error))); }
  }
  for (const [i, file] of files.entries()) {
    try {
      const id = await ensure(file.path.split("/").slice(0, -1));
      const result = await api.upload(await file.read(), mode, id);
      summary.success++;
      for (const warning of result.warnings) summary.messages.push(file.path + " · " + warning);
    } catch (error) {
      summary.messages.push(file.path + " · 导入失败，" + (error instanceof Error ? error.message : String(error)));
    }
    progress(i + 1);
  }
  return summary;
}

type DialogProps = Pick<PanelProps, "directory" | "current"> & {
  action: FolderAction;
  mode: "audit" | "strict";
  onDone(visit?: FolderId): void;
  onClose(): void;
};

export function FolderDialog({ action, current, directory, mode, onDone, onClose }: DialogProps) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [name, setName] = useState(action.type === "rename" ? action.folder.name : "");
  const [destination, setDestination] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [count, setCount] = useState(0);
  const [summary, setSummary] = useState<ImportSummary>();
  const moving = action.type === "move" || action.type === "file";
  const naming = action.type === "rename" || action.type === "create";
  const origin = action.type === "file" ? directory.locations.get(action.file.id) ?? null : action.type === "move" ? action.folder.parentId : current;
  const title = { create: "新建文件夹", rename: "重命名文件夹", remove: "删除文件夹", move: "移动文件夹", file: "移动文件", import: "导入文件夹" }[action.type];
  const close = () => { if (!busy) summary ? onDone(summary.root) : onClose(); };
  useLayoutEffect(() => {
    const node = dialog.current!;
    node.showModal();
    node.querySelector("input")?.select();
    return () => node.close();
  }, []);
  const submit = async () => {
    if (busy) return;
    if (summary) { onDone(summary.root); return; }
    setBusy(true);
    setError("");
    const target = destination === "root" ? null : destination;
    try {
      switch (action.type) {
        case "create": await api.createFolder(name.trim(), current); break;
        case "rename": await api.editFolder(action.folder.id, action.folder.version, { op: "rename", name: name.trim() }); break;
        case "move": await api.editFolder(action.folder.id, action.folder.version, { op: "move", parentId: target }); break;
        case "remove": await api.removeFolder(action.folder.id, action.folder.version); break;
        case "file": await api.moveFile(action.file.id, origin, target); break;
        case "import": setSummary(await importTree(action, current, mode, setCount)); return;
      }
      onDone(action.type === "create" ? current : undefined);
    } catch (err) {
      setError(err instanceof ApiRequestError && err.status === 409 ? "位置或名称已变更，请关闭后刷新文件列表。" : err instanceof Error ? err.message : String(err));
    } finally {
      setBusy(false);
    }
  };
  const label = action.type === "file" ? action.file.title : "folder" in action ? action.folder.name : "";
  return (
    <dialog ref={dialog} aria-label={title} className="folder-dialog" onCancel={e => { e.preventDefault(); close(); }}>
      <form onSubmit={event => { event.preventDefault(); void submit(); }}>
        <h2>{title}</h2>
        {naming && <label>文件夹名称<input aria-label="文件夹名称" placeholder="输入文件夹名称" value={name} onChange={e => setName(e.target.value)} disabled={busy} required /></label>}
        {moving && <>
          <p>将「{label}」移到所选位置，文件访问权限保持不变。</p>
          <label>目标位置<select aria-label="目标位置" required value={destination} disabled={!directory.ready || busy} onChange={e => setDestination(e.target.value)}>
            <option value="" disabled>选择目标文件夹</option>
            <option value="root" disabled={origin === null}>我的文件夹</option>
            {directory.folders.map(folder => {
              const chain = pathTo(directory.index, folder.id);
              const blocked = folder.id === origin || (action.type === "move" && chain.some(f => f.id === action.folder.id));
              return <option key={folder.id} value={folder.id} disabled={blocked}>{chain.map(f => f.name).join(" / ")}</option>;
            })}
          </select></label>
          {directory.error && <p role="alert">{directory.error}</p>}
        </>}
        {action.type === "remove" && <p>删除「{label}」后，里面的文件和子文件夹将保留并移到上一级。</p>}
        {action.type === "import" && action.fileListOnly && !summary &&
          <p>普通导入无法读取空目录。如需保留，请取消并在支持目录拖放的浏览器中拖入文件夹。</p>}
        {action.type === "import" && (summary ? <>
          <p role="status">已导入 {summary.success} 个文件，失败 {action.files.length - summary.success} 个。</p>
          {summary.messages.length > 0 && <ul>{summary.messages.map((text,i) => <li key={i}>{text}</li>)}</ul>}
        </> : <p role="status">{busy ? "已处理 " + count + " / " + action.files.length :
          "将导入「" + action.rootName + "」中的 " + action.files.length + " 个文件" + (action.folders.length ? "及 " + action.folders.length + " 个子目录" : "") + "。无法导入的项目会单独列出。"}</p>)}
        {error && <p role="alert">{error}</p>}
        <footer>
          {!summary && <button className="btn" type="button" disabled={busy} onClick={close}>取消</button>}
          <button className={"btn btn--primary" + (action.type === "remove" ? " folder-danger" : "")} type="submit"
            disabled={busy || (naming && !name.trim()) || (moving && (!destination || !directory.ready))}>
            {summary ? "查看文件夹" : action.type === "remove" ? "确认删除" : moving ? "确认移动" : action.type === "import" ? "开始导入" : action.type === "create" ? "创建" : "保存"}
          </button>
        </footer>
      </form>
    </dialog>
  );
}
