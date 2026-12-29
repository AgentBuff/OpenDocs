import { useCallback, useEffect, useLayoutEffect, useRef, useState, type ReactNode } from "react";
import type { SpaceAction, SpaceDirectory, SpaceRole } from "@open-office/schema/api";
import { api, ApiRequestError, type ArtifactKind, type ArtifactMeta } from "./api.js";
import { ArtifactIcon, FolderIcon, StorageIcon, PlusIcon, UploadIcon, RefreshIcon } from "./icons/index.js";
import "./workspace-spaces.css";

type Folder = SpaceDirectory["folders"][number];
type SpaceFile = SpaceDirectory["files"][number];
type Modal =
  | { title: "新建共享空间" | "重命名空间" | "新建空间文件夹" | "空间成员" | "新建空间文件" | "添加已有文件" | "导入空间文件" }
  | { title: "管理空间文件夹"; folder: Folder }
  | { title: "移动空间文件"; file: SpaceFile }
  | { title: "确认操作"; label: string; message: string; action: SpaceAction };
const roles: Record<SpaceRole, string> = { owner: "所有者", editor: "可编辑", viewer: "只读" };
const initial = (key: string) => new URLSearchParams(location.search).get(key) || null;

function Dialog({ title, children, onSubmit, onClose, busy, error, submit }: {
  title: string; children: ReactNode; onSubmit(data: FormData): void; onClose(): void;
  busy: boolean; error: string; submit: string;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  useLayoutEffect(() => {
    const dialog = ref.current!;
    dialog.showModal();
    dialog.querySelector<HTMLElement>("input, select")?.focus();
    return () => dialog.close();
  }, []);
  return <dialog ref={ref} aria-label={title} className="space-dialog"
    onCancel={event => { event.preventDefault(); if (!busy) onClose(); }}>
    <form onSubmit={event => { event.preventDefault(); onSubmit(new FormData(event.currentTarget)); }}>
      <h2>{title}</h2>
      <fieldset disabled={busy}>{children}</fieldset>
      {error && <p role="alert">{error}</p>}
      <footer><button type="button" onClick={onClose} disabled={busy}>取消</button>
        <button className="primary" disabled={busy}>{busy ? "正在处理…" : submit}</button></footer>
    </form>
  </dialog>;
}

export function WorkspaceSpaces({ documents, labels, mode, onFilesChanged }: {
  documents: ArtifactMeta[]; labels: Record<ArtifactKind, string>; mode: "audit" | "strict"; onFilesChanged(): void;
}) {
  const [data, setData] = useState<SpaceDirectory>();
  const [id, setId] = useState(() => initial("space"));
  const [folderId, setFolder] = useState(() => initial("spaceFolder"));
  const [modal, setModal] = useState<Modal>();
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");
  const sequence = useRef(0);
  const refresh = useCallback(async () => {
    const request = ++sequence.current;
    try {
      const result = await api.spaces();
      if (request === sequence.current) { setData(result); setError(""); }
    } catch (e) {
      if (request === sequence.current) { setData(undefined); setError(e instanceof Error ? e.message : "加载共享空间失败"); }
    }
  }, []);
  useEffect(() => {
    if (modal || busy) return;
    void refresh();
    const resume = () => { if (!document.hidden) void refresh(); };
    const timer = setInterval(resume, 30000);
    window.addEventListener("focus", resume);
    window.addEventListener("online", resume);
    return () => {
      sequence.current++;
      clearInterval(timer);
      window.removeEventListener("focus", resume);
      window.removeEventListener("online", resume);
    };
  }, [refresh, modal, busy]);
  useEffect(() => {
    const url = new URL(location.href);
    url.searchParams.set("space", id ?? "");
    if (folderId) url.searchParams.set("spaceFolder", folderId);
    else url.searchParams.delete("spaceFolder");
    history.replaceState(history.state, "", url);
  }, [id, folderId]);

  const space = data?.spaces.find(s => s.id === id);
  const owner = space?.role === "owner";
  const folders = data?.folders.filter(f => f.spaceId === id) ?? [];
  const index = new Map(folders.map(f => [f.id, f]));
  const current = folderId ? index.get(folderId) : undefined;
  const available = !!space && (!folderId || !!current);
  const writable = available && (owner || (space?.role === "editor" && !current?.locked));
  const files = data?.files.filter(f => f.spaceId === id) ?? [];
  const children = folders.filter(f => f.parentId === folderId);
  const visible = files.filter(f => f.folderId === folderId);
  const linked = new Set(files.map(f => f.id));
  const options = documents.filter(f => !linked.has(f.id));
  const members = data?.members.filter(m => m.spaceId === id) ?? [];
  function path(folder?: Folder) {
    const chain: Folder[] = [];
    while (folder) { chain.unshift(folder); folder = folder.parentId ? index.get(folder.parentId) : undefined; }
    return chain;
  }
  function visit(next: string | null, destination: string | null = null) {
    setId(next); setFolder(destination); setNotice(""); setError("");
  }
  function open(dialog?: Modal) {
    setError(""); setNotice(""); setModal(dialog);
  }
  function confirm(label: string, message: string, action: SpaceAction) {
    open({ title: "确认操作", label, message, action });
  }
  async function run(task: () => Promise<void>) {
    if (busy) return;
    setBusy(true); setError(""); setNotice("");
    try {
      await task();
      await refresh();
      setModal(undefined);
    } catch (e) {
      if (e instanceof ApiRequestError && [403, 404, 409].includes(e.status)) {
        setModal(undefined);
        setNotice("权限或内容已变更，操作未执行。请核对最新列表。");
      } else setError(e instanceof Error ? e.message : "操作失败");
    } finally { setBusy(false); }
  }
  async function change(action: SpaceAction) {
    if (!space) throw new Error("空间已不可用");
    await api.changeSpace(space.id, space.version, action);
    if (action.op === "leave" || action.op === "dissolve") visit(null);
  }
  function submit(form: FormData) {
    const field = (key: string) => String(form.get(key) ?? "").trim();
    const name = field("name");
    void run(async () => {
      if (!modal) return;
      if (modal.title === "新建共享空间") { visit(await api.createSpace(name)); return; }
      if (!space) throw new Error("空间已不可用");
      const destination = { spaceId: space.id, spaceFolderId: folderId };
      switch (modal.title) {
        case "确认操作": return change(modal.action);
        case "重命名空间": return change({ op: "rename", name });
        case "空间成员": return change({ op: "setMember", userId: field("user"), role: field("role") === "editor" ? "editor" : "viewer" });
        case "新建空间文件夹": return change({ op: "createFolder", parentId: folderId, name });
        case "管理空间文件夹": return change({ op: "renameFolder", folderId: modal.folder.id, name });
        case "移动空间文件": return change({ op: "moveFile", artifactId: modal.file.id, folderId: field("target") || null });
        case "添加已有文件": return change({ op: "addFile", artifactId: field("file"), folderId });
        case "新建空间文件":
          await api.create(field("kind") as ArtifactKind, name, undefined, undefined, destination);
          onFilesChanged(); break;
        case "导入空间文件": {
          const file = form.get("upload");
          if (!(file instanceof File) || !file.name) throw new Error("请选择文件");
          const { warnings } = await api.upload(file, mode, undefined, destination);
          if (warnings.length) setNotice(warnings.join(" · "));
          onFilesChanged(); break;
        }
      }
    });
  }
  const folderActions = (folder: Folder) => open({ title: "管理空间文件夹", folder });
  const contribution = "所有空间成员都能访问此文件。文件所有权和个人目录位置不变。";
  const departure = "该成员拥有的文件会移出本空间，原文件和单独授权保留。";
  const nameField = (label: string, value = "") => <label>{label}<input name="name" defaultValue={value} required maxLength={120} /></label>;
  const link = (file: SpaceFile) => {
    const url = new URL(location.href);
    url.searchParams.set("doc", file.id);
    if (file.role !== "owner") url.searchParams.set("shared", "1");
    return url.href;
  };
  return <section className="spaces" aria-label="共享空间">
    <header>
      <nav aria-label="空间路径">
        <button onClick={() => visit(null)}>全部空间</button>
        {space && <button onClick={() => visit(id)}>{space.name}</button>}
        {path(current || undefined).map(f => <button key={f.id} onClick={() => visit(id, f.id)}>{f.name}</button>)}
      </nav>
      <button disabled={busy} onClick={() => void refresh()}><RefreshIcon />刷新空间</button>
      {!id && <button className="primary" onClick={() => open({ title: "新建共享空间" })}><PlusIcon />新建共享空间</button>}
    </header>
    {!modal && error && <p role="alert">{error}</p>}
    {notice && <p role="status">{notice}</p>}
    {!data && !error && <p role="status">正在读取空间…</p>}
    {data && !id && <div className="space-grid">
      {data.spaces.map(item => <button key={item.id} onClick={() => visit(item.id)} aria-label={"打开空间 " + item.name}>
        <StorageIcon /><strong>{item.name}</strong><small>{roles[item.role]} · {item.ownerId}</small>
      </button>)}
      {!data.spaces.length && <p>还没有共享空间。创建后可邀请成员共同整理文件。</p>}
    </div>}
    {data && id && !available && <p role="status">空间或目录已不可用，请返回上级或全部空间。</p>}
    {space && available && <>
      <div className="space-admin" role="group" aria-label="空间管理">
        <strong>{roles[space.role]}</strong><small>{owner ? space.ownerId : "所有者 " + space.ownerId}</small>
        {owner ? <>
          <button onClick={() => open({ title: "空间成员" })}>空间成员</button>
          <button onClick={() => open({ title: "重命名空间" })}>重命名空间</button>
          <button aria-pressed={space.watermark} onClick={() => confirm(space.watermark ? "关闭水印" : "开启水印",
            "水印在共享页面显示访问者账号，文件所有者除外。导出文件不带此水印。",
            { op: "setWatermark", enabled: !space.watermark })}>预览水印</button>
          <button className="danger" onClick={() => confirm("解散空间", "将删除空间目录和成员授权，保留所有个人文件和单独授权。", { op: "dissolve" })}>解散空间</button>
        </> : <button onClick={() => confirm("退出空间", "退出后你拥有的文件会移出空间，原文件和单独授权保留。", { op: "leave" })}>退出空间</button>}
      </div>
      {current?.locked && <p>此目录对编辑成员只读。文件所有者及其他独立授权不受影响。</p>}
      {writable && <div className="space-tools" role="group" aria-label="空间操作">
        <button className="primary" onClick={() => open({ title: "新建空间文件" })}><PlusIcon />新建空间文件</button>
        <button onClick={() => open({ title: "新建空间文件夹" })}><FolderIcon />新建空间文件夹</button>
        <button onClick={() => open({ title: "添加已有文件" })}>添加已有文件</button>
        <button onClick={() => open({ title: "导入空间文件" })}><UploadIcon />导入空间文件</button>
      </div>}
      <div className="space-list">
        {children.map(f => <div key={f.id} onContextMenu={event => {
          if (owner) { event.preventDefault(); folderActions(f); }
        }}>
          <button className="space-entry" aria-label={"打开目录 " + f.name} onClick={() => visit(id, f.id)}><FolderIcon />{f.name}</button>
          <small>{f.readOnly ? "成员只读" : f.locked ? "继承只读" : "继承空间权限"}</small>
          {owner && <button onClick={() => folderActions(f)}>管理目录</button>}
        </div>)}
        {visible.map(file => <div key={file.id}>
          <a className="space-entry" href={link(file)}><ArtifactIcon kind={file.kind} />{file.title}</a>
          <small>{roles[file.role]} · {file.ownerId}</small>
          {owner && <button onClick={() => open({ title: "移动空间文件", file })}>移动文件</button>}
          {(owner || file.role === "owner") && <button onClick={() => confirm("移出空间", "移出「" + file.title + "」后仍保留原文件和单独授权。",
            { op: "removeFile", artifactId: file.id })}>移出空间</button>}
        </div>)}
        {!children.length && !visible.length && <p>此目录暂无文件</p>}
      </div>
    </>}
    {modal && <Dialog key={modal.title} title={modal.title} busy={busy} error={error} onClose={() => open()} onSubmit={submit}
      submit={modal.title === "确认操作" ? modal.label : modal.title === "空间成员" ? "保存成员" : "确定"}>
      {modal.title === "新建共享空间" && nameField("空间名称")}
      {modal.title === "重命名空间" && nameField("空间名称", space?.name)}
      {modal.title === "新建空间文件夹" && nameField("目录名称")}
      {modal.title === "确认操作" && <p>{modal.message}</p>}
      {modal.title === "空间成员" && <>
        <p>输入账号添加成员或更新权限。单独授权和其他空间的权限仍有效。</p>
        {members.map(m => <div className="space-member" key={m.userId}>
          <strong>{m.userId}</strong><small>{roles[m.role]}</small>
          <button type="button" onClick={() => confirm("转让空间", "将空间转让给 " + m.userId + "，你将成为编辑成员。个人文件所有权不变。", { op: "transfer", userId: m.userId })}>转让空间</button>
          <button type="button" onClick={() => confirm("移除成员", "移除 " + m.userId + "。" + departure, { op: "removeMember", userId: m.userId })}>移除成员</button>
        </div>)}
        <label>成员账号<input name="user" required maxLength={128} autoComplete="off" /></label>
        <label>成员权限<select aria-label="成员权限" name="role"><option value="viewer">只读</option><option value="editor">可编辑</option></select></label>
      </>}
      {modal.title === "管理空间文件夹" && <>
        {nameField("目录名称", modal.folder.name)}
        <p>只读设置对本目录及下级目录的编辑成员生效。单独授权和其他空间的权限仍有效。</p>
        <button type="button" aria-pressed={modal.folder.readOnly} onClick={() => void run(() =>
          change({ op: "setReadOnly", folderId: modal.folder.id, readOnly: !modal.folder.readOnly }))}>成员只读</button>
        <button type="button" className="danger" onClick={() => confirm("删除空目录", "仅能删除空目录。确认删除「" + modal.folder.name + "」？",
          { op: "removeFolder", folderId: modal.folder.id })}>删除空目录</button>
      </>}
      {modal.title === "移动空间文件" && <>
        <p>移动「{modal.file.title}」后将继承目标目录权限。</p>
        <label>目标目录<select aria-label="目标目录" name="target" defaultValue={folderId ?? ""}>
          <option value="">空间根目录</option>
          {folders.map(f => <option value={f.id} key={f.id}>{path(f).map(item => item.name).join(" / ")}{f.locked ? "（成员只读）" : ""}</option>)}
        </select></label>
      </>}
      {modal.title === "添加已有文件" && <>
        <p>{contribution}</p>
        <label>个人文件<select aria-label="个人文件" name="file" required>
          {!options.length && <option value="">暂无可添加的文件</option>}
          {options.map(f => <option key={f.id} value={f.id}>{labels[f.kind]} · {f.title}</option>)}
        </select></label>
      </>}
      {modal.title === "新建空间文件" && <>
        <p>{contribution}</p>
        <label>文件类型<select aria-label="文件类型" name="kind">{Object.entries(labels).map(([kind, label]) => <option key={kind} value={kind}>{label}</option>)}</select></label>
        {nameField("文件名称")}
      </>}
      {modal.title === "导入空间文件" && <>
        <p>{contribution}当前使用{mode === "audit" ? "审计" : "严格"}导入模式。</p>
        <label>本地文件<input name="upload" type="file" accept=".doc,.docx,.xlsx,.pptx,.mindmap.json,.whiteboard.json,.json,.md,.opmm,.mm,.xmind" required /></label>
      </>}
    </Dialog>}
  </section>;
}
