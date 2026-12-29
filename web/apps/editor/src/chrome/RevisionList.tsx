import { startFileDownload } from "../interaction/fileDownload.js";
import { ArtifactViewHistory } from "./ArtifactViewHistory.js";
import { lazy, Suspense, useEffect, useState, type ReactNode } from "react";
import { api, ApiRequestError, type ArtifactKind, type DocumentSnapshotMeta, type RevisionAction } from "../api.js";
import { useRevisionCopy } from "../hooks/useRevisionCopy.js";
import { formatDate } from "../utils/date.js";

const RevisionPreview = lazy(() => import("./RevisionPreview.js"));

export interface RevisionListProps {
  id: string;
  title: string;
  kind: ArtifactKind;
  revision: number | null;
  busy: boolean;
  locked?: boolean;
  nameRequest?: number;
  onRestore: (version: number, expectedRevision: number) => void;
  onOpenArtifact?: (id: string, title: string, kind: ArtifactKind) => void;
  preview?: (snapshot: DocumentSnapshotMeta) => ReactNode;
}

const actionLabels: Record<RevisionAction, string> = {
  create: "创建", edit: "编辑", undo: "撤销", redo: "重做", restore: "恢复", unknown: "操作未知",
};

type Action = "name" | "remove" | "restore";

function RevisionActions({ snapshot, initial, disabled, onName, onRestore, onDownload, onCopy }: {
  snapshot: DocumentSnapshotMeta;
  initial: boolean;
  disabled: boolean;
  onName: (name: string | null) => Promise<void>;
  onRestore?: () => void;
  onDownload: () => Promise<void>;
  onCopy?: () => Promise<void>;
}) {
  const [action, setAction] = useState<Action | null>(initial ? "name" : null);
  const [draft, setDraft] = useState(snapshot.name ?? "");
  const [error, setError] = useState("");
  const [conflict, setConflict] = useState(false);
  const [pending, setPending] = useState(false);
  const run = async (operation: () => Promise<void>) => {
    if (pending) return;
    setPending(true);
    setError("");
    try { await operation(); }
    catch (reason) { setError(reason instanceof Error ? reason.message : "操作失败，请重试。"); }
    finally { setPending(false); }
  };
  const cancel = () => {
    setError("");
    setDraft(snapshot.name ?? "");
    setAction(null);
  };
  const save = async (name: string | null) => {
    if (disabled || pending || conflict) return;
    setPending(true);
    try {
      await onName(name);
      setAction(null);
    } catch (reason) {
      if (reason instanceof ApiRequestError && reason.status === 409) {
        setConflict(true);
        setError("版本名称已被其他人修改，请刷新列表后再试。");
      } else setError(reason instanceof Error ? reason.message : "保存名称失败");
    } finally {
      setPending(false);
    }
  };
  const blocked = disabled || pending || conflict;
  const length = Array.from(draft.trim()).length;
  return <div className="revision-actions" onKeyDown={event => {
    event.stopPropagation();
    if (event.key === "Escape" && !pending && !event.nativeEvent.isComposing) cancel();
  }}>
    {!action && <div className="history-panel__actions">
      <button type="button" className="btn btn--ghost btn--sm" disabled={blocked} onClick={() => setAction("name")}>
        {snapshot.name ? "重命名" : "命名版本"}
      </button>
      {snapshot.name && <button type="button" className="btn btn--ghost btn--sm" disabled={blocked} onClick={() => setAction("remove")}>移除名称</button>}
      <button type="button" className="btn btn--ghost btn--sm" disabled={pending} onClick={() => void run(onDownload)}>下载此版</button>
      {onCopy && <button type="button" className="btn btn--ghost btn--sm" disabled={pending || disabled} onClick={() => void run(onCopy)}>生成副本</button>}
      {onRestore && <button type="button" className="btn btn--secondary btn--sm" disabled={blocked} onClick={() => setAction("restore")}>恢复此版</button>}
    </div>}
    {action && <form onSubmit={event => {
      event.preventDefault();
      if (blocked) return;
      if (action === "restore") onRestore?.();
      else if (action === "remove") void save(null);
      else if (length && length <= 80) void save(draft.trim());
    }}>
      {action === "name" ? <label>版本名称
        <input autoFocus value={draft} placeholder="例如，送审稿" disabled={blocked}
          onChange={event => setDraft(event.target.value)} onFocus={event => event.target.select()} />
        {length > 80 && <span role="alert">名称最多 80 个字符</span>}
      </label> : <p>{action === "remove" ? "移除名称后，仍可在全部版本中找到此版本。" :
        `将版本 ${snapshot.version} 的内容恢复为新版本。当前内容仍保留在历史记录中。`}</p>}
      <div className="history-panel__actions">
        <button type="button" className="btn btn--ghost btn--sm" disabled={pending} onClick={cancel}>取消</button>
        <button type="submit" className="btn btn--primary btn--sm" disabled={blocked || (action === "name" && (!length || length > 80))}>
          {action === "restore" ? "确认恢复" : action === "remove" ? "确认移除" : "保存名称"}
        </button>
      </div>
    </form>}
    {error && <p role="alert">{error}</p>}
  </div>;
}

export function RevisionList({ id, kind, title, revision, busy, locked, onRestore, nameRequest = 0, preview, onOpenArtifact }: RevisionListProps) {
  const copy = useRevisionCopy(id, kind, onOpenArtifact);
  const [snapshots, setSnapshots] = useState<DocumentSnapshotMeta[] | null>(null);
  const [selected, setSelected] = useState<number | null>(null);
  const [showViews, setShowViews] = useState(false);
  const [named, setNamed] = useState(false);
  const [author, setAuthor] = useState("");
  const [action, setAction] = useState("");
  const [query, setQuery] = useState("");
  const closeSelection = () => { setSelected(null); setStartNaming(false); };
  const [error, setError] = useState("");
  const [attempt, setAttempt] = useState(0);
  const [startNaming, setStartNaming] = useState(false);
  const [pendingRequest, setPendingRequest] = useState(Boolean(nameRequest));

  useEffect(() => {
    setSnapshots(null);
    setSelected(null);
    setStartNaming(false);
    setError("");
    if (revision === null) return;
    let active = true;
    void api.listSnapshots(id).then(list => {
      if (!active) return;
      setSnapshots(list);
    }).catch(reason => {
      if (active) setError(reason instanceof Error ? reason.message : "加载历史版本失败");
    });
    return () => { active = false; };
  }, [id, revision, attempt]);

  const current = snapshots?.find(snapshot => snapshot.current);
  const stale = current && current.version !== revision;
  useEffect(() => {
    if (!pendingRequest || !current || stale || locked || revision === null) return;
    setNamed(false);
    setAuthor("");
    setAction("");
    setQuery("");
    setSelected(current.version);
    setStartNaming(true);
    setPendingRequest(false);
  }, [current, locked, pendingRequest, revision, stale]);

  const refresh = () => setAttempt(value => value + 1);
  if (error) return <p role="alert">{error} <button type="button" onClick={refresh}>重试</button></p>;
  if (!snapshots || revision === null) return <p className="history-panel__empty">{revision === null ? "请联网并等待当前更改同步后查看版本。" : "正在加载…"}</p>;
  if (showViews && current?.canRestore) return <ArtifactViewHistory id={id} onBack={() => setShowViews(false)} />;
  const authors = [...new Set(snapshots.flatMap(item => item.authorId ? [item.authorId] : []))];
  const search = query.trim().toLocaleLowerCase();
  const visible = snapshots.filter(item =>
    (!named || item.name) && (!author || item.authorId === author) && (!action || item.action === action) &&
    (!search || item.name?.toLocaleLowerCase().includes(search) || String(item.version) === search ||
      "版本 " + item.version === search));
  const filtering = !!(author || action || search);
  const disabled = busy || !!locked || !!stale;
  return <>
    <div role="group" aria-label="筛选版本" onKeyDown={event => event.stopPropagation()}>
      <div className="revision-filters">
      {[false, true].map(filter => <button type="button" key={String(filter)} aria-pressed={filter === named}
        onClick={() => { setNamed(filter); closeSelection(); }}>
        {filter ? "已命名版本" : "全部版本"}
      </button>)}
      </div>
      <div className="revision-search">
        <input type="search" aria-label="搜索版本" placeholder="名称或版本号" value={query}
          onChange={event => { setQuery(event.target.value); closeSelection(); }} />
        <select aria-label="修订人" value={author} onChange={event => { setAuthor(event.target.value); closeSelection(); }}>
          <option value="">全部修订人</option>
          {authors.map(id => <option key={id} value={id}>{id}</option>)}
        </select>
        <select aria-label="版本操作" value={action} onChange={event => { setAction(event.target.value); closeSelection(); }}>
          <option value="">全部操作</option>
          {Object.entries(actionLabels).map(([value, label]) => <option key={value} value={value}>{label}</option>)}
        </select>
      </div>
      <div className="revision-summary">
        <span role="status">{visible.length} / {snapshots.length} 个版本</span>
        {current?.canRestore && <button type="button" disabled={busy} onClick={() => setShowViews(true)}>浏览记录</button>}
        <button type="button" disabled={!filtering && !named} onClick={() => {
          setAuthor(""); setAction(""); setQuery(""); setNamed(false); closeSelection();
        }}>重置筛选</button>
        <button type="button" disabled={busy} onClick={refresh}>刷新列表</button>
      </div>
    </div>
    {stale && <p role="alert">当前内容与服务器版本不一致，请刷新文件后重试。</p>}
    {!visible.length && <p className="history-panel__empty">{filtering ? "没有符合条件的版本" : named ? "暂无已命名版本" : "暂无历史版本"}</p>}
    <ul className="history-panel__list">
      {visible.map(snapshot => {
        const { version, createdAt, name } = snapshot;
        return <li key={version}>
          <button type="button" className={`history-panel__item${snapshot.current ? " is-current" : ""}`}
            aria-expanded={selected === version} disabled={busy}
            onClick={() => { setStartNaming(false); setSelected(selected === version ? null : version); }}>
            <span>版本 {version}{snapshot.current ? "（当前）" : ""}</span>
            <time dateTime={createdAt}>{formatDate(createdAt)}</time>
            <span className="revision-byline">
              <span>{snapshot.action === "restore" ? `从版本 ${snapshot.restoredFrom} 恢复` : actionLabels[snapshot.action]}</span>
              <span>修订人 <bdi>{snapshot.authorId ?? "未知"}</bdi></span>
            </span>
            {name && <small>{name}</small>}
          </button>
          {selected === version && <>
            <RevisionActions key={`${snapshot.labelVersion}-${startNaming ? nameRequest : 0}`} snapshot={snapshot}
              initial={startNaming} disabled={disabled}
              onCopy={snapshot.canCopy ? () => copy(version) : undefined}
              onRestore={!preview && snapshot.canRestore && !snapshot.current ? () => onRestore(version, revision) : undefined}
              onDownload={async () => {
                const { blob, extension } = await api.exportRevision(id, version, kind);
                const link = document.createElement("a");
                link.href = URL.createObjectURL(blob);
                link.download = `${title}-版本${version}.${extension}`;
                startFileDownload(link);
                window.setTimeout(() => URL.revokeObjectURL(link.href), 1000);
              }}
              onName={async next => {
                await api.setRevisionLabel(id, version, snapshot.labelVersion, next);
                setStartNaming(false);
                setSnapshots(list => list?.map(item => item.version === version ?
                  { ...item, name: next, labelVersion: item.labelVersion + 1 } : item) ?? null);
                if (named && !next) setSelected(null);
              }} />
            {preview ? preview({ ...snapshot, canRestore: snapshot.canRestore && !disabled }) : <Suspense fallback={<p role="status">正在加载预览…</p>}>
              <RevisionPreview key={version} id={id} kind={kind} version={version} />
            </Suspense>}
          </>}
        </li>;
      })}
    </ul>
  </>;
}
