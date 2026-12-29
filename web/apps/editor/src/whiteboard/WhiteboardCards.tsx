import { startFileDownload } from "../interaction/fileDownload.js";
import { authFetch } from "../auth/index.js";
import { createContext, useContext, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { whiteboardWebLink, type SceneElement, type WhiteboardCard } from "@open-office/schema/artifact";
import type { ArtifactLinkTarget } from "@open-office/schema/api";
import { api } from "../api.js";

import { artifactLink, linkKinds as kinds, linkRoles as roles, useLinkTargets as useTargets } from "../useLinkTargets.js";

// One permission-filtered directory per board. Never persist titles in the scene or in offline metadata.
const Targets = createContext<ReadonlyMap<string, ArtifactLinkTarget> | null>(null);
export const useCardTargets = () => useContext(Targets);
export function CardTargets({ elements, children }: { elements: readonly SceneElement[]; children: ReactNode }) {
  const { items, failed } = useTargets(elements.some(el => el.typeId === "whiteboard.artifact"));
  const byId = useMemo(() => items || failed ? new Map(items?.map(item => [item.artifactId, item])) : null, [items, failed]);
  return <Targets.Provider value={byId}>{children}</Targets.Provider>;
}

function fileSize(size: number) {
  return size < 1024 ? size + " B" : size < 1048576 ? (size / 1024).toFixed(1) + " KB" : (size / 1048576).toFixed(1) + " MB";
}

function Download({ url, name, size }: { url: string; name: string; size: number }) {
  const [state, setState] = useState<"idle" | "busy" | "error">("idle");
  async function download() {
    setState("busy");
    try {
      const response = await authFetch(url, { cache: "no-store" });
      if (!response.ok) throw new Error();
      const blob = await response.blob();
      if (blob.size !== size) throw new Error();
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = name;
      startFileDownload(a);
      window.setTimeout(() => URL.revokeObjectURL(a.href), 30000);
      setState("idle");
    } catch { setState("error"); }
  }
  return <button type="button" disabled={state === "busy"} onClick={() => void download()}
    title={state === "error" ? "下载失败，请检查网络和访问权限" : name}>
    {state === "error" ? "下载失败，重试" : state === "busy" ? "下载中…" : "下载"}
  </button>;
}

export function CardFace({ item, assetUrl }: { item: WhiteboardCard; assetUrl: (id: string) => string }) {
  const targets = useCardTargets();
  let title: string;
  let detail: string;
  let action: ReactNode;
  if (item.typeId === "whiteboard.link") {
    const url = whiteboardWebLink(item.attrs.href);
    title = item.attrs.title;
    detail = url?.host ?? "链接不可用";
    if (url) action = <a href={url.href} target="_blank" rel="noopener noreferrer" title={url.href}>打开链接</a>;
  } else if (item.typeId === "whiteboard.artifact") {
    const target = targets?.get(item.attrs.targetId);
    title = target?.title || "在线文档";
    detail = target ? kinds[target.kind] + " · " + roles[target.role] : targets ? "暂无权限或文件不可用" : "正在核对访问权限…";
    if (target) {
      action = <a href={artifactLink(target)} target="_blank" rel="noopener noreferrer">打开文档</a>;
    }
  } else {
    title = item.attrs.fileName;
    detail = "附件 · " + fileSize(item.attrs.size);
    action = <Download url={assetUrl(item.attrs.assetId)} name={title} size={item.attrs.size} />;
  }
  return <div className="wb-card">
    <svg viewBox="0 0 24 24" aria-hidden="true">
      <path d={item.typeId === "whiteboard.link"
        ? "M10 14l4-4M8 10l-3 3a4 4 0 005.7 5.7l3-3M16 14l3-3a4 4 0 00-5.7-5.7l-3 3"
        : item.typeId === "whiteboard.artifact"
          ? "M5 3h9l5 5v13H5z M14 3v6h5 M9 13h6 M9 17h4"
          : "M8 13l7-7a3 3 0 014.2 4.2L10 19.4a5 5 0 01-7-7l10-10 M8 13a1.5 1.5 0 002 2l6-6"} />
    </svg>
    <div><strong title={title}>{title}</strong><small title={detail}>{detail}</small></div>
    {action && <span onPointerDown={e => e.stopPropagation()} onDoubleClick={e => e.stopPropagation()}>{action}</span>}
  </div>;
}

export type CardDialogState = { mode: "link"; editing?: SceneElement & WhiteboardCard } | { mode: "artifact" };

export function CardDialog({ boardId, state, close, save }: {
  boardId: string; state: CardDialogState; close: () => void; save: (item: WhiteboardCard) => Promise<boolean>;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const picker = state.mode === "artifact";
  const editing = state.mode === "link" && state.editing?.typeId === "whiteboard.link" ? state.editing : undefined;
  const heading = picker ? "插入在线文档" : editing ? "编辑链接卡片" : "插入链接卡片";
  const [href, setHref] = useState(editing?.attrs.href ?? "");
  const [title, setTitle] = useState(editing?.attrs.title ?? "");
  const [filter, setFilter] = useState("");
  const [choice, setChoice] = useState("");
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState("");
  const { items, failed, refresh } = useTargets(picker);
  const visible = items?.filter(t => t.artifactId !== boardId &&
    (t.title + " " + kinds[t.kind]).toLowerCase().includes(filter.trim().toLowerCase()));
  const selected = visible?.find(t => t.artifactId === choice);
  useEffect(() => {
    const node = dialog.current!;
    node.showModal();
    node.querySelector("input")?.focus();
    return () => node.close();
  }, []);
  const submit = async () => {
    if (busy) return;
    setMessage("");
    setBusy(true);
    try {
      let item: WhiteboardCard;
      if (picker) {
        if (!selected) return;
        await api.linkTarget(selected.artifactId);
        item = { typeId: "whiteboard.artifact", attrs: { targetId: selected.artifactId } };
      } else {
        const url = whiteboardWebLink(href.trim());
        if (!url) { setMessage("请输入完整的 HTTP 或 HTTPS 链接，请勿包含账号或密码"); return; }
        if (!title.trim()) { setMessage("请填写显示名称"); return; }
        item = { typeId: "whiteboard.link", attrs: { href: href.trim(), title: title.trim() } };
      }
      if (await save(item)) close();
      else setMessage("未能保存卡片，请检查白板的同步状态后重试");
    } catch {
      if (picker) { refresh(); setChoice(""); }
      setMessage(picker ? "无法访问所选文档，请检查权限或网络后重试" : "未能保存链接，请重试");
    } finally { setBusy(false); }
  };
  return <dialog className="wb-card-dialog" ref={dialog} aria-label={heading}
    onCancel={e => { e.preventDefault(); if (!busy) close(); }} onKeyDown={e => e.stopPropagation()}>
    <form onSubmit={e => { e.preventDefault(); void submit(); }}>
      <header><h2>{heading}</h2><button type="button" aria-label="关闭" disabled={busy} onClick={close}>×</button></header>
      {picker ? <>
        <input type="search" aria-label="搜索在线文档" placeholder="按名称或文件类型搜索" value={filter} disabled={busy}
          onChange={e => { setFilter(e.target.value); setChoice(""); }} />
        <div className="wb-targets" role="radiogroup" aria-label="可插入的文件">
          {failed ? <button type="button" onClick={refresh}>获取文件失败，重试</button>
            : !visible ? <p>正在读取可访问的文件…</p>
            : !visible.length ? <p>{filter ? "未找到匹配的文件" : "没有可插入的文件"}</p>
            : visible.map(t => <label key={t.artifactId}>
              <input type="radio" name="target" value={t.artifactId} aria-label={t.title} checked={choice === t.artifactId}
                onChange={() => setChoice(t.artifactId)} disabled={busy} />
              <span title={t.title}>{t.title}</span><small>{kinds[t.kind]} · {roles[t.role]}</small>
            </label>)}
        </div>
        <small>仅插入文档入口。其他成员需要原文件的访问权限。</small>
      </> : <>
        <label>链接地址<input type="text" inputMode="url" placeholder="https://example.com" maxLength={8192}
          disabled={busy} value={href} onChange={e => setHref(e.target.value)} /></label>
        <label>显示名称<input type="text" maxLength={255} placeholder="卡片标题" value={title}
          disabled={busy} onChange={e => setTitle(e.target.value)} /></label>
      </>}
      {message && <p role="alert">{message}</p>}
      <footer><button type="button" disabled={busy} onClick={close}>取消</button>
        <button className="is-primary" type="submit" disabled={busy || (picker && !selected)}>{editing ? "保存" : "插入"}</button>
      </footer>
    </form>
  </dialog>;
}

/** Keep newly inserted cards distinct at the current zoom without changing the camera. */
export function cardBounds(existing: readonly Pick<SceneElement, "typeId" | "transform">[], center: { x: number; y: number }) {
  const width = 320, height = 88, gap = 16;
  const x = Math.round(center.x - width / 2);
  const y = Math.round(center.y - height / 2);
  const occupied = existing.filter(item => item.typeId !== "whiteboard.frame").map(item => item.transform)
    .filter(t => t.x < x + width && t.x + t.width > x).sort((a, b) => a.y - b.y);
  let below = y, above = y;
  for (const t of occupied) {
    if (t.y >= below + height + gap) break;
    below = Math.max(below, t.y + t.height + gap);
  }
  for (const t of occupied.reverse()) {
    if (t.y + t.height + gap > above) above = Math.min(above, t.y - gap - height);
  }
  return { x, y: below - y <= y - above ? below : above, width, height, rotation: 0 };
}
