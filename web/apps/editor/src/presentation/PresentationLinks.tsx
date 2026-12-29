import { isSlideLink } from "@open-office/schema";
import { actions, SlideNavigation, SlideJump, resolveSlide } from "./SlideNavigation.js";
import { useContext, useEffect, useRef, useState } from "react";
import type { PresentationV5Link, PresentationV5Asset, PresentationV5Node } from "@open-office/schema";
import { presentationLinkInfo } from "./presentationLinkInfo.js";
import { validLinkTooltip, webLink } from "@open-office/schema/artifact";
import { api } from "../api.js";
import { OnlineDocumentDialog } from "../OnlineDocumentDialog.js";
import { insertNodeCommand, registerPresentationAssetCommand } from "./commands.js";
import type { PresentationSubmit } from "./usePresentationSession.js";
import "../link-dialog.css";

type Kind = "web" | "document" | "attachment";
type Target = { slideId: string; revision: number };

export function PresentationLinkCard({ source, name, tooltip, artifactId, playback = false }: {
  source: string; name: string | null; tooltip?: string; artifactId: string; playback?: boolean;
}) {
  const nav = useContext(SlideNavigation);
  if (isSlideLink(source)) {
    const index = resolveSlide(nav, source);
    const action = actions.find(([value]) => value === source)?.[1];
    const text = name || action || "幻灯片";
    const info = <span className="ppt-link-card__title"><strong>{text}</strong>
      <small>{nav.slides[index] ? action || "第 " + (index + 1) + " 张" : "目标幻灯片不可用"}</small></span>;
    return <div className="ppt-link-card">
      {!playback && info}
      <SlideJump target={source} tip={tooltip} label={"跳转 " + text}>{playback ? info : "跳转"}</SlideJump>
    </div>;
  }
  const { attachment, label, href, details } = presentationLinkInfo(source, name, artifactId, playback);
  const content = <span className="ppt-link-card__title"><strong>{label}</strong><small>{details}</small></span>;
  const attributes = {
    href, download: attachment ? label : undefined, target: attachment ? undefined : "_blank", rel: "noopener noreferrer",
    title: attachment ? "下载 " + label : tooltip || href, "aria-label": (attachment ? "下载 " : "打开 ") + label,
  };
  return <div className="ppt-link-card" title={tooltip}>
    {playback && href
      ? <a {...attributes} onClick={e => e.stopPropagation()} onKeyDown={e => e.stopPropagation()}>{content}</a>
      : content}
    {!playback && href && <a {...attributes} draggable={false}
      onClick={e => e.stopPropagation()} onPointerDown={e => e.stopPropagation()}
      onKeyDown={e => e.stopPropagation()}>{attachment ? "下载" : "打开 ↗"}</a>}
  </div>;
}

export function usePresentationLinks({ artifactId, slideId, revision, nodes, page, submit, select, report, currentRevision }: {
  artifactId: string; slideId?: string; revision?: number; nodes: readonly PresentationV5Node[];
  page?: { width: number; height: number } | null;
  submit: PresentationSubmit; select: (nodeId: string) => void; report: (message: string) => void;
  currentRevision: () => number | undefined;
}) {
  const [panel, setPanel] = useState<(Target & { kind: Kind }) | null>(null);
  const [uploading, setUploading] = useState(false);
  const picker = useRef<HTMLInputElement>(null);
  const target = useRef<Target | null>(null);
  const active = useRef(slideId);
  useEffect(() => { active.current = slideId; return () => { active.current = undefined; }; }, [slideId, artifactId]);
  function open(kind: Kind) {
    if (!slideId || revision === undefined || uploading) return;
    if (kind === "attachment") {
      target.current = { slideId, revision };
      picker.current?.click();
    } else setPanel({ kind, slideId, revision });
  }
  async function insert(at: Target, source: string, name: string, asset?: PresentationV5Asset, tooltip?:string) {
    if (!page || at.slideId !== active.current || at.revision !== currentRevision()) return "页面已变化，请重新打开插入菜单";
    const id = "embed-" + crypto.randomUUID();
    // Reuse gaps after deletion. For a filled slide stagger the next card so it can be selected.
    const position = (seq: number) => {
      const cell = seq % 10;
      const offset = (Math.floor(seq / 10) % 5) * 0.012;
      return { x: page!.width * ((cell < 5 ? 0.06 : 0.54) + offset), y: page!.height * (0.09 + (cell % 5) * 0.17 + offset) };
    };
    const width = page.width * 0.4, height = page.height * 0.13;
    const occupied = nodes.filter(n => n.visible).map(n => n.transform);
    let location = position(0), best = Infinity;
    for (let i = 0; i < 50 && best > 0; i++) {
      const candidate = position(i);
      let overlap = 0;
      for (const rect of occupied) {
        const dx = Math.min(candidate.x + width, rect.x + rect.width) - Math.max(candidate.x, rect.x);
        const dy = Math.min(candidate.y + height, rect.y + rect.height) - Math.max(candidate.y, rect.y);
        if (dx > 0 && dy > 0) overlap += dx * dy;
      }
      if (overlap < best) { best = overlap; location = candidate; }
    }
    const node: PresentationV5Node = {
      id, orderKey: "ui-" + Date.now() + "-" + id, parentId: null, name,
      visible: true, locked: false, opacity: 1, layoutPlaceholderId: null, altText: null,
      transform: { ...location, width, height, rotation: 0 },
      kind: { type: "embed", data: { source, posterAssetId: null, ...(tooltip ? {tooltip} : {}) } },
    };
    const commands = asset ? [registerPresentationAssetCommand(asset)] : [];
    commands.push(insertNodeCommand(at.slideId, node, nodes.length));
    if (!await submit(commands, "local", at.slideId)) return "无法插入，请检查权限和同步状态";
    select(id);
    return null;
  }
  async function upload(file: File) {
    const at = target.current;
    target.current = null;
    if (!at || uploading) return;
    if (!file.size || file.size > 32 * 1024 * 1024) return report("请选择非空且不超过 32 MB 的文件");
    setUploading(true);
    let uploaded: string | undefined;
    try {
      const stored = await api.uploadAsset(artifactId, file, file.name);
      uploaded = stored.assetId;
      const failure = await insert(at, "agentbuff-asset:" + stored.assetId, file.name, {
        assetId: stored.assetId, digest: stored.checksum, mimeType: stored.contentType,
        width: null, height: null, originalAssetId: null,
      });
      if (failure) report(failure);
      else uploaded = undefined;
    } catch (reason) { report(reason instanceof Error ? reason.message : "文件上传失败"); }
    finally {
      if (uploaded) await api.deleteAsset(artifactId, uploaded).catch(() => undefined);
      setUploading(false);
    }
  }
  const close = () => setPanel(null);
  const dialogs = <>
    <input type="file" ref={picker} hidden aria-hidden="true" onChange={event => {
      const file = event.currentTarget.files?.[0];
      event.currentTarget.value = "";
      if (file) void upload(file);
    }} />
    {panel?.kind === "document" && <OnlineDocumentDialog id={artifactId} close={close}
      insert={(address, label) => insert(panel, new URL(address).search, label || "在线文档")} />}
    {panel?.kind === "web" && <WebLinkDialog close={close} save={(url, title, tip) => insert(panel, url, title, undefined, tip)} />}
  </>;
  return { dialogs, open, uploading };
}

export function WebLinkDialog({ close, save, selection }: {
  close: () => void;
  save: (address: string, label: string, tooltip?: string) => Promise<string | null>;
  selection?: { text: string; link?: PresentationV5Link; remove?: () => Promise<string | null> };
}) {
  const ref = useRef<HTMLDialogElement>(null);
  const navigation = useContext(SlideNavigation);
  const initial = selection?.link?.url ?? "";
  const [target, setTarget] = useState(isSlideLink(initial) ? initial : "");
  const [value, setValue] = useState(isSlideLink(initial) ? "" : initial);
  const destinations = navigation.slides.map((slide, i) => ["#slide:" + slide.slideId,
    "第 " + (i + 1) + " 张" + (slide.name ? " · " + slide.name : "")] as const);
  const title = [...destinations, ...actions].find(([id]) => id === target)?.[1];
  const [tip, setTip] = useState(selection?.link?.tooltip ?? "");
  const validTip = !tip.trim() || validLinkTooltip(tip.trim());
  const heading = selection ? "文字链接" : "插入链接";
  const [label, setLabel] = useState("");
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const url = webLink(value.trim());
  const valid = target ? !!title && isSlideLink(target) : !!url;
  useEffect(() => {
    const dialog = ref.current!;
    dialog.showModal();
    dialog.querySelector("input")?.focus();
    return () => dialog.close();
  }, []);
  async function apply(action: () => Promise<string | null>) {
    if (busy) return;
    setBusy(true);
    try {
      const reason = await action();
      if (reason) setError(reason);
      else close();
    } catch { setError("无法保存链接，请稍后重试"); }
    finally { setBusy(false); }
  }
  const remove = selection?.remove;
  return <dialog ref={ref} className="ss-link-dialog" aria-label={heading} onKeyDown={e => e.stopPropagation()}
    onCancel={e => { e.preventDefault(); if (!busy) close(); }}>
    <form onSubmit={async e => {
      e.preventDefault();
      if (busy || !valid || !validTip) return;
      await apply(() => save(target || value.trim(), label.trim() || title || url?.host || "", tip.trim() || undefined));
    }}>
      <header><h2>{heading}</h2><button type="button" aria-label="关闭链接设置" disabled={busy} onClick={close}>×</button></header>
      <label>链接到<select aria-label="链接到" disabled={busy} value={target} onChange={event => setTarget(event.target.value)}>
        <option value="">网页地址</option>
        {target && !title && <option value={target} disabled>目标幻灯片已删除</option>}
        <optgroup label="放映动作">{actions.map(([id, text]) => <option key={id} value={id}>{text}</option>)}</optgroup>
        <optgroup label="本文档中的幻灯片">{destinations.map(([id, text]) => <option key={id} value={id}>{text}</option>)}</optgroup>
      </select></label>
      {!target && <label>链接地址<input disabled={busy} value={value} onChange={e => setValue(e.target.value)} placeholder="https://example.com" /></label>}
      {selection ? <p className="ppt-selected-caption">{selection.text}</p> : <label>显示文字<input disabled={busy} value={label} onChange={e => setLabel(e.target.value)} placeholder={title || url?.host || "可选"} /></label>}
      <label>屏幕提示<input disabled={busy} value={tip} onChange={e => setTip(e.target.value)} placeholder="可选，鼠标悬停时显示" /></label>
      {!validTip && <p role="alert">请输入不超过 255 个字符的单行提示。</p>}
      {(error || (!target && value && !url)) && <p role="alert">{error || "请输入有效的 http:// 或 https:// 地址"}</p>}
      <footer>
        {remove && <button type="button" disabled={busy} onClick={() => void apply(remove)}>移除链接</button>}
        <button type="button" disabled={busy} onClick={close}>取消</button>
        <button type="submit" disabled={busy || !valid || !validTip}>{selection ? "应用" : "插入"}</button></footer>
    </form>
  </dialog>;
}

