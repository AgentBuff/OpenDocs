import { useEffect, useRef, useState } from "react";
import { api } from "./api.js";
import { artifactLink, linkKinds, linkRoles, useLinkTargets } from "./useLinkTargets.js";
import "./link-dialog.css";

type Props = {
  id: string;
  location?: string;
  initialText?: string;
  preserveValue?: boolean;
  preserveHint?: (busy: boolean) => React.ReactNode;
  showFilters?: boolean;
  close(): void;
  insert(address: string, text?: string): string | null | Promise<string | null>;
};

/** Resolve access again at submit time. Never copy a private filename into a shared artifact by default. */
export function OnlineDocumentDialog({ id, location, initialText = "", preserveValue, preserveHint, showFilters, close, insert }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [text, setText] = useState(initialText);
  const [scope, filter] = useState("全部");
  const [query, setQuery] = useState("");
  const [choice, setChoice] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const { items, failed, refresh } = useLinkTargets(true);
  const visible = items?.filter(
    (item) =>
      item.artifactId !== id &&
      (scope === "全部" || (scope === "最近查看" && item.lastViewedAt) ||
        (scope === "我的收藏" && item.starred) || (scope === "我的文档" && item.role === "owner")) &&
      (item.title + " " + linkKinds[item.kind]).toLowerCase().includes(query.trim().toLowerCase())
  );
  if (scope === "最近查看") visible?.sort((a, b) => Date.parse(b.lastViewedAt!) - Date.parse(a.lastViewedAt!));
  const selection = visible?.find((item) => item.artifactId === choice);
  useEffect(() => {
    const node = dialog.current!;
    node.showModal();
    node.querySelector("input")?.focus();
    return () => node.close();
  }, []);

  const save = async () => {
    if (!selection || busy) return;
    setBusy(true);
    setError("");
    try {
      const current = await api.linkTarget(selection.artifactId);
      if (!dialog.current?.open) return;
      const address = new URL(artifactLink(current), window.location.href).href;
      const label = !preserveValue && text.trim() && text !== initialText ? text.trim() : undefined;
      const reason = await insert(address, label ?? (!preserveValue && !initialText.trim() ? "在线文档" : undefined));
      if (reason) setError(reason);
      else close();
    } catch {
      setChoice("");
      refresh();
      setError("无法访问所选文档，请检查权限和网络。");
    } finally {
      setBusy(false);
    }
  };

  return (
    <dialog className="ss-link-dialog" ref={dialog} aria-label="插入在线文档"
      onKeyDown={event => event.stopPropagation()}
      onCancel={event => { event.preventDefault(); if (!busy) close(); }}>
      <form onSubmit={event => { event.preventDefault(); void save(); }}>
        <header>
          <h2>插入在线文档</h2>
          {location && <span>{location}</span>}
          <button type="button" aria-label="关闭链接设置" disabled={busy} onClick={close}>×</button>
        </header>
        <input
          type="search"
          aria-label="搜索在线文档"
          placeholder="按名称或文件类型搜索"
          value={query}
          disabled={busy}
          onChange={(e) => {
            setQuery(e.target.value);
            setChoice("");
          }}
        />
        {showFilters && <>
          <div className="ss-link-modes ss-link-filters" aria-label="筛选文件" role="group">
            {["全部","最近查看","我的收藏","我的文档"].map(name =>
              <button key={name} type="button" aria-pressed={name === scope} disabled={busy}
                onClick={() => { filter(name); setChoice(""); }}>{name}</button>)}
          </div>
          {scope === "最近查看" && <small>仅显示已开启浏览记录且你仍有权限的文件。</small>}
        </>}
        <div className="ss-link-targets" role="radiogroup" aria-label="可插入的文件">
          {failed ? (
            <button type="button" onClick={refresh}>
              获取文件失败，重试
            </button>
          ) : !visible ? (
            <p>正在读取可访问的文件…</p>
          ) : !visible.length ? (
            <p>没有匹配的文件</p>
          ) : (
            visible.map((item) => (
              <label key={item.artifactId}>
                <input
                  type="radio"
                  name="file"
                  value={item.artifactId}
                  aria-label={item.title}
                  disabled={busy}
                  checked={choice === item.artifactId}
                  onChange={() => setChoice(item.artifactId)}
                />
                <span>{item.title}</span>
                <small>
                  {linkKinds[item.kind]} · {linkRoles[item.role]}
                </small>
              </label>
            ))
          )}
        </div>
        <small>其他人打开链接时仍需原文件的访问权限。</small>
        {preserveValue ? preserveHint?.(busy) ?? <small>保留现有单元格值或公式，仅修改链接。</small> : (
          <label>显示文字
            <input type="text" maxLength={showFilters ? 120 : 32767} disabled={busy} value={text}
              placeholder={initialText || "在线文档"} onChange={event => setText(event.target.value)} />
          </label>
        )}
        {error && <p role="alert">{error}</p>}
        <footer>
          <button type="button" disabled={busy} onClick={close}>取消</button>
          <button type="submit" disabled={busy || !selection}>插入</button>
        </footer>
      </form>
    </dialog>
  );
}
