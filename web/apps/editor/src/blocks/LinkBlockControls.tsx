import { useEffect, useState } from "react";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import "./link-controls.css";

/** Stored targets remain data; only supported navigation schemes become links. */
export function navigableLink(raw: string): string | null {
  try {
    const url = new URL(raw.trim());
    return ["https:", "http:", "mailto:", "tel:"].includes(url.protocol) ? url.href : null;
  } catch { return null; }
}

export function LinkBlockControls({ blockId, url, session }: { blockId: string; url: string; session: BlockSessionApi }) {
  const [editing, setEditing] = useState(false);
  const [draft, setDraft] = useState(url);
  const [error, setError] = useState<string | null>(null);
  useEffect(() => { if (!editing) setDraft(url); }, [editing, url]);
  const href = navigableLink(url);
  return <div className="block-link-controls" onContextMenu={(event) => event.stopPropagation()}>
    {editing ? <form onSubmit={(event) => {
      event.preventDefault();
      const next = navigableLink(draft);
      if (!next) { setError("请输入完整的网页、邮件或电话链接"); return; }
      session.setLinkTarget(blockId, next);
      setError(null); setEditing(false);
    }}>
      <input aria-label="链接地址" autoFocus value={draft} disabled={session.state.editingLocked}
        onChange={(event) => setDraft(event.target.value)} onKeyDown={(event) => {
          if (event.key === "Escape") { setEditing(false); setError(null); }
        }} />
      <button type="submit" disabled={session.state.editingLocked}>保存链接</button>
      <button type="button" onClick={() => { setEditing(false); setError(null); }}>取消</button>
      {error && <span role="alert">{error}</span>}
    </form> : <>
      {href ? <a href={href} target="_blank" rel="noopener noreferrer" aria-label={`打开链接：${url}`}>{url}</a>
        : <span title="此链接格式暂不支持打开">{url}</span>}
      <button type="button" disabled={session.state.editingLocked} onClick={() => { setDraft(url); setEditing(true); }}>编辑链接</button>
    </>}
  </div>;
}
