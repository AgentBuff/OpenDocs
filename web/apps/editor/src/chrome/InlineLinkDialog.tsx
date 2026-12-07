import { useState } from "react";
import { parseInlineLink, type DocumentBookmark, type InlineLink } from "@open-office/schema/artifact";
import { Portal } from "@open-office/ui";

export function InlineLinkDialog({ initial, bookmarks, onApply, onClose }: { initial: InlineLink | null; bookmarks: DocumentBookmark[]; onApply: (link: InlineLink | null) => void; onClose: () => void }) {
  const [kind, setKind] = useState(initial?.type ?? "external");
  const [url, setUrl] = useState(initial?.type === "external" ? initial.url : "https://");
  const [targetId, setTargetId] = useState(initial?.type === "reference" ? initial.targetId : bookmarks[0]?.id ?? "");
  const [error, setError] = useState("");
  const submit = () => { try { onApply(parseInlineLink(kind === "external" ? { type: kind, url: url.trim() } : { type: kind, targetId })); } catch (cause) { setError(cause instanceof Error ? cause.message : "链接无效"); } };
  return <Portal><div className="paragraph-settings__scrim"><section className="paragraph-settings" role="dialog" aria-label="文字超链接" aria-modal="true" onKeyDown={event => { if (event.key === "Escape") { event.stopPropagation(); onClose(); } }}>
    <header className="paragraph-settings__header"><h2>文字超链接</h2></header>
    <div className="paragraph-settings__body"><label>链接到<select value={kind} onChange={event => setKind(event.target.value as "external" | "reference")}><option value="external">网址或邮箱</option><option value="reference">文档书签</option></select></label>
      {kind === "external" ? <label>链接地址<input autoFocus value={url} onChange={event => setUrl(event.target.value)} /></label> : <label>书签<select value={targetId} onChange={event => setTargetId(event.target.value)}><option value="">请选择书签</option>{bookmarks.map(item => <option key={item.id} value={item.id}>{item.name}</option>)}</select></label>}
      {error && <p role="alert">{error}</p>}</div>
    <footer className="paragraph-settings__footer"><button type="button" onClick={() => onApply(null)}>移除链接</button><button type="button" onClick={onClose}>取消</button><button type="button" onClick={submit}>确定</button></footer>
  </section></div></Portal>;
}
