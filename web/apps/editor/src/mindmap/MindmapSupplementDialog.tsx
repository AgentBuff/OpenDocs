import { useEffect, useRef, useState } from "react";
import { webLink, type MindmapNode, type MindmapNodeSupplement } from "@open-office/schema/artifact";
import { MINDMAP_MARKER_GROUPS } from "./appearance.js";

export const supplementTitles = {
  icons: "图标 / 优先级标记", emoji: "表情", tags: "标签", note: "备注说明", hyperlink: "超链接",
} as const;
export type SupplementTool = keyof typeof supplementTitles;

export function parseMarkers(value: string) {
  return [...new Set(value.split(/[,，]/).map(v => v.trim()).filter(Boolean))];
}

export function supplementError(patch: Partial<MindmapNodeSupplement>) {
  const bytes = new TextEncoder();
  if (patch.hyperlink && (!webLink(patch.hyperlink) || bytes.encode(patch.hyperlink).length > 2048))
    return "请输入有效的 http:// 或 https:// 地址，最长 2048 字节";
  if (patch.markers?.some(item => bytes.encode(item).length > 64)) return "单个标签不能超过 64 字节";
  return "";
}

export function MarkerPalette({ markers, disabled, onToggle, emoji = false }: {
  markers: string[];
  disabled: boolean;
  onToggle: (item: string) => void;
  emoji?: boolean;
}) {
  const [group, setGroup] = useState(emoji ? 3 : 0);
  return <>
    <div className="mm-marker-tabs">
      {MINDMAP_MARKER_GROUPS.map((item, i) =>
        <button type="button" key={item.label} aria-pressed={group === i}
          className={group === i ? "is-active" : ""} onClick={() => setGroup(i)}>{item.label.split(" ")[0]}</button>)}
    </div>
    <div className="mm-marker-grid">
      {MINDMAP_MARKER_GROUPS[group]!.items.map(marker =>
        <button key={marker} type="button" aria-label={"标记 " + marker} aria-pressed={markers.includes(marker)}
          className={markers.includes(marker) ? "is-active" : ""} disabled={disabled} onClick={() => onToggle(marker)}>{marker}</button>)}
    </div>
  </>;
}

export function MindmapSupplementDialog({ tool, node, busy, onSave, onClose }: {
  tool: SupplementTool;
  node: MindmapNode;
  busy: boolean;
  onSave: (patch: Partial<MindmapNodeSupplement>) => Promise<boolean>;
  onClose: () => void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  const [original] = useState(node.supplement);
  const note = tool === "note";
  const link = tool === "hyperlink";
  const field = note ? "note" : link ? "hyperlink" : "markers";
  const [value, setValue] = useState(note ? original.note?.text ?? "" : link ? original.hyperlink ?? "" : original.markers.join(", "));
  const markers = parseMarkers(value);
  const trimmed = value.trim();
  const patch = note ? { note: trimmed ? { text: trimmed, runs: [] } : null }
    : link ? { hyperlink: trimmed || null } : { markers };
  const stale = JSON.stringify(original[field]) !== JSON.stringify(node.supplement[field]);
  const [failed, setFailed] = useState(false);
  const error = stale ? "该项已被更新，请关闭后重新打开" : supplementError(patch);
  useEffect(() => {
    const dialog = ref.current!;
    dialog.showModal();
    dialog.querySelector<HTMLElement>("textarea, input, .mm-marker-grid button")?.focus();
    return () => dialog.close();
  }, []);
  const save = async () => {
    if (busy || error) return;
    if (await onSave(patch)) onClose();
    else setFailed(true);
  };
  return <dialog ref={ref} className="mm-supplement" aria-label={supplementTitles[tool]}
    onCancel={event => { event.preventDefault(); if (!busy) onClose(); }} onKeyDown={event => event.stopPropagation()}>
    <form className="mm-modal mm-modal--sm" onSubmit={event => { event.preventDefault(); void save(); }}>
      <header className="mm-modal__head">
        <div><h2>{supplementTitles[tool]}</h2><p>{node.content?.text || "未命名主题"}</p></div>
        <button type="button" disabled={busy} onClick={onClose} aria-label="关闭编辑">×</button>
      </header>
      <div className="mm-supplement__body">
        {note ? <textarea aria-label="主题备注" rows={6} value={value} disabled={busy} placeholder="添加主题说明…"
          onChange={e => setValue(e.target.value)}
          onKeyDown={e => { if ((e.ctrlKey || e.metaKey) && e.key === "Enter" && !e.nativeEvent.isComposing) { e.preventDefault(); void save(); } }} />
        : link ? <>
          <input aria-label="链接地址" inputMode="url" placeholder="https://example.com" disabled={busy} value={value} onChange={e => setValue(e.target.value)} />
          {trimmed && !error && <a href={trimmed} target="_blank" rel="noreferrer">打开链接 ↗</a>}
        </> : <>
          {tool !== "tags" && <MarkerPalette markers={markers} disabled={busy} emoji={tool === "emoji"}
            onToggle={item => setValue((markers.includes(item) ? markers.filter(v => v !== item) : [...markers, item]).join(", "))} />}
          <label>图标与标签，用逗号分隔
            <input aria-label="主题标记" placeholder="重点, 待办" value={value} disabled={busy} onChange={e => setValue(e.target.value)} />
          </label>
        </>}
        {(error || failed) && <span role="alert">{error || "保存失败，请稍后重试"}</span>}
      </div>
      <footer className="mm-modal__footer">
        <button type="button" disabled={busy || !value} onClick={() => setValue("")}>清空</button>
        <button type="button" disabled={busy} onClick={onClose}>取消</button>
        <button className="mm-btn--primary" type="submit" disabled={busy || !!error}>确定</button>
      </footer>
    </form>
  </dialog>;
}

