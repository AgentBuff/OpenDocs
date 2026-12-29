import { HEADING_LEVELS } from "../toolbar/documentStyles.js";
import { useLayoutEffect, useRef, useState } from "react";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { currentToc, readTocSettings, tocData, tocFields, tocFonts, tocLeaders, type TocSettings } from "../runtime/tocSettings.js";
import "./document-toc.css";

interface Props {
  session: BlockSessionApi;
  insertAfter: string;
  locked: boolean;
  onClose(): void;
}

export function DocumentTocDialog({ session, insertAfter, locked, onClose }: Props) {
  const ref = useRef<HTMLDialogElement>(null);
  const [target] = useState(() => {
    const model = session.readDocumentModel();
    const block = model && currentToc(model, session.state.activeBlockId);
    return { id: block?.id, after: insertAfter, initial: readTocSettings(tocData(block)?.raw) };
  });
  const [draft, update] = useState(target.initial);
  const [failure, setFailure] = useState("");
  const items = session.tableOfContents().filter(item => item.level <= draft.maxLevel);
  const changed = () => {
    if (!target.id) {
      const model = session.readDocumentModel();
      return !session.projection.getBlock(target.after) || !model || !!currentToc(model, null);
    }
    const ext = tocData(session.projection.getBlock(target.id));
    return !ext || JSON.stringify(readTocSettings(ext.raw)) !== JSON.stringify(target.initial);
  };
  const stale = changed();

  useLayoutEffect(() => {
    const node = ref.current!;
    node.showModal();
    return () => node.close();
  }, []);

  const save = () => {
    if (locked || changed() || !draft.title.trim()) return;
    const settings = readTocSettings(draft);
    let id = target.id;
    if (id) {
      const ext = tocData(session.projection.getBlock(id));
      if (!ext) return;
      if (JSON.stringify(settings) !== JSON.stringify(target.initial)
          && !session.setExtensionData(id, { ...ext, raw: { ...tocFields(ext.raw), font: undefined, leader: undefined, ...settings } })) {
        setFailure("目录设置未保存，请重试。");
        return;
      }
    } else {
      const inserted = session.insertExtensionAfter(target.after, "oo.toc", settings);
      if (!inserted) { setFailure("无法在此处插入目录。"); return; }
      id = inserted;
    }
    session.setActiveBlock(id);
    onClose();
    const escaped = CSS.escape(id);
    requestAnimationFrame(() => document.querySelector(`[data-block-id="${escaped}"],[data-virtual-block-id="${escaped}"]`)?.scrollIntoView({ block: "center" }));
  };

  return <dialog ref={ref} className="doc-modal-card toc-dialog" aria-label="设置目录"
    onCancel={onClose} onKeyDown={event => event.stopPropagation()}>
    <header className="doc-modal-card__head"><strong>设置目录</strong>
      <button type="button" className="btn btn--ghost btn--sm" onClick={onClose}>关闭</button>
    </header>
    <form onSubmit={event => { event.preventDefault(); save(); }}>
      <div className="doc-modal-card__body">
        <label className="doc-modal-field">目录标题
          <input required type="text" maxLength={48} value={draft.title} onChange={e => update({ ...draft, title: e.target.value })} />
        </label>
        <label className="doc-modal-field doc-modal-field--row">显示级别
          <select aria-label="显示级别" value={draft.maxLevel} onChange={e => update({ ...draft, maxLevel: Number(e.target.value) })}>
            {HEADING_LEVELS.map(n => <option key={n} value={n}>{n === 1 ? "仅一级标题" : `显示到 ${n} 级标题`}</option>)}
          </select>
        </label>
        <label className="doc-modal-field doc-modal-field--row">
          <input type="checkbox" checked={draft.indent} onChange={e => update({ ...draft, indent: e.target.checked })} />按级别缩进
        </label>
        <label className="doc-modal-field doc-modal-field--row">
          <input type="checkbox" checked={draft.showPageNumbers} onChange={e => update({ ...draft, showPageNumbers: e.target.checked })} />分页和打印时显示页码
        </label>
        <div className="toc-dialog__style">
          <label>目录字体<select aria-label="目录字体" value={draft.font ?? ""} onChange={e => update({ ...draft, font: tocFonts.find(f => f === e.target.value) })}>
            <option value="">跟随正文</option>
            {tocFonts.map(font => <option key={font}>{font}</option>)}
          </select></label>
          <label>前导符<select aria-label="前导符" value={draft.leader ?? "dotted"} disabled={!draft.showPageNumbers}
            onChange={e => update({ ...draft, leader: e.target.value as TocSettings["leader"] })}>
            {Object.entries(tocLeaders).map(([id, name]) => <option key={id} value={id}>{name}</option>)}
          </select></label>
        </div>
        <section aria-label="目录预览" style={{ fontFamily: draft.font }}  className="toc-dialog__preview">
          <header><strong>{draft.title.trim() || "文档目录"}</strong><span>{items.length} 个标题</span></header>
          {!items.length && <span>当前级别没有条目。设置标题样式或段落大纲级别后，目录会自动更新。</span>}
          {items.slice(0, 12).map(item => <div key={item.blockId} style={{ paddingInlineStart: draft.indent ? (item.level - 1) * 16 : 0 }}>
            {item.text.trim() || "未命名标题"}
            {draft.showPageNumbers && <i aria-hidden="true" style={{ borderBottomStyle: draft.leader ?? "dotted" }} />}
          </div>)}
          {items.length > 12 && <span>另有 {items.length - 12} 个标题</span>}
        </section>
        {(stale || failure) && <div role="alert">{stale ? "目录或插入位置已更改，请关闭后重新打开。" : failure}</div>}
      </div>
      <footer className="doc-modal-card__foot">
        <button type="button" className="btn btn--ghost btn--sm" onClick={onClose}>取消</button>
        <button type="submit" className="btn btn--primary btn--sm" disabled={locked || stale || !draft.title.trim()}>
          {target.id ? "应用" : "插入目录"}
        </button>
      </footer>
    </form>
  </dialog>;
}
