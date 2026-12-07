import { useEffect, useRef, useState } from "react";
import type { DocumentBlock, DocumentCommand, ReferenceDisplay } from "@open-office/schema/artifact";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { resolveDocumentReference } from "../interaction/documentReferences.js";
import "./document-references.css";
export function DocumentReferencesPanel({ session, focus, onClose }: { focus?: { kind: "bookmark" | "caption" } | null; session: BlockSessionApi; onClose: () => void }) {
  const model = session.readDocumentModel();
  const [name, setName] = useState(""); const [label, setLabel] = useState("图"); const [captionText, setCaptionText] = useState("");
  const [targetId, setTargetId] = useState(""); const [display, setDisplay] = useState<ReferenceDisplay>("labelAndNumber");
  const [error, setError] = useState("");
  const nameInput = useRef<HTMLInputElement>(null);
  const captionInput = useRef<HTMLInputElement>(null);
  useEffect(() => {
    if (focus) (focus.kind === "bookmark" ? nameInput : captionInput).current?.focus();
  }, [focus]);
  if (!model) return null;
  const active = model.blocks.find(block => block.id === session.state.activeBlockId) ?? model.blocks[0];
  const locate = (id: string) => { session.setActiveBlock(id); requestAnimationFrame(() => document.querySelector(`[data-block-id="${CSS.escape(id)}"]`)?.scrollIntoView({ block: "center" })); };
  const apply = (commands: DocumentCommand[]) => { const applied = session.applyReferenceCommands(commands); setError(applied ? "" : "操作失败，请查看文档提示。"); return applied; };
  const insert = (kind: "caption" | "reference") => {
    if (!active) return;
    if (kind === "caption" && !label.trim()) { setError("请输入题注标签。"); return; }
    if (kind === "reference" && !resolveDocumentReference(model, targetId, display)) { setError("请选择有效的引用目标。"); return; }
    const blockId = `block-${crypto.randomUUID()}`, id = crypto.randomUUID();
    const block: DocumentBlock = { id: blockId, kind: { type: "paragraph" }, data: { type: "none" }, children: [], presentation: { ...active.presentation, list: null }, content: { text: kind === "caption" ? captionText : "参见", runs: [] } };
    const parent = model.blocks.find(item => item.children.includes(active.id)); const siblings = parent?.children ?? model.root;
    const inserted = apply([{ type: "insertBlock", block, parentId: parent?.id ?? null, index: siblings.indexOf(active.id) + 1 }, kind === "caption" ? { type: "upsertCaption", caption: { id, blockId, targetBlockId: active.id, label: label.trim() } } : { type: "upsertCrossReference", reference: { id, blockId, targetId, display } }]);
    if (inserted) session.setActiveBlock(blockId);
  };
  return <aside className="document-references" aria-label="书签与引用"><header><strong>书签与引用</strong><button type="button" onClick={onClose}>关闭</button></header>
    <p>当前目标：{active?.content?.text.slice(0, 40) || active?.kind.type || "无"}</p>
    <fieldset><legend>书签</legend><label>书签名称<input ref={nameInput} value={name} onChange={event => setName(event.target.value)} /></label><button type="button" disabled={!active || !name.trim()} onClick={() => { if (!active) return; apply([{ type: "upsertBookmark", bookmark: { id: crypto.randomUUID(), name: name.trim(), blockId: active.id } }]); }}>添加书签</button>
      {model.references.bookmarks.map(item => <div key={item.id}><button type="button" disabled={!model.blocks.some(block => block.id === item.blockId)} onClick={() => locate(item.blockId)}>{item.name}</button><button type="button" aria-label={`删除书签 ${item.name}`} onClick={() => apply([{ type: "deleteBookmark", id: item.id }])}>删除</button></div>)}</fieldset>
    <fieldset><legend>自动题注</legend><label>题注标签<input value={label} onChange={event => setLabel(event.target.value)} /></label><label>题注文字<input ref={captionInput} value={captionText} onChange={event => setCaptionText(event.target.value)} /></label><button type="button" disabled={!active} onClick={() => insert("caption")}>插入题注</button><small>编号根据同标签题注的正文顺序自动更新。</small>
      {model.references.captions.map(item => <div key={item.id}><button type="button" onClick={() => locate(item.blockId)}>{resolveDocumentReference(model, item.id, "labelAndNumber")?.text ?? "题注目标已删除"}</button><button type="button" aria-label={`删除题注 ${item.id}`} onClick={() => apply([{ type: "deleteCaption", id: item.id }, ...(model.blocks.some(block => block.id === item.blockId) ? [{ type: "deleteBlock" as const, blockId: item.blockId }] : [])])}>删除</button></div>)}</fieldset>
    <fieldset><legend>交叉引用</legend><label>引用目标<select value={targetId} onChange={event => setTargetId(event.target.value)}><option value="">请选择</option>{[...model.references.bookmarks.map(item => ({ id: item.id, text: item.name })), ...model.references.captions.map(item => ({ id: item.id, text: resolveDocumentReference(model, item.id, "labelAndNumber")?.text ?? "题注目标已删除" }))].map(item => <option key={item.id} value={item.id}>{item.text}</option>)}</select></label>
      <label>显示内容<select value={display} onChange={event => setDisplay(event.target.value as ReferenceDisplay)}><option value="labelAndNumber">标签与编号</option><option value="number">编号</option><option value="text">目标文字</option></select></label><button type="button" disabled={!targetId || !active} onClick={() => insert("reference")}>插入交叉引用</button>
      {model.references.crossReferences.map(item => <div key={item.id}><button type="button" onClick={() => locate(item.blockId)}>{resolveDocumentReference(model, item.targetId, item.display)?.text ?? "引用目标已删除"}</button><button type="button" aria-label={`删除引用 ${item.id}`} onClick={() => apply([{ type: "deleteCrossReference", id: item.id }, ...(model.blocks.some(block => block.id === item.blockId) ? [{ type: "deleteBlock" as const, blockId: item.blockId }] : [])])}>删除</button></div>)}</fieldset>
    {error && <p role="alert">{error}</p>}
  </aside>;
}
