import { useCallback, useEffect, useRef, useState, type PointerEvent as ReactPointerEvent } from "react";
import type { SceneElement } from "@open-office/schema/artifact";
import { FontPicker } from "../typography/FontPicker.js";
import { useArtifactCapabilities } from "../hooks/useArtifactCapabilities.js";
import { useOfflineArtifactSession } from "../hooks/useOfflineArtifactSession.js";
import { OfflineSyncPanel } from "../chrome/OfflineSyncPanel.js";
import { artifactInputDraftKeys, useArtifactInputDraft } from "../runtime/artifactInputDrafts.js";
import "./whiteboard.css";

const isText = (value: unknown): value is string => typeof value === "string";

/** The renderer consumes canonical Scene Graph snapshots; gestures only preview transforms. */
export function WhiteboardStudio({ id, title, onBack }: { id: string; title: string; onBack: () => void }) {
  const { session, state } = useOfflineArtifactSession(id, "whiteboard", "whiteboard-web");
  const model = state.snapshot?.artifact.payload.kind === "whiteboard" ? state.snapshot.artifact.payload.data : null;
  const [selectedId, setSelectedId] = useState<string | null>(null);
  const [notice, setNotice] = useState<string | null>(null);
  const restoredOwner = useRef<string | null>(null);
  const gesture = useRef<{ id: string; pointerId: number; startX: number; startY: number; transform: SceneElement["transform"] } | null>(null);
  const [preview, setPreview] = useState<{ id: string; transform: SceneElement["transform"] } | null>(null);
  const { availableCapabilities, capabilitiesLoaded, capabilitiesError } = useArtifactCapabilities("whiteboard");
  const can = (typeId: string) => availableCapabilities.has(typeId);
  const selected = model?.elements.find(element => element.id === selectedId);
  const textSelected = selected?.typeId === "whiteboard.text";
  const textDraft = useArtifactInputDraft(`whiteboard:${selectedId ?? "none"}`, String(selected?.attrs.text ?? ""), isText, { artifactId: id, ownerId: state.ownerId });
  const text = textDraft.value;
  const saving = state.saving;

  useEffect(() => {
    if (!model || restoredOwner.current === `${id}:${state.ownerId}`) return;
    restoredOwner.current = `${id}:${state.ownerId}`;
    const keys = artifactInputDraftKeys(id, state.ownerId);
    const target = model.elements.find(element => keys.includes(`whiteboard:${element.id}`));
    if (target) setSelectedId(target.id);
  }, [model, id, state.ownerId]);
  useEffect(() => { if (selectedId && model && !model.elements.some(element => element.id === selectedId)) setSelectedId(null); }, [model, selectedId]);

  const updateText = useCallback(async (patch: Record<string, unknown>, force = false): Promise<boolean> => {
    if (!selected || !textSelected) return true;
    if (textDraft.conflicted && !force) { setNotice("此文字已被其他编辑者修改。你的输入草稿已保留，请先选择版本。"); return false; }
    const committedText = typeof patch.text === "string" ? patch.text : text;
    const attrs = { ...selected.attrs, text, ...patch };
    if (JSON.stringify(attrs) === JSON.stringify(selected.attrs)) { textDraft.clearIf(committedText); return true; }
    const accepted = await session.submit([{ typeId: "whiteboard.updateElement", payload: { type: "updateElement", elementId: selected.id, attrs } }]);
    if (accepted) { textDraft.clearIf(committedText); setNotice(null); }
    return accepted;
  }, [selected, textSelected, textDraft, text, session]);

  const addElement = async (kind: "text" | "rectangle" | "ellipse" | "line") => {
    if (!model) return;
    const element: SceneElement = {
      id: crypto.randomUUID(), typeId: kind === "text" ? "whiteboard.text" : "whiteboard.shape",
      transform: { x: 80 + model.elements.length * 24, y: 80 + model.elements.length * 32, width: kind === "text" ? 320 : 180, height: kind === "line" ? 4 : kind === "text" ? 160 : 120, rotation: 0 },
      attrs: kind === "text" ? { text: "双击编辑文字", fontFamily: '"Noto Sans SC", sans-serif', fontSize: 24 } : { shape: kind, fill: kind === "line" ? "#315ee7" : "#dce8ff", stroke: "#315ee7" }, children: [],
    };
    if (await session.submit([{ typeId: "whiteboard.addElement", payload: { type: "addElement", element, index: model.elements.length } }])) setSelectedId(element.id);
  };
  const deleteSelected = async () => {
    if (!selected) return;
    if (await session.submit([{ typeId: "whiteboard.deleteElement", payload: { type: "deleteElement", elementId: selected.id } }])) { textDraft.clear(); setSelectedId(null); }
  };
  const pointerDown = (event: ReactPointerEvent<HTMLDivElement>, element: SceneElement) => {
    if (event.button !== 0 || (event.target instanceof HTMLElement && event.target.closest("textarea, input, button, select"))) return;
    setSelectedId(element.id);
    if (!can("whiteboard.updateElement")) return;
    event.currentTarget.setPointerCapture(event.pointerId);
    gesture.current = { id: element.id, pointerId: event.pointerId, startX: event.clientX, startY: event.clientY, transform: element.transform };
  };
  const pointerMove = (event: ReactPointerEvent<HTMLDivElement>) => {
    const current = gesture.current;
    if (!current || current.pointerId !== event.pointerId) return;
    const scale = model?.camera.scale ?? 1;
    setPreview({ id: current.id, transform: { ...current.transform, x: current.transform.x + (event.clientX - current.startX) / scale, y: current.transform.y + (event.clientY - current.startY) / scale } });
  };
  const pointerUp = (event: ReactPointerEvent<HTMLDivElement>) => {
    const current = gesture.current;
    if (!current || current.pointerId !== event.pointerId) return;
    gesture.current = null;
    if (event.currentTarget.hasPointerCapture(event.pointerId)) event.currentTarget.releasePointerCapture(event.pointerId);
    const scale = model?.camera.scale ?? 1;
    const dx = (event.clientX - current.startX) / scale, dy = (event.clientY - current.startY) / scale;
    setPreview(null);
    if (Math.abs(dx) + Math.abs(dy) < 2) return;
    void session.submit([{ typeId: "whiteboard.updateElement", payload: { type: "updateElement", elementId: current.id, transform: { ...current.transform, x: current.transform.x + dx, y: current.transform.y + dy } } }]);
  };
  const history = (action: "undo" | "redo") => { void session.submitHistory(action); };
  return <main className="wb-studio" aria-label="白板编辑器" onKeyDown={event => {
    if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
    if ((event.target as HTMLElement).closest("textarea,input,select")) return;
    if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "z") { event.preventDefault(); history(event.shiftKey ? "redo" : "undo"); }
    if (event.key === "Delete" || event.key === "Backspace") { if (selected) { event.preventDefault(); void deleteSelected(); } }
  }}>
    <header><button onMouseDown={event => event.preventDefault()} onClick={() => { void updateText({ text }).then(accepted => { if (accepted) onBack(); }); }}>‹ 所有文件</button><strong>{title || "未命名白板"}</strong><span>{saving ? "同步中…" : state.pendingCount ? "待同步" : state.offline ? "离线副本" : textDraft.draft ? "输入草稿已保存在本机" : model && capabilitiesLoaded ? "已保存" : "加载中…"}</span></header>
    <div role="toolbar" aria-label="白板文字工具栏">
      <button disabled={!model || !can("whiteboard.addElement")} onClick={() => void addElement("text")}>添加文字</button>
      <button disabled={!model || !can("whiteboard.addElement")} onClick={() => void addElement("rectangle")}>矩形</button>
      <button disabled={!model || !can("whiteboard.addElement")} onClick={() => void addElement("ellipse")}>椭圆</button>
      <button disabled={!model || !can("whiteboard.addElement")} onClick={() => void addElement("line")}>线条</button>
      <FontPicker disabled={!textSelected || !can("whiteboard.updateElement")} value={typeof selected?.attrs.fontFamily === "string" ? selected.attrs.fontFamily : ""} onChange={fontFamily => { void updateText({ fontFamily }); }} />
      <label>字号<select aria-label="字号" disabled={!textSelected || !can("whiteboard.updateElement")} value={Number(selected?.attrs.fontSize) || 24} onChange={event => { void updateText({ fontSize: Number(event.target.value) }); }}>{[12,16,18,24,32,48,64,96].map(size => <option key={size}>{size}</option>)}</select></label>
      {selected?.typeId === "whiteboard.shape" && <label>填充颜色<input aria-label="图形填充颜色" type="color" value={String(selected.attrs.fill ?? "#dce8ff")} onChange={event => { void session.submit([{ typeId: "whiteboard.updateElement", payload: { type: "updateElement", elementId: selected.id, attrs: { ...selected.attrs, fill: event.target.value } } }]); }} /></label>}
      <button disabled={!selected || !can("whiteboard.deleteElement")} onMouseDown={event => event.preventDefault()} onClick={() => void deleteSelected()}>删除</button>
      <button aria-label="撤销" disabled={saving || !(state.canUndoPending || (can("whiteboard.history") && state.canUndo))} onClick={() => history("undo")}>撤销</button>
      <button aria-label="重做" disabled={saving || !(state.canRedoPending || (can("whiteboard.history") && state.canRedo))} onClick={() => history("redo")}>重做</button>
    </div>
    <OfflineSyncPanel session={session} />
    {(textDraft.conflicted || notice) && <div role="alert">{notice ?? "远端文字已更新，你的输入草稿已保留。"}<button onMouseDown={event => event.preventDefault()} onClick={() => { textDraft.acceptRemoteBaseline(); void updateText({ text }, true); }}>保留我的输入</button><button onMouseDown={event => event.preventDefault()} onClick={() => { textDraft.clear(); setNotice(null); }}>使用远端文字</button></div>}
    {textDraft.warning && <p role="alert">{textDraft.warning}</p>}
    {capabilitiesError && !availableCapabilities.size && <p role="alert">读取白板能力目录失败：{capabilitiesError}</p>}
    <div className="wb-canvas" aria-label="白板画布" onPointerDown={event => { if (event.target === event.currentTarget) { void updateText({ text }); setSelectedId(null); } }}>
      {state.loading && <p>正在加载白板…</p>}
      <div className="wb-scene" style={{ transform: `translate(${model?.camera.x ?? 0}px, ${model?.camera.y ?? 0}px) scale(${model?.camera.scale ?? 1})` }}>
        {model?.elements.map(element => {
          const transform = preview?.id === element.id ? preview.transform : element.transform;
          const shape = element.typeId === "whiteboard.shape";
          return <div key={element.id} data-element-id={element.id} className={`wb-element${shape ? " wb-element--shape" : ""}${selectedId === element.id ? " is-selected" : ""}`} tabIndex={0} role="group" aria-label={shape ? element.attrs.shape === "ellipse" ? "椭圆" : element.attrs.shape === "line" ? "线条" : "矩形" : "文字对象"} style={{ left: transform.x, top: transform.y, width: transform.width, height: transform.height, transform: `rotate(${transform.rotation}deg)`, fontFamily: typeof element.attrs.fontFamily === "string" ? element.attrs.fontFamily : undefined, fontSize: Number(element.attrs.fontSize) || 24, ...(shape ? { background: String(element.attrs.fill ?? "#dce8ff"), borderColor: String(element.attrs.stroke ?? "#315ee7"), borderRadius: element.attrs.shape === "ellipse" ? "50%" : 0 } : {}) }} onClick={() => setSelectedId(element.id)} onPointerDown={event => pointerDown(event, element)} onPointerMove={pointerMove} onPointerUp={pointerUp} onPointerCancel={() => { gesture.current = null; setPreview(null); }}>
            {element.typeId === "whiteboard.text" ? selectedId === element.id ? <textarea aria-label="白板文字" autoFocus value={text} onChange={event => textDraft.update(event.target.value)} onBlur={() => { void updateText({ text }); }} /> : <span>{String(element.attrs.text ?? "")}</span> : !shape && <span>暂不支持的对象：{element.typeId}</span>}
          </div>;
        })}
      </div>
    </div>
  </main>;
}
