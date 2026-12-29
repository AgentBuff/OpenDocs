import {PdfReader} from "../pdf/PdfReader.js";
import { useArtifactVisit } from "../hooks/useArtifactVisit.js";
import { type CSSProperties, useEffect, useRef, useState } from "react";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { api } from "../api.js";
import { WhiteboardPresentation } from "./WhiteboardPresentation.js";
import { StaticWhiteboardScene } from "./StaticWhiteboardScene.js";
import { useWhiteboardReviews, WhiteboardReviews } from "./WhiteboardReviews.js";
import { computeElementsBounds, type Camera } from "./whiteboardTypes.js";

/** Read-only links never open a writable offline session or replay its local drafts. */
export function WhiteboardReader({ id, title, onBack, onAccessChange, canComment, previewKey }: { previewKey?: string; canComment: boolean; onAccessChange: () => void; id: string; title: string; onBack(): void }) {
  const [snapshot, setSnapshot] = useState<SnapshotEnvelope | null>(null);
  useArtifactVisit(id, !!snapshot);
  const [error, setError] = useState("");
  const reviews = useWhiteboardReviews(id, canComment, onAccessChange, false);
  const [placing, setPlacing] = useState(false);
  const start = () => { reviews.show(null); setPlacing(true); };
  useEffect(() => {
    if (!canComment) setPlacing(false);
  }, [canComment]);
  const revision = reviews.page?.revision;
  const area = useRef<HTMLDivElement>(null);
  const drag = useRef<{ x: number; y: number } | null>(null);
  const [position, setPosition] = useState<Camera | null>(null);
  useEffect(() => {
    let active = true;
    if (revision === undefined) { setSnapshot(null); return; }
    void api.getArtifact(id).then(next => {
      if (next.artifact.artifactId !== id || next.artifact.payload.kind !== "whiteboard") throw new Error("白板数据不匹配");
      if (active) { setSnapshot(next); setError(""); }
    }).catch(e => { if (active) { setSnapshot(null); setError(String(e)); } });
    return () => { active = false; };
  }, [id, revision]);
  const payload = snapshot?.artifact.payload;
  const model = payload?.kind === "whiteboard" ? payload.data : null;
  const camera = position ?? model?.camera ?? { x: 0, y: 0, scale: 1 };
  const fit = () => {
    const box = area.current?.getBoundingClientRect();
    const bounds = model && computeElementsBounds(model.elements);
    if (!box || !bounds) { setPosition(null); return; }
    const scale = Math.min(2, (box.width - 80) / bounds.width, (box.height - 80) / bounds.height);
    setPosition({ scale, x: box.width / 2 - (bounds.minX + bounds.width / 2) * scale,
      y: box.height / 2 - (bounds.minY + bounds.height / 2) * scale });
  };
  const [presenting, setPresenting] = useState(false);
  const frames = model?.elements.filter(el => el.typeId === "whiteboard.frame") ?? [];
  useEffect(() => { if (!frames.length) setPresenting(false); }, [frames.length]);
  if(model?.elements[0]?.typeId==="whiteboard.pdf")return <PdfReader key={previewKey} previewOnly={!!previewKey} id={id} role="viewer" title={title} onBack={onBack}
    reviews={reviews} pages={Number(model.elements[0].attrs.pages)} onAccessChange={onAccessChange}/>;
  if (presenting && model && frames[0]) return <WhiteboardPresentation id={id} elements={model.elements}
    frames={frames} start={frames[0].id} exit={() => setPresenting(false)} />;
  return <main className="wb-studio wb-reader" aria-label="只读白板">
    <header className="wb-header">
      <button type="button" onClick={onBack}>返回文件列表</button>
      <strong>{title}</strong><span>只读</span>
      <button type="button" onClick={fit}>适应画布</button>
      {frames.length > 0 && <button type="button" onClick={() => setPresenting(true)}>分区演示</button>}
      {canComment && <button type="button" disabled={!model || reviews.busy}
        aria-pressed={placing} onClick={() => placing ? setPlacing(false) : start()}>
        {placing ? "取消定位" : "添加评论"}</button>}
      <button className="wb-reviews-toggle" aria-label="白板评论列表" aria-expanded={!!reviews.view}
        onClick={() => { setPlacing(false); reviews.show(reviews.view ? null : { kind: "list" }); }}>评论</button>
    </header>
    <div className="wb-canvas wb-canvas--grid-dots wb-cursor--grab" ref={area} aria-label="白板画布"
      style={{ cursor: placing ? "crosshair" : undefined, "--wb-cam-x": camera.x + "px", "--wb-cam-y": camera.y + "px", "--wb-grid-step": Math.max(10, 24 * camera.scale) + "px" } as CSSProperties}
      onWheel={e => {
        const box = e.currentTarget.getBoundingClientRect();
        const x = e.clientX - box.left, y = e.clientY - box.top;
        const scale = Math.max(.1, Math.min(4, camera.scale * Math.exp(-e.deltaY * .001)));
        setPosition({ scale, x: x - (x - camera.x) * scale / camera.scale, y: y - (y - camera.y) * scale / camera.scale });
      }}
      onPointerDown={e => {
        if (e.button !== 0) return;
        if (placing && canComment) {
          const rect = e.currentTarget.getBoundingClientRect();
          reviews.show({ kind: "new", point: { x: (e.clientX - rect.left - camera.x) / camera.scale,
            y: (e.clientY - rect.top - camera.y) / camera.scale } });
          setPlacing(false);
          return;
        }
        e.currentTarget.setPointerCapture(e.pointerId);
        drag.current = { x: e.clientX - camera.x, y: e.clientY - camera.y };
      }}
      onPointerMove={e => { if (drag.current) setPosition({ ...camera, x: e.clientX - drag.current.x, y: e.clientY - drag.current.y }); }}
      onLostPointerCapture={() => { drag.current = null; }}>
      {!model && <p role="status">{error || reviews.problem || "正在读取白板…"}</p>}
      <div className="wb-scene" style={{ transform: `translate(${camera.x}px,${camera.y}px) scale(${camera.scale})` }}>
        {model && <StaticWhiteboardScene id={id} elements={model.elements} />}
      </div>
      <WhiteboardReviews reviews={reviews} camera={camera} revision={revision ?? 0} start={start} synced={!!model && snapshot?.artifact.revision === revision}
        locate={p => setPosition({ ...camera, x: Math.max(80, ((area.current?.clientWidth ?? 0) - 352) / 2) - p.x * camera.scale,
          y: (area.current?.clientHeight ?? 0) / 2 - p.y * camera.scale })} />
    </div>
  </main>;
}
