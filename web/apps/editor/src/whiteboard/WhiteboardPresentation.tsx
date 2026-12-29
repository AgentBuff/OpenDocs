import { useEffect, useLayoutEffect, useRef, useState } from "react";
import type { SceneElement } from "@open-office/schema/artifact";
import { StaticWhiteboardScene } from "./StaticWhiteboardScene.js";
import { WhiteboardFramePresentBar } from "./WhiteboardDialogs.js";

/** Present a clipped read-only scene. The editor camera and selection remain untouched. */
export function WhiteboardPresentation({ id, elements, frames, start, exit }: {
  id: string;
  elements: readonly SceneElement[];
  frames: readonly SceneElement[];
  start: string;
  exit: () => void;
}) {
  const [activeId, setActiveId] = useState(start);
  const index = Math.max(0, frames.findIndex(frame => frame.id === activeId));
  const frame = frames[index];
  const area = useRef<HTMLDivElement>(null);
  const [size, setSize] = useState({ width: 0, height: 0 });
  const swipe = useRef<{ id: number; x: number; y: number } | null>(null);
  useEffect(() => {
    if (!frame) exit();
    else if (frame.id !== activeId) setActiveId(frame.id);
  }, [frame, activeId, exit]);
  useLayoutEffect(() => {
    const node = area.current;
    if (!node) return;
    node.focus();
    const resize = () => setSize({ width: node.clientWidth, height: node.clientHeight });
    resize();
    const observer = new ResizeObserver(resize);
    observer.observe(node);
    return () => observer.disconnect();
  }, []);
  if (!frame) return null;
  const { x, y, width, height, rotation } = frame.transform;
  const scale = Math.min(size.width / Math.max(width, 1), size.height / Math.max(height, 1));
  const step = (next: number) => {
    const target = frames[next];
    if (target) setActiveId(target.id);
  };
  return <main aria-label="白板分区演示" className="wb-studio wb-presentation"
    onDragOver={event => event.preventDefault()} onDrop={event => event.preventDefault()}>
    <div className="wb-stage" tabIndex={-1} ref={area} aria-label="分区放映区"
      onContextMenu={event => event.preventDefault()}
      onPointerDown={event => {
        if (!event.isPrimary || event.button !== 0) return;
        event.currentTarget.setPointerCapture(event.pointerId);
        swipe.current = { id: event.pointerId, x: event.clientX, y: event.clientY };
      }}
      onLostPointerCapture={() => { swipe.current = null; }}
      onPointerUp={event => {
        const origin = swipe.current;
        swipe.current = null;
        if (origin?.id !== event.pointerId) return;
        const dx = event.clientX - origin.x;
        if (Math.abs(dx) >= 48 && Math.abs(dx) > Math.abs(event.clientY - origin.y)) step(index + (dx < 0 ? 1 : -1));
      }}>
      <div className="wb-stage-clip" style={{ width: width * scale, height: height * scale }} ref={node => { if (node) node.inert = true; }}>
        <div className="wb-scene" style={{
          transform: `scale(${scale}) translate(${width / 2}px,${height / 2}px) rotate(${-rotation}deg) translate(${-x - width / 2}px,${-y - height / 2}px)`,
        }}>
          <StaticWhiteboardScene id={id} elements={elements} />
        </div>
      </div>
    </div>
    <WhiteboardFramePresentBar frames={frames} currentIndex={index} onStep={step} onExit={exit} />
  </main>;
}
