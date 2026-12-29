import { useLayoutEffect, useRef, useState, type RefObject } from "react";
import { createPortal } from "react-dom";
import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import {
  changeLink,
  connections,
  ports,
  sectionFrames,
  type Connection,
  type Port,
} from "./connections.js";
import { layer, snap } from "./connectionLayer.js";
import { shapeSettings } from "./shapeView.js";

const labels = { top: "上", bottom: "下", left: "左", right: "右" };
const options = ports.map((side) => (
  <option key={side} value={side}>
    {labels[side]}侧
  </option>
));

export function ConnectionTools({
  source,
  session,
  frame,
  before,
}: {
  source: string;
  session: BlockSessionApi;
  frame: RefObject<HTMLDivElement | null>;
  before: unknown;
}) {
  const [open, setOpen] = useState(false);
  const [target, setTarget] = useState("");
  const [start, setStart] = useState<Port>("bottom");
  const [end, setEnd] = useState<Port>("top");
  const [line, setLine] = useState<Connection["line"]>("elbow");
  const [error, setError] = useState("");
  const drag = useRef<{
    page: Element;
    pointer: number;
    before: unknown;
    x: number;
    y: number;
  } | null>(null);
  function cancel() {
    if (!drag.current) return;
    layer(drag.current.page).preview();
    drag.current = null;
  }
  useLayoutEffect(() => cancel, [open]);
  function escape(e: React.KeyboardEvent) {
    if (!open || e.key !== "Escape" || e.nativeEvent.isComposing) return;
    e.preventDefault();
    e.stopPropagation();
    if (!drag.current) setOpen(false);
    cancel();
  }
  function commit(edit: Connection | number, original: unknown) {
    const model = session.readDocumentModel();
    if (!model || session.state.editingLocked) return;
    try {
      session.insertCommandBatch([changeLink(model, source, original, edit)]);
      setError("");
    } catch (e) {
      setError(e instanceof Error ? e.message : "无法修改连线");
    }
  }
  const toggle = (
    <button
      type="button"
      aria-expanded={open}
      onKeyDown={escape}
      onClick={() => {
        setError("");
        setOpen(!open);
      }}
    >
      连接形状
    </button>
  );
  if (!open || !frame.current) return toggle;
  const model = session.readDocumentModel();
  const names = new Map<string, string>();
  if (model)
    for (const [id, raw] of sectionFrames(model, source)) {
      if (id === source) continue;
      const s = shapeSettings(raw);
      names.set(
        id,
        names.size +
          1 +
          " · " +
          (s.textBox ? "文本框" : s.preset.name) +
          " " +
          s.label.slice(0, 22),
      );
    }
  const chosen = target || names.keys().next().value;
  const links = connections(source, before);
  return (
    <>
      {toggle}
      {createPortal(
        <div className="shape-ports" onKeyDown={escape} onBlur={cancel}>
          {ports.map((side) => (
            <button
              key={side}
              type="button"
              data-port={side}
              aria-label={"从" + labels[side] + "侧连线"}
              title="拖到目标形状，或点击选定起点"
              aria-pressed={start === side}
              onClick={() => setStart(side)}
              onPointerDown={(event) => {
                const page = frame.current?.closest(".block-editor__page");
                if (!page || event.button !== 0 || !event.isPrimary) return;
                event.stopPropagation();
                event.currentTarget.focus({ preventScroll: true });
                event.currentTarget.setPointerCapture(event.pointerId);
                drag.current = {
                  page,
                  pointer: event.pointerId,
                  before,
                  x: event.clientX,
                  y: event.clientY,
                };
                setStart(side);
                setError("");
              }}
              onPointerMove={(e) => {
                const d = drag.current;
                if (!d || e.pointerId !== d.pointer || !frame.current) return;
                layer(d.page).preview({
                  frame: frame.current,
                  start: side,
                  point: { x: e.clientX, y: e.clientY },
                  line,
                });
              }}
              onPointerUp={(e) => {
                const d = drag.current;
                if (!d || e.pointerId !== d.pointer || !frame.current) return;
                if (Math.hypot(d.x - e.clientX, d.y - e.clientY) < 4)
                  return cancel();
                const hit = snap(d.page, {
                  frame: frame.current,
                  start: side,
                  point: { x: e.clientX, y: e.clientY },
                  line,
                });
                cancel();
                if (hit) {
                  setTarget(hit.target);
                  setEnd(hit.end);
                  commit(
                    {
                      source,
                      target: hit.target,
                      start: side,
                      end: hit.end,
                      line,
                    },
                    d.before,
                  );
                }
              }}
              onLostPointerCapture={cancel}
              onPointerCancel={cancel}
            />
          ))}
        </div>,
        frame.current,
      )}
      <div
        className="shape-link-tools"
        role="group"
        aria-label="连线设置"
        onKeyDown={escape}
      >
        {names.size ? (
          <>
            <span>拖动端点，或选择</span>
            <select
              aria-label="连线起点"
              value={start}
              onChange={(e) => setStart(e.target.value as Port)}
            >
              {options}
            </select>
            <span>→</span>
            <select
              aria-label="目标形状"
              value={chosen}
              onChange={(e) => setTarget(e.target.value)}
            >
              {chosen && !names.has(chosen) && (
                <option value={chosen} disabled>
                  目标不可用
                </option>
              )}
              {[...names].map(([id, name]) => (
                <option key={id} value={id}>
                  {name}
                </option>
              ))}
            </select>
            <select
              aria-label="连线终点"
              value={end}
              onChange={(e) => setEnd(e.target.value as Port)}
            >
              {options}
            </select>
            <select
              aria-label="连线样式"
              value={line}
              onChange={(e) => setLine(e.target.value as Connection["line"])}
            >
              <option value="elbow">折线</option>
              <option value="straight">直线</option>
            </select>
            <button
              type="button"
              disabled={!chosen || !names.has(chosen)}
              onClick={() =>
                chosen &&
                commit({ source, target: chosen, start, end, line }, before)
              }
            >
              添加连线
            </button>
          </>
        ) : (
          <span>请在本节再插入一个形状或文本框</span>
        )}
        {links.map((c, i) => (
          <button key={i} type="button" onClick={() => commit(i, before)}>
            断开 {labels[c.start]} → {names.get(c.target) ?? "目标不可用"}（
            {labels[c.end]}）
          </button>
        ))}
        {error && <span role="alert">{error}</span>}
      </div>
    </>
  );
}
