import { useImperativeHandle, useRef, useState, type PointerEvent, type RefObject } from "react";
import type { SpreadsheetChart, SpreadsheetChartFrame as Frame } from "@open-office/schema/artifact";
import { ChartSvg, useChartData } from "./SpreadsheetChartPanel.js";
import { changeChartFrame, chartFrame, chartHandles, sameFrame, type ChartGesture } from "./chartLayout.js";
import type { ChartProjection } from "./chartEngine.js";

export interface ChartGridActions {
  placement: () => Frame;
  reveal: (id: string) => void;
  clear: () => void;
}

export interface ChartGridTools {
  actions: RefObject<ChartGridActions>;
  visible: boolean;
  canEdit: boolean;
  canDelete: boolean;
  select: (id: string, openPanel: boolean) => void;
  move: (id: string, frame: Frame) => void;
  remove: (id: string) => void;
}

interface LayerProps {
  tools: ChartGridTools;
  sheetId: string;
  charts: readonly SpreadsheetChart[];
  project: ChartProjection;
  viewport: RefObject<HTMLDivElement>;
  scale: number;
  left: number;
  top: number;
  width: number;
  height: number;
  frozenWidth: number;
  frozenHeight: number;
}

export function SpreadsheetChartLayer(props: LayerProps) {
  const { charts, viewport, tools, scale, left, top, width, height, frozenWidth, frozenHeight } = props;
  const [selected, select] = useState<string | null>(null);
  useImperativeHandle(tools.actions, () => ({
    placement() {
      const offset = (charts.length % 6) * 24;
      const room = (width - frozenWidth) / scale;
      const x = Math.max(12, Math.min(240 + offset, room - 436));
      const y = Math.max(12, Math.min(28 + offset, (height - frozenHeight) / scale - 276));
      return changeChartFrame({ x: 0, y: 0, width: 416, height: 256 }, "move",
        (left + frozenWidth) / scale + x, (top + frozenHeight) / scale + y);
    },
    clear: () => select(null),
    reveal(id) {
      const index = charts.findIndex(chart => chart.id === id);
      if (index < 0 || !viewport.current) return;
      select(id);
      const box = chartFrame(charts[index].frame, index);
      viewport.current.scrollTo({
        left: box.x * scale - frozenWidth - Math.max(12, (width - frozenWidth - box.width * scale) / 2),
        top: box.y * scale - frozenHeight - Math.max(12, (height - frozenHeight - box.height * scale) / 2),
      });
    },
  }));

  if (!tools.visible) return null;
  // Only project charts intersecting this viewport. Keep selected objects
  // mounted during a gesture so the browser retains pointer capture.
  return <>{charts.map((chart, index) => {
    const frame = chartFrame(chart.frame, index);
    const active = selected === chart.id;
    const visible = (frame.x + frame.width) * scale >= left && (frame.y + frame.height) * scale >= top
      && frame.x * scale <= left + width && frame.y * scale <= top + height;
    if (!active && !visible) return null;
    return <GridChart key={chart.id} {...props} chart={chart} frame={frame} active={active} select={select} />;
  })}</>;
}

type Gesture = { pointer: number; action: ChartGesture; start: Frame; x: number; y: number };

function GridChart({ chart, frame, active, select, project, sheetId, scale, viewport, tools }: LayerProps & {
  chart: SpreadsheetChart; frame: Frame; active: boolean; select: (id: string | null) => void;
}) {
  const result = useChartData(chart, sheetId, project);
  const gesture = useRef<Gesture | null>(null);
  const [draft, setDraft] = useState<Frame | null>(null);
  const box = draft ?? frame;
  const point = (event: PointerEvent) => ({
    x: event.clientX + (viewport.current?.scrollLeft ?? 0),
    y: event.clientY + (viewport.current?.scrollTop ?? 0),
  });
  function start(event: PointerEvent<HTMLDivElement>) {
    if (event.button !== 0 || !event.isPrimary || gesture.current || (event.target as Element).closest("button")) return;
    event.preventDefault();
    event.stopPropagation();
    event.currentTarget.focus({ preventScroll: true });
    select(chart.id);
    if (!tools.canEdit) return;
    const action = ((event.target as HTMLElement).dataset.handle ?? "move") as ChartGesture;
    gesture.current = { pointer: event.pointerId, action, start: frame, ...point(event) };
    event.currentTarget.setPointerCapture(event.pointerId);
  }
  function cancel() {
    gesture.current = null;
    setDraft(null);
  }
  function update(event: PointerEvent<HTMLDivElement>, commit: boolean) {
    const drag = gesture.current;
    if (!drag || drag.pointer !== event.pointerId) return;
    event.stopPropagation();
    if (!tools.canEdit || !sameFrame(frame, drag.start)) return cancel();
    const pos = point(event);
    const next = changeChartFrame(drag.start, drag.action, (pos.x - drag.x) / scale, (pos.y - drag.y) / scale);
    if (!commit) return setDraft(next);
    cancel();
    if (!sameFrame(frame, next)) tools.move(chart.id, next);
  }
  return <div className={`ss-grid-chart${active ? " is-selected" : ""}${draft ? " is-dragging" : ""}`}
    style={{ left: box.x * scale, top: box.y * scale, width: box.width * scale, height: box.height * scale }}
    role="group" tabIndex={0} aria-label={`工作表图表 ${chart.title || "未命名图表"}`} data-editable={tools.canEdit}
    aria-description={tools.canEdit ? "拖动或方向键移动，按住 Shift 加方向键调整尺寸，回车打开图表设置" : "回车打开图表面板"}
    onFocus={() => { select(chart.id); tools.select(chart.id, false); }}
    onPointerDown={start} onPointerMove={event => update(event, false)} onPointerUp={event => update(event, true)}
    onLostPointerCapture={cancel} onPointerCancel={cancel}
    onDoubleClick={() => tools.select(chart.id, true)}
    onKeyDown={event => {
      if ((event.ctrlKey || event.metaKey) && ["s", "z", "y"].includes(event.key.toLowerCase())) return;
      event.stopPropagation();
      if ((event.target as Element).closest("button") && event.key !== "Escape") return;
      const key = event.key;
      if (key === "Escape") {
        event.preventDefault();
        if (gesture.current) cancel();
        else { select(null); viewport.current?.focus({ preventScroll: true }); }
      } else if (gesture.current) return;
      else if (key === "Enter" || key === " ") {
        event.preventDefault();
        tools.select(chart.id, true);
      } else if (key === "Backspace" || key === "Delete") {
        event.preventDefault();
        if (tools.canDelete) {
          viewport.current?.focus({ preventScroll: true });
          tools.remove(chart.id);
        }
      } else if (key.startsWith("Arrow")) {
        event.preventDefault();
        if (!tools.canEdit) return;
        const dx = key === "ArrowLeft" ? -1 : key === "ArrowRight" ? 1 : 0;
        const dy = key === "ArrowUp" ? -1 : key === "ArrowDown" ? 1 : 0;
        const next = changeChartFrame(frame, event.shiftKey ? "se" : "move", dx * 8, dy * 8);
        if (!sameFrame(frame, next)) tools.move(chart.id, next);
      }
    }}>
    {result?.dataset ? <ChartSvg chart={chart} dataset={result.dataset} aspect={box.width / box.height} />
      : <span>{result?.error ?? "正在计算图表…"}</span>}
    {active && <>
      <button type="button" className="ss-grid-chart__edit" aria-label="打开图表设置"
        onClick={() => tools.select(chart.id, true)}>设置</button>
      {tools.canEdit && Object.entries(chartHandles).map(([key, name]) =>
        <span key={key} className="ss-grid-chart__handle" data-handle={key} title={`调整图表大小（${name}）`}
          style={{ left: key.includes("w") ? 0 : key.includes("e") ? "100%" : "50%",
            top: key.includes("n") ? 0 : key.includes("s") ? "100%" : "50%", cursor: `${key}-resize` }} />)}
      {draft && <output>{box.width} × {box.height} · ({box.x}, {box.y})</output>}
    </>}
  </div>;
}
