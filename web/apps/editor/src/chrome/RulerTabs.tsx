import { useDismissableLayer } from "@open-office/ui";
import { useEffect, useRef, useState, type PointerEvent } from "react";
import type { ParagraphTabStop as Stop } from "@open-office/schema/artifact";
import type { RulerTabIntent } from "../toolbar/paragraphCommands.js";

type Align = Stop["align"];
export type CaptureTabChange = () => (intent: RulerTabIntent) => void;
export const tabNames = {
  left: "左对齐式制表位",
  decimal: "小数点对齐式制表位",
  center: "居中对齐式制表位",
  right: "右对齐式制表位",
};
const types = Object.keys(tabNames) as Align[];

function SymbolMark({ align }: { align: Align }) {
  return (
    <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
      <path
        stroke="currentColor"
        strokeWidth="1.8"
        fill="none"
        d={
          align === "left"
            ? "M3 2v9h9"
            : align === "right"
              ? "M11 2v9H2"
              : "M7 2v9M1 11h12"
        }
      />
      {align === "decimal" && (
        <circle fill="currentColor" cx="11" cy="6" r="1.5" />
      )}
    </svg>
  );
}

export function TabSelector({
  align,
  disabled,
  select,
}: {
  align: Align;
  disabled: boolean;
  select: (align: Align) => void;
}) {
  const host = useRef<HTMLDivElement>(null);
  const [open, setOpen] = useState(false);
  useEffect(() => {
    if (disabled) setOpen(false);
  }, [disabled]);
  const [index, setIndex] = useState(0);
  useDismissableLayer({
    enabled: open,
    rootRef: host,
    onDismiss: () => setOpen(false),
  });
  return (
    <div
      className="ruler-selector"
      ref={host}
      onBlur={(e) => {
        if (!e.currentTarget.contains(e.relatedTarget)) setOpen(false);
      }}
      onKeyDown={(event) => {
        if (
          !open ||
          !["ArrowUp", "ArrowDown", "Enter", " "].includes(event.key)
        )
          return;
        event.preventDefault();
        event.stopPropagation();
        if (event.key === "ArrowDown" || event.key === "ArrowUp") {
          setIndex(
            (i) =>
              (i + (event.key === "ArrowDown" ? 1 : types.length - 1)) %
              types.length,
          );
        } else {
          select(types[index]!);
          setOpen(false);
        }
      }}
      onPointerDown={(e) => e.preventDefault()}
    >
      <button
        type="button"
        aria-label="制表位类型"
        aria-expanded={open}
        aria-haspopup="menu"
        disabled={disabled}
        title={tabNames[align] + " · 选择后单击标尺添加"}
        onClick={() => {
          setIndex(types.indexOf(align));
          setOpen(!open);
        }}
      >
        <SymbolMark align={align} />
      </button>
      {open && !disabled && (
        <div
          role="menu"
          aria-label="制表位类型"
          className="ruler-selector__menu"
        >
          {types.map((key, i) => (
            <button
              key={key}
              type="button"
              role="menuitemradio"
              aria-checked={key === align}
              tabIndex={-1}
              data-current={i === index}
              onPointerEnter={() => setIndex(i)}
              onClick={() => {
                select(key);
                setOpen(false);
              }}
            >
              <SymbolMark align={key} />
              {tabNames[key]}
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

type Drag = {
  id: number;
  x: number;
  source?: Stop;
  startTwips: number;
  twips: number;
  remove: boolean;
  apply: (intent: RulerTabIntent) => void;
};

export function RulerTabs({
  origin,
  end,
  scale,
  height,
  align,
  stops = [],
  interval,
  capture,
}: {
  origin: number;
  end: number;
  scale: number;
  height: number;
  align: Align;
  stops?: readonly Stop[];
  interval: number;
  capture?: CaptureTabChange;
}) {
  const lane = useRef<HTMLDivElement>(null);
  const [drag, setDrag] = useState<Drag | null>(null);
  const limit = Math.min(31680, Math.floor(((end - origin) * 15) / scale));
  const px = (value: number) => (value * scale) / 15;
  const enabled = !!capture && limit > 0;
  const last = stops.at(-1)?.positionTwips ?? 0;
  const step = px(interval);
  // Don't generate thousands of indistinguishable ticks for a subpixel interval.
  const defaults: number[] = [];
  if (step >= 4)
    for (
      let t = (Math.floor(last / interval) + 1) * interval;
      t <= limit;
      t += interval
    )
      defaults.push(t);

  useDismissableLayer({
    enabled: drag !== null,
    rootRef: lane,
    onDismiss: () => setDrag(null),
  });
  const start = (event: PointerEvent<HTMLElement>, source?: Stop) => {
    if (!capture || !enabled || event.button !== 0 || drag || !lane.current)
      return;
    event.preventDefault();
    event.stopPropagation();
    const twips =
      source?.positionTwips ??
      Math.round(
        ((event.clientX - lane.current.getBoundingClientRect().left) * 15) /
          scale,
      );
    if (twips < 1 || twips > limit) return;
    event.currentTarget.setPointerCapture(event.pointerId);
    setDrag({
      id: event.pointerId,
      x: event.clientX,
      source,
      startTwips: twips,
      twips,
      remove: false,
      apply: capture(),
    });
  };
  function update(e: PointerEvent, finish: boolean) {
    if (!drag || drag.id !== e.pointerId || !lane.current) return;
    e.preventDefault();
    e.stopPropagation();
    const box = lane.current.getBoundingClientRect();
    const remove = e.clientY < box.top - 16 || e.clientY > box.bottom + 16;
    const twips = Math.max(
      1,
      Math.min(
        limit,
        drag.startTwips + Math.round(((e.clientX - drag.x) * 15) / scale),
      ),
    );
    if (!finish) {
      setDrag({ ...drag, twips, remove });
      return;
    }
    setDrag(null);
    if (!enabled) return;
    const from = drag.source?.positionTwips;
    if (remove) {
      if (from) drag.apply({ type: "tabStop", action: "remove", from });
    } else if (from) {
      if (from !== twips)
        drag.apply({ type: "tabStop", action: "move", from, to: twips });
    } else {
      drag.apply({
        type: "tabStop",
        action: "add",
        stop: { align, positionTwips: twips, leader: "none" },
      });
    }
  }
  const label = (v: number) => Number((v / 20).toFixed(2)) + " 磅";
  return (
    <div
      ref={lane}
      className="ruler-tabs"
      style={{ left: origin, width: Math.max(0, end - origin) }}
      data-enabled={enabled}
      aria-label="自定义制表位刻度"
      role="group"
      onPointerDown={(e) => start(e)}
      onPointerMove={(e) => update(e, false)}
      onPointerUp={(e) => update(e, true)}
      onLostPointerCapture={() => setDrag(null)}
      onPointerCancel={() => setDrag(null)}
    >
      {defaults.map((v) => (
        <i key={v} style={{ left: px(v) }} />
      ))}
      {stops
        .filter((s) => s.positionTwips <= limit)
        .map((s) => {
          const moving = drag?.source?.positionTwips === s.positionTwips;
          const title = tabNames[s.align] + " " + label(s.positionTwips);
          return (
            <button
              type="button"
              key={s.positionTwips}
              className="ruler-tabs__stop"
              style={{
                left: px(moving && drag ? drag.twips : s.positionTwips),
              }}
              aria-label={title}
              disabled={!enabled}
              data-moving={moving}
              data-align={s.align}
              title={title + " · 拖出标尺删除，方向键移动，Delete 删除"}
              onPointerDown={(e) => start(e, s)}
              onKeyDown={(e) => {
                if (
                  !capture ||
                  !["ArrowLeft", "ArrowRight", "Delete", "Backspace"].includes(
                    e.key,
                  )
                )
                  return;
                e.preventDefault();
                e.stopPropagation();
                const from = s.positionTwips;
                if (e.key === "Delete" || e.key === "Backspace") {
                  capture()({ type: "tabStop", action: "remove", from });
                  return;
                }
                const to = Math.max(
                  1,
                  Math.min(
                    limit,
                    from +
                      (e.key === "ArrowLeft" ? -1 : 1) *
                        (e.shiftKey ? 200 : 20),
                  ),
                );
                if (to === from) return;
                capture()({ type: "tabStop", action: "move", from, to });
                requestAnimationFrame(() =>
                  lane.current?.querySelectorAll("button").forEach((b) => {
                    if (
                      b.getAttribute("aria-label") ===
                      tabNames[s.align] + " " + label(to)
                    )
                      b.focus({ preventScroll: true });
                  }),
                );
              }}
            >
              <SymbolMark align={s.align} />
            </button>
          );
        })}
      {drag && (
        <>
          <div
            className="doc-ruler__guide-line"
            style={{ left: px(drag.twips), height }}
          />
          <div
            className="doc-ruler__hud"
            style={{ left: px(drag.twips) }}
            role="status"
          >
            {drag.remove
              ? drag.source
                ? "移除制表位"
                : "取消添加"
              : label(drag.twips)}
          </div>
        </>
      )}
    </div>
  );
}
