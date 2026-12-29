import { signedOffset } from "./floating.js";
import { WordArtPicker } from "./WordArtPicker.js";
import { useRef } from "react";
import { boxFonts, boxLines } from "./boxView.js";
import {
  shapeSize,
  shapeOffset,
  type ShapePatch,
  type ShapeSettings,
} from "./shapeView.js";

type FrameProps = {
  settings: ShapeSettings;
  apply: (patch: ShapePatch) => void;
};
export function MoveFrame({
  settings: s,
  apply,
  root,
  moveBy,
}: Omit<FrameProps, "apply"> & {
  root: boolean;
  moveBy: (delta: -1 | 1) => void;
  apply: (patch: ShapePatch, drop?: { id: string; after: boolean }) => void;
}) {
  const origin = useRef<{
    x: number;
    y: number;
    scale: number;
    left: number;
    top: number;
    available: number;
    raw: ShapeSettings["raw"];
    frame: HTMLElement;
    target?: HTMLElement;
    surface: HTMLElement | null;
    scrollTop: number;
    scrollLeft: number;
    animation?: number;
    edgeSince?: number;
  } | null>(null);
  function metrics(node: HTMLButtonElement) {
    const frame = node.parentElement!,
      container = frame.parentElement!;
    const scale =
      container.getBoundingClientRect().width / container.offsetWidth || 1;
    return {
      scale,
      left:
        (frame.getBoundingClientRect().left -
          container.getBoundingClientRect().left) /
        scale,
      top: s.floating
        ? (frame.getBoundingClientRect().top -
            container.getBoundingClientRect().top) /
          scale
        : s.offsetY,
      available: Math.max(0, container.clientWidth - frame.offsetWidth),
      raw: s.raw,
    };
  }
  function offset(
    dx: number,
    dy: number,
    start: ReturnType<typeof metrics>,
  ): ShapePatch {
    if (s.floating) {
      const f = { ...s.floating };
      if (dx) {
        f.x = signedOffset((f.alignH ? start.left : f.x) + dx);
        if (f.alignH) f.relativeH = "column";
        delete f.alignH;
      }
      if (dy) {
        f.y = signedOffset((f.alignV ? start.top : f.y) + dy);
        if (f.alignV) f.relativeV = "paragraph";
        delete f.alignV;
      }
      return { floating: f };
    }
    if (s.wrapSide !== "none") {
      const side = dx < 0 ? "left" : dx > 0 ? "right" : s.wrapSide;
      return { wrapSide: side, align: side };
    }
    const offsetY = shapeOffset(start.top + dy);
    if (Math.abs(dx) < 0.5) return { offsetY };
    return {
      align: "left",
      offsetX: shapeOffset(Math.min(start.available, start.left + dx)),
      offsetY,
    };
  }
  function delta(
    x: number,
    y: number,
    start: NonNullable<typeof origin.current>,
  ) {
    return {
      dx:
        (x - start.x + (start.surface?.scrollLeft ?? 0) - start.scrollLeft) /
        start.scale,
      dy:
        (y - start.y + (start.surface?.scrollTop ?? 0) - start.scrollTop) /
        start.scale,
    };
  }
  function preview(x: number, y: number) {
    const start = origin.current;
    if (!start || !start.frame.isConnected) return;
    if (start.animation !== undefined) cancelAnimationFrame(start.animation);
    const surface = start.surface;
    if (surface && Math.hypot(x - start.x, y - start.y) > 5) {
      const bounds = surface.getBoundingClientRect();
      const speed = Math.max(
        -20,
        Math.min(
          20,
          Math.min(0, y - bounds.top - 36) +
            Math.max(0, y - bounds.bottom + 36),
        ),
      );
      if (
        speed &&
        (speed < 0
          ? surface.scrollTop > 0
          : surface.scrollTop + surface.clientHeight < surface.scrollHeight - 1)
      ) {
        // A paragraph can be flush with the viewport edge. Give a quick drop
        // priority over scrolling so the pointer stays on the intended side.
        start.edgeSince ??= performance.now();
        start.animation = requestAnimationFrame(() => {
          if (origin.current !== start || !start.frame.isConnected) return;
          if (performance.now() - start.edgeSince! >= 320)
            surface.scrollTop += speed;
          preview(x, y);
        });
      } else delete start.edgeSince;
    } else delete start.edgeSince;
    const { dx, dy } = delta(x, y, start);
    start.frame.style.translate = dx + "px " + dy + "px";
  }
  function position(e: React.PointerEvent<HTMLButtonElement>) {
    const start = origin.current;
    if (!start || start.raw !== s.raw) return null;
    const { dx, dy } = delta(e.clientX, e.clientY, start);
    const slot = start.frame.closest<HTMLElement>("[data-virtual-block-id]");
    const stage = slot?.closest(".block-editor__stage");
    start.target?.removeAttribute("data-frame-drop");
    start.target = undefined;
    const moved = Math.hypot(dx, dy) > 5;
    // Choose the side from the drop position, not a one-pixel change in
    // direction on a vertical drag. Keyboard arrows still snap to either side.
    const horizontal =
      s.wrapSide === "none"
        ? dx
        : !moved
          ? 0
          : start.left + dx < start.available / 2
            ? -1
            : 1;
    if (root && stage && moved) {
      const target = document
        .elementsFromPoint(e.clientX, e.clientY)
        .map((el) => el.closest<HTMLElement>("[data-virtual-block-id]"))
        .find(
          (el) =>
            el &&
            el !== slot &&
            el.closest(".block-editor__stage") === stage &&
            el.closest(".block-editor__page-body") &&
            el.dataset.virtualMounted === "true",
        );
      if (
        target &&
        s.floating &&
        slot &&
        (target.dataset.sheet !== slot.dataset.sheet ||
          target.closest(".block-editor__page") !==
            slot.closest(".block-editor__page"))
      ) {
        const a = slot.getBoundingClientRect(),
          b = target.getBoundingClientRect();
        const f = { ...s.floating };
        delete f.alignV;
        delete f.alignH;
        return {
          patch: {
            floating: {
              ...f,
              relativeH: "column" as const,
              relativeV: "paragraph" as const,
              x: signedOffset(
                start.left + dx + (a.left - b.left) / start.scale,
              ),
              y: signedOffset(start.top + dy + (a.top - b.top) / start.scale),
            },
          },
          drop: { id: target.dataset.virtualBlockId!, after: false },
        };
      }
      if (target && !s.floating) {
        const rect = target.getBoundingClientRect();
        const after = e.clientY > rect.top + rect.height / 2;
        target.dataset.frameDrop = after ? "after" : "before";
        start.target = target;
        return {
          patch: { ...offset(horizontal, 0, start), offsetY: 0 },
          drop: { id: target.dataset.virtualBlockId!, after },
        };
      }
    }
    return { patch: offset(horizontal, dy, start) };
  }
  function cancel() {
    if (origin.current) {
      if (origin.current.animation !== undefined)
        cancelAnimationFrame(origin.current.animation);
      origin.current.frame.style.removeProperty("translate");
      origin.current.target?.removeAttribute("data-frame-drop");
      origin.current = null;
    }
  }
  return (
    <button
      className="shape-move"
      type="button"
      aria-label={s.textBox ? "移动文本框" : "移动形状"}
      title="拖到本页或其他页的段落上方或下方移动，Alt + ↑↓ 跨段，方向键微调，Shift 加速"
      onPointerDown={(e) => {
        if (e.button !== 0) return;
        e.currentTarget.setPointerCapture(e.pointerId);
        const surface = root
          ? e.currentTarget.closest<HTMLElement>(".editor__surface--blocks")
          : null;
        origin.current = {
          surface,
          scrollTop: surface?.scrollTop ?? 0,
          scrollLeft: surface?.scrollLeft ?? 0,
          ...metrics(e.currentTarget),
          frame: e.currentTarget.parentElement!,
          x: e.clientX,
          y: e.clientY,
        };
      }}
      onPointerMove={(e) => {
        if (position(e)) preview(e.clientX, e.clientY);
      }}
      onPointerUp={(e) => {
        const p = position(e);
        cancel();
        if (p) apply(p.patch, p.drop);
      }}
      onPointerCancel={cancel}
      onLostPointerCapture={cancel}
      onKeyDown={(e) => {
        if (e.key === "Escape") {
          cancel();
          return;
        }
        const step = e.shiftKey ? 10 : 1;
        const dx =
          e.key === "ArrowLeft" ? -step : e.key === "ArrowRight" ? step : 0;
        const dy =
          e.key === "ArrowUp" ? -step : e.key === "ArrowDown" ? step : 0;
        if (!dx && !dy) return;
        e.preventDefault();
        e.stopPropagation();
        if (dy && (e.altKey || s.wrapSide !== "none")) moveBy(dy < 0 ? -1 : 1);
        else apply(offset(dx, dy, metrics(e.currentTarget)));
      }}
    >
      <svg
        width="18"
        height="12"
        viewBox="0 0 18 12"
        fill="currentColor"
        aria-hidden="true"
      >
        {[4, 9, 14].map((x) => (
          <g key={x}>
            <circle cx={x} cy="4" r="1.3" />
            <circle cx={x} cy="8" r="1.3" />
          </g>
        ))}
      </svg>
    </button>
  );
}
export function BoxText({
  settings: s,
  apply,
  onSelect,
}: FrameProps & { onSelect?: () => void }) {
  return (
    <textarea
      key={s.label}
      className="shape-text-editor"
      aria-label="文本框内容"
      placeholder="请输入文字"
      defaultValue={s.label}
      style={{
        writingMode: s.vertical ? "vertical-rl" : "horizontal-tb",
        textAlign: s.textAlign as React.CSSProperties["textAlign"],
        fontSize:
          "min(" + s.fontPx + "px, " + (s.fontPx / s.width) * 100 + "cqw)",
        fontFamily: boxFonts,
        fontWeight: s.bold ? "bold" : "normal",
        fontStyle: s.italic ? "italic" : "normal",
        padding: 8 + s.weight,
        color: s.ink,
      }}
      onFocus={(event) => {
        onSelect?.();
        if (s.textWarp !== "textNoShape" && s.label === "在此输入艺术字")
          event.currentTarget.select();
      }}
      onKeyDown={(e) => {
        e.stopPropagation();
        if (e.nativeEvent.isComposing) return;
        if ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey) {
          const key = e.key.toLowerCase();
          if (key === "b" || key === "i") {
            e.preventDefault();
            apply(key === "b" ? { bold: !s.bold } : { italic: !s.italic });
            return;
          }
        }
        if (e.key === "Escape") e.currentTarget.value = s.label;
        if (
          e.key === "Escape" ||
          ((e.ctrlKey || e.metaKey) && e.key === "Enter")
        ) {
          e.preventDefault();
          e.currentTarget.blur();
        }
      }}
      onBlur={(e) => {
        const label = e.currentTarget.value;
        if (s.label === label) return;
        const { needed } = boxLines({ ...s, label });
        const axis = s.vertical ? "width" : "height";
        apply({
          label,
          ...(needed > s[axis] ? { [axis]: shapeSize(needed) } : {}),
        });
      }}
    />
  );
}
export function TextTools({ settings: s, apply }: FrameProps) {
  const { needed, art } = boxLines(s);
  const axis = s.vertical ? "width" : "height";
  return (
    <>
      <WordArtPicker
        area="文本框格式"
        current={s.textWarp}
        choose={(textWarp) => apply({ textWarp })}
      />
      <select
        aria-label="文字方向"
        value={s.vertical ? "vertical" : "horizontal"}
        onChange={(e) =>
          apply({
            vertical: e.target.value === "vertical",
            width: s.height,
            height: s.width,
          })
        }
      >
        <option value="horizontal">横排</option>
        <option value="vertical">竖排</option>
      </select>
      <label>
        字号
        <input
          aria-label="文本框字号"
          type="number"
          min={8}
          max={96}
          key={s.fontPx}
          defaultValue={s.fontPx}
          onKeyDown={(e) => {
            if (e.key === "Escape") e.currentTarget.value = String(s.fontPx);
            if (e.key === "Escape" || e.key === "Enter") {
              e.preventDefault();
              e.currentTarget.blur();
            }
          }}
          onBlur={(e) => {
            const input = e.currentTarget;
            const fontPx = Number.isFinite(input.valueAsNumber)
              ? Math.min(96, Math.max(8, Math.round(input.valueAsNumber)))
              : s.fontPx;
            input.value = String(fontPx);
            apply({ fontPx });
          }}
        />
      </label>
      <button
        type="button"
        aria-pressed={s.bold}
        onClick={() => apply({ bold: !s.bold })}
      >
        加粗
      </button>
      <button
        type="button"
        aria-pressed={s.italic}
        onClick={() => apply({ italic: !s.italic })}
      >
        倾斜
      </button>
      <select
        aria-label="框内文字对齐"
        value={s.textAlign}
        onChange={(e) => apply({ textAlign: e.target.value })}
      >
        <option value="left">{s.vertical ? "顶端对齐" : "文字居左"}</option>
        <option value="center">文字居中</option>
        <option value="right">{s.vertical ? "底端对齐" : "文字居右"}</option>
      </select>
      <button
        type="button"
        aria-pressed={s.noStroke}
        onClick={() => apply({ noStroke: !s.noStroke })}
      >
        无轮廓
      </button>
      <button
        type="button"
        onClick={() => apply({ [axis]: shapeSize(needed) })}
      >
        适应文字
      </button>
      {s.textWarp !== "textNoShape" && !art && (
        <span role="status">
          内容过长，已按普通文本框显示，请缩短文字或分框
        </span>
      )}
      {needed > s[axis] && !art && (
        <span role="status">文字超出边框，导出可能截断，请调整尺寸或字号</span>
      )}
    </>
  );
}
