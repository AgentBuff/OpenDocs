import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import {
  changeLayer,
  floatingFrames,
  signedOffset,
  type Floating,
  type LayerMove,
} from "./floating.js";
import { shapeSettings, type ShapePatch } from "./shapeView.js";
import type { RefObject } from "react";

export function FloatingTools({
  id,
  session,
  frame,
  value,
  apply,
}: {
  id: string;
  session: BlockSessionApi;
  frame: RefObject<HTMLDivElement | null>;
  value: Floating;
  apply: (patch: ShapePatch) => void;
}) {
  const model = session.readDocumentModel();
  if (!model) return null;
  const list = floatingFrames(model, id);
  const peers = list.filter((item) => item.frame.behind === value.behind);
  const index = peers.findIndex((item) => item.key === id);
  function move(type: LayerMove) {
    const current = session.readDocumentModel();
    if (!current || session.state.editingLocked) return;
    try {
      const batch = changeLayer(current, id, value, type);
      if (batch.length) session.insertCommandBatch(batch);
    } catch (e) {
      session.reportError(e instanceof Error ? e.message : "调整图层失败");
    }
  }
  function axis(key: "x" | "y", name: string) {
    const horizontal = key === "x";
    const align = horizontal ? "alignH" : "alignV";
    return (
      <label>
        {name}
        <input
          key={key + value[key] + value[align]}
          type="number"
          min={-8192}
          max={8192}
          aria-label={"浮动对象" + name + "偏移"}
          defaultValue={value[key]}
          onKeyDown={(e) => {
            if (e.nativeEvent.isComposing) return;
            if (e.key === "Escape")
              e.currentTarget.value = e.currentTarget.defaultValue;
            if (e.key === "Escape" || e.key === "Enter") {
              e.preventDefault();
              e.currentTarget.blur();
            }
          }}
          onBlur={(e) => {
            const node = e.currentTarget;
            const v = Number.isFinite(node.valueAsNumber)
              ? signedOffset(node.valueAsNumber)
              : value[key];
            node.value = String(v);
            if (v !== value[key]) {
              const floating = { ...value, [key]: v };
              delete floating[align];
              apply({ floating });
            }
          }}
        />
      </label>
    );
  }
  return (
    <div
      className="shape-floating-tools"
      role="group"
      aria-label="浮动位置与图层"
    >
      {axis("x", "水平")}
      {axis("y", "垂直")}
      <select
        aria-label="水平定位基准"
        value={value.relativeH}
        onChange={(e) =>
          apply({
            floating: {
              ...value,
              relativeH: e.target.value as Floating["relativeH"],
            },
          })
        }
      >
        <option value="column">相对栏</option>
        <option value="margin">相对页边距</option>
        <option value="page">相对页面</option>
        {value.relativeH === "character" && (
          <option value="character">相对字符</option>
        )}
      </select>
      <select
        aria-label="垂直定位基准"
        value={value.relativeV}
        onChange={(e) =>
          apply({
            floating: {
              ...value,
              relativeV: e.target.value as Floating["relativeV"],
            },
          })
        }
      >
        <option value="paragraph">相对段落</option>
        <option value="margin">相对页边距</option>
        <option value="page">相对页面</option>
        {value.relativeV === "line" && <option value="line">相对行</option>}
      </select>
      {(
        [
          ["raise", "上移一层"],
          ["lower", "下移一层"],
          ["first", "置于顶层"],
          ["last", "置于底层"],
        ] as const
      ).map(([type, label]) => (
        <button
          key={type}
          type="button"
          disabled={
            index < 0 ||
            (type === "raise" || type === "first"
              ? index === peers.length - 1
              : index === 0)
          }
          onClick={() => move(type)}
        >
          {label}
        </button>
      ))}
      {list.length > 1 && (
        <select
          aria-label="选择浮动对象"
          value={id}
          onChange={(e) => {
            const key = e.target.value;
            const dest = frame.current
              ?.closest(".block-editor__page")
              ?.querySelector<HTMLElement>(
                '[data-shape-frame="' + CSS.escape(key) + '"]',
              )
              ?.closest<HTMLElement>(".block-shape-card");
            if (!dest) {
              session.reportError("请滚动至目标对象后重试。");
              return;
            }
            dest.focus();
            dest
              .querySelector(".shape-frame")
              ?.scrollIntoView({ block: "nearest" });
          }}
        >
          {list.map(({ key, raw, frame }, i) => {
            const s = shapeSettings(raw);
            return (
              <option key={key} value={key}>
                {i + 1} · {frame.behind ? "文字下" : "文字上"} ·{" "}
                {s.label.slice(0, 18) || (s.textBox ? "文本框" : s.preset.name)}
              </option>
            );
          })}
        </select>
      )}
    </div>
  );
}
