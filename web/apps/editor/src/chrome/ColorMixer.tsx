import { useState, type PointerEvent } from "react";
import {
  channels,
  clamp,
  editChannel,
  readTint,
  type Tint,
  type Channel,
} from "./colorChannels.js";
import "./color-mixer.css";

const names = {
  hex: "Hex",
  r: "红色 R",
  g: "绿色 G",
  b: "蓝色 B",
  a: "不透明度 A",
};
export function ColorMixer({
  initial,
  opacity,
  onApply,
  onBack,
}: {
  initial: string;
  opacity: boolean;
  onApply: (color: string) => void;
  onBack: () => void;
}) {
  const [tint, setTint] = useState(
    () => readTint(initial) ?? readTint("#333333")!,
  );
  const [draft, setDraft] = useState<{
    key: Channel;
    text: string;
    invalid: boolean;
    initial: Tint;
  } | null>(null);
  const rgba = channels(tint);
  const { h, s, v } = tint;
  const update = (change: Partial<Tint>) => {
    setDraft(null);
    setTint({ ...tint, ...change });
  };
  function point(event: PointerEvent<HTMLButtonElement>) {
    const rect = event.currentTarget.getBoundingClientRect();
    update({
      s: clamp((event.clientX - rect.left) / rect.width),
      v: 1 - clamp((event.clientY - rect.top) / rect.height),
    });
  }
  function input(key: Channel, text: string) {
    // A four-digit prefix is valid RGBA. Typing a six-digit RGB value
    // must not inherit that temporary fourth digit as its final opacity.
    const initial = draft?.key === key ? draft.initial : tint;
    const next = editChannel(initial, key, text);
    const invalid = !next || (!opacity && next.a !== 255);
    setDraft({ key, text, invalid, initial });
    if (!invalid) setTint(next);
  }
  return (
    <div
      className="doc-mixer"
      role="group"
      aria-label="自定义颜色"
      onKeyDown={(event) => {
        if (event.key !== "Escape") event.stopPropagation();
        if (event.key === "Enter" && event.target instanceof HTMLInputElement) {
          event.preventDefault();
          if (!draft?.invalid && !event.nativeEvent.isComposing)
            onApply(rgba.token);
        }
      }}
    >
      <div className="doc-mixer__heading">
        <strong>更多颜色</strong>
        <output>{rgba.token.toUpperCase()}</output>
      </div>
      <button
        className="doc-mixer__plane"
        type="button"
        aria-label="饱和度和明度"
        title="左右调整饱和度，上下调整明度"
        style={{ backgroundColor: "hsl(" + h + " 100% 50%)" }}
        onPointerDown={(e) => {
          if (e.button === 0) {
            e.currentTarget.setPointerCapture(e.pointerId);
            point(e);
          }
        }}
        onPointerMove={(e) => {
          if (e.currentTarget.hasPointerCapture(e.pointerId)) point(e);
        }}
        onKeyDown={(event) => {
          const step = event.shiftKey ? 0.1 : 0.01;
          if (event.key === "ArrowLeft") update({ s: clamp(s - step) });
          else if (event.key === "ArrowRight") update({ s: clamp(s + step) });
          else if (event.key === "ArrowUp") update({ v: clamp(v + step) });
          else if (event.key === "ArrowDown") update({ v: clamp(v - step) });
          else return;
          event.preventDefault();
        }}
      >
        <span style={{ left: s * 100 + "%", top: (1 - v) * 100 + "%" }} />
      </button>
      <div className="doc-mixer__bars">
        <div>
          <input
            type="range"
            min={0}
            max={360}
            aria-label="色相"
            value={Math.round(h)}
            onChange={(e) => update({ h: e.currentTarget.valueAsNumber })}
          />
          {opacity && (
            <div className="doc-mixer__check">
              <input
                type="range"
                aria-label="不透明度滑块"
                min={0}
                max={100}
                value={rgba.a}
                style={{
                  background:
                    "linear-gradient(to right, #" +
                    rgba.hex +
                    "00, #" +
                    rgba.hex +
                    ")",
                }}
                onChange={(e) =>
                  update({
                    a: Math.round((e.currentTarget.valueAsNumber * 255) / 100),
                  })
                }
              />
            </div>
          )}
        </div>
        <div className="doc-mixer__check doc-mixer__preview" title="系统取色器">
          <span style={{ backgroundColor: rgba.token }} />
          <input
            type="color"
            aria-label="选择自定义颜色"
            value={"#" + rgba.hex}
            onChange={(e) => {
              setDraft(null);
              const next = readTint(e.currentTarget.value);
              if (next) setTint({ ...next, a: tint.a });
            }}
          />
        </div>
      </div>
      <div className="doc-mixer__fields">
        {(Object.keys(names) as Channel[])
          .filter((k) => opacity || k !== "a")
          .map((key) => (
            <label key={key}>
              <input
                type="text"
                autoComplete="off"
                spellCheck={false}
                inputMode={key === "hex" ? "text" : "numeric"}
                aria-label={names[key]}
                aria-invalid={draft?.key === key && draft.invalid}
                value={draft?.key === key ? draft.text : rgba[key]}
                onFocus={(e) => e.target.select()}
                onBlur={() => {
                  if (!draft?.invalid) setDraft(null);
                }}
                onChange={(e) => input(key, e.target.value)}
              />
              {key === "hex" ? "Hex" : key.toUpperCase()}
            </label>
          ))}
      </div>
      {draft?.invalid && (
        <span role="alert">
          {draft.key === "hex"
            ? "请输入有效的十六进制颜色"
            : draft.key === "a"
              ? "不透明度应为 0 到 100 的整数"
              : "RGB 应为 0 到 255 的整数"}
        </span>
      )}
      <div className="doc-mixer__actions">
        <button type="button" onClick={onBack}>
          取消
        </button>
        <button
          type="button"
          disabled={!!draft?.invalid}
          onClick={() => onApply(rgba.token)}
        >
          应用
        </button>
      </div>
    </div>
  );
}
