import { useEffect, useRef, useState } from "react";
import type { CharacterEnclosure } from "@open-office/schema/artifact";
import {
  enclosureInput,
  presets,
  selectedBase,
  shapes,
} from "../toolbar/enclosure.js";
import type { PhoneticTarget } from "../toolbar/phonetic.js";
import "./enclosure.css";

type Size = CharacterEnclosure["size"] | "none";
const modes = { none: "无", shrink: "缩小文字", enlarge: "增大圈号" } as const;

function useModal() {
  const dialog = useRef<HTMLDialogElement>(null);
  useEffect(() => {
    const node = dialog.current!;
    node.showModal();
    node.querySelector("input")?.focus();
    return () => node.close();
  }, []);
  return dialog;
}

export function PhoneticSelectionPrompt({ close }: { close: () => void }) {
  const dialog = useModal();
  return (
    <dialog
      ref={dialog}
      className="doc-enclosure"
      aria-label="拼音指南"
      role="alertdialog"
      onCancel={close}
      onKeyDown={(e) => e.stopPropagation()}
    >
      <h2>拼音指南</h2>
      <p>请为“拼音指南”选择基准文字。</p>
      <footer>
        <button type="button" onClick={close}>
          取消
        </button>
        <button type="button" className="primary" onClick={close}>
          确定
        </button>
      </footer>
    </dialog>
  );
}

export function EnclosureDialog({
  target,
  onClose,
  onSubmit,
}: {
  target: PhoneticTarget;
  onClose: () => void;
  onSubmit: (text: string, format: CharacterEnclosure | null) => void;
}) {
  const dialog = useModal();
  const { content, range } = target;
  const initial = selectedBase(target);
  const mark = initial
    ? content.runs.find((r) => r.start <= range.start && r.end > range.start)
        ?.style.enclosure
    : null;
  const [value, setValue] = useState(initial);
  const [size, setSize] = useState<Size>(mark?.size ?? "shrink");
  const [shape, setShape] = useState(mark?.shape ?? "circle");
  const [composing, setComposing] = useState(false);
  const glyph = enclosureInput(value);
  const pair = Array.from(glyph).length === 2;
  const mixedPair =
    pair &&
    glyph === initial &&
    size !== "none" &&
    content.runs.filter((r) => r.end > range.start && r.start < range.end)
      .length > 1;
  const canApply =
    !mixedPair && !!glyph && !composing && !(size === "none" && !initial);
  return (
    <dialog
      ref={dialog}
      className="doc-enclosure"
      aria-label="带圈字符"
      onCancel={(e) => {
        e.preventDefault();
        onClose();
      }}
      onKeyDown={(e) => e.stopPropagation()}
    >
      <form
        onSubmit={(e) => {
          e.preventDefault();
          if (canApply)
            onSubmit(
              glyph,
              size === "none"
                ? null
                : { shape, size, ...(pair ? { pair: true } : {}) },
            );
        }}
      >
        <header>
          <h2>带圈字符</h2>
          <button aria-label="关闭" type="button" onClick={onClose}>
            ×
          </button>
        </header>
        <section aria-label="样式">
          <h3>样式</h3>
          <div className="doc-enclosure__styles">
            {(Object.keys(modes) as Size[]).map((mode) => (
              <button
                type="button"
                key={mode}
                aria-label={modes[mode]}
                aria-pressed={size === mode}
                onClick={() => setSize(mode)}
              >
                <span aria-hidden="true" className="doc-enclosure__sample">
                  {mode === "none" ? (
                    glyph || "A"
                  ) : (
                    <span
                      className="ab-enclosure"
                      data-enclosure={shape}
                      data-enclosure-size={mode}
                    >
                      <span
                        className="ab-enclosure-text"
                        data-pair={pair || undefined}
                      >
                        {glyph || "A"}
                      </span>
                    </span>
                  )}
                </span>
                {modes[mode]}
              </button>
            ))}
          </div>
        </section>
        <div className="doc-enclosure__choices">
          <section>
            <h3>字符</h3>
            <input
              aria-label="字符"
              value={value}
              autoComplete="off"
              onCompositionStart={() => setComposing(true)}
              onCompositionEnd={(e) => {
                setComposing(false);
                setValue(enclosureInput(e.currentTarget.value));
              }}
              onChange={(e) =>
                setValue(
                  composing ? e.target.value : enclosureInput(e.target.value),
                )
              }
            />
            <div
              role="group"
              aria-label="预设字符"
              className="doc-enclosure__list"
            >
              {presets.map((char) => (
                <button
                  type="button"
                  key={char}
                  aria-pressed={glyph === char}
                  onClick={() => setValue(char)}
                >
                  {char}
                </button>
              ))}
            </div>
          </section>
          <section>
            <h3>圈号</h3>
            <div role="group" aria-label="圈号" className="doc-enclosure__list">
              {(Object.keys(shapes) as CharacterEnclosure["shape"][]).map(
                (key) => (
                  <button
                    type="button"
                    key={key}
                    aria-pressed={shape === key}
                    disabled={size === "none"}
                    onClick={() => setShape(key)}
                  >
                    {shapes[key]}
                  </button>
                ),
              )}
            </div>
          </section>
        </div>
        {mixedPair && (
          <p role="status">请先统一这两个字符的格式，再添加同一个圈号。</p>
        )}
        <footer>
          <button type="button" onClick={onClose}>
            取消
          </button>
          <button type="submit" className="primary" disabled={!canApply}>
            确定
          </button>
        </footer>
      </form>
    </dialog>
  );
}
