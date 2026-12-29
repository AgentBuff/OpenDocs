import { useEffect, useId, useMemo, useRef, useState } from "react";
import { isPhonetic, type DocumentCommand } from "@open-office/schema/artifact";
import {
  clearReadings,
  readingCommands,
  readings,
  type Dictionary,
  type PhoneticTarget,
  type Tone,
} from "../toolbar/phonetic.js";
import "./phonetic.css";

export function PhoneticDialog({
  targets,
  dictionary,
  onClose,
  onApply,
}: {
  targets: PhoneticTarget[];
  dictionary: Dictionary;
  onClose: () => void;
  onApply: (commands: DocumentCommand[]) => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const prefix = useId();
  const [tone, setTone] = useState<Tone>("symbol");
  const entries = useMemo(
    () => readings(targets, dictionary, tone),
    [targets, dictionary, tone],
  );
  const [changes, setChanges] = useState<Record<number, string>>({});
  const pageSize = 24;
  const [from, setFrom] = useState(0);
  const [reset, setReset] = useState(false);
  const values = entries.map(
    (entry, i) =>
      changes[i] ?? ((!reset && entry.previous) || entry.suggestion),
  );
  const clear = clearReadings(targets);
  const invalid = values.some((value) => value !== "" && !isPhonetic(value));
  useEffect(() => {
    const el = dialog.current!;
    el.showModal();
    return () => el.close();
  }, []);
  function regenerate(next: Tone) {
    setChanges({});
    setReset(true);
    setTone(next);
  }
  return (
    <dialog
      className="doc-phonetic"
      ref={dialog}
      aria-label="拼音指南"
      onCancel={(event) => {
        event.preventDefault();
        onClose();
      }}
      onKeyDown={(event) => event.stopPropagation()}
    >
      <form
        onSubmit={(e) => {
          e.preventDefault();
          if (!invalid) onApply(readingCommands(entries, values));
        }}
      >
        <header>
          <h2>拼音指南</h2>
          <button type="button" aria-label="关闭" onClick={onClose}>
            ×
          </button>
        </header>
        <div className="doc-phonetic__tools">
          <label>
            声调
            <select
              aria-label="声调"
              value={tone}
              onChange={(e) => regenerate(e.target.value as Tone)}
            >
              <option value="symbol">标注声调（pīn）</option>
              <option value="num">数字声调（pin1）</option>
              <option value="none">无声调（pin）</option>
            </select>
          </label>
          <button type="button" onClick={() => regenerate(tone)}>
            重新识别
          </button>
        </div>
        {entries.length > pageSize && (
          <div className="doc-phonetic__tools">
            <button
              type="button"
              disabled={invalid || from === 0}
              onClick={() => setFrom(from - pageSize)}
            >
              上一组
            </button>
            <span aria-live="polite">
              {from + 1}–{Math.min(entries.length, from + pageSize)} /{" "}
              {entries.length} 字
            </span>
            <button
              type="button"
              disabled={invalid || from + pageSize >= entries.length}
              onClick={() => setFrom(from + pageSize)}
            >
              下一组
            </button>
          </div>
        )}
        <div className="doc-phonetic__grid" key={from}>
          {entries
            .slice(from, from + pageSize)
            .map(({ char, options }, local) => {
              const index = from + local;
              const id = prefix + "-" + index;
              return (
                <label key={index}>
                  <input
                    autoComplete="off"
                    spellCheck={false}
                    list={options.length > 1 ? id : undefined}
                    aria-label={char + " 的读音 " + (index + 1)}
                    aria-invalid={!!values[index] && !isPhonetic(values[index])}
                    value={values[index]}
                    onChange={(event) =>
                      setChanges({ ...changes, [index]: event.target.value })
                    }
                  />
                  {options.length > 1 && (
                    <datalist id={id}>
                      {options.map((py) => (
                        <option key={py} value={py} />
                      ))}
                    </datalist>
                  )}
                  <span>{char}</span>
                </label>
              );
            })}
        </div>
        <p aria-live="polite">
          {invalid
            ? "每字最多 24 个字符，不能包含空格或控制字符。"
            : "可直接修改读音，留空可移除单字注音。切换声调会重新识别。"}
        </p>
        <footer>
          <button
            type="button"
            disabled={!clear.length}
            onClick={() => onApply(clear)}
          >
            移除全部注音
          </button>
          <button type="button" onClick={onClose}>
            取消
          </button>
          <button type="submit" disabled={invalid}>
            应用
          </button>
        </footer>
      </form>
    </dialog>
  );
}
