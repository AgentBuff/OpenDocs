import type { SmartField } from "@open-office/schema/artifact";
import { SmartReference } from "./SmartReference.js";
import { preparePhoto } from "../collection/Media.js";
import { display } from "./smartTable.js";

export function RecordFields({
  fields,
  values,
  set,
  report,
  setPending,
  readonly,
  cell = false,
}: {
  fields: SmartField[];
  values: unknown[];
  set: (v: unknown[]) => void;
  report: (v: string) => void;
  setPending: (busy: boolean) => void;
  readonly: boolean;
  cell?: boolean;
}) {
  return (
    <>
      {fields.map((f, i) => {
        const change = (value: unknown) => {
          const next = values.slice();
          next[i] = value;
          set(next);
        };
        const value = display(values[i]);
        if (f.kind === "member" || f.kind === "relation")
          return <SmartReference key={i} field={f} value={value} change={change} readonly={readonly} />;
        if (f.kind === "multiSelect") {
          const selected = value.split(",");
          return <fieldset key={i} className="st-choices" disabled={readonly}><legend>{f.name}</legend>
            {f.options.map(opt => <label key={opt}>
              <input type="checkbox" checked={selected.includes(opt)}
                onChange={e => change(f.options.filter(v => v === opt ? e.target.checked : selected.includes(v)).join(","))} />
              {opt}
            </label>)}
          </fieldset>;
        }
        return (
          <label key={i}>
            {f.name}
            {f.kind === "select" ? (
              <select
                disabled={readonly}
                aria-label={f.name}
                value={value}
                onChange={(e) => change(e.target.value)}
              >
                <option value="">请选择</option>
                {f.options.map((opt) => (
                  <option key={opt}>{opt}</option>
                ))}
              </select>
            ) : f.kind === "checkbox" ? (
              <input
                disabled={readonly}
                aria-label={f.name}
                type="checkbox"
                checked={!!values[i]}
                onChange={(e) => change(e.target.checked)}
              />
            ) : f.kind === "image" ? (
              <>
                {value && <img alt={f.name} src={value} />}
                <input
                  aria-label={f.name}
                  disabled={readonly}
                  type="file"
                  accept="image/jpeg,image/png,image/webp"
                  onChange={async (e) => {
                    const file = e.target.files?.[0];
                    e.target.value = "";
                    if (!file) return;
                    setPending(true);
                    report("");
                    try {
                      change((await preparePhoto(file)).src);
                    } catch (e) {
                      report(e instanceof Error ? e.message : "图片处理失败");
                    } finally {
                      setPending(false);
                    }
                  }}
                />
                {!readonly && value && (
                  <button
                    type="button"
                    onClick={(e) => {
                      e.preventDefault();
                      change(undefined);
                    }}
                  >
                    移除图片
                  </button>
                )}
              </>
            ) : (
              <input
                aria-label={f.name}
                disabled={readonly}
                type={cell && f.kind === "number" ? "text" : f.kind}
                inputMode={f.kind === "number" ? "decimal" : undefined}
                step={f.kind === "number" ? "any" : undefined}
                value={value}
                onChange={(e) => change(e.target.value)}
              />
            )}
          </label>
        );
      })}
    </>
  );
}
