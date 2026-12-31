import { useEffect, useLayoutEffect, useMemo, useRef, useState, type KeyboardEvent } from "react";
import { createPortal } from "react-dom";
import { cellRef, dateOffset } from "@open-office/spreadsheet-ui";
import type { DataValidationRule, DateSystem, SheetModel } from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import {
  dateSerial,
  dayText,
  getOptionTagStyle,
  linkedRule,
  listType,
  resolveListRangeOptions,
  todaySerial,
  validationHint,
} from "./spreadsheetValidation.js";
import { allowedDay, dateChoices, seekDay, type DateChoice } from "./validationDays.js";

type ListChoice = {
  type: "list";
  items: string[];
  multiple: boolean;
  colors?: Record<string, string>;
  pending?: DataValidationRule[];
};
type Picker = (DateChoice | ListChoice) & { allowBlank: boolean; hint: string };
export type ValidationTarget = {
  row: number;
  column: number;
  rect: DOMRect;
  value: unknown;
  picker: Picker;
  resolveOptions?: (row: number, column: number) => Promise<Map<string, string[]>>;
  sheets?: readonly SheetModel[];
  activeSheetId?: string;
  computedValues?: ReadonlyMap<string, SpreadsheetCalculatedValue>;
};
export type PickValue = string | number | null;

function commonItems(lists: string[][]) {
  if (!lists.length) return [];
  if (lists.length === 1) return lists[0];
  const others = lists.slice(1).map((list) => new Set(list));
  return [...new Set(lists[0])].filter((item) => others.every((list) => list.has(item)));
}

export function pickerFor(rules: DataValidationRule[], formattedDate: boolean, system?: DateSystem): Picker | undefined {
  if (!rules.length && !formattedDate) return;
  const strict = rules.filter((r) => !r.warningOnly);
  const common = { allowBlank: strict.every((r) => r.allowBlank), hint: rules.map((r) => validationHint(r, system)).join("，") };
  // Warnings suggest values but cannot narrow another rule's permitted set.
  const suggestions = strict.some((r) => listType(r.kind) || r.kind.type === "date") ? strict : rules;
  const lists = suggestions.filter((r) => listType(r.kind));
  if (lists.length) {
    const multiple = lists.every((r) => r.multiple);
    const colors = lists.find((r) => r.optionColors && Object.keys(r.optionColors).length > 0)?.optionColors;
    const pending = lists.some((r) => r.kind.type === "listRange") ? lists : undefined;
    const items = pending ? [] : commonItems(lists.flatMap((r) => (r.kind.type === "list" ? [r.kind.value] : [])));
    return { type: "list", items, multiple, colors, pending, ...common };
  }
  const dates = suggestions.flatMap((r) => (r.kind.type === "date" ? [r.kind.value] : []));
  if (!dates.length && !formattedDate) return;
  return { ...dateChoices(dates, dateOffset(system)), ...common };
}

type Choose = (value: PickValue) => void;

function ListPicker({
  items,
  value,
  choose,
  multiple,
  allowBlank,
  close,
  colors,
  pending,
}: {
  pending?: DataValidationRule[];
  colors?: Record<string, string>;
  items: string[];
  value: unknown;
  choose: Choose;
  multiple: boolean;
  allowBlank: boolean;
  close: () => void;
}) {
  const unique = useMemo(() => [...new Set(items)], [items]);
  const initial = useMemo(
    () => String(value ?? "").split(/[,，;；、\r\n]/).map((item) => item.trim()).filter(Boolean),
    [value],
  );
  const [selected, setSelected] = useState(() => new Set(initial));
  const unknown = useMemo(() => {
    const allowed = new Set(unique);
    return initial.filter((item) => !allowed.has(item));
  }, [initial, unique]);
  const valid = useMemo(() => unique.filter((item) => selected.has(item)), [unique, selected]);
  const commit = () => {
    if (valid.length || allowBlank) choose(valid.length ? valid.join(", ") : null);
  };
  const toggle = (item: string) => {
    if (!multiple) return choose(item);
    setSelected((current) => {
      const next = new Set(current);
      if (next.has(item)) next.delete(item);
      else next.add(item);
      return next;
    });
  };
  const [query, setQuery] = useState("");
  const [index, move] = useState(() => Math.max(0, unique.indexOf(String(value ?? ""))));
  const results = useMemo(() => {
    const needle = query.toLowerCase();
    return needle ? unique.filter((v) => v.toLowerCase().includes(needle)) : unique;
  }, [unique, query]);
  const list = useRef<HTMLDivElement>(null);
  const pageSize = 100;
  const start = Math.floor(index / pageSize) * pageSize;
  useLayoutEffect(() => {
    list.current?.children[index - start]?.scrollIntoView({ block: "nearest" });
  }, [index, query, start]);

  return (
    <div
      onKeyDown={(e) => {
        if (e.nativeEvent.isComposing) return;
        if (multiple && e.key === "Enter" && (e.metaKey || e.ctrlKey)) {
          e.preventDefault();
          commit();
          return;
        }
        if (!results.length || (e.target instanceof HTMLButtonElement && e.target.getAttribute("role") !== "option")) return;
        if (e.key === "ArrowDown" || e.key === "ArrowUp") {
          e.preventDefault();
          move((index + (e.key === "ArrowDown" ? 1 : -1) + results.length) % results.length);
        } else if (e.key === "Enter") {
          e.preventDefault();
          toggle(results[index]!);
        }
      }}
    >
      <input
        autoFocus
        aria-label="搜索下拉选项"
        aria-controls="ss-validation-list"
        aria-expanded="true"
        role="combobox"
        aria-activedescendant={results.length ? "ss-choice-" + index : undefined}
        value={query}
        onChange={(e) => {
          setQuery(e.target.value);
          move(0);
        }}
        placeholder="搜索选项"
      />
      {multiple && (
        <div className="ss-validation__summary">
          <span role="status">已选 {valid.length} 项</span>
          <button type="button" disabled={!results.length} onClick={() => setSelected(new Set([...selected, ...results]))}>
            {query ? "全选结果" : "全选"}
          </button>
          <button type="button" disabled={!valid.length} onClick={() => setSelected(new Set())}>
            清空
          </button>
        </div>
      )}
      {multiple && unknown.length > 0 && <p role="alert">有 {unknown.length} 项不在列表中，确认后将移除。</p>}
      <div
        className="ss-validation__choices"
        role="listbox"
        aria-multiselectable={multiple || undefined}
        ref={list}
        id="ss-validation-list"
        aria-label="下拉选项"
      >
        {results.slice(start, start + pageSize).map((v, i) => {
          const rawColor = colors && Object.hasOwn(colors, v) ? colors[v] : undefined;
          const tagStyle = getOptionTagStyle(rawColor);
          return (
            <button
              key={v}
              id={"ss-choice-" + (i + start)}
              role="option"
              tabIndex={-1}
              type="button"
              aria-posinset={i + start + 1}
              aria-setsize={results.length}
              aria-selected={multiple ? selected.has(v) : value != null && String(value) === v}
              data-current={index === i + start}
              className="ss-grid__dv-option"
              onClick={() => {
                move(i + start);
                toggle(v);
              }}
            >
              {tagStyle ? (
                <span
                  className="ss-validation__pill"
                  style={{ backgroundColor: tagStyle.bg, color: tagStyle.fg, borderColor: tagStyle.border }}
                >
                  {v}
                </span>
              ) : (
                v
              )}
            </button>
          );
        })}
      </div>
      {results.length > pageSize && (
        <div className="ss-validation__summary">
          <span>
            {start + 1}–{Math.min(start + pageSize, results.length)} / {results.length}
          </span>
          <button type="button" disabled={!start} onClick={() => move(start - pageSize)}>
            上一页
          </button>
          <button type="button" disabled={start + pageSize >= results.length} onClick={() => move(start + pageSize)}>
            下一页
          </button>
        </div>
      )}
      {!results.length && <p role="status">
        {!items.length && pending?.some(linkedRule)
          ? "暂无联动选项，请先填写上级单元格或检查对应的命名区域。"
          : "没有符合条件的选项"}
      </p>}
      {multiple && (
        <div className="ss-validation__actions">
          <button type="button" onClick={close}>
            取消
          </button>
          <button type="submit" disabled={!valid.length && !allowBlank} onClick={commit} title="Ctrl / ⌘ + Enter">
            确定
          </button>
        </div>
      )}
    </div>
  );
}

function dateFromDay(n: number) {
  return new Date(dayText(n) + "T00:00:00Z");
}
function serialFromDate(day: Date) {
  return dateSerial(day.toISOString().slice(0, 10));
}

function Calendar({ allowed, value, choose }: DateChoice & { value: unknown; choose: Choose }) {
  const today = todaySerial();
  const valid = (n: number) => allowedDay(allowed, n);
  const first = allowed[0]?.[0] ?? 1, last = allowed.at(-1)?.[1] ?? 0;
  const [cursor, setCursor] = useState(() =>
    seekDay(allowed, typeof value === "number" && valid(Math.floor(value)) ? Math.floor(value) : today, 0),
  );
  const calendar = useRef<HTMLDivElement>(null);
  const [focusDay, focus] = useState(true);
  useLayoutEffect(() => {
    if (focusDay) calendar.current?.querySelector<HTMLButtonElement>('[tabindex="0"]')?.focus({ preventScroll: true });
  }, [cursor, focusDay]);
  if (first > last) return <p role="alert">没有符合规则的可选日期。</p>;
  const day = dateFromDay(cursor), year = day.getUTCFullYear(), month = day.getUTCMonth();
  const offset = (new Date(Date.UTC(year, month, 1)).getUTCDay() + 6) % 7;
  const move = (y: number, m: number, d: number, focusCurrent: boolean) => {
    const end = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
    const next = new Date(Date.UTC(y, m, Math.min(d, end)));
    const serial = serialFromDate(next) ?? (next.getUTCFullYear() < 1900 ? first : last);
    focus(focusCurrent);
    setCursor(seekDay(allowed, serial, Math.sign(serial - cursor)));
  };
  const previous = dayText(first).slice(0, 7), next = dayText(last).slice(0, 7), current = dayText(cursor).slice(0, 7);
  const navigate = (event: KeyboardEvent) => {
    const steps: Record<string, number> = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -7, ArrowDown: 7 };
    const step = steps[event.key], page = event.key === "PageUp" ? -1 : event.key === "PageDown" ? 1 : 0;
    if (!step && !page) return;
    event.preventDefault();
    const origin = event.target instanceof HTMLButtonElement ? Number(event.target.dataset.serial) : cursor;
    const from = Number.isFinite(origin) ? dateFromDay(origin) : day;
    if (step) {
      const dest = new Date(from.getTime() + step * 86400000);
      const serial = serialFromDate(dest) ?? (step < 0 ? first : last);
      const nextSerial = seekDay(allowed, serial, Math.sign(step));
      focus(true);
      setCursor(nextSerial);
      if (nextSerial === cursor) calendar.current?.querySelector<HTMLButtonElement>('[tabindex="0"]')?.focus();
    } else move(from.getUTCFullYear(), from.getUTCMonth() + page, from.getUTCDate(), true);
  };
  return (
    <>
      <div className="ss-validation__month">
        <button type="button" aria-label="上个月" disabled={current === previous} onClick={() => move(year, month - 1, day.getUTCDate(), false)}>
          ‹
        </button>
        <input
          aria-label="选择年月"
          type="month"
          value={current}
          min={previous}
          max={next}
          onChange={(e) => {
            const [y, m] = e.target.value.split("-").map(Number);
            if (m && y >= 1900 && y <= 9999) move(y, m - 1, day.getUTCDate(), false);
          }}
        />
        <button type="button" aria-label="下个月" disabled={current === next} onClick={() => move(year, month + 1, day.getUTCDate(), false)}>
          ›
        </button>
      </div>
      <div className="ss-validation__days" ref={calendar} onKeyDown={navigate}>
        {Array.from("一二三四五六日", (v) => (
          <span key={v}>{v}</span>
        ))}
        {Array.from({ length: 42 }, (_, i) => {
          const d = new Date(Date.UTC(year, month, 1 + i - offset));
          const n = serialFromDate(d);
          if (!n) return <span key={i} />;
          return (
            <button
              key={i}
              data-serial={n}
              type="button"
              tabIndex={n === cursor ? 0 : -1}
              aria-label={dayText(n)}
              disabled={!valid(n)}
              data-outside={d.getUTCMonth() !== month}
              aria-current={today === n ? "date" : undefined}
              aria-pressed={typeof value === "number" && n === Math.floor(value)}
              onClick={() => choose(n)}
            >
              {d.getUTCDate()}
            </button>
          );
        })}
      </div>
    </>
  );
}

export function ValidationPicker({ target, close, pick }: { target: ValidationTarget; close: () => void; pick: Choose }) {
  const { row, column, rect, picker, value } = target;
  const [loaded, setLoaded] = useState<{ target: ValidationTarget; items?: string[] }>();
  const pending = picker.type === "list" && picker.pending;
  const options = loaded?.target === target ? loaded : undefined;

  useEffect(() => {
    if (!pending || picker.type !== "list") return;
    let active = true;
    async function read(lists: DataValidationRule[], multiple: boolean) {
      try {
        const resolved = target.resolveOptions ? await target.resolveOptions(row, column) : undefined;
        const items = commonItems(
          lists.map((rule) => {
            if (rule.kind.type === "list") return rule.kind.value;
            let values = resolved?.get(rule.id);
            if (!values && target.sheets?.length && rule.kind.type === "listRange") {
              const local = resolveListRangeOptions(
                rule.kind.value,
                target.sheets,
                target.activeSheetId,
                target.computedValues,
              );
              if (!local.error) values = local.options;
            }
            if (!values) throw Error("无法读取引用区域");
            return multiple ? values.filter((item) => item === item.trim() && !/[,，;；、\r\n]/.test(item)) : values;
          }),
        );
        if (active) setLoaded({ target, items });
      } catch {
        if (active) setLoaded({ target });
      }
    }
    void read(pending, picker.multiple);
    return () => {
      active = false;
    };
  }, [target, pending, picker, row, column]);

  const node = useRef<HTMLDialogElement>(null);
  const today = todaySerial();
  useLayoutEffect(() => {
    const el = node.current!;
    el.showModal();
    return () => el.close();
  }, []);
  useLayoutEffect(() => {
    const el = node.current!;
    el.querySelector<HTMLButtonElement>('.ss-validation__days [tabindex="0"]')?.focus({ preventScroll: true });
    const height = el.offsetHeight;
    el.style.left = Math.max(6, Math.min(rect.left, innerWidth - el.offsetWidth - 6)) + "px";
    const top = rect.bottom + height + 4 > innerHeight && rect.top > height + 4 ? rect.top - height - 4 : rect.bottom + 4;
    el.style.top = Math.max(6, Math.min(top, innerHeight - height - 6)) + "px";
  }, [rect, options]);
  useEffect(() => {
    window.addEventListener("resize", close);
    return () => window.removeEventListener("resize", close);
  }, [close]);

  return createPortal(
    <dialog
      className="ss-validation ss-validation--picker"
      ref={node}
      aria-label={(picker.type === "date" ? "选择日期 " : "下拉选择 ") + cellRef(row, column)}
      onPointerDown={(event) => {
        event.stopPropagation();
        if (event.target === event.currentTarget) {
          const box = event.currentTarget.getBoundingClientRect();
          if (event.clientX < box.left || event.clientX > box.right || event.clientY < box.top || event.clientY > box.bottom) {
            close();
          }
        }
      }}
      onKeyDown={(e) => e.stopPropagation()}
      onCancel={(e) => {
        e.preventDefault();
        close();
      }}
    >
      {picker.hint && <div className="ss-validation__hint">{picker.hint}</div>}
      {picker.type === "date" ? (
        <Calendar {...picker} value={value} choose={pick} />
      ) : pending && !options ? (
        <p role="status">正在读取选项…</p>
      ) : pending && !options?.items ? (
        <p role="alert">无法读取选项，请检查来源区域。</p>
      ) : (
        <ListPicker {...picker} items={options?.items ?? picker.items} value={value} choose={pick} close={close} />
      )}
      {(picker.type !== "list" || !picker.multiple || (pending && !options?.items)) && (
        <div className="ss-validation__actions">
          {picker.type === "date" && (
            <button
              type="button"
              style={{ marginRight: "auto" }}
              disabled={!allowedDay(picker.allowed, today)}
              onClick={() => pick(today)}
            >
              今天
            </button>
          )}
          {picker.allowBlank && (
            <button type="button" disabled={value == null} onClick={() => pick(null)}>
              清空
            </button>
          )}
          <button type="button" onClick={close}>
            取消
          </button>
        </div>
      )}
    </dialog>,
    document.body,
  );
}
