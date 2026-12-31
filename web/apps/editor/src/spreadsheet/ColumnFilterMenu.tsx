import type { ConditionalIcon } from "@open-office/schema/artifact";
import { FormatIcon, iconLabel } from "./ConditionalIcons.js";
import { iconChoices, iconKey, colorEntries, dataRows, useColors, type Paint, type ColorSource } from "./effectiveColors.js";
import { useEffect, useMemo, useRef, useState } from "react";
import type { CellModel, FilterPredicate, GridRange, SortDirection } from "@open-office/schema/artifact";
import { columnToLetters } from "@open-office/spreadsheet-ui";
import {
  filterCells,
  filterItems,
  normalizeFilterColor,
  type FilterItem,
  type ProjectWindow,
} from "./spreadsheetFilterView.js";
import type { PersonalSort, PersonalSpec } from "../api.js";
import { condition, conditionFields, withoutValue, type Condition } from "./filterConditions.js";
import { buildPersonalSort } from "./personalOrder.js";
import { personalSortScope } from "./spreadsheetSort.js";
import { SpreadsheetSortDialog } from "./SpreadsheetSortDialog.js";
import "./saved-filter-views.css";

export type ColumnFilterTab = "values" | "condition" | "color" | "icon";

export type ConditionOperator = Exclude<Condition, "fillColor" | "fontColor">;
export type ConditionOption = "none" | ConditionOperator;

export type ColorChoice =
  | { type: "fillColor"; value: string | null }
  | { type: "fontColor"; value: string | null };

export interface ColorSwatch {
  color: string | null;
  count: number;
  label: string;
}

export interface ColumnFilterMenuProps {
  sheetId: string;
  spec: PersonalSpec;
  cells: readonly CellModel[];
  project: ProjectWindow;
  formats?: ColorSource["formats"];
  column: number;
  x: number;
  y: number;
  personal: boolean;
  canShare: boolean;
  initialTab?: ColumnFilterTab;
  apply(column: number, predicate: FilterPredicate | null, personal: boolean): void;
  personalSort?: (column: number, sort: PersonalSort, predicate?: FilterPredicate | null) => void;
  sortIssue?: string;
  sort?: (column: number, direction: SortDirection) => void;
  close(): void;
}

export const CONDITION_GROUPS: readonly {
  label: string;
  options: readonly { value: ConditionOperator; label: string }[];
}[] = [
  {
    label: "文本",
    options: [
      { value: "contains", label: "包含" },
      { value: "notContains", label: "不包含" },
      { value: "equals", label: "等于" },
      { value: "notEquals", label: "不等于" },
      { value: "startsWith", label: "开头是" },
      { value: "endsWith", label: "结尾是" },
    ],
  },
  {
    label: "数值",
    options: [
      { value: "greaterThan", label: "大于" },
      { value: "greaterThanOrEqual", label: "大于或等于" },
      { value: "lessThan", label: "小于" },
      { value: "lessThanOrEqual", label: "小于或等于" },
      { value: "between", label: "介于" },
    ],
  },
  {
    label: "空值",
    options: [
      { value: "isBlank", label: "为空" },
      { value: "isNotBlank", label: "非空" },
    ],
  },
];

const NUMERIC_OPERATORS = new Set<ConditionOperator>([
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
  "between",
]);

export function predicateTab(predicate?: FilterPredicate): ColumnFilterTab | null {
  if (!predicate) return null;
  if (predicate.type === "values") return "values";
  if (predicate.type === "icon") return "icon";
  if (predicate.type === "fillColor" || predicate.type === "fontColor") return "color";
  return "condition";
}

export function defaultFilterTab(
  predicate?: FilterPredicate,
  initialTab?: ColumnFilterTab,
): ColumnFilterTab {
  if (initialTab) return initialTab;
  return predicateTab(predicate) ?? "values";
}

export function initialConditionDraft(predicate?: FilterPredicate): {
  op: ConditionOption;
  first: string;
  second: string;
} {
  if (!predicate || predicate.type === "values" || predicate.type === "fillColor" || predicate.type === "fontColor") {
    return { op: "none", first: "", second: "" };
  }
  const parsed = conditionFields(predicate);
  if (parsed.type === "values" || parsed.type === "fillColor" || parsed.type === "fontColor") {
    return { op: "none", first: "", second: "" };
  }
  return { op: parsed.type, first: parsed.first, second: parsed.second };
}

export function initialColorChoice(predicate?: FilterPredicate): ColorChoice | null {
  if (!predicate || (predicate.type !== "fillColor" && predicate.type !== "fontColor")) return null;
  return { type: predicate.type, value: normalizeFilterColor(predicate.value) };
}

export function buildConditionPredicate(
  op: ConditionOption,
  first: string,
  second = "",
): FilterPredicate | null | undefined {
  if (op === "none") return null;
  if (op === "isBlank") return { type: "isBlank" };
  if (op === "isNotBlank") return { type: "isNotBlank" };
  return condition(op, first, second);
}

export function extractColumnColors(
  cells: readonly CellModel[],
  range: GridRange,
  column: number,
  current?: FilterPredicate,
  overrides?: ReadonlyMap<string,Paint>,
): { fill: ColorSwatch[]; font: ColorSwatch[] } {
  const firstDataRow = range.startRow < range.endRow ? range.startRow + 1 : range.startRow;
  const totalRows = Math.max(0, range.endRow - firstDataRow + 1);
  const fillByRow = new Map<number, string>();
  const fontByRow = new Map<number, string>();
  for (const [row,,bg,fg] of colorEntries(cells,dataRows(range),new Set([column]),overrides)) {
    const fill=normalizeFilterColor(bg), font=normalizeFilterColor(fg);
    if (fill) fillByRow.set(row,fill);
    if (font) fontByRow.set(row,font);
  }
  const fillCounts = new Map<string, number>();
  for (const hex of fillByRow.values()) fillCounts.set(hex, (fillCounts.get(hex) ?? 0) + 1);
  const fontCounts = new Map<string, number>();
  for (const hex of fontByRow.values()) fontCounts.set(hex, (fontCounts.get(hex) ?? 0) + 1);

  if (current?.type === "fillColor" && current.value) {
    const active = normalizeFilterColor(current.value);
    if (active && !fillCounts.has(active)) fillCounts.set(active, 0);
  }
  if (current?.type === "fontColor" && current.value) {
    const active = normalizeFilterColor(current.value);
    if (active && !fontCounts.has(active)) fontCounts.set(active, 0);
  }

  const sortSwatches = (map: Map<string, number>): ColorSwatch[] =>
    [...map.entries()]
      .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
      .map(([color, count]) => ({ color, count, label: color }));

  const fill: ColorSwatch[] = [
    ...sortSwatches(fillCounts),
    { color: null, count: Math.max(0, totalRows - fillByRow.size), label: "无填充" },
  ];
  const font: ColorSwatch[] = [
    ...sortSwatches(fontCounts),
    { color: null, count: Math.max(0, totalRows - fontByRow.size), label: "自动字体色" },
  ];
  return { fill, font };
}

function textRepresentation(raw: FilterItem["raw"]): string | null {
  if (typeof raw === "string") return raw.length ? raw : null;
  if (typeof raw === "number") return String(Object.is(raw, -0) ? 0 : raw);
  if (typeof raw === "boolean") return raw ? "TRUE" : "FALSE";
  return null;
}

export function countMatchingConditionRows(items: readonly FilterItem[], predicate: FilterPredicate): number {
  let count = 0;
  for (const item of items) {
    const raw = item.raw;
    const isBlank = raw === null || raw === "";
    let match = false;
    switch (predicate.type) {
      case "isBlank":
        match = isBlank;
        break;
      case "isNotBlank":
        match = !isBlank;
        break;
      case "contains": {
        const needle = predicate.value.toLowerCase();
        const text = textRepresentation(raw);
        match = needle === "" ? !isBlank : text !== null && text.toLowerCase().includes(needle);
        break;
      }
      case "notContains": {
        const needle = predicate.value.toLowerCase();
        const text = textRepresentation(raw);
        match = needle === "" ? isBlank : !(text !== null && text.toLowerCase().includes(needle));
        break;
      }
      case "startsWith": {
        const text = textRepresentation(raw);
        match = text !== null && text.toLowerCase().startsWith(predicate.value.toLowerCase());
        break;
      }
      case "endsWith": {
        const text = textRepresentation(raw);
        match = text !== null && text.toLowerCase().endsWith(predicate.value.toLowerCase());
        break;
      }
      case "equals": {
        const expected = predicate.value;
        match = expected === null || expected === "" ? isBlank : expected === raw;
        break;
      }
      case "notEquals": {
        const expected = predicate.value;
        match = expected === null || expected === "" ? !isBlank : expected !== raw;
        break;
      }
      case "greaterThan":
        match = typeof raw === "number" && raw > predicate.value;
        break;
      case "greaterThanOrEqual":
        match = typeof raw === "number" && raw >= predicate.value;
        break;
      case "lessThan":
        match = typeof raw === "number" && raw < predicate.value;
        break;
      case "lessThanOrEqual":
        match = typeof raw === "number" && raw <= predicate.value;
        break;
      case "between": {
        const lo = Math.min(predicate.value.min, predicate.value.max);
        const hi = Math.max(predicate.value.min, predicate.value.max);
        match = typeof raw === "number" && raw >= lo && raw <= hi;
        break;
      }
      default:
        match = false;
    }
    if (match) count += item.count;
  }
  return count;
}

export function ColumnFilterMenu({
  sheetId,
  spec,
  cells,
  project,
  formats,
  column,
  x,
  y,
  personal,
  canShare,
  initialTab,
  apply,
  sort,
  personalSort,
  sortIssue,
  close,
}: ColumnFilterMenuProps) {
  const [custom, customize] = useState(false);
  const [publish, share] = useState(canShare && !personal);
  const shared = canShare && publish;
  const [opened] = useState(() => JSON.stringify(spec));
  const changed = opened !== JSON.stringify(spec);
  const current = spec.columns.find(c => c.column === column)?.predicate;
  const activePredicateTab = predicateTab(current);

  const [tab, setTab] = useState<ColumnFilterTab>(() => defaultFilterTab(current, initialTab));
  const [cond, setCond] = useState(() => initialConditionDraft(current));
  const savedIcon = current?.type==="icon" ? current.value : undefined;
  const [iconChoice,setIconChoice] = useState<ConditionalIcon|null|undefined>(savedIcon);
  const [colorChoice, setColorChoice] = useState<ColorChoice | null>(() => initialColorChoice(current));

  const [items, setItems] = useState<FilterItem[]>();
  const [search, setSearch] = useState("");
  const [checked, check] = useState(new Set<string>());
  const touched = useRef(false);
  const [failed, fail] = useState(false);
  const [limit, expand] = useState(100);

  const prevInit = useRef({ column, initialTab });
  useEffect(() => {
    if (prevInit.current.column === column && prevInit.current.initialTab === initialTab) return;
    prevInit.current = { column, initialTab };
    setTab(defaultFilterTab(current, initialTab));
    setCond(initialConditionDraft(current));
    setIconChoice(savedIcon);
    setColorChoice(initialColorChoice(current));
    setSearch("");
    expand(100);
    touched.current = false;
  }, [column, initialTab, current, savedIcon]);

  const source=formats ? {sheetId,formats,project} : undefined;
  const paint=useColors(source,dataRows(spec.range),tab==="color" || tab==="icon" ? [column] : []);
  const hasIcons = savedIcon!==undefined || tab==="icon" || formats?.some(({predicate,range})=>
    predicate.type==="iconSet" && range.startColumn<=column && range.endColumn>=column &&
    range.startRow<=spec.range.endRow && range.endRow>spec.range.startRow);
  const icons = useMemo(()=>tab!=="icon" || paint.loading || paint.error ? []
    : iconChoices(paint.overrides,column,dataRows(spec.range),savedIcon),
    [tab,paint.loading,paint.error,paint.overrides,column,spec.range,savedIcon]);
  const colorSwatches = useMemo(
    () => paint.loading || paint.error ? {fill:[],font:[]} : extractColumnColors(cells,spec.range,column,current,paint.overrides),
    [cells,spec.range,column,current,paint.loading,paint.error,paint.overrides],
  );

  useEffect(() => {
    let stopped = false;
    fail(false);
    void filterCells(sheetId, cells, spec.range, new Set([column]), project, () => stopped).then(values => {
      if (stopped) return;
      const choices = filterItems(values, spec.range);
      setItems(choices);
      const selected = current?.type === "values" ? new Set(current.value.map(v => JSON.stringify(v))) : undefined;
      // Live cell writes may refresh the counts while a collaborator is choosing items.
      check(previous => new Set(choices.filter(c => touched.current ? previous.has(c.key) : !selected || selected.has(c.key)).map(c => c.key)));
    }).catch(() => { if (!stopped) fail(true); });
    return () => { stopped = true; };
  }, [sheetId, cells, spec.range, project, column, current]);

  const matches = useMemo(() => {
    const q = search.trim().toLowerCase();
    return items?.filter(item => item.label.toLowerCase().includes(q)) ?? [];
  }, [items, search]);

  const picked = useMemo(
    () => items?.filter(item => checked.has(item.key)) ?? [],
    [items, checked],
  );
  const allMatches = matches.length > 0 && matches.every(item => checked.has(item.key));

  const condPredicate = useMemo(
    () => buildConditionPredicate(cond.op, cond.first, cond.second),
    [cond.op, cond.first, cond.second],
  );

  const selection = (): FilterPredicate | null => {
    if (tab === "values") {
      if (!items) return current ?? null;
      return picked.length === items.length ? null : { type: "values", value: picked.map(item => item.raw) };
    }
    if (tab === "condition") {
      return condPredicate ?? null;
    }
    if (tab==="icon") return iconChoice===undefined ? null : {type:"icon",value:iconChoice};
    return colorChoice ? { type: colorChoice.type, value: colorChoice.value } : null;
  };

  const invalid =
    tab === "values"
      ? !picked.length || failed
      : tab === "condition"
        ? condPredicate === undefined
        : (tab==="icon" ? iconChoice===undefined : colorChoice===null) || paint.loading || !!paint.error;

  const condValidationError = useMemo(() => {
    if (tab !== "condition" || cond.op === "none" || withoutValue(cond.op) || condPredicate !== undefined) {
      return "";
    }
    if (cond.op === "between") {
      if (!cond.first.trim() || !cond.second.trim()) return "";
      return "请输入有效数字，且最小值不能大于最大值。";
    }
    if (NUMERIC_OPERATORS.has(cond.op) && cond.first.trim()) {
      return "请输入有效数字。";
    }
    return "";
  }, [tab, cond.op, cond.first, cond.second, condPredicate]);

  const matchCountLabel = useMemo(() => {
    if (tab === "values") {
      if (!items) return "";
      return `${picked.reduce((sum, v) => sum + v.count, 0)} 行`;
    }
    if (tab === "condition") {
      if (!items) return "";
      if (cond.op === "none") return `${items.reduce((sum, v) => sum + v.count, 0)} 行`;
      if (!condPredicate) return "";
      return `匹配 ${countMatchingConditionRows(items, condPredicate)} 行`;
    }
    if (tab==="icon") {
      const hit = iconChoice===undefined ? undefined : icons.find(s=>iconKey(s.icon)===iconKey(iconChoice));
      return hit ? "匹配 "+hit.count+" 行" : "";
    }
    if (!colorChoice) return "";
    const list = colorChoice.type === "fillColor" ? colorSwatches.fill : colorSwatches.font;
    const hit = list.find(s => s.color === colorChoice.value);
    return hit ? `匹配 ${hit.count} 行` : "";
  }, [tab, items, picked, cond.op, condPredicate, colorChoice, colorSwatches, icons, iconChoice]);

  const orderBy = shared ? (personal ? undefined : sort) : personalSort;
  const blocked = changed || !!sortIssue || (touched.current && invalid);
  const applyOrder = (key: PersonalSort) => {
    if (!blocked) personalSort?.(column, key, touched.current ? selection() : undefined);
  };

  if (custom && personalSort && !shared) {
    const scope = personalSortScope({ cells }, spec, column);
    const key = spec.sort ?? { column: scope.key.column, direction: "ascending" as const };
    return (
      <SpreadsheetSortDialog
        cells={cells} colorSource={source}
        personal={key}
        scope={scope}
        busy={false}
        issue={() =>
          changed
            ? "筛选已变更，请重新打开筛选菜单。"
            : sortIssue || (blocked ? "筛选项已变更，请重新选择。" : "")
        }
        filtered={() => false}
        submit={async (_, keys, criteria) => {
          applyOrder(buildPersonalSort(keys, criteria));
          return true;
        }}
        close={close}
      />
    );
  }

  const save = (next: FilterPredicate | null) => {
    apply(column, next, !shared);
    close();
  };

  const submitIfValid = () => {
    if (!changed && !invalid) save(selection());
  };

  const clampedLeft =
    typeof window !== "undefined" ? Math.max(8, Math.min(x, window.innerWidth - 304)) : x;

  return (
    <>
      <div className="ss__ctxmenu-overlay" onPointerDown={close} />
      <div
        role="dialog"
        className="ss-grid__filter-popover ss-filter-menu"
        aria-label={"筛选 " + columnToLetters(column) + " 列"}
        style={{ left: clampedLeft, top: y, maxHeight: "calc(100dvh - " + (y + 8) + "px)" }}
        onPointerDown={e => e.stopPropagation()}
        onKeyDown={e => {
          e.stopPropagation();
          if (e.key === "Escape") close();
        }}
      >
        {(sort || personalSort) && (
          <div className="ss-grid__filter-actions">
            {(["ascending", "descending"] as const).map(direction => (
              <button
                key={direction}
                type="button"
                disabled={changed || !orderBy || (!shared && blocked)}
                title={
                  !shared
                    ? sortIssue || "仅在自己的视图中排序，原行号不变"
                    : personal
                      ? "退出个人筛选后可更改共享行顺序"
                      : "更改共享表格的行顺序"
                }
                onClick={() => {
                  if (shared) sort?.(column, direction);
                  else applyOrder({ column, direction });
                  close();
                }}
              >
                {shared
                  ? direction === "ascending"
                    ? "↑ 升序排列"
                    : "↓ 降序排列"
                  : direction === "ascending"
                    ? "↑ 个人升序"
                    : "↓ 个人降序"}
              </button>
            ))}
            {!shared && personalSort && (
              <button
                type="button"
                style={{ gridColumn: "1 / -1" }}
                disabled={blocked}
                aria-haspopup="dialog"
                onClick={() => customize(true)}
              >
                个人多级排序…
              </button>
            )}
          </div>
        )}
        {!shared && personalSort && sortIssue && <small role="status">{sortIssue}</small>}

        <div className="ss-filter-menu__tabs" role="tablist" aria-label="筛选方式">
          {(
            [
              ["values", "按值筛选"],
              ["condition", "按条件筛选"],
              ["color", "按颜色筛选"],
              ["icon", "按图标筛选"],
            ] as const
          ).filter(([id])=>id!=="icon" || hasIcons).map(([id, label]) => (
            <button
              key={id}
              type="button"
              role="tab"
              aria-selected={tab === id}
              className={"ss-filter-menu__tab" + (tab === id ? " is-active" : "")}
              onClick={() => setTab(id)}
            >
              <span>{label}</span>
              {activePredicateTab === id && <i className="ss-filter-menu__dot" aria-hidden="true" />}
            </button>
          ))}
        </div>

        {tab === "values" && (
          <div className="ss-filter-menu__panel" role="tabpanel" aria-label="按值筛选">
            <input
              type="search"
              autoFocus
              className="ss-grid__filter-search"
              placeholder="搜索筛选值…"
              aria-label="搜索筛选值"
              value={search}
              onChange={e => {
                setSearch(e.target.value);
                expand(100);
              }}
            />
            <div className="ss-grid__filter-list">
              {matches.length > 0 && (
                <label className="ss-grid__filter-item ss-grid__filter-all">
                  <input
                    type="checkbox"
                    checked={allMatches}
                    ref={el => {
                      if (el) el.indeterminate = !allMatches && matches.some(item => checked.has(item.key));
                    }}
                    onChange={e => {
                      const next = new Set(checked);
                      for (const item of matches) {
                        if (e.target.checked) next.add(item.key);
                        else next.delete(item.key);
                      }
                      touched.current = true;
                      check(next);
                    }}
                  />
                  <span>
                    {search.trim() ? "全选搜索结果" : "全选"}（{matches.length}）
                  </span>
                </label>
              )}
              {matches.slice(0, limit).map(item => (
                <label key={item.key} className="ss-grid__filter-item">
                  <input
                    type="checkbox"
                    checked={checked.has(item.key)}
                    onChange={e => {
                      const next = new Set(checked);
                      if (e.target.checked) next.add(item.key);
                      else next.delete(item.key);
                      touched.current = true;
                      check(next);
                    }}
                  />
                  <span title={item.label}>{item.label}</span>
                  <small aria-hidden="true">{item.count}</small>
                </label>
              ))}
              {matches.length > limit && (
                <button type="button" className="ss-filter-menu__more" onClick={() => expand(limit + 100)}>
                  显示更多
                </button>
              )}
              {!matches.length && (
                <div className="ss-grid__filter-empty">
                  {failed ? "无法读取筛选值" : items ? "无匹配值" : "正在读取筛选值…"}
                </div>
              )}
            </div>
          </div>
        )}

        {tab === "condition" && (
          <div className="ss-filter-menu__panel ss-filter-menu__cond" role="tabpanel" aria-label="按条件筛选">
            <select
              className="ss-grid__filter-search"
              aria-label="筛选条件"
              value={cond.op}
              onChange={e => {
                const nextOp = e.target.value as ConditionOption;
                touched.current = true;
                setCond(prev => ({
                  op: nextOp,
                  first: nextOp === "none" || withoutValue(nextOp) ? "" : prev.first,
                  second: nextOp === "between" ? prev.second : "",
                }));
              }}
            >
              <option value="none">无</option>
              {CONDITION_GROUPS.map(group => (
                <optgroup key={group.label} label={group.label}>
                  {group.options.map(opt => (
                    <option key={opt.value} value={opt.value}>
                      {opt.label}
                    </option>
                  ))}
                </optgroup>
              ))}
            </select>

            {cond.op === "none" && (
              <small className="ss-filter-menu__hint">选择条件以筛选当前列；选择“无”并确定可清除当前列筛选。</small>
            )}
            {cond.op === "isBlank" && (
              <small className="ss-filter-menu__hint">仅显示当前列中为空白的单元格。</small>
            )}
            {cond.op === "isNotBlank" && (
              <small className="ss-filter-menu__hint">仅显示当前列中非空的单元格。</small>
            )}

            {cond.op !== "none" && !withoutValue(cond.op) && (
              <>
                {cond.op === "between" ? (
                  <div className="ss-filter-menu__between">
                    <input
                      className="ss-grid__filter-search"
                      autoFocus
                      aria-label="最小值"
                      placeholder="最小值"
                      value={cond.first}
                      onChange={e => {
                        touched.current = true;
                        setCond(prev => ({ ...prev, first: e.target.value }));
                      }}
                      onKeyDown={e => {
                        if (e.key === "Enter") {
                          e.preventDefault();
                          submitIfValid();
                        }
                      }}
                    />
                    <span aria-hidden="true">~</span>
                    <input
                      className="ss-grid__filter-search"
                      aria-label="最大值"
                      placeholder="最大值"
                      value={cond.second}
                      onChange={e => {
                        touched.current = true;
                        setCond(prev => ({ ...prev, second: e.target.value }));
                      }}
                      onKeyDown={e => {
                        if (e.key === "Enter") {
                          e.preventDefault();
                          submitIfValid();
                        }
                      }}
                    />
                  </div>
                ) : (
                  <input
                    className="ss-grid__filter-search"
                    autoFocus
                    aria-label="条件值"
                    placeholder={NUMERIC_OPERATORS.has(cond.op) ? "请输入数值" : "请输入条件值"}
                    value={cond.first}
                    onChange={e => {
                      touched.current = true;
                      setCond(prev => ({ ...prev, first: e.target.value }));
                    }}
                    onKeyDown={e => {
                      if (e.key === "Enter") {
                        e.preventDefault();
                        submitIfValid();
                      }
                    }}
                  />
                )}
                {condValidationError && (
                  <small role="alert" className="ss-filter-menu__error">
                    {condValidationError}
                  </small>
                )}
                {(cond.op === "equals" || cond.op === "notEquals") && (
                  <small className="ss-filter-menu__hint">以英文单引号开头（如 &apos;12）可按纯文本匹配数字。</small>
                )}
              </>
            )}
          </div>
        )}

        {tab === "icon" && (
          <div className="ss-filter-menu__panel ss-filter-menu__color-panel" role="tabpanel" aria-label="按图标筛选">
            <div className="ss-filter-menu__swatches">
              {icons.map(({icon,count})=>{
                const active = iconChoice!==undefined && iconKey(iconChoice)===iconKey(icon);
                return <button key={iconKey(icon)} type="button" aria-pressed={active}
                  aria-label={"按图标筛选 "+iconLabel(icon)}
                  className={"ss-filter-menu__swatch"+(active ? " is-selected" : "")}
                  onClick={()=>{ touched.current=true; setIconChoice(icon); }}>
                  {icon && <FormatIcon {...icon}/>}
                  <span className="ss-filter-menu__swatch-label">{iconLabel(icon)}</span>
                  <small className="ss-filter-menu__swatch-count" aria-hidden="true">{count}</small>
                </button>;
              })}
            </div>
            <small className="ss-filter-menu__hint" role={paint.error?"alert":"status"}>
              {paint.error || (paint.loading ? "正在读取图标…" : "按条件格式实际显示的图标筛选。")}
            </small>
          </div>
        )}
        {tab === "color" && (
          <div className="ss-filter-menu__panel ss-filter-menu__color-panel" role="tabpanel" aria-label="按颜色筛选">
            <div className="ss-filter-menu__color-group">
              <div className="ss-filter-menu__color-title">按填充颜色</div>
              <div className="ss-filter-menu__swatches">
                {colorSwatches.fill.map(swatch => {
                  const active = colorChoice?.type === "fillColor" && colorChoice.value === swatch.color;
                  return (
                    <button
                      key={"fill:" + (swatch.color ?? "none")}
                      type="button"
                      className={"ss-filter-menu__swatch" + (active ? " is-selected" : "")}
                      aria-pressed={active}
                      aria-label={"按填充色筛选 " + swatch.label}
                      onClick={() => {
                        touched.current = true;
                        setColorChoice({ type: "fillColor", value: swatch.color });
                      }}
                    >
                      <span
                        className={"ss-filter-menu__chip" + (swatch.color === null ? " is-none" : "")}
                        style={swatch.color ? { backgroundColor: swatch.color } : undefined}
                        aria-hidden="true"
                      />
                      <span className="ss-filter-menu__swatch-label">{swatch.label}</span>
                      <small className="ss-filter-menu__swatch-count" aria-hidden="true">
                        {swatch.count}
                      </small>
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="ss-filter-menu__color-group">
              <div className="ss-filter-menu__color-title">按字体颜色</div>
              <div className="ss-filter-menu__swatches">
                {colorSwatches.font.map(swatch => {
                  const active = colorChoice?.type === "fontColor" && colorChoice.value === swatch.color;
                  return (
                    <button
                      key={"font:" + (swatch.color ?? "auto")}
                      type="button"
                      className={"ss-filter-menu__swatch" + (active ? " is-selected" : "")}
                      aria-pressed={active}
                      aria-label={"按字体色筛选 " + swatch.label}
                      onClick={() => {
                        touched.current = true;
                        setColorChoice({ type: "fontColor", value: swatch.color });
                      }}
                    >
                      <span
                        className="ss-filter-menu__chip ss-filter-menu__chip--font"
                        style={swatch.color ? { color: swatch.color } : undefined}
                        aria-hidden="true"
                      >
                        A
                      </span>
                      <span className="ss-filter-menu__swatch-label">{swatch.label}</span>
                      <small className="ss-filter-menu__swatch-count" aria-hidden="true">
                        {swatch.count}
                      </small>
                    </button>
                  );
                })}
              </div>
            </div>

            <small className="ss-filter-menu__hint" role={paint.error?"alert":"status"}>{paint.error ||
              (paint.loading ? "正在读取颜色…" : "包含手动设置和条件格式的颜色。")}</small>
          </div>
        )}

        <div className="ss-grid__filter-scope">
          <label>
            <input
              type="checkbox"
              checked={shared}
              disabled={!canShare}
              onChange={e => share(e.target.checked)}
            />
            筛选对所有人可见
          </label>
          {matchCountLabel && <span>{matchCountLabel}</span>}
        </div>

        {changed && (
          <span role="alert" className="ss-filter-menu__error">
            筛选已变更，请重新打开筛选菜单。
          </span>
        )}

        <div className="ss-grid__filter-footer">
          <button type="button" disabled={changed} onClick={() => save(null)}>
            清除筛选
          </button>
          <button type="button" className="is-primary" disabled={changed || invalid} onClick={submitIfValid}>
            确定
          </button>
        </div>
      </div>
    </>
  );
}
