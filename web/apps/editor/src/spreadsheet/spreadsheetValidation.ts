import type {
  DateSystem,
  CellModel,
  DataValidationKind,
  DataValidationRule,
  GridRange,
  SheetModel,
} from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import {
  dateOffset, DATE_TIME_CODES,
  EMPTY_CELL_STYLE,
  formatDisplayValue,
  lettersToColumn,
  parseRangeRef,
  rangeRef,
  type SpreadsheetClipboardProjection,
} from "@open-office/spreadsheet-ui";
import { inRange } from "./spreadsheetCellDisplay.js";
import { MAX_COLUMNS, MAX_ROWS } from "./sheetDimensions.js";

type Operator = import("@open-office/schema/artifact").ValidationOperator;
export type ValidationFields = {
  type: DataValidationKind["type"];
  first: string;
  second: string;
  allowBlank: boolean;
  operator?: Operator;
  multiple?: boolean;
  warningOnly?: boolean;
  errorMessage: string;
  optionColors?: Record<string, string>;
};

export const names = {
  list: "下拉列表",
  listRange: "下拉列表（引用区域）",
  wholeNumber: "整数",
  decimal: "小数",
  date: "日期",
  textLength: "文本长度",
  unique: "拒绝重复项",
  customFormula: "自定义公式",
} satisfies Record<DataValidationKind["type"], string>;

export const operators = {
  between: "介于",
  notBetween: "不介于",
  equal: "等于",
  notEqual: "不等于",
  greaterThan: "大于",
  greaterThanOrEqual: "大于或等于",
  lessThan: "小于",
  lessThanOrEqual: "小于或等于",
} satisfies Record<Operator, string>;

export type OptionTagColorKey =
  | "gray"
  | "blue"
  | "green"
  | "yellow"
  | "orange"
  | "red"
  | "purple"
  | "cyan";

export interface OptionTagPreset {
  key: OptionTagColorKey;
  label: string;
  swatch: string;
  bg: string;
  fg: string;
  border: string;
}

export interface OptionTagStyle {
  bg: string;
  fg: string;
  border: string;
  swatch: string;
  key?: OptionTagColorKey;
}

export interface DropdownPill {
  label: string;
  bg: string;
  fg: string;
  border: string;
}

/** 8 soft Tencent Docs style pill presets for dropdown option color tags. */
export const OPTION_TAG_PALETTE: readonly OptionTagPreset[] = [
  { key: "gray", label: "灰", swatch: "#86909c", bg: "#f2f3f5", fg: "#4e5969", border: "#d9dde3" },
  { key: "blue", label: "蓝", swatch: "#165dff", bg: "#e8f3ff", fg: "#165dff", border: "#bedaff" },
  { key: "green", label: "绿", swatch: "#00b42a", bg: "#e8ffea", fg: "#009a29", border: "#aff0b5" },
  { key: "yellow", label: "黄", swatch: "#f7ba1e", bg: "#fffce8", fg: "#a86400", border: "#fadc6d" },
  { key: "orange", label: "橙", swatch: "#ff7d00", bg: "#fff7e8", fg: "#d25f00", border: "#ffd591" },
  { key: "red", label: "红", swatch: "#f53f3f", bg: "#ffece8", fg: "#cb2634", border: "#fdcdc5" },
  { key: "purple", label: "紫", swatch: "#722ed1", bg: "#f5e8ff", fg: "#722ed1", border: "#d3adf7" },
  { key: "cyan", label: "青", swatch: "#14c9c9", bg: "#e8fffb", fg: "#0e8a8a", border: "#87e8de" },
];

const NEUTRAL_PILL: OptionTagStyle = {
  key: "gray",
  swatch: "#86909c",
  bg: "#f2f3f5",
  fg: "#4e5969",
  border: "#d9dde3",
};

function normalizeHex(raw: string): string | null {
  const s = raw.trim().toLowerCase();
  if (/^#[0-9a-f]{6}$/.test(s)) return s;
  if (/^#[0-9a-f]{3}$/.test(s)) {
    return "#" + s[1] + s[1] + s[2] + s[2] + s[3] + s[3];
  }
  return null;
}

function toHex(r: number, g: number, b: number): string {
  const clamp = (n: number) => Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, "0");
  return `#${clamp(r)}${clamp(g)}${clamp(b)}`;
}

function blendHex(hex: string, targetR: number, targetG: number, targetB: number, ratio: number): string {
  const r = parseInt(hex.slice(1, 3), 16);
  const g = parseInt(hex.slice(3, 5), 16);
  const b = parseInt(hex.slice(5, 7), 16);
  return toHex(
    r + (targetR - r) * ratio,
    g + (targetG - g) * ratio,
    b + (targetB - b) * ratio,
  );
}

/**
 * Resolves a preset key (`"blue"`), preset hex (`"#165dff"` / `"#e8f3ff"`), or
 * custom `#rrggbb` hex into a consistent soft tinted pill style shared by both
 * `SpreadsheetGrid` and `ValidationPicker`.
 */
export function getOptionTagStyle(colorKeyOrHex: string | null | undefined): OptionTagStyle | null {
  if (!colorKeyOrHex) return null;
  const trimmed = colorKeyOrHex.trim().toLowerCase();
  if (!trimmed) return null;

  const byKey = OPTION_TAG_PALETTE.find((preset) => preset.key === trimmed);
  if (byKey) {
    return { key: byKey.key, swatch: byKey.swatch, bg: byKey.bg, fg: byKey.fg, border: byKey.border };
  }

  const hex = normalizeHex(trimmed);
  if (!hex) return null;

  const byHex = OPTION_TAG_PALETTE.find((preset) => preset.swatch === hex || preset.bg === hex);
  if (byHex) {
    return { key: byHex.key, swatch: byHex.swatch, bg: byHex.bg, fg: byHex.fg, border: byHex.border };
  }

  const r = parseInt(hex.slice(1, 3), 16);
  const g = parseInt(hex.slice(3, 5), 16);
  const b = parseInt(hex.slice(5, 7), 16);
  const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
  const bg = luminance > 0.82 ? hex : blendHex(hex, 255, 255, 255, 0.86);
  const border = luminance > 0.82 ? blendHex(hex, 29, 33, 41, 0.18) : blendHex(hex, 255, 255, 255, 0.6);
  const fg = luminance > 0.56 ? blendHex(hex, 29, 33, 41, 0.5) : hex;
  return { bg, fg, border, swatch: hex };
}

/**
 * Resolves Tencent-style colored dropdown pill badge(s) for a cell's rendered
 * value. Accepts either a single rule or all rules covering the cell. Returns
 * `null` when the cell has no colored dropdown rule or no matching colored tag.
 */
export function resolveCellDropdownPills(
  rule: DataValidationRule | readonly DataValidationRule[] | undefined,
  displayValue: unknown,
): DropdownPill[] | null {
  if (!rule || displayValue === null || displayValue === undefined) return null;
  const text = String(displayValue).trim();
  if (!text) return null;

  const candidates = Array.isArray(rule) ? rule : [rule];
  const strictLists = candidates.filter(
    (r) => !r.warningOnly && listType(r.kind) && r.optionColors && Object.keys(r.optionColors).length > 0,
  );
  const listRule = strictLists[0] ?? candidates.find(
    (r) => listType(r.kind) && r.optionColors && Object.keys(r.optionColors).length > 0,
  );
  if (!listRule?.optionColors) return null;

  const colors = listRule.optionColors;
  const tokens = listRule.multiple
    ? text.split(/[,，;；、\r\n]/).map((item) => item.trim()).filter(Boolean)
    : [text];
  if (!tokens.length) return null;

  let anyStyled = false;
  const pills: DropdownPill[] = tokens.map((label) => {
    const rawColor = Object.hasOwn(colors, label) ? colors[label] : undefined;
    const style = getOptionTagStyle(rawColor);
    if (style) {
      anyStyled = true;
      return { label, bg: style.bg, fg: style.fg, border: style.border };
    }
    return { label, bg: NEUTRAL_PILL.bg, fg: NEUTRAL_PILL.fg, border: NEUTRAL_PILL.border };
  });

  return anyStyled ? pills : null;
}

export const twoBounds = (op?: Operator) => !op || op === "between" || op === "notBetween";
export const linkedSource = (reference: string) => /^=?\s*INDIRECT\s*\(/i.test(reference.trim());
export const linkedRule = (rule: DataValidationRule) =>
  rule.kind.type === "listRange" && linkedSource(rule.kind.value);
export const listType = (kind: DataValidationKind) => kind.type === "list" || kind.type === "listRange";
export const listItems = (text: string) =>
  [...new Set(text.split(/[,，;；\r\n]/).map((item) => item.trim()).filter(Boolean))];
export const DATE_FORMAT = "yyyy-mm-dd";
export const dateFormat = (value?: string | null) => ["yyyy-mm-dd","yyyy/mm/dd","mm-dd-yy"].includes(value?.toLowerCase() ?? "");
export const temporalFormat = (value?: string | null) => DATE_TIME_CODES.includes(value?.toLowerCase() ?? "");
export const lastDay = 2958465;
export const dayText = (serial: number) => formatDisplayValue(serial, DATE_FORMAT);
const dayMs = 86400000;
const epoch = Date.UTC(1899, 11, 31);

// Compare components in UTC so a pasted date never crosses midnight because
// of a timezone conversion. Excel reserves serial 60 for a non-calendar day.
export function dateSerial(text: string, system?: DateSystem): number | undefined {
  const parts = /^(\d{4})([-/.])(\d{1,2})\2(\d{1,2})$/.exec(
    text.trim().replace(/^(\d{4})年(\d{1,2})月(\d{1,2})日$/, "$1-$2-$3"),
  );
  if (!parts) return;
  const y = +parts[1], m = +parts[3], d = +parts[4];
  if (y < (system === "excel1904" ? 1904 : 1900)) return;
  const date = new Date(Date.UTC(y, m - 1, d));
  if (date.getUTCFullYear() !== y || date.getUTCMonth() !== m - 1 || date.getUTCDate() !== d) return;
  const n = (date.getTime() - epoch) / dayMs;
  return (n < 60 ? n : n + 1) - dateOffset(system);
}

export function todaySerial(now = new Date()) {
  return dateSerial([now.getFullYear(), now.getMonth() + 1, now.getDate()].join("-"))!;
}

export function dateBound(text: string, system?: DateSystem): number {
  if (!text.trim()) return NaN;
  return dateSerial(text, system) ?? Number(text);
}

export function parseValidationAreas(text: string): GridRange[] {
  const tokens = text.split(/[,，、;；]+/).map((part) => part.trim()).filter(Boolean);
  if (!tokens.length) throw Error("请输入有效的应用范围，例如 B2:B20。");
  return tokens.map((token) => {
    const cleaned = token.replaceAll("$", "");
    if (!/^[A-Za-z]{1,3}[1-9]\d*(?::[A-Za-z]{1,3}[1-9]\d*)?$/.test(cleaned)) {
      throw Error(`应用范围格式无效：${token}，请输入例如 B2:B20。`);
    }
    const parsed = parseRangeRef(cleaned);
    if (parsed.endRow >= MAX_ROWS || parsed.endColumn >= MAX_COLUMNS) {
      throw Error(`应用范围超出工作表上限：${token}。`);
    }
    return parsed;
  });
}

export interface ResolvedListRange {
  options: string[];
  sheetName?: string;
  error?: string;
}

function splitSheetQualifiedRef(raw: string): { sheetName?: string; rangePart: string } | { error: string } {
  const trimmed = raw.trim().replace(/^=\s*/, "");
  if (!trimmed) return { error: "请输入选项来源区域，例如 A2:A20 或 Sheet2!A2:A10。" };
  if (trimmed.startsWith("'")) {
    let i = 1;
    let sheetName = "";
    let closed = false;
    while (i < trimmed.length) {
      if (trimmed[i] === "'") {
        if (trimmed[i + 1] === "'") {
          sheetName += "'";
          i += 2;
          continue;
        }
        closed = true;
        i += 1;
        break;
      }
      sheetName += trimmed[i++];
    }
    if (!closed || trimmed[i] !== "!") {
      return { error: "工作表引用格式无效，请使用 '工作表名'!A1:A10。" };
    }
    return { sheetName, rangePart: trimmed.slice(i + 1).trim() };
  }
  const bang = trimmed.indexOf("!");
  if (bang >= 0) {
    const sheetName = trimmed.slice(0, bang).trim();
    const rangePart = trimmed.slice(bang + 1).trim();
    if (!sheetName || !rangePart) {
      return { error: "来源区域格式无效，请使用 Sheet2!A1:A10。" };
    }
    return { sheetName, rangePart };
  }
  return { rangePart: trimmed };
}

function formatOptionCellValue(
  cell: CellModel | undefined,
  computed: SpreadsheetCalculatedValue | undefined,
): string | null {
  if (cell?.formula && computed) {
    if (computed.type === "blank" || computed.type === "error") return null;
    if (computed.type === "bool") return computed.value ? "TRUE" : "FALSE";
    const s = String(computed.value);
    return s.trim() ? s : null;
  }
  const value = cell?.value;
  if (value === null || value === undefined) return null;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  const s = String(value);
  return s.trim() ? s : null;
}

/**
 * Resolves a `listRange` reference (`=A1:A10`, `Sheet2!A1:A10`, `'表 2'!$A$1:$A$10`, `A:A`, `1:1`)
 * dynamically from workbook sheets/cells in row-major order, skipping blanks and deduplicating.
 */
export function resolveListRangeOptions(
  reference: string,
  sheets: readonly SheetModel[],
  activeSheetId?: string,
  computedValues?: ReadonlyMap<string, SpreadsheetCalculatedValue>,
): ResolvedListRange {
  const split = splitSheetQualifiedRef(reference);
  if ("error" in split) return { options: [], error: split.error };

  const targetSheet = split.sheetName
    ? (sheets.find((s) => s.name === split.sheetName)
      ?? sheets.find((s) => s.name.toLowerCase() === split.sheetName!.toLowerCase()))
    : (sheets.find((s) => s.id === activeSheetId) ?? sheets[0]);
  if (!targetSheet) {
    return {
      options: [],
      sheetName: split.sheetName,
      error: split.sheetName ? `未找到工作表「${split.sheetName}」` : "当前工作表不可用。",
    };
  }

  const useComputed = targetSheet.id === activeSheetId ? computedValues : undefined;
  const cleaned = split.rangePart.replaceAll("$", "").trim();
  const options: string[] = [];
  const seen = new Set<string>();
  const pushOption = (cell: CellModel | undefined) => {
    if (!cell) return;
    const text = formatOptionCellValue(cell, useComputed?.get(`${cell.row}:${cell.column}`));
    if (text !== null && !seen.has(text)) {
      seen.add(text);
      options.push(text);
    }
  };

  // Whole column reference: e.g. A:A or B:D
  const wholeCol = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(cleaned);
  if (wholeCol) {
    const c1 = lettersToColumn(wholeCol[1]);
    const c2 = lettersToColumn(wholeCol[2]);
    if (c1 >= MAX_COLUMNS || c2 >= MAX_COLUMNS) {
      return { options: [], sheetName: targetSheet.name, error: "列引用超出上限。" };
    }
    const minCol = Math.min(c1, c2);
    const maxCol = Math.max(c1, c2);
    const matched = targetSheet.cells
      .filter((c) => c.column >= minCol && c.column <= maxCol)
      .sort((a, b) => a.row - b.row || a.column - b.column);
    for (const cell of matched) pushOption(cell);
    return { options, sheetName: targetSheet.name };
  }

  // Whole row reference: e.g. 1:1 or 2:5
  const wholeRow = /^([1-9]\d*):([1-9]\d*)$/.exec(cleaned);
  if (wholeRow) {
    const r1 = Number(wholeRow[1]) - 1;
    const r2 = Number(wholeRow[2]) - 1;
    if (r1 >= MAX_ROWS || r2 >= MAX_ROWS) {
      return { options: [], sheetName: targetSheet.name, error: "行引用超出上限。" };
    }
    const minRow = Math.min(r1, r2);
    const maxRow = Math.max(r1, r2);
    const matched = targetSheet.cells
      .filter((c) => c.row >= minRow && c.row <= maxRow)
      .sort((a, b) => a.row - b.row || a.column - b.column);
    for (const cell of matched) pushOption(cell);
    return { options, sheetName: targetSheet.name };
  }

  // Cell or rectangular cell range: e.g. A1 or A1:B10
  if (!/^[A-Za-z]{1,3}[1-9]\d*(?::[A-Za-z]{1,3}[1-9]\d*)?$/.test(cleaned)) {
    return { options: [], sheetName: targetSheet.name, error: "来源区域格式无效，例如 A2:A20 或 Sheet2!A2:A10。" };
  }
  const rect = parseRangeRef(cleaned);
  if (rect.endRow >= MAX_ROWS || rect.endColumn >= MAX_COLUMNS) {
    return { options: [], sheetName: targetSheet.name, error: "来源区域超出工作表上限。" };
  }
  const matched = targetSheet.cells
    .filter((c) => c.row >= rect.startRow && c.row <= rect.endRow && c.column >= rect.startColumn && c.column <= rect.endColumn)
    .sort((a, b) => a.row - b.row || a.column - b.column);
  for (const cell of matched) pushOption(cell);
  return { options, sheetName: targetSheet.name };
}

export function fieldsFor(rule?: DataValidationRule, system?: DateSystem): ValidationFields {
  const kind = rule?.kind;
  const date = (n: number) => {
    const absolute = n + dateOffset(system);
    return n >= 0 && absolute >= 1 && absolute <= lastDay && absolute !== 60 && Number.isInteger(n)
      ? dayText(absolute)
      : String(n);
  };
  let first = "", second = "", operator: Operator | undefined;
  if (kind && kind.type !== "unique") {
    if (kind.type === "list") first = kind.value.join("\n");
    else if (kind.type === "listRange" || kind.type === "customFormula") first = kind.value;
    else {
      operator = kind.value.operator;
      if (kind.type === "date") {
        first = date(kind.value.min_serial);
        second = date(kind.value.max_serial);
      } else {
        first = String(kind.value.min ?? (twoBounds(operator) ? "" : kind.value.max ?? ""));
        second = String(kind.value.max ?? "");
      }
      if (!twoBounds(operator)) second = "";
    }
  }
  return {
    type: kind?.type ?? "list",
    first,
    second,
    operator,
    optionColors: rule?.optionColors,
    multiple: !!rule?.multiple,
    warningOnly: !!rule?.warningOnly,
    allowBlank: rule?.allowBlank ?? true,
    errorMessage: rule?.errorMessage ?? "",
  };
}

export function validationKind(input: ValidationFields, system?: DateSystem): DataValidationKind {
  const { type, first, second, operator } = input;
  if (type === "unique") return { type };
  if (type === "customFormula") {
    const value = first.trim();
    if (!/^=\s*\S/.test(value)) throw Error("请输入以等号开头的验证公式，例如 =A1>0。");
    return { type, value };
  }
  if (type === "listRange") {
    const ref = first.trim().replace(/^=\s*/, "");
    if (!ref) throw Error("请输入选项来源区域，例如 A2:A20 或 字典!B2:B20。");
    return { type, value: "=" + ref };
  }
  if (type === "list") {
    const value = listItems(first);
    if (input.multiple && value.some((item) => item.includes("、"))) {
      throw Error("多选项内不能使用顿号，请将选项分行填写。");
    }
    if (!value.length) throw Error("列表验证至少需要一个允许值。");
    return { type, value };
  }
  const op = operator && operator !== "between" ? { operator } : {};
  const pair = twoBounds(operator);
  if (type === "textLength") {
    const length = (s: string) => {
      if (!s.trim()) return undefined;
      if (!/^\d+$/.test(s.trim()) || Number(s) > 0xffffffff) {
        throw Error("文本长度须为非负整数，不能超过 4294967295。");
      }
      return Number(s);
    };
    const min = length(first), max = pair ? length(second) : undefined;
    if (min == null && max == null) throw Error("请至少填写一个长度。");
    if (min != null && max != null && min > max) throw Error("最小长度不能大于最大长度。");
    return { type, value: { ...(min != null && { min }), ...(max != null && { max }), ...op } };
  }
  const min = type === "date" ? dateBound(first, system) : Number(first);
  const max = pair ? (type === "date" ? dateBound(second, system) : Number(second)) : min;
  if (!first.trim() || (pair && !second.trim()) || !Number.isFinite(min) || !Number.isFinite(max) || min > max) {
    throw Error(
      type === "date"
        ? "请输入有效日期或序列号，开始日期不能晚于结束日期。"
        : "验证范围需要有效数字，且最小值不能大于最大值。",
    );
  }
  if (type === "wholeNumber" && (!Number.isSafeInteger(min) || !Number.isSafeInteger(max))) {
    throw Error("整数验证的上下限必须是安全整数。");
  }
  return type === "date"
    ? { type, value: { min_serial: min, max_serial: max, ...op } }
    : { type, value: { min, max, ...op } };
}

export function ruleLabel(rule: DataValidationRule) {
  const ref = rangeRef(rule.range);
  return (ref.includes(":") ? ref : ref + ":" + ref) + " · "
    + (rule.multiple ? "多选列表" : names[rule.kind.type])
    + (rule.warningOnly ? " · 仅警告" : "");
}

export function validationHint(rule: DataValidationRule, system?: DateSystem) {
  const k = rule.kind;
  let hint: string;
  switch (k.type) {
    case "list":
      hint = "从 " + k.value.length + " 个选项中选择";
      break;
    case "listRange":
      hint = "选项来源 " + k.value.replace(/^=/, "");
      break;
    case "customFormula":
      hint = "须满足自定义公式";
      break;
    case "unique":
      hint = "区域内不允许重复";
      break;
    default: {
      const { first, second } = fieldsFor(rule, system);
      const op = k.value.operator ?? "between";
      const bounds = twoBounds(op) ? (first || "0") + " 至 " + (second || "不限") : first;
      hint = (k.type === "date" ? "日期" : k.type === "textLength" ? "文本长度" : k.type === "wholeNumber" ? "整数" : "小数")
        + (op === "between" ? " " : operators[op] + " ") + bounds;
    }
  }
  return hint + (rule.multiple ? " · 可多选" : "") + (rule.allowBlank ? "" : " · 必填") + (rule.warningOnly ? " · 仅警告" : "");
}

export function describeValidationRule(
  rule: DataValidationRule,
  system?: DateSystem,
): { title: string; summary: string; modeLabel: string; rangeText: string } {
  const k = rule.kind;
  const rangeText = rangeRef(rule.range);
  const modeLabel = rule.warningOnly ? "仅警告" : "拒绝输入";
  let title: string;
  let summary: string;
  switch (k.type) {
    case "list": {
      title = rule.multiple ? "下拉选项（多选）" : "下拉选项";
      const preview = k.value.slice(0, 4).join("、");
      summary = k.value.length > 4 ? `${preview} 等 ${k.value.length} 项` : preview;
      break;
    }
    case "listRange":
      title = rule.multiple ? "下拉选项（引用区域 · 多选）" : "下拉选项（引用区域）";
      summary = `引用 ${k.value.replace(/^=/, "")}`;
      break;
    case "unique":
      title = "拒绝重复项";
      summary = "区域内不允许录入重复值";
      break;
    case "customFormula":
      title = "自定义公式";
      summary = k.value;
      break;
    default: {
      const { first, second } = fieldsFor(rule, system);
      const op = k.value.operator ?? "between";
      title = names[k.type];
      summary = twoBounds(op)
        ? `${operators[op]} ${first || "0"} ～ ${second || "不限"}`
        : `${operators[op]} ${first}`;
      break;
    }
  }
  if (!rule.allowBlank) summary += " · 必填";
  return { title, summary, modeLabel, rangeText };
}

export function rulesAt(rules: readonly DataValidationRule[], row: number, column: number) {
  return rules.filter((r) => inRange(row, column, r.range));
}

export function isDateTarget(rules: readonly DataValidationRule[], row: number, column: number, cell?: CellModel) {
  return rules.some((r) => r.kind.type === "date" && inRange(row, column, r.range))
    || (dateFormat(cell?.style?.numberFormat) && !rules.some((r) => listType(r.kind) && inRange(row, column, r.range)));
}

// A clock-only cell and a duration are distinct. Only the latter accepts 24+ hours.
function clockValue(raw: string, elapsed: boolean) {
  const parts = /^(\d{1,8}):(\d{2})(?::(\d{2}))?\s*(am|pm)?$/i.exec(raw);
  if (!parts) return;
  let hours = Number(parts[1]);
  const minutes = Number(parts[2]), seconds = Number(parts[3] ?? 0);
  if (minutes > 59 || seconds > 59 || (!elapsed && hours > 23)) return;
  if (parts[4]) {
    if (hours < 1 || hours > 12) return;
    hours = hours % 12 + (parts[4].toLowerCase() === "pm" ? 12 : 0);
  }
  const value = (hours * 3600 + minutes * 60 + seconds) / 86400;
  return value < 2958466 ? value : undefined;
}

export function parseTimeInput(text: string, code: string, system?: DateSystem) {
  if (!code.includes("d")) return clockValue(text.trim(),code === "[h]:mm:ss");
  const match = /^(\S+?)(?:[T\s]+(.+))?$/.exec(text.trim());
  if (!match) return;
  const day = dateSerial(match[1],system), time = match[2] ? clockValue(match[2],false) : 0;
  if (day != null && time != null) return day + time;
}

export function temporalInput(text: string, rules: readonly DataValidationRule[], row: number, column: number,
  cell?: CellModel, system?: DateSystem): number | undefined {
  const code = cell?.style?.numberFormat?.toLowerCase();
  if (code?.includes(":") && temporalFormat(code) &&
      !rules.some(r => listType(r.kind) && inRange(row,column,r.range))) {
    return parseTimeInput(text,code,system);
  }
  if (isDateTarget(rules,row,column,cell)) {
    if (text.includes(":") && dateFormat(code) && !rules.some(r=>r.kind.type==="date" && inRange(row,column,r.range))) {
      return parseTimeInput(text,"yyyy-mm-dd hh:mm:ss",system);
    }
    return dateSerial(text,system);
  }
}

// Only offer a formatted editing string if submitting it again is lossless.
export function temporalEditText(value:number, format?:string|null, system?:DateSystem) {
  const code = format?.toLowerCase();
  if (!code || !temporalFormat(code) || !Number.isFinite(value) || value < 0) return;
  if (dateFormat(code)) {
    const serial = value + dateOffset(system);
    if (Number.isInteger(value) && serial>0 && serial<=2958465 && serial!==60) return dayText(serial);
    return;
  }
  const editCode = code.includes("d") ? "yyyy-mm-dd hh:mm:ss" : code === "[h]:mm:ss" ? code : "hh:mm:ss";
  const text = formatDisplayValue(value,editCode,system);
  if (parseTimeInput(text,code,system) === value) return text;
}

export function datePaste(
  source: SpreadsheetClipboardProjection,
  area: GridRange,
  rules: readonly DataValidationRule[],
  findCell: (row: number, column: number) => CellModel | undefined,
  system?: DateSystem,
) {
  const cells = source.cells.map((cell) => {
    if (cell.formula || typeof cell.value !== "string") return cell;
    const row = area.startRow + cell.rowOffset, column = area.startColumn + cell.columnOffset;
    const existing = findCell(row, column);
    const serial = temporalInput(cell.value, rules, row, column, existing, system);
    if (serial == null) return cell;
    const code = existing?.style?.numberFormat;
    return { ...cell, value: serial, style: { ...(cell.style ?? existing?.style ?? EMPTY_CELL_STYLE),
      numberFormat: temporalFormat(code) ? code! : DATE_FORMAT } };
  });
  return { ...source, cells };
}
