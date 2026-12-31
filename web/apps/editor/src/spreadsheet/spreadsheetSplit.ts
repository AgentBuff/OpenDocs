import type { CellModel, GridRange, SheetModel } from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import type { SemanticCommandInput } from "@open-office/sdk";
import { cellRef, parseCellRef, pasteRangeCommand, setColumnDimensionsCommand, setRowDimensionsCommand } from "@open-office/spreadsheet-ui";
import { MAX_COLUMNS, MAX_ROWS } from "./sheetDimensions.js";

export const delimiters = {
  comma: ["逗号", ",", "，"], tab: ["制表符", "\t"], semicolon: ["分号", ";", "；"],
  pipe: ["竖线", "|", "｜"], line: ["换行", "\r\n", "\n", "\r"], space: ["空格", " ", "　"],
  enumeration: ["顿号", "、"], colon: ["冒号", ":", "："], dash: ["连字符", "-"], slash: ["斜线", "/"],
} as const;
export type Separator = keyof typeof delimiters;
export const choices = Object.keys(delimiters) as Separator[];
export type SplitOptions = {
  mode: "auto" | "manual" | "fixed";
  selected: Separator[];
  custom: string;
  breaks: string;
  combine: boolean;
  trim: boolean;
  quotes: boolean;
};
export const initialSplit: SplitOptions = {
  mode: "auto", selected: ["comma"], custom: "", breaks: "", combine: false, trim: true, quotes: true,
};
export type Format = "auto" | "text" | "skip";
type Source = { row: number; text: string; formula: boolean };
export type RecordParts = Source & { parts: string[] };

export function sourceRows(sheet: SheetModel, range: GridRange, computed: ReadonlyMap<string, SpreadsheetCalculatedValue>) {
  const rows: Source[] = [];
  for (const cell of sheet.cells) {
    const { row, column, formula } = cell;
    if (column !== range.startColumn || row < range.startRow || row > range.endRow) continue;
    const result = computed.get(row + ":" + column);
    const text = formula ? (result?.type === "text" ? result.value : null) : cell.value;
    if (typeof text === "string" && text.length) rows.push({ row, text, formula: !!formula });
  }
  return rows.sort((a,b) => a.row - b.row);
}

function separators(keys: Separator[], custom: string) {
  const tokens = keys.flatMap(key => delimiters[key].slice(1) as string[]);
  if (custom) tokens.push(custom);
  return [...new Set(tokens)].sort((a,b) => b.length - a.length);
}

// Match literal strings, including multi-character delimiters. Only a quote at
// the start of a field can open a quoted field. Two internal quotes encode one.
export function splitFields(text: string, tokens: string[], options: SplitOptions): string[] {
  const fields: string[] = [];
  let value = "", quoted = false, previous = false;
  const push = () => {
    if (fields.length >= MAX_COLUMNS) throw Error("拆分结果超过工作表列数上限。");
    fields.push(options.trim ? value.trim() : value);
    value = "";
  };
  for (let i = 0; i < text.length;) {
    if (options.quotes && text[i] === '"') {
      if (quoted) {
        if (text[i+1] === '"') { value += '"'; i += 2; continue; }
        quoted = false;
        i++;
        continue;
      }
      if (!value || (options.trim && !value.trim())) {
        quoted = true; previous = false; i++; continue;
      }
    }
    const token = !quoted && tokens.find(t => t && text.startsWith(t,i));
    if (token) {
      if (!previous || !options.combine) push();
      previous = true;
      i += token.length;
    } else {
      previous = false;
      value += text[i++];
    }
  }
  if (quoted) throw Error("双引号未闭合，请检查原文或关闭双引号识别。");
  push();
  return fields;
}

function detect(rows: Source[], options: SplitOptions) {
  // Prefer consistent field counts across rows. Spaces inside comma-separated
  // names, line breaks in quotes and hyphens in identifiers are weaker evidence.
  let best: Separator | undefined, score = 0;
  const sample = rows.slice(0,100);
  for (const key of choices) {
    const counts = new Map<number, number>();
    const tokens = separators([key], "");
    let matches = 0, common = 0;
    for (const {text} of sample) {
      if (!tokens.some(token => text.includes(token))) continue;
      let n: number;
      try { n = splitFields(text,tokens,options).length; } catch { continue; }
      if (n < 2) continue;
      matches++;
      counts.set(n, (counts.get(n) ?? 0) + 1);
      common = Math.max(common, counts.get(n)!);
    }
    const candidate = matches * 2 + common;
    if (candidate > score) { best = key; score = candidate; }
  }
  return best;
}

function fixedPositions(text: string) {
  const parts = text.trim().split(/[,，、\s]+/);
  const values = parts.map(Number);
  if (parts.length >= MAX_COLUMNS || parts.some((s,i) => !/^[1-9]\d*$/.test(s) ||
      !Number.isSafeInteger(values[i]) || (i > 0 && values[i] <= values[i-1]))) {
    throw Error("请按升序输入断开位置，例如 3,6。");
  }
  return values;
}

export function splitRecords(rows: Source[], options: SplitOptions) {
  const detected = options.mode === "auto" ? detect(rows,options) : undefined;
  const fixed = options.mode === "fixed" ? fixedPositions(options.breaks) : [];
  const tokens = detected ? separators([detected],"") : separators(options.selected,options.custom);
  if (options.mode === "manual" && !tokens.length) throw Error("请选择分隔符或输入自定义分隔符。");
  if (options.mode === "auto" && !detected) throw Error("未识别出分隔符，请手动指定分隔符或按位置拆分。");
  const records: RecordParts[] = [];
  let width = 0, total = 0;
  for (const row of rows) {
    let parts: string[];
    if (fixed.length) {
      const chars = Array.from(row.text);
      parts = [];
      let start = 0;
      for (const end of fixed) {
        if (end >= chars.length) break;
        parts.push(chars.slice(start,end).join(""));
        start = end;
      }
      parts.push(chars.slice(start).join(""));
      if (options.trim) parts = parts.map(s=>s.trim());
    } else {
      try { parts = splitFields(row.text,tokens,options); }
      catch (e) { throw Error("第 " + (row.row+1) + " 行" + (e as Error).message); }
    }
    if (parts.length < 2) continue;
    total += parts.length;
    if (total > 100_000) throw Error("一次最多拆分 100,000 格，请缩小选区。");
    width = Math.max(width,parts.length);
    records.push({...row,parts});
  }
  if (!records.length) throw Error("没有可拆分的行，请调整规则。");
  return { records, detected, width };
}

export function splitValue(text: string, format: Format) {
  if (!text) return null;
  if (format === "text") return text;
  // Avoid losing leading zeros, international phone prefixes and long identifiers.
  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(text) && text.replace(/[-.]/g,"").length <= 15) return Number(text);
  if (text === "TRUE" || text === "FALSE") return text === "TRUE";
  return text;
}

export type SplitAccess = {
  editable: (range: GridRange) => boolean;
  privateAt: (column: number) => boolean;
  canExpand: boolean;
  bounds: {rows: number; columns: number};
};
type Output = { index: number; column: number; value: unknown; attrs: CellModel["attrs"]; overwrite: boolean };
type OutputRow = { source: RecordParts; row: number; fields: Output[] };

export function planSplit(input: {
  sheet: SheetModel; range: GridRange; records: RecordParts[]; destination: string; formats: Format[];
  access: SplitAccess; computed: ReadonlyMap<string,SpreadsheetCalculatedValue>;
}) {
  const {sheet,range,records,formats,access,computed} = input;
  const dest = input.destination.trim();
  if (!/^\$?[a-z]{1,3}\$?[1-9]\d*$/i.test(dest)) throw Error("请输入当前工作表中的起始单元格，例如 C2。");
  const start = parseCellRef(dest.replaceAll("$",""));
  const cells = new Map(sheet.cells.map(c=>[c.row+":"+c.column,c]));
  const rows: OutputRow[] = [];
  const examples: string[] = [];
  const hidden = new Set(sheet.metadata.rowLayout?.filter(r=>r.hidden).map(r=>r.row));
  const merges = sheet.metadata.mergedRanges.filter(m=>m.endColumn>=start.column && m.endRow>=start.row);
  let endColumn = start.column, endRow = start.row, overwrites = 0;
  for (const source of records) {
    const row = start.row + source.row - range.startRow;
    const fields: Output[] = [];
    for (let index = 0; index < source.parts.length; index++) {
      if (formats[index] === "skip") continue;
      const column = start.column + fields.length;
      fields.push({ index, column, value: splitValue(source.parts[index],formats[index] ?? "auto"), attrs:{}, overwrite:false });
    }
    if (!fields.length) continue;
    const last = fields[fields.length-1].column;
    if (row >= MAX_ROWS || last >= MAX_COLUMNS) throw Error("分列结果超出工作表上限，请调整起始单元格。");
    if (!access.canExpand && (row >= access.bounds.rows || last >= access.bounds.columns)) throw Error("目标超出当前工作表边界，无法扩展。");
    if (hidden.has(row) || !access.editable({startRow:row,endRow:row,startColumn:start.column,endColumn:last})) {
      throw Error("目标包含只读、不可见或已筛掉的单元格，请调整输出位置。");
    }
    if (merges.some(m=>row>=m.startRow && row<=m.endRow && last>=m.startColumn)) throw Error("目标包含合并单元格，请另选位置。");
    for (const field of fields) {
      const {column} = field;
      if (access.privateAt(range.startColumn) && (!access.privateAt(column) || row !== source.row)) {
        throw Error("隐私数据只能在原行的隐私范围内拆分。");
      }
      const key = row+":"+column;
      const old = cells.get(key);
      if (computed.has(key) && computed.get(key)?.type!=="blank" && !old?.formula && old?.value == null) throw Error("目标包含公式展开结果，请另选位置。");
      if (old?.attrs.widget) throw Error("目标包含单元格控件，请另选位置。");
      field.attrs = old?.attrs ?? {};
      const replacingSource = row === source.row && column === range.startColumn;
      field.overwrite = !!old?.formula || (!replacingSource && old?.value != null && old.value !== field.value);
      if (field.overwrite) {
        overwrites++;
        if (examples.length < 4) examples.push(cellRef(row,column));
      }
    }
    endColumn = Math.max(endColumn,last);
    endRow = row;
    rows.push({ source, row, fields });
  }
  if (!rows.length) throw Error("请至少保留一列结果。");
  const extent = {startRow:rows[0].row, startColumn:start.column, endRow, endColumn};
  return {rows, extent, overwrites, examples};
}

export type SplitPlan = ReturnType<typeof planSplit>;

// Paste only the touched rectangles. Short and skipped rows must never clear
// neighbouring cells. The engine validates all runs as one atomic history step.
export function splitCommands(sheet: SheetModel, plan: SplitPlan) {
  const commands: SemanticCommandInput[] = [];
  const {rows,extent} = plan;
  if (sheet.metadata.rowCount != null && extent.endRow >= sheet.metadata.rowCount)
    commands.push(setRowDimensionsCommand(sheet.id,extent.endRow+1));
  if (sheet.metadata.columnCount != null && extent.endColumn >= sheet.metadata.columnCount)
    commands.push(setColumnDimensionsCommand(sheet.id,extent.endColumn+1));
  for (let i=0;i<rows.length;) {
    const first = rows[i], width = first.fields.length;
    let next = i+1;
    while (next < rows.length && rows[next].row === rows[next-1].row+1 && rows[next].fields.length === width) next++;
    const cells = rows.slice(i,next).flatMap(({fields},rowOffset) => fields.map(({value,attrs},columnOffset) =>
      ({rowOffset,columnOffset,value,attrs})));
    commands.push(pasteRangeCommand(sheet.id,first.row,extent.startColumn,
      {rowCount:next-i,columnCount:width,cells},"values"));
    i = next;
  }
  return commands;
}
