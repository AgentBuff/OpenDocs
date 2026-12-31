import type {
  CellModel,
  CellStyle,
  ConditionalFormatRule,
  DataValidationRule,
  GridRange,
} from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import type { SemanticCommandInput } from "@open-office/sdk";
import {
  cellRef,
  clearCellCommand,
  clearRangeCommand,
  columnToLetters,
  projectClipboardRange,
  pasteRangeCommand,
  formatRangeCommand,
  mergeCellsCommand,
  setCellCommand,
  setCellFormulaCommand,
  upsertDataValidationCommand,
} from "@open-office/spreadsheet-ui";

export interface SelectionStats {
  count: number;
  numericCount: number;
  sum: number;
  average: number;
  min: number;
  max: number;
}

export function resolveCellScalar(
  cell: CellModel | undefined,
  computed?: SpreadsheetCalculatedValue,
): unknown {
  if (cell?.formula && computed) {
    if (computed.type === "blank" || computed.type === "error") return null;
    return computed.value;
  }
  return cell?.value ?? null;
}

export function computeSelectionStats(
  cellsByKey: ReadonlyMap<string, CellModel>,
  valuesByKey: ReadonlyMap<string, SpreadsheetCalculatedValue>,
  selection: GridRange | readonly GridRange[] | null,
  readable?: (row: number, column: number) => boolean,
  missingFormula?: (row: number, column: number) => void,
): SelectionStats {
  if (!selection) {
    return { count: 0, numericCount: 0, sum: 0, average: 0, min: 0, max: 0 };
  }
  const areas = "startRow" in selection ? [selection] : selection;
  const size = areas.reduce((n, r) => n + (r.endRow - r.startRow + 1) * (r.endColumn - r.startColumn + 1), 0);
  const seen = areas.length > 1 && size <= 5000 ? new Set<string>() : undefined;
  let count = 0;
  let numericCount = 0;
  let sum = 0;
  let min = Infinity;
  let max = -Infinity;

  const inspect = (row: number, column: number) => {
    const key = `${row}:${column}`;
    if (seen?.has(key) || (readable && !readable(row, column))) return;
    seen?.add(key);
    const calculated = valuesByKey.get(key);
    if (!calculated && missingFormula && cellsByKey.get(key)?.formula) {
      missingFormula(row, column);
      return;
    }
    // An array spill can be a calculated value without a stored formula.
    const raw = calculated ? calculated.type === "blank" || calculated.type === "error" ? null : calculated.value
      : cellsByKey.get(key)?.value;
    if (raw === null || raw === undefined || raw === "") return;
    count += 1;
    if (typeof raw === "number" && Number.isFinite(raw)) {
      numericCount += 1;
      sum += raw;
      if (raw < min) min = raw;
      if (raw > max) max = raw;
    }
  };

  if (size <= 5000) {
    for (const area of areas) {
      for (let r = area.startRow; r <= area.endRow; r++) {
        for (let c = area.startColumn; c <= area.endColumn; c++) inspect(r, c);
      }
    }
  } else {
    // Visit each sparse coordinate at most once, including virtual results.
    for (const { row, column } of cellsByKey.values()) {
      if (areas.some(a => pointInRange(a, row, column))) inspect(row, column);
    }
    for (const key of valuesByKey.keys()) {
      if (cellsByKey.has(key)) continue;
      const [row, column] = key.split(":").map(Number);
      if (areas.some(a => pointInRange(a, row, column))) inspect(row, column);
    }
  }

  return {
    count,
    numericCount,
    sum,
    average: numericCount > 0 ? sum / numericCount : 0,
    min: numericCount > 0 ? min : 0,
    max: numericCount > 0 ? max : 0,
  };
}

function rangesIntersect(a: GridRange, b: GridRange): boolean {
  return !(a.endRow < b.startRow || a.startRow > b.endRow || a.endColumn < b.startColumn || a.startColumn > b.endColumn);
}

function sameRange(a: GridRange, b: GridRange): boolean {
  return a.startRow === b.startRow && a.endRow === b.endRow
    && a.startColumn === b.startColumn && a.endColumn === b.endColumn;
}

function pointInRange(r: GridRange, row: number, column: number): boolean {
  return r.startRow <= row && row <= r.endRow && r.startColumn <= column && column <= r.endColumn;
}

function isPopulatedCell(cell: CellModel): boolean {
  return (cell.value !== null && cell.value !== undefined && cell.value !== "")
    || Boolean(cell.formula)
    || Object.keys(cell.attrs).length > 0;
}

/**
 * Resolves the target range for Duplicates operations (`高亮重复项`, `删除重复项`,
 * `拒绝录入重复项`). Multi-cell selections are returned verbatim; a single cell
 * inside an active AutoFilter or contiguous data table auto-expands just like
 * `sortScope`.
 */
export function resolveDuplicatesScope(
  selection: GridRange,
  cells: readonly CellModel[] | ReadonlyMap<string, CellModel>,
  autoFilterRange?: GridRange | null,
): GridRange {
  const isSingleCell = selection.startRow === selection.endRow && selection.startColumn === selection.endColumn;
  if (!isSingleCell) return selection;

  const anchorRow = selection.startRow;
  const anchorCol = selection.startColumn;
  if (autoFilterRange && pointInRange(autoFilterRange, anchorRow, anchorCol)) {
    return autoFilterRange;
  }

  const allCells: readonly CellModel[] = Array.isArray(cells)
    ? cells
    : [...(cells as ReadonlyMap<string, CellModel>).values()];
  let points = allCells
    .filter(isPopulatedCell)
    .map((c) => ({ row: c.row, column: c.column }));
  if (!points.some((p) => p.row === anchorRow && p.column === anchorCol)) {
    return selection;
  }

  for (let pass = 0; pass < 32; pass += 1) {
    const rows = new Set<number>();
    const cols = new Set<number>();
    for (const p of points) {
      rows.add(p.row);
      cols.add(p.column);
    }
    let startRow = anchorRow;
    let endRow = anchorRow;
    let startColumn = anchorCol;
    let endColumn = anchorCol;
    while (rows.has(startRow - 1)) startRow -= 1;
    while (rows.has(endRow + 1)) endRow += 1;
    while (cols.has(startColumn - 1)) startColumn -= 1;
    while (cols.has(endColumn + 1)) endColumn += 1;
    const area: GridRange = { startRow, endRow, startColumn, endColumn };
    const next = points.filter((p) => pointInRange(area, p.row, p.column));
    if (next.length === points.length) return area;
    points = next;
  }
  return selection;
}

const DUPLICATE_HIGHLIGHT_STYLE: CellStyle = {
  numberFormat: null,
  font: { family: null, size: null, bold: true, italic: false, strikethrough: false, underline: false, color: "#cf1322" },
  fill: { foreground: null, background: "#fff1f0" },
  alignment: null,
  borders: null,
};

function isDuplicateHighlightRule(rule: ConditionalFormatRule): boolean {
  if (rule.id.startsWith("cf-dup-")) return true;
  if (rule.predicate.type !== "formula") return false;
  return /^=\s*COUNTIF\s*\([^)]+\)\s*>\s*1\s*$/i.test(rule.predicate.value.trim());
}

/**
 * Builds a conditional format rule (`cf-dup-<ts>`) using `=COUNTIF($A$1:$B$10,A1)>1`
 * with warm red highlight styling. Reuses an existing `cf-dup-*` id on the exact
 * same range to avoid duplicate stacked rules.
 */
export function buildHighlightDuplicatesRule(
  _sheetId: string,
  range: GridRange,
  existingRules: readonly ConditionalFormatRule[],
  now = Date.now(),
  source: "conditional" | "data" = "data",
): ConditionalFormatRule {
  const existing = existingRules.find((rule) => isDuplicateHighlightRule(rule) && sameRange(rule.range, range));
  const usedIds = new Set(existingRules.map((r) => r.id));
  let id = existing?.id ?? `cf-dup-${now}`;
  if (!existing) {
    let suffix = 1;
    while (usedIds.has(id)) {
      id = `cf-dup-${now}-${suffix++}`;
    }
  }
  const topLeft = cellRef(range.startRow, range.startColumn);
  const absRange = `$${columnToLetters(range.startColumn)}$${range.startRow + 1}:$${columnToLetters(range.endColumn)}$${range.endRow + 1}`;
  return {
    id,
    range,
    predicate: { type: "formula", value: `=COUNTIF(${absRange},${topLeft})>1` },
    style: source === "data" ? DUPLICATE_HIGHLIGHT_STYLE : {
      ...DUPLICATE_HIGHLIGHT_STYLE,
      font: { ...DUPLICATE_HIGHLIGHT_STYLE.font!, color: "#d25f00" },
      fill: { foreground: null, background: "#fff7e8" },
    },
  };
}

/**
 * Finds duplicate-highlight conditional format rule IDs (`cf-dup-*` or
 * `=COUNTIF(...)>1`) intersecting `selection`, or all such rules on the sheet
 * when none intersect `selection`.
 */
export function findDuplicateHighlightRuleIds(
  rules: readonly ConditionalFormatRule[],
  selection: GridRange | readonly GridRange[],
): string[] {
  const dupRules = rules.filter(isDuplicateHighlightRule);
  if (!dupRules.length) return [];
  const areas = "startRow" in selection ? [selection] : selection;
  const intersecting = dupRules.filter((rule) => areas.some(area => rangesIntersect(rule.range, area)));
  return (areas.length !== 1 || intersecting.length ? intersecting : dupRules).map((rule) => rule.id);
}

function isRejectDuplicatesRule(rule: DataValidationRule): boolean {
  return rule.kind.type === "unique" || rule.id.startsWith("dv-unique-");
}

/**
 * Builds a blocking `unique` DataValidationRule (`dv-unique-<ts>`) to reject
 * duplicate entries in `range`. Emits the unit variant `{ type: "unique" }`
 * with no `.value` property.
 */
export function buildRejectDuplicatesRule(
  range: GridRange,
  existingRules: readonly DataValidationRule[],
  now = Date.now(),
): DataValidationRule {
  const existing = existingRules.find((rule) => isRejectDuplicatesRule(rule) && sameRange(rule.range, range));
  const usedIds = new Set(existingRules.map((r) => r.id));
  let id = existing?.id ?? `dv-unique-${now}`;
  if (!existing) {
    let suffix = 1;
    while (usedIds.has(id)) {
      id = `dv-unique-${now}-${suffix++}`;
    }
  }
  return {
    id,
    range,
    kind: { type: "unique" },
    allowBlank: true,
    warningOnly: false,
    errorMessage: "该区域不允许录入重复项",
  };
}

/**
 * Finds reject-duplicates validation rule IDs (`kind.type === "unique"` or
 * `dv-unique-*`) intersecting `selection`, or all such rules on the sheet when
 * none intersect `selection`.
 */
export function findRejectDuplicatesRuleIds(
  rules: readonly DataValidationRule[],
  selection: GridRange | readonly GridRange[],
): string[] {
  const uniqueRules = rules.filter(isRejectDuplicatesRule);
  if (!uniqueRules.length) return [];
  const areas = "startRow" in selection ? [selection] : selection;
  const intersecting = uniqueRules.filter((rule) => areas.some(area => rangesIntersect(rule.range, area)));
  return (areas.length !== 1 || intersecting.length ? intersecting : uniqueRules).map((rule) => rule.id);
}

/** Group by computed keys. Use the original row numbers for both the
 * confirmation and the movement plan, even when keeping the last occurrence. */
export function buildRemoveDuplicatesCommands(
  sheetId: string,
  cellsByKey: ReadonlyMap<string, CellModel>,
  valuesByKey: ReadonlyMap<string, SpreadsheetCalculatedValue>,
  range: GridRange,
  keyColumns: readonly number[],
  hasHeader: boolean,
  options = { keepLast: false, ignoreCase: false, trim: true },
) {
  const startRow = hasHeader ? range.startRow + 1 : range.startRow;
  const groups = new Map<string,number[]>();
  const commands: SemanticCommandInput[] = [];
  const duplicates: { kept: number; removed: number }[] = [];
  const width = range.endColumn - range.startColumn + 1;
  if (width * (range.endRow-startRow+1)>100_000) throw Error("一次最多处理 100,000 格，请缩小选区。");
  for (const [key,value] of valuesByKey) {
    const [row,col] = key.split(":").map(Number);
    if (row<startRow || row>range.endRow || col<range.startColumn || col>range.endColumn) continue;
    const source = cellsByKey.get(key);
    if (!source?.formula && source?.value == null && value.type !== "blank") throw Error("选区内有公式展开结果，无法移动。");
  }
  if (keyColumns.length) for (let row=startRow; row<=range.endRow; row++) {
    const parts = keyColumns.map(column=>{
      const key=row+":"+column;
      const cell=cellsByKey.get(key), result=valuesByKey.get(key);
      if (cell?.formula && (!result || result.type==="error")) throw Error("第 "+(row+1)+" 行公式结果不可用，请先核对公式。");
      const text=String(resolveCellScalar(cell,result) ?? "");
      const normalized=options.trim ? text.trim() : text;
      return options.ignoreCase ? normalized.toLowerCase() : normalized;
    });
    if (parts.every(part=>!part)) continue;
    const key=JSON.stringify(parts);
    const group=groups.get(key);
    if (group) group.push(row);
    else groups.set(key,[row]);
  }
  for (const rows of groups.values()) {
    if (rows.length<2) continue;
    const kept=options.keepLast ? rows[rows.length-1] : rows[0];
    for (const removed of rows) if (removed!==kept) duplicates.push({kept,removed});
  }
  duplicates.sort((a,b)=>a.removed-b.removed);
  const removedCount=duplicates.length;
  if (!removedCount) return {commands,removedCount,duplicates};

  // Contiguous source runs have the same translation offset. The canonical
  // paste command moves relative references, formatting and links together.
  let target=duplicates[0].removed;
  for (let index=0; index<removedCount; index++) {
    const from=duplicates[index].removed+1;
    const to=(duplicates[index+1]?.removed ?? range.endRow+1)-1;
    if (from>to) continue;
    const projection=projectClipboardRange({...range,startRow:from,endRow:to},
      (r,c)=>cellsByKey.get(r+":"+c) ?? null);
    commands.push(pasteRangeCommand(sheetId,target,range.startColumn,projection));
    target+=projection.rowCount;
  }
  commands.push(clearRangeCommand(sheetId,{...range,startRow:target},"all"));
  return {commands,removedCount,duplicates};
}

/** 合并相同单元格：将选区每列中连续相同非空值纵向合并。 */
export function buildMergeIdenticalCommands(
  sheetId: string,
  cellsByKey: ReadonlyMap<string, CellModel>,
  valuesByKey: ReadonlyMap<string, SpreadsheetCalculatedValue>,
  range: GridRange,
  existingMerges: readonly GridRange[],
): SemanticCommandInput[] {
  const overlapsExisting = (candidate: GridRange) => existingMerges.some((m) =>
    !(candidate.endRow < m.startRow || candidate.startRow > m.endRow
      || candidate.endColumn < m.startColumn || candidate.startColumn > m.endColumn));

  const commands: SemanticCommandInput[] = [];
  // Full-column and full-sheet selections can span billions of empty coordinates.
  // Only stored cells can participate in a merge. A missing row breaks a run.
  const cells = Array.from(cellsByKey.values())
    .filter(cell => pointInRange(range, cell.row, cell.column))
    .sort((a, b) => a.column - b.column || a.row - b.row);
  let run: GridRange | undefined;
  let value: string | undefined;
  const flush = () => {
    if (run && run.endRow > run.startRow && !overlapsExisting(run)) {
      commands.push(mergeCellsCommand(sheetId, run));
    }
  };
  for (const cell of cells) {
    const { row, column } = cell;
    const raw = resolveCellScalar(cell, valuesByKey.get(`${row}:${column}`));
    if (raw == null || raw === "") continue;
    const text = String(raw);
    if (run && column === run.startColumn && row === run.endRow + 1 && text === value) {
      run.endRow = row;
    } else {
      flush();
      run = { startRow: row, endRow: row, startColumn: column, endColumn: column };
      value = text;
    }
  }
  flush();
  return commands;
}

/** 转置粘贴：行列互换写入目标区域。 */
export function buildTransposeCommands(
  sheetId: string,
  cellsByKey: ReadonlyMap<string, CellModel>,
  valuesByKey: ReadonlyMap<string, SpreadsheetCalculatedValue>,
  sourceRange: GridRange,
  destRow: number,
  destColumn: number,
): SemanticCommandInput[] {
  const commands: SemanticCommandInput[] = [];
  const rows = sourceRange.endRow - sourceRange.startRow + 1;
  const cols = sourceRange.endColumn - sourceRange.startColumn + 1;
  for (let r = 0; r < rows; r += 1) {
    for (let c = 0; c < cols; c += 1) {
      const val = resolveCellScalar(
        cellsByKey.get(`${sourceRange.startRow + r}:${sourceRange.startColumn + c}`),
        valuesByKey.get(`${sourceRange.startRow + r}:${sourceRange.startColumn + c}`),
      );
      const targetRow = destRow + c;
      const targetCol = destColumn + r;
      if (val === null || val === undefined || val === "") {
        commands.push(clearCellCommand(sheetId, targetRow, targetCol));
      } else {
        commands.push(setCellCommand(sheetId, targetRow, targetCol, val));
      }
    }
  }
  return commands;
}

/** 批量文本与空值清洗。 */
export function buildCleanRangeCommands(
  sheetId: string,
  cellsByKey: ReadonlyMap<string, CellModel>,
  range: GridRange,
  mode: "trim" | "upper" | "lower" | "fillZero",
): SemanticCommandInput[] {
  const commands: SemanticCommandInput[] = [];
  for (let r = range.startRow; r <= range.endRow; r += 1) {
    for (let c = range.startColumn; c <= range.endColumn; c += 1) {
      const cell = cellsByKey.get(`${r}:${c}`);
      if (cell?.formula) continue;
      if (mode === "fillZero") {
        if (!cell || cell.value === null || cell.value === undefined || cell.value === "") {
          commands.push(setCellCommand(sheetId, r, c, 0));
        }
        continue;
      }
      if (typeof cell?.value !== "string") continue;
      const next = mode === "trim"
        ? cell.value.trim().replace(/\s+/g, " ")
        : mode === "upper"
          ? cell.value.toUpperCase()
          : cell.value.toLowerCase();
      if (next !== cell.value) {
        commands.push(setCellCommand(sheetId, r, c, next));
      }
    }
  }
  return commands;
}

/** 在选区插入或切换复选框单元格（规范 attrs.widget = "checkbox" + boolean 值）。 */
export function buildToggleCheckboxCommands(
  sheetId: string,
  cellsByKey: ReadonlyMap<string, CellModel>,
  range: GridRange,
): SemanticCommandInput[] {
  const commands: SemanticCommandInput[] = [];
  for (let r = range.startRow; r <= range.endRow; r += 1) {
    for (let c = range.startColumn; c <= range.endColumn; c += 1) {
      const existing = cellsByKey.get(`${r}:${c}`);
      const isChecked = existing?.value === true;
      commands.push({
        typeId: "spreadsheet.setCell",
        payload: {
          type: "setCell",
          sheetId,
          row: r,
          column: c,
          value: existing?.attrs?.widget === "checkbox" ? !isChecked : isChecked,
          formula: null,
          attrs: { ...(existing?.attrs ?? {}), widget: "checkbox" },
        },
      });
    }
  }
  return commands;
}

export interface SpreadsheetTemplateDescriptor {
  id: "sales" | "project" | "budget" | "attendance";
  title: string;
  subtitle: string;
}

export const SPREADSHEET_TEMPLATES: readonly SpreadsheetTemplateDescriptor[] = [
  { id: "sales", title: "销售业绩统计表", subtitle: "含地区/品类、SUM/AVERAGE/SUMIFS 公式与格式化" },
  { id: "project", title: "项目进度跟踪表", subtitle: "含负责人、状态下拉菜单、复选框与完成率" },
  { id: "budget", title: "个人收支记账表", subtitle: "含分类支出、货币格式与收支结余汇总" },
  { id: "attendance", title: "团队排班与任务表", subtitle: "含复选框打卡与 COUNTIF 统计" },
];

const HEADER_STYLE: CellStyle = {
  numberFormat: null,
  font: { family: null, size: 11, bold: true, italic: false, strikethrough: false, underline: false, color: "#ffffff" },
  fill: { foreground: null, background: "#3b5bdb" },
  alignment: { horizontal: "center", vertical: "middle", wrap: false },
  borders: {
    top: { style: "thin", color: "#3b5bdb" },
    bottom: { style: "medium", color: "#364fc7" },
    left: { style: "thin", color: "#4c6ef5" },
    right: { style: "thin", color: "#4c6ef5" },
  },
};

const TOTAL_STYLE: CellStyle = {
  numberFormat: null,
  font: { family: null, size: 11, bold: true, italic: false, strikethrough: false, underline: false, color: "#1d2129" },
  fill: { foreground: null, background: "#eef2ff" },
  alignment: null,
  borders: {
    top: { style: "medium", color: "#3b5bdb" },
    bottom: { style: "double", color: "#3b5bdb" },
    left: null,
    right: null,
  },
};

export function buildSpreadsheetTemplateCommands(
  sheetId: string,
  templateId: SpreadsheetTemplateDescriptor["id"],
): SemanticCommandInput[] {
  const cmds: SemanticCommandInput[] = [];
  const putRow = (row: number, values: ReadonlyArray<unknown>) => {
    values.forEach((v, col) => {
      if (typeof v === "string" && v.startsWith("=")) {
        cmds.push(setCellFormulaCommand(sheetId, row, col, v));
      } else if (v && typeof v === "object" && "__checkbox" in (v as Record<string, unknown>)) {
        cmds.push({
          typeId: "spreadsheet.setCell",
          payload: {
            type: "setCell",
            sheetId,
            row,
            column: col,
            value: Boolean((v as { __checkbox: boolean }).__checkbox),
            formula: null,
            attrs: { widget: "checkbox" },
          },
        });
      } else {
        cmds.push(setCellCommand(sheetId, row, col, v));
      }
    });
  };

  if (templateId === "sales") {
    putRow(0, ["区域", "品类", "负责人", "Q1 销售额", "Q2 销售额", "半年合计", "环比增长"]);
    putRow(1, ["华东", "云办公", "林晓", 128000, 156000, "=SUM(D2:E2)", "=(E2-D2)/D2"]);
    putRow(2, ["华东", "协作套件", "陈默", 94000, 112000, "=SUM(D3:E3)", "=(E3-D3)/D3"]);
    putRow(3, ["华北", "云办公", "周宁", 115000, 134000, "=SUM(D4:E4)", "=(E4-D4)/D4"]);
    putRow(4, ["华南", "数据分析", "苏晴", 86000, 118000, "=SUM(D5:E5)", "=(E5-D5)/D5"]);
    putRow(5, ["华北", "数据分析", "许航", 72000, 89000, "=SUM(D6:E6)", "=(E6-D6)/D6"]);
    putRow(6, ["总计", "", "", "=SUM(D2:D6)", "=SUM(E2:E6)", "=SUM(F2:F6)", "=(E7-D7)/D7"]);
    putRow(7, ["华东汇总", "", "", "=SUMIFS(D2:D6,A2:A6,\"华东\")", "=SUMIFS(E2:E6,A2:A6,\"华东\")", "=SUMIFS(F2:F6,A2:A6,\"华东\")", ""]);
    putRow(8, ["平均销售额", "", "", "=AVERAGE(D2:D6)", "=AVERAGE(E2:E6)", "=AVERAGE(F2:F6)", ""]);
    cmds.push(
      formatRangeCommand(sheetId, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 6 }, HEADER_STYLE),
      formatRangeCommand(sheetId, { startRow: 6, endRow: 8, startColumn: 0, endColumn: 6 }, TOTAL_STYLE, ["fillBackground", "fontColor", "fontBold", "borders"]),
      formatRangeCommand(sheetId, { startRow: 1, endRow: 8, startColumn: 3, endColumn: 5 }, { numberFormat: "¥#,##0", font: null, fill: null, alignment: null, borders: null }, ["numberFormat"]),
      formatRangeCommand(sheetId, { startRow: 1, endRow: 6, startColumn: 6, endColumn: 6 }, { numberFormat: "0.00%", font: null, fill: null, alignment: null, borders: null }, ["numberFormat"]),
    );
  } else if (templateId === "project") {
    putRow(0, ["任务名称", "负责人", "优先级", "状态", "完成确认", "工时(h)"]);
    putRow(1, ["在线表格公式引擎扩容", "张伟", "高", "已完成", { __checkbox: true }, 16]);
    putRow(2, ["数据透视表与图表模块", "李敏", "高", "进行中", { __checkbox: false }, 24]);
    putRow(3, ["条件格式色阶与数据条", "王浩", "中", "进行中", { __checkbox: false }, 12]);
    putRow(4, ["CSV / HTML 多格式导出", "赵雪", "中", "已完成", { __checkbox: true }, 8]);
    putRow(5, ["汇总", "=COUNTA(A2:A5)", "", "=COUNTIF(D2:D5,\"已完成\")", "=COUNTIF(E2:E5,TRUE)", "=SUM(F2:F5)"]);
    putRow(6, ["确认完成率", "=IF(B6=0,0,E6/B6)"]);
    cmds.push(
      formatRangeCommand(sheetId, { startRow: 6, endRow: 6, startColumn: 1, endColumn: 1 }, { numberFormat: "0.00%", font: null, fill: null, alignment: null, borders: null }, ["numberFormat"]),
      formatRangeCommand(sheetId, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 5 }, HEADER_STYLE),
      formatRangeCommand(sheetId, { startRow: 5, endRow: 6, startColumn: 0, endColumn: 5 }, TOTAL_STYLE, ["fillBackground", "fontColor", "fontBold", "borders"]),
      upsertDataValidationCommand(sheetId, {
        id: `dv-status-${Date.now()}`,
        range: { startRow: 1, endRow: 4, startColumn: 3, endColumn: 3 },
        kind: { type: "list", value: ["未开始", "进行中", "已完成", "已延期"] },
        allowBlank: true,
        errorMessage: "请从下拉状态列表中选择",
      }),
    );
  } else if (templateId === "budget") {
    putRow(0, ["日期", "分类", "明细说明", "类型", "金额"]);
    putRow(1, ["2026-12-01", "薪资", "12月工资入账", "收入", 18000]);
    putRow(2, ["2026-12-03", "餐饮", "团队聚餐", "支出", 680]);
    putRow(3, ["2026-12-05", "住房", "本月房租物业", "支出", 4200]);
    putRow(4, ["2026-12-08", "数码", "机械键盘", "支出", 599]);
    putRow(5, ["2026-12-10", "副业", "技术咨询收入", "收入", 3200]);
    putRow(6, ["总收入", "", "", "", "=SUMIF(D2:D6,\"收入\",E2:E6)"]);
    putRow(7, ["总支出", "", "", "", "=SUMIF(D2:D6,\"支出\",E2:E6)"]);
    putRow(8, ["本月结余", "", "", "", "=E7-E8"]);
    cmds.push(
      formatRangeCommand(sheetId, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 4 }, HEADER_STYLE),
      formatRangeCommand(sheetId, { startRow: 6, endRow: 8, startColumn: 0, endColumn: 4 }, TOTAL_STYLE, ["fillBackground", "fontColor", "fontBold", "borders"]),
      formatRangeCommand(sheetId, { startRow: 1, endRow: 8, startColumn: 4, endColumn: 4 }, { numberFormat: "¥#,##0.00", font: null, fill: null, alignment: null, borders: null }, ["numberFormat"]),
    );
  } else {
    putRow(0, ["成员", "周一", "周二", "周三", "周四", "周五", "出勤天数"]);
    putRow(1, ["林晓", { __checkbox: true }, { __checkbox: true }, { __checkbox: true }, { __checkbox: true }, { __checkbox: true }, "=COUNTIF(B2:F2,TRUE)"]);
    putRow(2, ["陈默", { __checkbox: true }, { __checkbox: true }, { __checkbox: false }, { __checkbox: true }, { __checkbox: true }, "=COUNTIF(B3:F3,TRUE)"]);
    putRow(3, ["周宁", { __checkbox: true }, { __checkbox: false }, { __checkbox: true }, { __checkbox: true }, { __checkbox: true }, "=COUNTIF(B4:F4,TRUE)"]);
    putRow(4, ["日出勤人数", "=COUNTIF(B2:B4,TRUE)", "=COUNTIF(C2:C4,TRUE)", "=COUNTIF(D2:D4,TRUE)", "=COUNTIF(E2:E4,TRUE)", "=COUNTIF(F2:F4,TRUE)", "=SUM(G2:G4)"]);
    cmds.push(
      formatRangeCommand(sheetId, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 6 }, HEADER_STYLE),
      formatRangeCommand(sheetId, { startRow: 4, endRow: 4, startColumn: 0, endColumn: 6 }, TOTAL_STYLE, ["fillBackground", "fontColor", "fontBold", "borders"]),
    );
  }

  return cmds;
}
