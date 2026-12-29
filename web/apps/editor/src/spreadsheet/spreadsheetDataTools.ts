import type { CellModel, CellStyle, GridRange } from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import type { SemanticCommandInput } from "@open-office/sdk";
import {
  clearCellCommand,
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
  range: GridRange | null,
): SelectionStats {
  if (!range) {
    return { count: 0, numericCount: 0, sum: 0, average: 0, min: 0, max: 0 };
  }
  const area = (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1);
  let count = 0;
  let numericCount = 0;
  let sum = 0;
  let min = Infinity;
  let max = -Infinity;

  const inspect = (row: number, column: number) => {
    const key = `${row}:${column}`;
    const raw = resolveCellScalar(cellsByKey.get(key), valuesByKey.get(key));
    if (raw === null || raw === undefined || raw === "") return;
    count += 1;
    if (typeof raw === "number" && Number.isFinite(raw)) {
      numericCount += 1;
      sum += raw;
      if (raw < min) min = raw;
      if (raw > max) max = raw;
    }
  };

  if (area <= 5000) {
    for (let r = range.startRow; r <= range.endRow; r += 1) {
      for (let c = range.startColumn; c <= range.endColumn; c += 1) {
        inspect(r, c);
      }
    }
  } else {
    for (const cell of cellsByKey.values()) {
      if (
        cell.row >= range.startRow && cell.row <= range.endRow
        && cell.column >= range.startColumn && cell.column <= range.endColumn
      ) {
        inspect(cell.row, cell.column);
      }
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

function parseAutoScalar(text: string): unknown {
  const trimmed = text.trim();
  if (trimmed === "") return null;
  if (/^[+-]?\d+(\.\d+)?$/.test(trimmed)) return Number(trimmed);
  if (trimmed === "TRUE") return true;
  if (trimmed === "FALSE") return false;
  return trimmed;
}

/** 分列（Text to Columns）：按分隔符把单列文本拆分到右侧相邻列。 */
export function buildSplitColumnCommands(
  sheetId: string,
  cellsByKey: ReadonlyMap<string, CellModel>,
  range: GridRange,
  delimiter: string,
): { commands: SemanticCommandInput[]; maxParts: number } {
  const commands: SemanticCommandInput[] = [];
  let maxParts = 0;
  const effectiveDelimiter = delimiter === "\\t" ? "\t" : delimiter;
  if (!effectiveDelimiter) return { commands, maxParts };

  for (let row = range.startRow; row <= range.endRow; row += 1) {
    const cell = cellsByKey.get(`${row}:${range.startColumn}`);
    const text = cell?.value == null ? "" : String(cell.value);
    if (!text) continue;
    const parts = text.split(effectiveDelimiter);
    if (parts.length <= 1) continue;
    maxParts = Math.max(maxParts, parts.length);
    for (let i = 0; i < parts.length; i += 1) {
      const value = parseAutoScalar(parts[i]);
      if (value === null) commands.push(clearCellCommand(sheetId, row, range.startColumn + i));
      else commands.push(setCellCommand(sheetId, row, range.startColumn + i, value));
    }
  }
  return { commands, maxParts };
}

/** 删除重复项：按指定列组合识别重复行，保留首次出现的行并紧凑上移去重结果。 */
export function buildRemoveDuplicatesCommands(
  sheetId: string,
  cellsByKey: ReadonlyMap<string, CellModel>,
  valuesByKey: ReadonlyMap<string, SpreadsheetCalculatedValue>,
  range: GridRange,
  keyColumns: readonly number[],
  hasHeader: boolean,
): { commands: SemanticCommandInput[]; removedCount: number } {
  const startRow = hasHeader ? range.startRow + 1 : range.startRow;
  if (startRow > range.endRow || keyColumns.length === 0) {
    return { commands: [], removedCount: 0 };
  }

  const seen = new Set<string>();
  const keptRows: Array<Array<{ value: unknown; formula: string | null }>> = [];
  let removedCount = 0;

  for (let r = startRow; r <= range.endRow; r += 1) {
    const keyParts = keyColumns.map((col) => {
      const val = resolveCellScalar(cellsByKey.get(`${r}:${col}`), valuesByKey.get(`${r}:${col}`));
      return val === null || val === undefined ? "" : String(val).trim();
    });
    const isRowEmpty = keyParts.every((p) => p === "");
    const signature = keyParts.join("\u001f");
    if (!isRowEmpty && seen.has(signature)) {
      removedCount += 1;
      continue;
    }
    if (!isRowEmpty) seen.add(signature);
    const rowData: Array<{ value: unknown; formula: string | null }> = [];
    for (let c = range.startColumn; c <= range.endColumn; c += 1) {
      const cell = cellsByKey.get(`${r}:${c}`);
      rowData.push({ value: cell?.value ?? null, formula: cell?.formula ?? null });
    }
    keptRows.push(rowData);
  }

  if (removedCount === 0) return { commands: [], removedCount: 0 };

  const commands: SemanticCommandInput[] = [];
  for (let offset = 0; offset <= range.endRow - startRow; offset += 1) {
    const targetRow = startRow + offset;
    const rowData = keptRows[offset];
    for (let colOffset = 0; colOffset <= range.endColumn - range.startColumn; colOffset += 1) {
      const col = range.startColumn + colOffset;
      if (!rowData) {
        commands.push(clearCellCommand(sheetId, targetRow, col));
      } else {
        const entry = rowData[colOffset];
        if (entry.formula) {
          commands.push(setCellFormulaCommand(sheetId, targetRow, col, entry.formula));
        } else if (entry.value === null || entry.value === undefined || entry.value === "") {
          commands.push(clearCellCommand(sheetId, targetRow, col));
        } else {
          commands.push(setCellCommand(sheetId, targetRow, col, entry.value));
        }
      }
    }
  }
  return { commands, removedCount };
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
  for (let col = range.startColumn; col <= range.endColumn; col += 1) {
    let runStart = range.startRow;
    let runValue: string | null = null;
    const flush = (runEnd: number) => {
      if (runValue !== null && runEnd > runStart) {
        const candidate: GridRange = {
          startRow: runStart,
          endRow: runEnd,
          startColumn: col,
          endColumn: col,
        };
        if (!overlapsExisting(candidate)) {
          commands.push(mergeCellsCommand(sheetId, candidate));
        }
      }
    };
    for (let row = range.startRow; row <= range.endRow; row += 1) {
      const raw = resolveCellScalar(cellsByKey.get(`${row}:${col}`), valuesByKey.get(`${row}:${col}`));
      const text = raw === null || raw === undefined || raw === "" ? null : String(raw);
      if (text !== null && text === runValue) {
        continue;
      }
      flush(row - 1);
      runStart = row;
      runValue = text;
    }
    flush(range.endRow);
  }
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
