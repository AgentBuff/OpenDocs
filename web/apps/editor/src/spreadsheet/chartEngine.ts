import { rangeRef } from "@open-office/spreadsheet-ui";
import type { CellModel, GridRange, SpreadsheetChart, SpreadsheetChartType } from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import { resolveCellScalar } from "./spreadsheetDataTools.js";

export type { SpreadsheetChartType as ChartType, SpreadsheetChart as SpreadsheetChartSpec } from "@open-office/schema/artifact";

export interface ChartSeries {
  name: string;
  color: string;
  values: number[];
}

export interface ChartDataset {
  categories: string[];
  series: ChartSeries[];
}

export const CHART_TYPES: ReadonlyArray<{ id: SpreadsheetChartType; label: string }> = [
  { id: "column", label: "柱状图" },
  { id: "bar", label: "条形图" },
  { id: "line", label: "折线图" },
  { id: "area", label: "面积图" },
  { id: "pie", label: "饼图" },
  { id: "donut", label: "环形图" },
  { id: "scatter", label: "散点图" },
];

export function chartConflictPreview(target: string, value: unknown) {
  if (!target.includes(":图表:")) return undefined;
  if (!value) return "图表已删除或尚未创建";
  const chart = value as SpreadsheetChart;
  if (!chart.range || !CHART_TYPES.some(item => item.id === chart.type)) return undefined;
  const type = CHART_TYPES.find(item => item.id === chart.type)?.label;
  return [
    chart.title || "未命名图表",
    [type, rangeRef(chart.range), chart.seriesInRows ? "按行" : "按列"].join(" · "),
    [chart.showLegend ? "显示图例" : "隐藏图例", chart.showDataLabels ? "显示数值" : "隐藏数值"].join(" · "),
    chart.frame ? `位置 (${chart.frame.x}, ${chart.frame.y}) · 尺寸 ${chart.frame.width} × ${chart.frame.height}` : "默认位置和尺寸",
  ].join("\n");
}

export const CHART_PALETTE = [
  "#4f5ee8",
  "#0ca678",
  "#f59f00",
  "#e64980",
  "#228be6",
  "#7950f2",
  "#fd7e14",
  "#12b886",
] as const;

function toFiniteNumber(raw: unknown): number {
  if (typeof raw === "number" && Number.isFinite(raw)) return raw;
  if (typeof raw === "string") {
    const cleaned = raw.trim().replace(/[¥$,%]/g, "");
    const parsed = Number(cleaned);
    if (Number.isFinite(parsed)) return parsed;
  }
  return 0;
}

function isNumericLike(raw: unknown): boolean {
  if (typeof raw === "number" && Number.isFinite(raw)) return true;
  if (typeof raw === "string" && raw.trim() !== "") {
    return Number.isFinite(Number(raw.trim().replace(/[¥$,%]/g, "")));
  }
  return false;
}

export function extractChartDataset(
  cellsByKey: ReadonlyMap<string, CellModel>,
  valuesByKey: ReadonlyMap<string, SpreadsheetCalculatedValue>,
  range: GridRange,
  seriesInRows = false,
): ChartDataset {
  const rowCount = range.endRow - range.startRow + 1;
  const colCount = range.endColumn - range.startColumn + 1;
  const grid: unknown[][] = [];

  for (let r = 0; r < rowCount; r += 1) {
    const row: unknown[] = [];
    for (let c = 0; c < colCount; c += 1) {
      const key = `${range.startRow + r}:${range.startColumn + c}`;
      row.push(resolveCellScalar(cellsByKey.get(key), valuesByKey.get(key)));
    }
    grid.push(row);
  }

  const matrix = seriesInRows
    ? Array.from({ length: colCount }, (_, c) => Array.from({ length: rowCount }, (_, r) => grid[r][c]))
    : grid;

  if (matrix.length === 0 || matrix[0].length === 0) {
    return { categories: [], series: [] };
  }

  // Single column of numbers -> generate auto categories
  if (matrix[0].length === 1) {
    const hasHeader = matrix.length > 1 && !isNumericLike(matrix[0][0]);
    const name = hasHeader ? String(matrix[0][0] ?? "系列 1") : "系列 1";
    const dataRows = hasHeader ? matrix.slice(1) : matrix;
    return {
      categories: dataRows.map((_, i) => `项 ${i + 1}`),
      series: [{ name, color: CHART_PALETTE[0], values: dataRows.map((row) => toFiniteNumber(row[0])) }],
    };
  }

  // Detect whether row 0 is a header row (non-numeric series labels)
  const firstRowDataCells = matrix[0].slice(1);
  const hasHeaderRow = matrix.length > 1 && firstRowDataCells.some((cell) => cell !== null && cell !== undefined && !isNumericLike(cell));
  const dataRows = hasHeaderRow ? matrix.slice(1) : matrix;

  const categories = dataRows.map((row, idx) => {
    const raw = row[0];
    return raw !== null && raw !== undefined && String(raw).trim() !== "" ? String(raw) : `类目 ${idx + 1}`;
  });

  const seriesCount = matrix[0].length - 1;
  const series: ChartSeries[] = [];
  for (let s = 0; s < seriesCount; s += 1) {
    const headerVal = hasHeaderRow ? matrix[0][s + 1] : null;
    const name = headerVal !== null && headerVal !== undefined && String(headerVal).trim() !== ""
      ? String(headerVal)
      : `系列 ${s + 1}`;
    const values = dataRows.map((row) => toFiniteNumber(row[s + 1]));
    series.push({
      name,
      color: CHART_PALETTE[s % CHART_PALETTE.length],
      values,
    });
  }

  return { categories, series };
}

// Loading only the grid's visible cells would leave off-screen formulas at zero.
// Read the same immutable projection in the engine's half-open window sizes.
export type ChartProjection = (request: import("@open-office/schema/api").SpreadsheetProjectionRequest) =>
  Promise<{ data: import("@open-office/schema/api").SpreadsheetGridProjection }>;

export async function projectChartDataset(
  sheetId: string,
  range: GridRange,
  seriesInRows: boolean,
  project: ChartProjection,
  signal: AbortSignal,
): Promise<ChartDataset> {
  const area = (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1);
  if (area > 20_000) throw new Error("图表预览最多支持 20,000 个单元格，请缩小数据范围。");
  const cells = new Map<string, CellModel>();
  const values = new Map<string, SpreadsheetCalculatedValue>();
  for (let row = range.startRow; row <= range.endRow; row += 1_000) {
    for (let column = range.startColumn; column <= range.endColumn; column += 200) {
      signal.throwIfAborted();
      const { data } = await project({
        sheetId, startRow: row, startColumn: column, endRow: Math.min(range.endRow + 1, row + 1_000),
        endColumn: Math.min(range.endColumn + 1, column + 200),
      });
      if (data.sheetId !== sheetId) throw new Error("图表与工作表不匹配");
      for (const { address, ...cell } of data.cells) {
        cells.set(`${address.row}:${address.column}`, { ...cell, row: address.row, column: address.column });
      }
      for (const [key, value] of Object.entries(data.values)) values.set(key, value);
    }
  }
  signal.throwIfAborted();
  return extractChartDataset(cells, values, range, seriesInRows);
}
