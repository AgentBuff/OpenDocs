import type { PresentationV5ChartSpec } from "@open-office/schema";
import { parseDelimitedMatrix } from "@open-office/spreadsheet-ui";

function label(value: string) {
  return /[,，"\\\t\r\n]|^\s|\s$/.test(value) ? JSON.stringify(value) : value;
}

export function chartCategoriesDraft(spec: PresentationV5ChartSpec) {
  return spec.categories.map(label).join(", ");
}

export function chartSeriesDraft(spec: PresentationV5ChartSpec) {
  return spec.series.map((series) => label(series.name) + ": " + series.values.join(", ")).join("\n");
}

function readLabel(text: string) {
  if (text.startsWith('"')) {
    try {
      const value: unknown = JSON.parse(text);
      if (typeof value === "string" && value.trim()) return value;
    } catch { /* The message below includes the field context. */ }
    throw new Error("请用成对的英文双引号包住含逗号的名称。");
  }
  if (!text.trim()) throw new Error("分类和系列名称不能为空。");
  return text.trim();
}

function categoriesFromDraft(text: string) {
  if (!text.trim()) throw new Error("请至少提供一个分类。");
  const tokens = /\s*("(?:[^"\\]|\\.)*"|[^,，"]*)\s*([,，]|$)/gy;
  const labels: string[] = [];
  for (;;) {
    const token = tokens.exec(text);
    if (!token) throw new Error("分类格式无效，请用英文双引号包住含逗号的名称。");
    labels.push(readLabel(token[1]!.trim()));
    if (!token[2]) return labels;
  }
}

export function parseChartInspectorDraft(input: {
  chartType: PresentationV5ChartSpec["chartType"];
  title: string;
  categories: string;
  seriesText: string;
  previous: PresentationV5ChartSpec;
}): PresentationV5ChartSpec {
  const categories = categoriesFromDraft(input.categories);
  if (!input.seriesText.trim()) throw new Error("请至少提供一个数据系列。");
  const series = input.seriesText.trim().split("\n").map((line, index) => {
    const separator = Math.max(line.lastIndexOf(":"), line.lastIndexOf("："));
    if (separator <= 0) throw new Error("第 " + (index + 1) + " 个系列需填写名称、冒号和数值。");
    const name = readLabel(line.slice(0, separator).trim());
    const values = line.slice(separator + 1).split(/[,，]/).map((raw, i) => {
      const text = raw.trim();
      const value = Number(text);
      if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(text) || !Number.isFinite(value)) {
        throw new Error("“" + name + "”的第 " + (i + 1) + " 个数值无效，请填写数字。");
      }
      return value;
    });
    if (values.length !== categories.length) throw new Error("“" + name + "”的数据数量必须等于分类数量。");
    if (input.chartType === "pie" && values.some((value) => value < 0)) throw new Error("饼图数值不能为负数。");
    const previous = input.previous.series.find(item => item.name === name) ?? input.previous.series[index];
    return { name, values, color: previous?.color ?? null };
  });
  if (new Set(series.map((entry) => entry.name)).size !== series.length) throw new Error("数据系列名称不能重复。");
  if (input.chartType === "pie" && series.length !== 1) throw new Error("饼图只支持一个数据系列。");
  return { chartType: input.chartType, title: input.title.trim() || null, categories, series };
}

export function chartTableDraft(text: string) {
  const [headers, ...rows] = parseDelimitedMatrix(text.replace(/\r\n?/g, "\n").replace(/\n$/, ""), "\t", true);
  if (!headers || headers.length < 2 || !rows.length || rows.some(row => row.length !== headers.length)) {
    throw new Error("请粘贴列数一致、带表头和分类的数据区域。");
  }
  if (headers.slice(1).some(value => !value.trim()) || rows.some(row => !row[0]?.trim())) {
    throw new Error("首行的系列名称和首列的分类不能为空。");
  }
  const seriesText = headers.slice(1).map((name, i) => {
    const values = rows.map(row => {
      const value = row[i + 1]!.trim();
      if (/[,，:：\n]/.test(value)) throw new Error("每个数据格请只填写一个数字。");
      return value;
    });
    return label(name) + ": " + values.join(", ");
  }).join("\n");
  return { categories: rows.map(row => label(row[0]!)).join(", "), seriesText };
}
