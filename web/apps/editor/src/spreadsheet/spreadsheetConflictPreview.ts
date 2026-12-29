import type { CellModel, SpreadsheetModel } from "@open-office/schema/artifact";
import { cellRef, rangeRef } from "@open-office/spreadsheet-ui";
import { chartConflictPreview } from "./chartEngine.js";

const cellKey = /^表格:(.+):单元格:(\d+):(\d+)$/;

export function spreadsheetConflictLabel(model: SpreadsheetModel | null, target: string) {
  if (target === "工作簿") return target;
  const match = cellKey.exec(target);
  if (!match) return;
  const sheet = model?.sheets.find(item => item.id === match[1]);
  return [sheet?.name, cellRef(Number(match[2]), Number(match[3]))].filter(Boolean).join(" · ");
}

export function spreadsheetConflictPreview(target: string, value: unknown) {
  if (!cellKey.test(target)) return chartConflictPreview(target, value);
  if (!value) return "工作表不存在";
  const { cell } = value as { cell: CellModel | null };
  if (!cell) return "空白单元格";
  const content = cell.formula ?? cell.value;
  const text = content == null || content === "" ? "空白单元格"
    : typeof content === "object" ? JSON.stringify(content) : String(content);
  const link = cell.attrs.internalLink;
  return [text, cell.attrs.linkTooltip, cell.attrs.hyperlink, link && `表内链接 · ${rangeRef(link.range)}`].filter(Boolean).join("\n");
}
