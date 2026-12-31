import { columnToLetters, lettersToColumn } from "@open-office/spreadsheet-ui";
import type { RowInputPolicy } from "../api.js";
import { MAX_COLUMNS } from "./sheetDimensions.js";

export function parseInputColumns(text: string, width: number): number[] | undefined {
  const columns = new Set<number>();
  for (const part of text.split(/[,，、]/)) {
    const match = /^([a-z]{1,3})(?:\s*[:：]\s*([a-z]{1,3}))?$/i.exec(part.trim());
    if (!match) return;
    const start = lettersToColumn(match[1].toUpperCase());
    const end = match[2] ? lettersToColumn(match[2].toUpperCase()) : start;
    if (start < 0 || start > end || end >= Math.min(width, MAX_COLUMNS)) return;
    for (let n = start; n <= end; n++) {
      if (columns.has(n)) return;
      columns.add(n);
    }
  }
  return [...columns].sort((a, b) => a - b);
}

export function inputLetters(columns: readonly number[]) {
  const parts: string[] = [];
  for (let i = 0; i < columns.length; i++) {
    const start = columns[i];
    while (columns[i + 1] === columns[i] + 1) i++;
    parts.push(columnToLetters(start) + (columns[i] === start ? "" : ":" + columnToLetters(columns[i])));
  }
  return parts.join(", ");
}

export function inputSummary(policy?: RowInputPolicy) {
  if (policy?.paused) return "已暂停填写";
  if (!policy || policy.allColumns) return "未限定填写列";
  const letters = inputLetters(policy.columns);
  return letters.length > 22 ? "已指定 " + policy.columns.length + " 列可填" : "可填列 " + letters;
}
