import { iconNames } from "./ConditionalIcons.js";
import type { ConditionalFormatRule, GridRange, ComparisonOperator } from "@open-office/schema/artifact";
import { deleteConditionalFormatCommand, upsertConditionalFormatCommand } from "@open-office/spreadsheet-ui";
import type { SemanticCommandInput } from "@open-office/sdk";

export const comparisonLabels: Record<ComparisonOperator, string> = {
  greaterThan: "大于", lessThan: "小于", equal: "等于", notEqual: "不等于",
  greaterThanOrEqual: "大于或等于", lessThanOrEqual: "小于或等于",
};

export function conditionalLabel({ predicate }: ConditionalFormatRule) {
  if (predicate.type === "formula") return "公式 " + predicate.value;
  if (predicate.type === "colorScale") return (predicate.value.middle ? "三色色阶 " : "色阶 ") +
    [predicate.value.min, predicate.value.middle?.color, predicate.value.max].filter(Boolean).join(" → ");
  if (predicate.type === "dataBar") return "数据条 · " + predicate.value.minLength + "% 至 " + predicate.value.maxLength + "%";
  if (predicate.type === "iconSet") return "图标集 · " + iconNames[predicate.value.icons] + (predicate.value.reverse ? "（反向）" : "");
  if (predicate.type === "top10") {
    const { rank, bottom, percent } = predicate.value;
    return (bottom ? "后 " : "前 ") + rank + (percent ? "%" : " 项");
  }
  if (predicate.type === "aboveAverage") {
    const { above, equal, deviations } = predicate.value;
    return (above ? "高于" : "低于") + (equal ? "或等于" : "") + "平均值"
      + (deviations ? (above ? " + " : " − ") + deviations + " 个标准差" : "");
  }
  return comparisonLabels[predicate.value.operator] + " " + String(predicate.value.value);
}

// Subtract rectangles without enumerating individual cells, even for a whole column.
export function subtractRange(range: GridRange, remove: GridRange): GridRange[] {
  const top = Math.max(range.startRow, remove.startRow);
  const left = Math.max(range.startColumn, remove.startColumn);
  const bottom = Math.min(range.endRow, remove.endRow);
  const right = Math.min(range.endColumn, remove.endColumn);
  if (bottom < top || right < left) return [range];
  const parts: GridRange[] = [];
  if (top > range.startRow) parts.push({ ...range, endRow: top - 1 });
  if (left > range.startColumn) parts.push({ ...range, startRow: top, endRow: bottom, endColumn: left - 1 });
  if (right < range.endColumn) parts.push({ ...range, startRow: top, endRow: bottom, startColumn: right + 1 });
  if (bottom < range.endRow) parts.push({ ...range, startRow: bottom + 1 });
  return parts;
}

export function clearConditionalAreas(
  sheetId: string, rules: readonly ConditionalFormatRule[], areas: readonly GridRange[],
  translate: (formula: string, dr: number, dc: number) => string,
): SemanticCommandInput[] {
  const commands: SemanticCommandInput[] = [];
  // Walk backwards so earlier insertions don't shift the indices left to process.
  for (let index = rules.length - 1; index >= 0; index--) {
    const rule = rules[index];
    let parts = [rule.range];
    for (const area of areas) parts = parts.flatMap(r => subtractRange(r, area));
    if (parts.length === 1 && parts[0] === rule.range) continue;
    if (!parts.length) commands.push(deleteConditionalFormatCommand(sheetId, rule.id));
    parts.forEach((range, offset) => {
      const id = offset ? "cf-" + crypto.randomUUID() : rule.id;
      const predicate = rule.predicate.type === "formula" ? {
        type: "formula" as const, value: translate(rule.predicate.value,
          range.startRow - rule.range.startRow, range.startColumn - rule.range.startColumn),
      } : rule.predicate;
      commands.push(upsertConditionalFormatCommand(sheetId, { ...rule, id, range, predicate }, index + offset));
    });
  }
  return commands;
}
