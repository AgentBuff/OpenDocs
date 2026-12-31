import type { GridRange, SpreadsheetNamedRange as Named } from "@open-office/schema/artifact";
import { parseRangeRef } from "@open-office/spreadsheet-ui";
import { MAX_COLUMNS, MAX_ROWS } from "./sheetDimensions.js";

// Spreadsheet identifiers use ASCII case folding, just like the schema.
const key = (name: string) => name.replace(/[A-Z]/g, letter => letter.toLowerCase());
export function nameIssue(name: string, scope: string | null, names: Named[], before?: Named | null) {
  if (!/^[\p{L}_][\p{L}\p{N}_.]{0,254}$/u.test(name))
    return "名称应以汉字、字母或下划线开头，可含数字和句点，最多 255 个字符。";
  if (/^(?:[A-Z]{1,4}\d+|R\d*C\d*|TRUE|FALSE|R|C)$|^_xlnm\./i.test(name))
    return "请避开单元格地址和保留名称。";
  if (names.some(n => n !== before && n.scopeSheetId === scope && key(n.name) === key(name)))
    return "此作用域已有同名区域。";
  return "";
}

export function visibleNames(names: Named[], sheetId: string) {
  const local = names.filter(n => n.scopeSheetId === sheetId);
  const keys = new Set(local.map(n => key(n.name)));
  return [...local, ...names.filter(n => !n.scopeSheetId && !keys.has(key(n.name)))];
}

export function namedAddress(text: string): GridRange | undefined {
  const ref = text.trim().replace(/\s*:\s*/g, ":");
  if (!/^\$?[A-Z]{1,3}\$?[1-9]\d*(?::\$?[A-Z]{1,3}\$?[1-9]\d*)?$/i.test(ref)) return;
  const parsed = parseRangeRef(ref.replaceAll("$",""));
  if (parsed.endRow < MAX_ROWS && parsed.endColumn < MAX_COLUMNS) return parsed;
}

export function matchingName(names: Named[], text: string) {
  return names.find(n => key(n.name) === key(text.trim()));
}
