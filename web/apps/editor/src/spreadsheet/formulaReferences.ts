import type { GridRange } from "@open-office/schema/artifact";
import { lettersToColumn } from "@open-office/spreadsheet-ui";
import { MAX_COLUMNS, MAX_ROWS } from "./sheetDimensions.js";

// The formula bar edits text, never the workbook. Ignore strings (including
// doubled quotes), sheet names, function names such as LOG10, and named ranges.
const tokens = /"(?:[^"]|"")*(?:"|$)|'(?:[^']|'')*(?:'|$)|(?<![\p{L}\p{N}_.\x24])(?:\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6})(?![\p{L}\p{N}_.\x24!]|\s*\()/gu;
const address = /^(\$?)([A-Z]+)(\$?)(\d+)$/i;

export function sheetPrefix(name: string) {
  return "'" + name.replaceAll("'", "''") + "'!";
}

export function canPoint(value: string, start: number, end: number) {
  const before = value.slice(0, start);
  if (!before.trimStart().startsWith("=")) return false;
  for (const token of value.matchAll(tokens)) {
    if (token.index >= start) break;
    const literal = token[0];
    if (/^["']/.test(literal)) {
      const stop = token.index + literal.length;
      if (stop > start || (stop === start && literal.split(literal[0]).length % 2 === 0)) return false;
    }
  }
  return start !== end || /[=+\-*/^&(<>,;:]\s*$/.test(before);
}

function gridReference(token: string): GridRange | null {
  const [a, b = a] = token.replaceAll("$", "").split(":");
  const first = address.exec(a), last = address.exec(b);
  const columns = /^[A-Z]+$/i.test(a);
  const ca = first ? lettersToColumn(first[2]) : columns ? lettersToColumn(a) : 0;
  const cb = last ? lettersToColumn(last[2]) : columns ? lettersToColumn(b) : MAX_COLUMNS - 1;
  const ra = first ? Number(first[4]) - 1 : columns ? 0 : Number(a) - 1;
  const rb = last ? Number(last[4]) - 1 : columns ? MAX_ROWS - 1 : Number(b) - 1;
  if (Math.max(ra,rb) >= MAX_ROWS || Math.max(ca,cb) >= MAX_COLUMNS) return null;
  return { startRow: Math.min(ra,rb), endRow: Math.max(ra,rb), startColumn: Math.min(ca,cb), endColumn: Math.max(ca,cb) };
}

// A modifier can append a separate function argument, but must not turn
// ordinary arithmetic, text, or a grouping parenthesis into a list.
export function canAppendReference(value: string, caret: number) {
  if (!value.trimStart().startsWith("=") || !/^\s*(?:[,)]|$)/.test(value.slice(caret))) return false;
  let matched = false;
  for (const m of value.matchAll(tokens)) {
    if (m.index >= caret) break;
    if (m.index + m[0].length !== caret || /^["']/.test(m[0])) continue;
    matched = !!gridReference(m[0]);
    break;
  }
  if (!matched) return false;
  const stack: boolean[] = [];
  let quote = "";
  for (let i = 0; i < caret; i++) {
    const ch = value[i];
    if (quote) {
      if (ch === quote && value[i+1] === quote) i++;
      else if (ch === quote) quote = "";
    } else if (ch === '"' || ch === "'") quote = ch;
    else if (ch === "(") stack.push(/[A-Za-z0-9_.]\s*$/.test(value.slice(0, i)));
    else if (ch === ")") stack.pop();
  }
  return !quote && stack.at(-1) === true;
}

export type ReferenceToken = { index: number; text: string };
export type ReferenceHighlight = { range: GridRange; color: string; tokens: ReferenceToken[] };

const colors = ["#2563eb", "#c04418", "#078264", "#8736bf", "#bb286a", "#077893"];
export function referenceHighlights(value: string | undefined, sheet: { id: string; name: string }, local: boolean) {
  const result: ReferenceHighlight[] = [];
  if (!value?.trimStart().startsWith("=")) return result;
  const seen = new Map<string, ReferenceToken[]>();
  let n = 0;
  for (const token of value.matchAll(tokens)) {
    if (/^["']/.test(token[0])) continue;
    const range = gridReference(token[0]);
    if (!range) continue;
    const prefix = value[token.index - 1] === "!" ?
      /(?:'((?:[^']|'')*)'|([\p{L}\p{N}_.]+))!$/u.exec(value.slice(0, token.index)) : null;
    const name = prefix && (prefix[1]?.replaceAll("''", "'") ?? prefix[2]).toLowerCase();
    const key = [name, range.startRow, range.startColumn, range.endRow, range.endColumn].join("/");
    const occurrence = { index: token.index, text: token[0] };
    const prior = seen.get(key);
    if (prior) { prior.push(occurrence); continue; }
    const occurrences = [occurrence];
    seen.set(key, occurrences);
    const color = colors[n++ % colors.length];
    if (name ? sheet.name.toLowerCase() !== name && sheet.id.toLowerCase() !== name : !local) continue;
    result.push({ range, color, tokens: occurrences });
  }
  return result;
}

// Excel reference order: A1 → $A$1 → A$1 → $A1 → A1.
export function cycleReference(value: string, start: number, end: number) {
  if (!value.trimStart().startsWith("=")) return null;
  let text = "", cursor = 0, left = start, right = end;
  for (const match of value.matchAll(tokens)) {
    const from = match.index, to = from + match[0].length;
    if (from > end) break;
    if (/^["']/.test(match[0]) || (start === end ? to < start : to <= start || from >= end)) continue;
    if (!gridReference(match[0])) continue;
    const next = match[0].split(":").map(part => {
      const cell = address.exec(part);
      if (!cell) return part.startsWith("$") ? part.slice(1) : "$" + part;
      const [, colLock, col, rowLock, row] = cell;
      return (colLock ? "" : "$") + col + (colLock === rowLock ? "$" : "") + row;
    }).join(":");
    text += value.slice(cursor, from) + next;
    cursor = to;
    if (start === end) left = right = text.length;
    else {
      left = Math.min(left, from);
      right = Math.max(end, to) + text.length - to;
    }
  }
  return cursor ? { value: text + value.slice(cursor), start: left, end: right } : null;
}

// Finish missing trailing parentheses only for a complete final operand.
// Do not change quoted strings, sheet names, or incomplete argument lists.
export function closeFormulaCalls(value: string) {
  if (!value.startsWith("=") || !/[\p{L}\p{N}")%]$/u.test(value)) return value;
  let quote = "", depth = 0;
  for (let i = 1; i < value.length; i++) {
    const ch = value[i];
    if (quote) {
      if (ch === quote && value[i + 1] === quote) i++;
      else if (ch === quote) quote = "";
    } else if (ch === '"' || ch === "'") quote = ch;
    else if (ch === "(") depth++;
    else if (ch === ")" && --depth < 0) return value;
  }
  return quote || !depth || depth > 64 ? value : value + ")".repeat(depth);
}
