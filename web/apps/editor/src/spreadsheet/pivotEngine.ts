import type { GridRange, PivotFields, SheetLink, SheetModel, SpreadsheetPivot } from "@open-office/schema/artifact";
import { parseRangeRef } from "@open-office/spreadsheet-ui";

export function pivotAddress(input: string, single = false): GridRange | null {
  const ref = input.trim();
  if (!/^\$?[a-z]{1,3}\$?[1-9]\d{0,6}(:\$?[a-z]{1,3}\$?[1-9]\d{0,6})?$/i.test(ref) || (single && ref.includes(":"))) return null;
  const range = parseRangeRef(ref.replaceAll("$", ""));
  return range.endRow < 1048576 && range.endColumn < 16384 ? range : null;
}

/** Inserting on either outer edge can move a whole pivot, but splitting its output cannot be refreshed. */
export function splitsPivot(pivots: SpreadsheetPivot[] | undefined, axis: "row" | "column", at: number, deleting = false) {
  return pivots?.some(({ output }) => {
    const first = axis === "row" ? output.startRow : output.startColumn;
    const last = axis === "row" ? output.endRow : output.endColumn;
    return (deleting ? at >= first : at > first) && at <= last;
  }) ?? false;
}

export function pivotAt(pivots: SpreadsheetPivot[] | undefined, row: number, column: number) {
  return pivots?.find(({ output: r }) => row >= r.startRow && row <= r.endRow && column >= r.startColumn && column <= r.endColumn);
}

export function compatibleFields(fields: PivotFields | undefined, range: GridRange) {
  return fields && [fields.rowField, fields.columnField, fields.valueField, fields.filterField,
    ...[...fields.rowLevels ?? [], ...fields.columnLevels ?? [], ...fields.additionalValues ?? []].map(item => item.field)]
    .every(n => n == null || n >= range.startColumn && n <= range.endColumn) ? fields : undefined;
}

export function placementError(sheet: SheetModel | undefined, source: SheetLink, output: GridRange, existing?: SpreadsheetPivot) {
  if (output.endRow >= 1048576 || output.endColumn >= 16384) return "输出位置超出工作表边界";
  if (!sheet) return null;
  const overlaps = (a: GridRange, b: GridRange) => a.startRow <= b.endRow && b.startRow <= a.endRow &&
    a.startColumn <= b.endColumn && b.startColumn <= a.endColumn;
  if (source.sheetId === sheet.id && (overlaps(source.range, output) || existing && overlaps(source.range, existing.output)))
    return "数据源和透视表结果不能重叠";
  if (sheet.cells.some(c => c.row >= output.startRow && c.row <= output.endRow && c.column >= output.startColumn &&
    c.column <= output.endColumn && !pivotAt(existing ? [existing] : undefined, c.row, c.column)) ||
    sheet.metadata.mergedRanges.some(r => overlaps(output, r)) || sheet.metadata.media.some(m => overlaps(output, m.anchor)))
    return "输出区域已有内容，请选择空白位置";
  return null;
}
