import type { GridRange, SheetModel } from "@open-office/schema/artifact";

export type RowFormulaCheck=(row:number,column:number,formula:string)=>boolean;

// New short decimal inputs can take part in aggregates. Preserve identifier
// text, including leading zeroes, phone numbers and long account numbers.
export function privateRowValue(text:string, format?:string|null) {
  if (format==="@" || !/^[+-]?(?:0|[1-9]\d{0,9})(?:\.\d+)?$/.test(text) ||
      text.replace(/\D/g,"").length>15) return text;
  return Number(text);
}

export type PrivacyIssue = {
  kind:"公式"|"合并单元格"|"透视表结果";
  count:number;
  first:GridRange;
};

// Owner-only preview. Match the server's full-column or whole-sheet scope,
// including hidden rows, the public header and cells outside the viewport.
export function privacyIssues(sheet:SheetModel, column:number, wholeRow:boolean,allowed?:RowFormulaCheck):PrivacyIssue[] {
  const issues:PrivacyIssue[]=[];
  function add(kind:PrivacyIssue["kind"],range:GridRange) {
    if (!wholeRow && (column<range.startColumn || column>range.endColumn)) return;
    const issue=issues.find(item=>item.kind===kind);
    if (!issue) {
      issues.push({kind,count:1,first:range});
      return;
    }
    issue.count++;
    const first=issue.first;
    if (range.startRow<first.startRow || (range.startRow===first.startRow && range.startColumn<first.startColumn)) {
      issue.first=range;
    }
  }
  for (const cell of sheet.cells) if (cell.formula!=null) {
    if (wholeRow && allowed?.(cell.row,cell.column,cell.formula)) continue;
    add("公式",{startRow:cell.row,endRow:cell.row,startColumn:cell.column,endColumn:cell.column});
  }
  for (const range of sheet.metadata.mergedRanges) add("合并单元格",range);
  for (const pivot of sheet.metadata.pivots ?? []) add("透视表结果",pivot.output);
  return issues;
}
