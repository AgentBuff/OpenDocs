import type { CellModel, DataValidationRule, DateSystem, GridRange } from "@open-office/schema/artifact";
import { numberEntry, temporalEntry } from "./numericEntry.js";
import { cellRef, decimalFormat, EMPTY_CELL_STYLE, formatRangeCommand, pasteRangeCommand, spreadsheetLiteral, type SpreadsheetClipboardCellProjection,
  type SpreadsheetClipboardProjection, type SpreadsheetPasteMode } from "@open-office/spreadsheet-ui";
import { DATE_FORMAT, datePaste, temporalInput, temporalFormat, rulesAt } from "./spreadsheetValidation.js";
import { privateRowValue, type RowFormulaCheck } from "./privacyReadiness.js";

type Privacy = { wholeRow?: boolean } | undefined;

type Entry = { value: string|number|boolean|undefined; numberFormat?:string };

// Only an undefined value requests formula authorization. Pasted unmarked
// numbers already represent underlying values, including in percent columns.
function parseLiteral(text:string,format:string|null|undefined,privacy:Privacy,
  rules:readonly DataValidationRule[],typing:boolean,system?:DateSystem):Entry {
  const literal={value:text};
  if (rules.some(r => r.kind.type === "list" && r.kind.value.includes(text))) return literal;
  const numeric=rules.some(r=>["date","decimal","wholeNumber"].includes(r.kind.type));
  if (!numeric && format==="@") return literal;
  if (!numeric && !text.startsWith("=") && rules.some(r=>r.kind.type==="listRange" || r.kind.type==="textLength")) return literal;
  if (text.startsWith("=")) return {value:undefined};
  if (typing && text.startsWith("'") && text.length>1 && !privacy) return {value:text.slice(1)};
  const template=format && decimalFormat(format);
  const constrained=rules.some(r=>r.kind.type==="list" || r.kind.type==="date");
  if (!constrained && (numeric || !privacy || (privacy.wholeRow && template))) {
    const amount=numberEntry(text,format,typing);
    if (amount) return amount;
    if (typing && !privacy && !numeric && (!format || format.toLowerCase()==="general")) {
      const result=temporalEntry(text,system);
      if (result) return result;
    }
  }
  if (!numeric && privacy) return {value:privacy.wholeRow ? privateRowValue(text,format) : text};
  return {value:spreadsheetLiteral(text,numeric)};
}

export function inputLiteral(text:string,format:string|null|undefined,privacy:Privacy,rules:readonly DataValidationRule[]) {
  return parseLiteral(text,format,privacy,rules,true).value;
}

export function typedEntry(text:string,rules:readonly DataValidationRule[],row:number,column:number,
  existing?:CellModel,privacy?:Privacy,system?:DateSystem):Entry {
  const format=existing?.style?.numberFormat;
  const day=temporalInput(text,rules,row,column,existing,system);
  if (day!=null) return {value:day,numberFormat:temporalFormat(format) ? undefined : DATE_FORMAT};
  return parseLiteral(text,format,privacy,rulesAt(rules,row,column),true,system);
}

export function entryAttrs(cell?:CellModel) {
  const a=cell?.attrs;
  const tip=a?.linkTooltip ? {linkTooltip:a.linkTooltip} : {};
  return a?.hyperlink ? {hyperlink:a.hyperlink,...tip} : a?.internalLink ? {internalLink:a.internalLink,...tip} : {};
}

export function entryFormat(sheetId:string,area:GridRange,numberFormat:string) {
  return formatRangeCommand(sheetId,area,{...EMPTY_CELL_STYLE,numberFormat},["numberFormat"]);
}

// Ctrl+Enter uses the compact fill command for uniform input. A mixed selection
// must interpret the same keystrokes against each destination's own template.
export function mixedEntries(sheetId:string,areas:GridRange[],text:string,anchor:Entry,
  rules:readonly DataValidationRule[],find:(row:number,column:number)=>CellModel|null,system?:DateSystem) {
  const at=(r:number,c:number)=>typedEntry(text,rules,r,c,find(r,c) ?? undefined,undefined,system);
  const uniform=areas.every(area=>{
    for (let r=area.startRow;r<=area.endRow;r++) for (let c=area.startColumn;c<=area.endColumn;c++) {
      const entry=at(r,c);
      if (entry.value!==anchor.value || entry.numberFormat!==anchor.numberFormat) return false;
    }
    return true;
  });
  if (uniform) return;
  return areas.map(area=>{
    const {startRow,startColumn,endRow,endColumn}=area;
    const cells:SpreadsheetClipboardCellProjection[]=[];
    for (let r=startRow;r<=endRow;r++) for (let c=startColumn;c<=endColumn;c++) {
      const prior=find(r,c) ?? undefined;
      const {value,numberFormat}=at(r,c);
      const style=numberFormat ? {...(prior?.style ?? EMPTY_CELL_STYLE),numberFormat} : prior?.style;
      cells.push({rowOffset:r-startRow,columnOffset:c-startColumn,value,style,attrs:entryAttrs(prior)});
    }
    return pasteRangeCommand(sheetId,startRow,startColumn,
      {rowCount:endRow-startRow+1,columnCount:endColumn-startColumn+1,cells});
  });
}

export function externalPaste(source: SpreadsheetClipboardProjection, area: GridRange, mode: SpreadsheetPasteMode,
  rules: readonly DataValidationRule[], find: (row: number, column: number) => CellModel | null,
  privacyAt: (column: number) => Privacy, check: RowFormulaCheck | undefined, system?: DateSystem,
  table?: { strings:Set<number>; transpose:boolean; keepStyle:boolean; values:boolean; period?: {rows:number;columns:number} }): SpreadsheetClipboardProjection {
  if (mode === "formats" && table) return {...source,cells:source.cells.map(({rowOffset,columnOffset,style,value})=>({rowOffset,columnOffset,style,value:value || undefined,attrs:{}}))};
  if (mode === "formats") throw Error("外部剪贴板只有文本，未修改单元格格式。请先在表格内复制格式。");
  const cells: SpreadsheetClipboardCellProjection[] = [];
  // Plain text has no source styles. Keep the template, including formatted
  // blanks. Placement was bounded by planSpreadsheetPaste before this walk.
  let next = 0;
  for (let r = 0; r < source.rowCount; r++) {
    for (let c = 0; c < source.columnCount; c++) {
      const row = area.startRow + r, column = area.startColumn + c;
      const target = find(row, column)?.style;
      const entry = source.cells[next];
      if (entry?.rowOffset !== r || entry.columnOffset !== c) {
        if (target && mode === "all" && !table?.keepStyle) cells.push({ rowOffset: r, columnOffset: c, attrs: {}, style:target });
        continue;
      }
      next++;
      const raw = entry.value;
      if (typeof raw !== "string") throw Error("未读取到原始文本，请重新复制。");
      const privacy = privacyAt(column);
      const style = table?.keepStyle ? entry.style : target;
      const base = { rowOffset: r, columnOffset: c, attrs: {}, style };
      const sr=table?.period ? r%table.period.rows : r, sc=table?.period ? c%table.period.columns : c;
      const literal = table?.strings.has(table.transpose ? sc*16384+sr : sr*16384+sc);
      if (!raw && !literal) {
        if (style && mode === "all") cells.push(base);
        continue;
      }
      const {value,numberFormat}:Entry = literal ? {value:raw} :
        parseLiteral(raw,target?.numberFormat ?? style?.numberFormat,privacy,rulesAt(rules,row,column),false);
      if (numberFormat && mode==="all" && !style?.numberFormat) {
        base.style={...(style ?? EMPTY_CELL_STYLE),numberFormat};
      }
      if (value !== undefined || mode === "values" || table?.values) {
        // No evaluated value accompanies a plain-text formula. Paste the
        // literal in values-only mode rather than clearing the destination.
        cells.push({ ...base, value: value ?? raw });
      } else {
        if (privacy && !privacy.wholeRow)
          throw Error(cellRef(row, column) + " 为隐私列，不能粘贴公式。未修改任何内容。");
        if (privacy && !check?.(row, column, raw))
          throw Error(cellRef(row, column) + " 只支持本行公式。请检查函数和引用，未修改任何内容。");
        cells.push({ ...base, formula: raw });
      }
    }
  }
  return datePaste({ ...source, cells }, area, rules, (r,c) => find(r,c) ?? undefined, system);
}
