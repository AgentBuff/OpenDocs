import { loadArtifactEngine } from "@open-office/artifact-engine";
import type { RowFormulaCheck } from "./privacyReadiness.js";
import { hiddenColumns } from "./columnLayout.js";
import { calculated } from "./spreadsheetCalculated.js";
import { collectCollapsedOutlineIndices } from "./spreadsheetOutline.js";
import { formatFields, formatKey, type FormatPart } from "./searchFormat.js";
import { searchPattern } from "./searchPattern.js";
export { searchPattern };
import type { CellStyle, CellModel, GridRange, SpreadsheetModel } from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import type { SemanticCommandInput } from "@open-office/sdk";
import { formatRangeCommand, spreadsheetLiteral, cellRef, formatDisplayValue, lettersToColumn, parseRangeRef, setCellCommand, setCellFormulaCommand } from "@open-office/spreadsheet-ui";
import type { PersonalSpec, SpreadsheetPolicy } from "../api.js";
import { noFilteredRows } from "./row-metrics.js";
import { cellAccess, privateColumn } from "./SpreadsheetProtection.js";
import { naturalOrder, sortRestriction } from "./personalOrder.js";
import { projectedRows, type ProjectWindow } from "./spreadsheetFilterView.js";
import { cellContent, inRange } from "./spreadsheetCellDisplay.js";
import { pivotAt } from "./pivotEngine.js";
import { MAX_COLUMNS, MAX_ROWS } from "./sheetDimensions.js";

export type SearchMode = "display" | "value" | "formula";
export type SearchTarget = { sheetId: string; row: number; column: number };
export type SearchHighlight = { sheetId: string; keys: ReadonlySet<string>; current?: string; areas?:readonly GridRange[] };
export type SearchMatch = SearchTarget & {
  sheetName: string;
  text: string;
  original?: CellModel;
  locked?: string;
  canFormat?: boolean;
  checkRowFormula?: RowFormulaCheck;
};
export type SearchInput = {
  model: SpreadsheetModel;
  revision: number;
  policy?: SpreadsheetPolicy;
  protection?: SpreadsheetPolicy;
  project: ProjectWindow;
  personal: ReadonlyMap<string, {spec: PersonalSpec}>;
  sheetId?: string;
  areas?: GridRange[];
  mode: SearchMode;
  zero: boolean;
  byColumn?: boolean;
  includeStyledBlanks?: boolean;
};

export function searchAreas(text: string): GridRange[] {
  const parts = text.split(/[,，、;]/);
  if (parts.length > 32) throw new Error("一次最多查找 32 个区域。");
  return parts.map(part=>{
    const area = part.trim().toUpperCase().replace(/\s*:\s*/g,":");
    const columns = /^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$/.exec(area);
    const rows = /^\$?([1-9]\d*):\$?([1-9]\d*)$/.exec(area);
    let range: GridRange;
    if (columns) {
      const left = lettersToColumn(columns[1]), right = lettersToColumn(columns[2]);
      range = { startRow:0,endRow:MAX_ROWS-1,startColumn:Math.min(left,right),endColumn:Math.max(left,right) };
    } else if (rows) {
      const first = Number(rows[1])-1, last = Number(rows[2])-1;
      range = { startColumn:0,endColumn:MAX_COLUMNS-1,startRow:Math.min(first,last),endRow:Math.max(first,last) };
    } else {
      if (!/^\$?[A-Z]{1,3}\$?[1-9]\d*(?::\$?[A-Z]{1,3}\$?[1-9]\d*)?$/.test(area))
        throw new Error("请输入 A1、B2:D8、A:C 或 2:5，多个范围用逗号分隔。");
      range = parseRangeRef(area.replaceAll("$",""));
    }
    if (range.endRow >= MAX_ROWS || range.endColumn >= MAX_COLUMNS) throw new Error("查找范围超出工作表上限。");
    return range;
  });
}

export async function searchCells(input: SearchInput, signal: AbortSignal) {
  const result: SearchMatch[] = [];
  for (const sheet of input.model.sheets) {
    if (sheet.metadata.visibility !== "visible" || (input.sheetId && sheet.id !== input.sheetId)) continue;
    const {id:sheetId,name:sheetName,metadata} = sheet;
    const filter = input.personal.get(sheetId)?.spec ?? metadata.autoFilter;
    const allowSort=!input.protection?.privateColumns?.length && !input.policy?.rules.some(r=>r.defaultAccess==="hidden");
    const {rows:excluded,order}=filter ? await projectedRows(sheet,filter,input.project,()=>signal.aborted,
      allowSort && !sortRestriction(sheet,filter.range)) : {rows:noFilteredRows,order:naturalOrder};
    signal.throwIfAborted();
    const columns = hiddenColumns(metadata);
    const hidden = collectCollapsedOutlineIndices(metadata.rowGroups);
    for (const layout of metadata.rowLayout ?? []) if (layout.hidden) hidden.add(layout.row);
    const values = input.mode==="display" ? await calculated(sheet,input,signal) : new Map<string,SpreadsheetCalculatedValue>();
    const checkRowFormula = input.mode==="formula" && input.protection?.privateColumns?.some(c=>c.sheetId===sheetId && c.wholeRow)
      ? (await loadArtifactEngine()).privateRowFormula : undefined;
    signal.throwIfAborted();
    const found: SearchMatch[] = [];
    function add(row:number,column:number,original:CellModel|undefined,computed?:SpreadsheetCalculatedValue) {
      if (columns.has(column) || hidden.has(row) || excluded.has(row) || (input.areas && !input.areas.some(r=>inRange(row,column,r)))) return;
      const access = cellAccess(input.policy,sheetId,row,column);
      if (access === "hidden") return;
      const raw = original?.value;
      const formula = original?.formula;
      const value = input.mode === "display" && computed ? cellContent(undefined,computed) : raw;
      let text: string;
      if (input.mode === "formula") {
        if (!formula) return;
        text = formula;
      } else if (input.mode === "value") {
        if (formula) return;
        text = formatDisplayValue(raw,null);
      } else {
        if (formula && !computed || (!input.zero && value === 0)) return;
        text = formatDisplayValue(value,original?.style?.numberFormat,input.model.metadata.dateSystem);
      }
      if (!text && !(input.includeStyledBlanks && original?.style)) return;
      const commonLock = access !== "edit" || input.protection?.collectionSheetId === sheetId ? "该单元格只读" :
        pivotAt(metadata.pivots,row,column) ? "请在透视表源数据中修改" :
        original?.attrs.widget === "checkbox" ? "请直接操作复选框" : undefined;
      const locked = commonLock ?? (
        input.mode==="display" && (formula || raw == null) ? "计算结果只读，请查找公式或修改源数据" :
        input.mode==="display" && text !== formatDisplayValue(raw,null) ? "请切换到单元格原值后替换" :
        formula && !checkRowFormula && privateColumn(input.protection,sheetId,column) ? "隐私列不允许写入公式" : undefined);
      found.push({sheetId,sheetName,row,column,text,original,locked,canFormat:!!original && !commonLock,checkRowFormula});
    }
    for (const cell of sheet.cells) {
      const key=cell.row+":"+cell.column;
      add(cell.row,cell.column,cell,values.get(key));
      values.delete(key);
    }
    for (const [key,value] of values) {
      const [row,column] = key.split(":").map(Number);
      add(row,column,undefined,value);
    }
    found.sort((a,b)=> {
      const rows=order.slot(a.row)-order.slot(b.row), columns=a.column-b.column;
      return input.byColumn ? columns || rows : rows || columns;
    });
    for (const item of found) result.push(item);
  }
  return result;
}

type ReplacementFormat = { part:FormatPart; style:CellStyle };
export function replacementPlan(matches: readonly SearchMatch[], pattern: ReturnType<typeof searchPattern>,
  replacement: string, format?: ReplacementFormat) {
  const commands: SemanticCommandInput[] = [];
  const styles: {sheetId:string;range:GridRange}[] = [];
  const target = format && formatKey(format.style,format.part);
  const onlyFormat = !!format && replacement==="";
  let count=0;
  let first: {before:string; after:string; address:string} | undefined;
  for (const m of matches) {
    const {sheetId,sheetName,row,column,original} = m;
    const address=sheetName+"!"+cellRef(row,column);
    if (!original || (format && !m.canFormat) || (!onlyFormat && m.locked))
      throw new Error(address+" · "+(m.locked ?? "单元格只读"));
    const beforeCount=commands.length;
    const after=onlyFormat ? m.text : pattern.replace(m.text,replacement);
    if (after!==m.text) {
      if (original.formula) {
        if (!/^=\s*\S/.test(after)) throw new Error(address+" · 公式须保留等号和表达式。");
        if (m.checkRowFormula && !m.checkRowFormula(row,column,after)) {
          throw new Error(address+" · 整行隐私只支持本行公式，未替换任何内容。");
        }
        commands.push(setCellFormulaCommand(sheetId,row,column,after,original.attrs));
      } else {
        let value: unknown = after || null;
        if (typeof original.value==="number" && after && !/^(TRUE|FALSE)$/i.test(after)) value=spreadsheetLiteral(after);
        if (typeof original.value==="boolean" && /^(TRUE|FALSE)$/i.test(after)) value=after.toUpperCase()==="TRUE";
        if (value!==original.value) commands.push(setCellCommand(sheetId,row,column,value,original.attrs));
      }
    }
    const changeStyle=format && formatKey(original.style,format.part)!==target;
    if (changeStyle) {
      // Coalesce contiguous runs only. Never span a filtered or protected gap.
      const last=styles.at(-1);
      const range=last?.sheetId===sheetId ? last.range : undefined;
      if (range && range.startRow===row && range.endRow===row && range.endColumn+1===column) {
        range.endColumn=column;
      } else if (range && range.startColumn===column && range.endColumn===column && range.endRow+1===row) {
        range.endRow=row;
      } else styles.push({sheetId,range:{startRow:row,endRow:row,startColumn:column,endColumn:column}});
    }
    if (changeStyle || commands.length!==beforeCount) {
      count++;
      first ??= {before:m.text,after,address};
    }
  }
  if (format) for (const {sheetId,range} of styles) {
    commands.push(formatRangeCommand(sheetId,range,format.style,formatFields[format.part]));
  }
  if (!commands.length) throw new Error("替换前后内容相同。");
  return {commands,first:first!,count,onlyFormat};
}
