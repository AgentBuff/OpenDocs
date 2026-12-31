import { setCellCommand, setCellFormulaCommand } from "@open-office/spreadsheet-ui";
import type { CellModel } from "@open-office/schema/artifact";
import { request, type RevisionAction } from "../api.js";

export type CellInput = { type: "blank" } | { type: "literal"; value: string | number | boolean } | { type: "formula"; value: string };
export type CellChange = {
  version: number;
  createdAt: string;
  authorId: string | null;
  action: RevisionAction;
  before: CellInput | null;
  after: CellInput;
};
export type HistoryAddress = { sheetId: string; row: number; column: number };
export type HistoryPage = { changes: CellChange[]; nextThrough: number | null; revision: number };

export const actionNames = {
  create: "创建", edit: "编辑", undo: "撤销", redo: "重做", restore: "恢复版本", unknown: "留存版本",
} satisfies Record<RevisionAction,string>;

function record(value: unknown): Record<string,unknown> {
  if (!value || typeof value !== "object" || Array.isArray(value)) throw Error("编辑记录无效");
  return value as Record<string,unknown>;
}

function input(value: unknown): CellInput {
  const item = record(value);
  const data = item.value;
  if (item.type === "blank" && data === undefined) return { type:"blank" };
  if (item.type === "formula" && typeof data === "string" && data.startsWith("=")) return {type:"formula", value:data};
  if (item.type === "literal" && (typeof data === "string" || typeof data === "boolean" ||
      (typeof data === "number" && Number.isFinite(data)))) return {type:"literal", value:data};
  throw Error("单元格历史内容无效");
}

export function parseCellHistory(raw: unknown, revision: number, through: number): HistoryPage {
  const page = record(raw);
  const { nextThrough, changes } = page;
  if (page.revision !== revision || !Array.isArray(changes) || changes.length > 20 ||
      !(nextThrough === null || (typeof nextThrough === "number" && Number.isSafeInteger(nextThrough)
        && nextThrough > 0 && nextThrough < through))) throw Error("编辑记录的版本无效");
  let last = through + 1;
  return {revision, nextThrough, changes: changes.map((item): CellChange=>{
    const {version, authorId, createdAt, action, before, after} = record(item);
    if (typeof version !== "number" || !Number.isSafeInteger(version) || version >= last || version <= (nextThrough ?? 0) ||
        !(authorId === null || (typeof authorId === "string" && authorId.length > 0)) ||
        typeof createdAt !== "string" || !Number.isFinite(Date.parse(createdAt)) ||
        typeof action !== "string" || !Object.hasOwn(actionNames, action)) throw Error("编辑记录格式无效");
    last = version;
    return {version, authorId, createdAt, action:action as RevisionAction, before:before===null ? null : input(before), after:input(after)};
  })};
}

export async function readCellHistory(id:string, address:HistoryAddress, revision:number, through:number, signal:AbortSignal) {
  const query = new URLSearchParams({sheetId:address.sheetId, row:String(address.row), column:String(address.column),
    expectedRevision:String(revision), through:String(through)});
  const data = await request<unknown>("/api/artifacts/"+encodeURIComponent(id)+"/spreadsheet-cell-history?"+query, {signal,cache:"no-store"});
  return parseCellHistory(data, revision, through);
}

export function sameInput(cell:CellModel|undefined, value:CellInput) {
  if (value.type === "formula") return cell?.formula === value.value;
  if (cell?.formula != null) return false;
  return value.type === "blank" ? cell?.value == null : cell?.value === value.value;
}

export function restoreInputCommand(address:HistoryAddress, cell:CellModel|undefined, value:CellInput) {
  const {sheetId,row,column} = address;
  // Keep the current links, widget and style. A literal like "=2+2" stays text.
  return value.type === "formula"
    ? setCellFormulaCommand(sheetId,row,column,value.value,cell?.attrs)
    : setCellCommand(sheetId,row,column,value.type==="blank" ? null : value.value,cell?.attrs);
}
