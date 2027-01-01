import { accountStorage } from "../auth/accountStorage.js";
import { useCallback, useEffect, useRef, useState } from "react";
import type { SpreadsheetModel } from "@open-office/schema/artifact";
import type { CellCoordinate } from "@open-office/spreadsheet-ui";

export interface SpreadsheetInputDraft {
  kind: "grid" | "formula";
  sheetId: string;
  cell: CellCoordinate;
  value: string;
  baseline: string;
}
export function spreadsheetCellText(model: SpreadsheetModel | null, sheetId: string, target: CellCoordinate): string {
  const cell = model?.sheets.find(sheet => sheet.id === sheetId)?.cells.find(cell => cell.row === target.row && cell.column === target.column);
  if (cell?.formula) return cell.formula;
  return cell?.value === null || cell?.value === undefined ? "" : String(cell.value);
}
function valid(value: unknown): value is SpreadsheetInputDraft {
  const d = value as SpreadsheetInputDraft | null;
  return Boolean(d && ["grid", "formula"].includes(d.kind) && typeof d.sheetId === "string" && typeof d.value === "string" && typeof d.baseline === "string"
    && Number.isSafeInteger(d.cell?.row) && d.cell.row >= 0 && Number.isSafeInteger(d.cell?.column) && d.cell.column >= 0);
}
const sameTarget = (a: SpreadsheetInputDraft, sheetId: string, cell: CellCoordinate) => a.sheetId === sheetId && a.cell.row === cell.row && a.cell.column === cell.column;

/** An unfinished input is UI state, separate from canonical cells and durable semantic transactions. */
export function useSpreadsheetInputDraft(id: string, owner: string, model: SpreadsheetModel | null, enabled: boolean, readState: () => { memoryOnly?: boolean; pendingCount: number; saving: boolean }) {
  const storage = accountStorage();
  const key = `open-office:input-draft:v1:${encodeURIComponent(id)}:${encodeURIComponent(owner)}:spreadsheet`;
  const [draft, setDraft] = useState<SpreadsheetInputDraft | null>(null);
  const [restored, setRestored] = useState<SpreadsheetInputDraft | null>(null);
  const [warning, setWarning] = useState<string | null>(null);
  const ref = useRef<SpreadsheetInputDraft | null>(null);
  useEffect(() => {
    ref.current = null; setDraft(null); setRestored(null);
    if (!enabled) return;
    try {
      const raw = storage.getItem(key);
      if (!raw) return;
      const stored: unknown = JSON.parse(raw);
      if (!valid(stored)) throw new Error("invalid input draft");
      ref.current = stored; setDraft(stored); setRestored(stored);
    } catch { setWarning("无法读取本机单元格输入草稿，原始记录已保留。"); }
  }, [key, enabled]);
  const save = useCallback((next: SpreadsheetInputDraft) => {
    try { if (enabled && !readState().memoryOnly) storage.setItem(key, JSON.stringify(next)); setWarning(null); }
    catch { setWarning("输入草稿无法保存到本机，请保持页面打开并完成保存。"); }
    ref.current = next; setDraft(next);
  }, [key, enabled, readState]);
  const update = useCallback((kind: SpreadsheetInputDraft["kind"], sheetId: string, cell: CellCoordinate, value: string, initialBaseline?: string) => {
    const current = ref.current;
    const baseline = current && sameTarget(current, sheetId, cell) ? current.baseline : initialBaseline ?? spreadsheetCellText(model, sheetId, cell);
    save({ kind, sheetId, cell: { ...cell }, value, baseline });
  }, [model, save]);
  const clear = useCallback(() => {
    try { if (enabled) storage.removeItem(key); } catch { setWarning("无法清除本机输入草稿。"); }
    ref.current = null; setDraft(null); setRestored(null);
  }, [key, enabled]);
  const clearIf = useCallback((sheetId: string, cell: CellCoordinate, value: string) => {
    const current = ref.current;
    if (current && sameTarget(current, sheetId, cell) && current.value === value) clear();
  }, [clear]);
  const currentText = draft ? spreadsheetCellText(model, draft.sheetId, draft.cell) : "";
  const missingSheet = Boolean(draft && model && !model.sheets.some(sheet => sheet.id === draft.sheetId));
  const conflicted = Boolean(draft && (missingSheet || draft.baseline !== currentText && draft.value !== currentText));
  const acceptRemoteBaseline = useCallback(() => { if (ref.current && !missingSheet) save({ ...ref.current, baseline: currentText }); }, [currentText, missingSheet, save]);
  const confirmLeave = useCallback(() => {
    const state = readState();
    const input = ref.current;
    if (!state.memoryOnly || (!state.pendingCount && !state.saving && (!input || input.value === input.baseline))) return true;
    return window.confirm("此表格不保存离线副本。离开页面可能丢失未同步的更改，仍要离开吗？");
  }, [readState]);
  const protectInput = enabled && readState().memoryOnly && draft?.value !== draft?.baseline;
  useEffect(() => {
    if (!protectInput && !(warning && draft)) return;
    const guard = (event: BeforeUnloadEvent) => { event.preventDefault(); event.returnValue = ""; };
    window.addEventListener("beforeunload", guard);
    return () => window.removeEventListener("beforeunload", guard);
  }, [warning, Boolean(draft), protectInput]);
  return { confirmLeave, draft, restored, update, clear, clearIf, conflicted, currentText, missingSheet, acceptRemoteBaseline, warning };
}
