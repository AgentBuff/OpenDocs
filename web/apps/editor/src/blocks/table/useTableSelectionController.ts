import { continueAfterBlock } from "../behaviors/blockContinuation.js";
import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type KeyboardEvent,
  type ClipboardEvent,
  type PointerEvent,
  type RefObject,
} from "react";

import type { TableBlock } from "@open-office/schema/artifact";
import { flushSync } from "react-dom";
import type { BlockSessionApi } from "../../hooks/useBlockSession.js";

import { readTableCellTextSelection, type TableCellTextSelection } from "../../utils/blockSelection.js";
import {
  normalizeTableSelection,
  selectionStillExists,
  shouldPromotePointerToTableRange,
  tableSelectionText,
  selectionIncludesCell,
  type TableSelection,
} from "./model.js";

// React portal events bubble through the table wrapper. Typing, Space,
// paste and cut inside a popup must never replace a selected rectangle.
function fromGrid(event: KeyboardEvent<HTMLDivElement> | ClipboardEvent<HTMLDivElement>) {
  return event.target instanceof Element && event.currentTarget.contains(event.target)
    && !event.target.closest(".block-table__selection-toolbar");
}

interface CellAddress {
  rowId: string;
  columnId: string;
  cellId: string;
}

interface CellDrag {
  anchorRowId: string;
  anchorColumnId: string;
  pointerId: number;
  startX: number;
  startY: number;
  canStartRange: boolean;
  active: boolean;
}

/**
 * Owns the ephemeral, stable-id selection state of one table. The document
 * model never receives browser coordinates: pointer and keyboard gestures are
 * reduced here to row/column ids before the view publishes them to the shared
 * interaction store.
 */
export function useTableSelectionController({
  table,
  rootRef,
  onSelectionChange,
  blockId,
  session,
}: {
  table: TableBlock | null;
  rootRef: RefObject<HTMLDivElement | null>;
  onSelectionChange?: (selection: TableSelection | null) => void;
  blockId: string;
  session: BlockSessionApi;
}) {
  const [selection, setSelection] = useState<TableSelection | null>(null);
  const [cellTextSelection, setCellTextSelection] = useState<TableCellTextSelection | null>(null);
  const [isCellSelecting, setIsCellSelecting] = useState(false);
  const selectionRef = useRef<TableSelection | null>(null);
  const pointerSelectionRef = useRef<TableSelection | null>(null);
  const cellDragRef = useRef<CellDrag | null>(null);

  const commitSelection = useCallback((next: TableSelection | null): TableSelection | null => {
    const normalized = next && table ? normalizeTableSelection(table, next) : next;
    selectionRef.current = normalized;
    setSelection(normalized);
    return normalized;
  }, [table]);

  const selectSelection = useCallback((next: TableSelection) => {
    const normalized = commitSelection(next);
    pointerSelectionRef.current = normalized;
    return normalized;
  }, [commitSelection]);

  const selectCell = useCallback((address: CellAddress, extend: boolean) => {
    const current = selectionRef.current;
    if (!table || !extend || !current || (current.kind !== "cell" && current.kind !== "range")) {
      return selectSelection({ kind: "cell", rowId: address.rowId, cellId: address.cellId });
    }
    let startRowId = address.rowId;
    let startColumnId = address.columnId;
    if (current.kind === "range") {
      startRowId = current.startRowId;
      startColumnId = current.startColumnId;
    } else {
      const selectedRow = table.rows.find((row) => row.id === current.rowId);
      const selectedCellIndex = selectedRow?.cells.findIndex((cell) => cell.id === current.cellId) ?? -1;
      const selectedColumn = table.columns[selectedCellIndex];
      if (!selectedRow || !selectedColumn) return selectSelection({ kind: "cell", rowId: address.rowId, cellId: address.cellId });
      startRowId = selectedRow.id;
      startColumnId = selectedColumn.id;
    }
    return selectSelection({
      kind: "range",
      startRowId,
      endRowId: address.rowId,
      startColumnId,
      endColumnId: address.columnId,
    });
  }, [selectSelection, table]);

  const finishCellDrag = useCallback(() => {
    cellDragRef.current = null;
    setIsCellSelecting(false);
  }, []);

  useEffect(() => {
    const extendCellDrag = (event: globalThis.PointerEvent) => {
      const drag = cellDragRef.current;
      const root = rootRef.current;
      if (!drag || drag.pointerId !== event.pointerId || !root || !table) return;
      const target = document.elementFromPoint(event.clientX, event.clientY);
      const cell = target instanceof Element ? target.closest<HTMLElement>("[data-table-cell-id]") : null;
      if (!cell || !root.contains(cell)) return;
      const rowId = cell.dataset.tableRowId;
      const columnId = cell.dataset.tableColumnId;
      if (!rowId || !columnId) return;
      const sameCell = rowId === drag.anchorRowId && columnId === drag.anchorColumnId;
      if (!drag.active && !shouldPromotePointerToTableRange({
        canStartRange: drag.canStartRange, sameCell, startX: drag.startX, startY: drag.startY, currentX: event.clientX, currentY: event.clientY,
      })) return;
      if (!drag.active) {
        drag.active = true;
        setIsCellSelecting(true);
        window.getSelection()?.removeAllRanges();
      }
      event.preventDefault();
      selectSelection({
        kind: "range",
        startRowId: drag.anchorRowId,
        endRowId: rowId,
        startColumnId: drag.anchorColumnId,
        endColumnId: columnId,
      });
    };
    window.addEventListener("pointermove", extendCellDrag);
    window.addEventListener("pointerup", finishCellDrag);
    window.addEventListener("pointercancel", finishCellDrag);
    return () => {
      window.removeEventListener("pointermove", extendCellDrag);
      window.removeEventListener("pointerup", finishCellDrag);
      window.removeEventListener("pointercancel", finishCellDrag);
    };
  }, [finishCellDrag, rootRef, selectSelection, table]);

  const onCellPointerDown = useCallback((event: PointerEvent<HTMLTableCellElement>, address: CellAddress) => {
    if (event.button !== 0 || !table) return;
    const startedOnCellSurface = event.target === event.currentTarget;
    let anchorRowId = address.rowId;
    let anchorColumnId = address.columnId;
    const current = selectionRef.current;
    if (event.shiftKey && current) {
      if (current.kind === "range") {
        anchorRowId = current.startRowId;
        anchorColumnId = current.startColumnId;
      } else if (current.kind === "cell") {
        anchorRowId = current.rowId;
        const anchorRow = table.rows.find((row) => row.id === current.rowId);
        const anchorCellIndex = anchorRow?.cells.findIndex((cell) => cell.id === current.cellId) ?? -1;
        anchorColumnId = anchorCellIndex >= 0 ? table.columns[anchorCellIndex]?.id ?? address.columnId : address.columnId;
      }
    }
    if (!event.shiftKey) {
      cellDragRef.current = {
        anchorRowId: address.rowId, anchorColumnId: address.columnId, pointerId: event.pointerId,
        startX: event.clientX, startY: event.clientY, canStartRange: startedOnCellSurface, active: false,
      };
      setIsCellSelecting(false);
      selectCell(address, false);
      return;
    }
    event.preventDefault();
    event.stopPropagation();
    const isRange = anchorRowId !== address.rowId || anchorColumnId !== address.columnId;
    cellDragRef.current = {
      anchorRowId, anchorColumnId, pointerId: event.pointerId, startX: event.clientX, startY: event.clientY,
      canStartRange: true, active: isRange,
    };
    if (isRange) {
      selectCell(address, true);
      setIsCellSelecting(true);
    } else {
      selectCell(address, false);
    }
  }, [selectCell, table]);

  const onCellPointerEnter = useCallback((event: PointerEvent<HTMLTableCellElement>, address: CellAddress) => {
    const drag = cellDragRef.current;
    if (!drag || drag.pointerId !== event.pointerId) return;
    const sameCell = address.rowId === drag.anchorRowId && address.columnId === drag.anchorColumnId;
    if (!drag.active && !shouldPromotePointerToTableRange({
      canStartRange: drag.canStartRange, sameCell, startX: drag.startX, startY: drag.startY, currentX: event.clientX, currentY: event.clientY,
    })) return;
    if (!drag.active) {
      drag.active = true;
      setIsCellSelecting(true);
      window.getSelection()?.removeAllRanges();
    }
    event.preventDefault();
    selectSelection({
      kind: "range",
      startRowId: drag.anchorRowId,
      endRowId: address.rowId,
      startColumnId: drag.anchorColumnId,
      endColumnId: address.columnId,
    });
  }, [selectSelection]);

  const onCellFocus = useCallback((address: CellAddress) => {
    const pointerSelection = pointerSelectionRef.current;
    pointerSelectionRef.current = null;
    const pointerCommittedThisCell = pointerSelection?.kind === "cell"
      && pointerSelection.rowId === address.rowId && pointerSelection.cellId === address.cellId;
    if (!pointerCommittedThisCell && pointerSelection?.kind !== "range" && !selectionRef.current) {
      commitSelection({ kind: "cell", rowId: address.rowId, cellId: address.cellId });
    }
  }, [commitSelection]);

  const onCellKeyDown = useCallback((event: KeyboardEvent<HTMLTableCellElement>, address: CellAddress) => {
    if (!table || event.defaultPrevented || event.nativeEvent.isComposing || event.keyCode === 229) return;
    if (event.key === "Enter" && (event.ctrlKey || event.metaKey) && !event.shiftKey && !event.altKey && !session.state.editingLocked) {
      event.preventDefault();
      if (!event.repeat) continueAfterBlock(session, blockId);
      return;
    }
    if (event.key === "Tab") {
      const cells = Array.from(rootRef.current?.querySelectorAll<HTMLTableCellElement>("[data-table-cell-id]") ?? []);
      const index = cells.indexOf(event.currentTarget);
      const next = cells[index + (event.shiftKey ? -1 : 1)];
      if (!next) {
        if (event.shiftKey || index !== cells.length - 1) return;
        event.preventDefault();
        flushSync(() => session.insertTableRow(blockId));
        const added = rootRef.current?.querySelectorAll<HTMLTableCellElement>("[data-table-cell-id]")[cells.length];
        if (added?.dataset.tableRowId && added.dataset.tableCellId) {
          commitSelection({ kind: "cell", rowId: added.dataset.tableRowId, cellId: added.dataset.tableCellId });
          focusCellText(added);
        }
        return;
      }
      const rowId = next.dataset.tableRowId;
      const cellId = next.dataset.tableCellId;
      if (!rowId || !cellId) return;
      event.preventDefault();
      commitSelection({ kind: "cell", rowId, cellId });
      focusCellText(next);
      return;
    }
    if (!event.shiftKey && !event.altKey && !event.ctrlKey && !event.metaKey && (event.key === "ArrowUp" || event.key === "ArrowDown")) {
      const direction = event.key === "ArrowUp" ? -1 : 1;
      if (isCaretAtVerticalCellEdge(event.currentTarget, direction)) {
        const rowIndex = table.rows.findIndex((row) => row.id === address.rowId);
        const row = table.rows[rowIndex];
        const cellIndex = row?.cells.findIndex((cell) => cell.id === address.cellId) ?? -1;
        const nextRowIndex = rowIndex + direction;
        if (direction === 1 && cellIndex >= 0 && nextRowIndex === table.rows.length && selectionRef.current?.kind === "cell" && !session.state.editingLocked) {
          event.preventDefault();
          if (!event.repeat) continueAfterBlock(session, blockId, "down");
          return;
        }
        if (rowIndex >= 0 && cellIndex >= 0 && nextRowIndex >= 0 && nextRowIndex < table.rows.length) {
          const nextRow = table.rows[nextRowIndex];
          const nextCell = nextRow?.cells[Math.min(cellIndex, nextRow.cells.length - 1)];
          const nextElement = nextCell
            ? Array.from(rootRef.current?.querySelectorAll<HTMLTableCellElement>("[data-table-cell-id]") ?? [])
              .find((element) => element.dataset.tableCellId === nextCell.id)
            : null;
          if (nextRow && nextCell && nextElement) {
            event.preventDefault();
            commitSelection({ kind: "cell", rowId: nextRow.id, cellId: nextCell.id });
            focusCellText(nextElement);
            return;
          }
        }
      }
    }
    if (!event.shiftKey || !["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(event.key)) return;
    // A text-editing caret owns Shift+Arrow. Grid extension starts on an empty
    // cell or continues an explicit rectangular selection.
    if (selectionRef.current?.kind === "cell" && event.currentTarget.textContent) return;
    const rowIndex = table.rows.findIndex((row) => row.id === address.rowId);
    const row = table.rows[rowIndex];
    const cellIndex = row?.cells.findIndex((cell) => cell.id === address.cellId) ?? -1;
    if (rowIndex < 0 || cellIndex < 0) return;
    const rowDelta = event.key === "ArrowUp" ? -1 : event.key === "ArrowDown" ? 1 : 0;
    const columnDelta = event.key === "ArrowLeft" ? -1 : event.key === "ArrowRight" ? 1 : 0;
    const nextRowIndex = Math.max(0, Math.min(table.rows.length - 1, rowIndex + rowDelta));
    const nextColumnIndex = Math.max(0, Math.min(table.columns.length - 1, cellIndex + columnDelta));
    if (nextRowIndex === rowIndex && nextColumnIndex === cellIndex) return;
    const current = selectionRef.current;
    const anchor = current?.kind === "range"
      ? current
      : { startRowId: address.rowId, startColumnId: table.columns[cellIndex].id };
    const nextRow = table.rows[nextRowIndex];
    const nextColumn = table.columns[nextColumnIndex];
    selectSelection({
      kind: "range",
      startRowId: anchor.startRowId,
      endRowId: nextRow.id,
      startColumnId: anchor.startColumnId,
      endColumnId: nextColumn.id,
    });
    event.preventDefault();
    const nextCell = nextRow.cells[nextColumnIndex];
    const nextElement = Array.from(rootRef.current?.querySelectorAll<HTMLTableCellElement>("[data-table-cell-id]") ?? [])
      .find((element) => element.dataset.tableCellId === nextCell.id);
    nextElement?.focus({ preventScroll: true });
  }, [blockId, commitSelection, rootRef, selectSelection, session, table]);

  const firstSelectedCell = useCallback((current: TableSelection) => {
    if (!table) return null;
    return Array.from(rootRef.current?.querySelectorAll<HTMLTableCellElement>("[data-table-cell-id]") ?? [])
      .find((cell) => selectionIncludesCell(table, current, cell.dataset.tableRowId ?? "", cell.dataset.tableColumnId ?? "", cell.dataset.tableCellId ?? "")) ?? null;
  }, [rootRef, table]);

  const replaceGrid = useCallback((text: string) => {
    const current = selectionRef.current;
    if (!current) return false;
    const target = firstSelectedCell(current);
    let applied = false;
    flushSync(() => { applied = session.pasteTableCells(blockId, current, text); });
    if (applied && target?.dataset.tableRowId && target.dataset.tableCellId) {
      commitSelection({ kind: "cell", rowId: target.dataset.tableRowId, cellId: target.dataset.tableCellId });
      focusCellText(target);
    }
    return applied;
  }, [blockId, commitSelection, firstSelectedCell, session]);

  const onGridKeyDown = useCallback((event: KeyboardEvent<HTMLDivElement>) => {
    if (!fromGrid(event)) return;
    const current = selectionRef.current;
    if (event.defaultPrevented || event.nativeEvent.isComposing || event.keyCode === 229 || !current || current.kind === "cell" || session.state.editingLocked) return;
    if (event.key === "Escape") {
      event.preventDefault(); event.stopPropagation();
      commitSelection(null);
      return;
    }
    if (event.key === "Delete" || event.key === "Backspace") {
      event.preventDefault(); event.stopPropagation();
      window.getSelection()?.removeAllRanges();
      session.clearTableCells(blockId, current);
    } else if (event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey) {
      event.preventDefault(); event.stopPropagation();
      replaceGrid(event.key);
    }
  }, [blockId, commitSelection, replaceGrid, session]);

  const onGridCopy = useCallback((event: ClipboardEvent<HTMLDivElement>, cut = false) => {
    if (!fromGrid(event)) return;
    const current = selectionRef.current;
    if (!table || !current || current.kind === "cell") return;
    event.preventDefault(); event.stopPropagation();
    event.clipboardData.setData("text/plain", tableSelectionText(table, current));
    if (cut && !session.state.editingLocked) session.clearTableCells(blockId, current);
  }, [blockId, session, table]);

  const onGridPaste = useCallback((event: ClipboardEvent<HTMLDivElement>) => {
    if (!fromGrid(event)) return;
    const current = selectionRef.current;
    if (!current || session.state.editingLocked) return;
    // An unsupported clipboard payload is not an empty text replacement.
    if (!event.clipboardData.types.includes("text/plain")) {
      if (current.kind !== "cell") {
        event.preventDefault(); event.stopPropagation();
        session.reportError("此选区暂只支持粘贴文本或表格数据，原内容已保留");
      }
      return;
    }
    const text = event.clipboardData.getData("text/plain");
    if (current.kind === "cell" && !text.includes("\t")) return;
    event.preventDefault(); event.stopPropagation();
    replaceGrid(text);
  }, [replaceGrid, session]);

  useEffect(() => {
    if (table && selection && !selectionStillExists(table, selection)) commitSelection(null);
  }, [commitSelection, selection, table]);

  useEffect(() => {
    onSelectionChange?.(selection);
  }, [onSelectionChange, selection]);

  useEffect(() => {
    const updateCellTextSelection = () => {
      const root = rootRef.current;
      if (!root || !selection || selection.kind !== "cell") {
        setCellTextSelection(null);
        return;
      }
      const next = readTableCellTextSelection(root);
      setCellTextSelection(next?.cellId === selection.cellId ? next : null);
    };
    updateCellTextSelection();
    document.addEventListener("selectionchange", updateCellTextSelection);
    document.addEventListener("keyup", updateCellTextSelection);
    return () => {
      document.removeEventListener("selectionchange", updateCellTextSelection);
      document.removeEventListener("keyup", updateCellTextSelection);
    };
  }, [rootRef, selection]);

  return {
    selection,
    cellTextSelection,
    isCellSelecting,
    commitSelection,
    selectSelection,
    onCellFocus,
    onCellPointerDown,
    onCellPointerEnter,
    onCellKeyDown,
    onGridKeyDown,
    onGridCopy,
    onGridPaste,
  };
}

function isCaretAtVerticalCellEdge(cell: HTMLTableCellElement, direction: -1 | 1): boolean {
  const text = cell.textContent ?? "";
  if (!text) return true;
  const sel = window.getSelection();
  if (!sel || !sel.isCollapsed || sel.rangeCount === 0) return false;
  const range = sel.getRangeAt(0);
  if (!cell.contains(range.startContainer)) return false;
  const caretRect = range.getClientRects()[0] ?? range.getBoundingClientRect();
  if (!caretRect || (caretRect.width === 0 && caretRect.height === 0)) {
    return !text.includes("\n");
  }
  const cellRect = cell.getBoundingClientRect();
  const computed = window.getComputedStyle(cell);
  const padTop = Number.parseFloat(computed.paddingTop) || 8;
  const padBottom = Number.parseFloat(computed.paddingBottom) || 8;
  const lineAllowance = Math.max(caretRect.height * 0.75, 10);
  if (direction < 0) return caretRect.top <= cellRect.top + padTop + lineAllowance;
  return caretRect.bottom >= cellRect.bottom - padBottom - lineAllowance;
}

function focusCellText(element: HTMLTableCellElement) {
  element.focus({ preventScroll: true });
  const range = document.createRange();
  range.selectNodeContents(element);
  range.collapse(false);
  const selection = window.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(range);
}
