import { useCallback, useMemo, useRef, useState, type RefObject } from "react";

import { flushSync } from "react-dom";
import type { TableBlock } from "@open-office/schema/artifact";

import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import { restoreTableCellTextSelection, type TableCellTextSelection } from "../../utils/blockSelection.js";
import { tableCommandSelection, tableTextAttrsToInlinePatch } from "./commands.js";
import { concatRichText, sliceRichText } from "../richText.js";
import { cellPlainText, rangeImages } from "./cellImages.js";
import { containsPictureMarkup } from "../../interaction/officePictures.js";
import { readTextClipboard, writeTextClipboard } from "../clipboard.js";
import {
  canMergeTableSelection,
  tableAxisSpan,
  tableInnerEdges,
  mergedRangeForSelection,
  mergeableTableRange,
  tableCellTextSelectionFormatState,
  tableSelectionFormatState,
  tableSelectionText,
  type TableFormatState,
  type TableSelection,
} from "./model.js";

const EMPTY_TABLE_FORMAT_STATE: TableFormatState = {
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  fontSize: null,
  textColor: null,
  shadingColor: null,
  fillColor: null,
  horizontalAlign: null,
  verticalAlign: null,
};

/**
 * The sole command coordinator for a selected table. It converts the
 * transient stable-id selection into semantic session commands, allowing the
 * context menu and floating toolbar to share exactly the same mutation path.
 */
export function useTableCommandController({
  blockId,
  table,
  selection,
  cellTextSelection,
  pasteTextSelection,
  session,
  rootRef,
  commitSelection,
  onDismiss,
}: {
  blockId: string;
  table: TableBlock | null;
  selection: TableSelection | null;
  cellTextSelection: TableCellTextSelection | null;
  pasteTextSelection?: TableCellTextSelection | null;
  session: BlockSessionApi;
  rootRef: RefObject<HTMLDivElement | null>;
  commitSelection: (selection: TableSelection | null) => TableSelection | null;
  onDismiss: () => void;
}) {
  const [clipboardError, setClipboardError] = useState<string | null>(null);
  const clipboardPending = useRef(false);
  const innerEdges = useMemo(() => table && selection ? tableInnerEdges(table, selection) : undefined, [table, selection]);
  const splitRange = useMemo(() => table ? mergedRangeForSelection(table, selection) : null, [selection, table]);
  const canMerge = useMemo(() => table ? canMergeTableSelection(table, selection) : false, [selection, table]);
  const formatState = useMemo(() => table
    ? tableCellTextSelectionFormatState(table, cellTextSelection) ?? tableSelectionFormatState(table, selection)
    : EMPTY_TABLE_FORMAT_STATE, [cellTextSelection, selection, table]);

  const insertAtSelection = useCallback((direction: "before" | "after", axis: "row" | "column" = selection?.kind === "column" ? "column" : "row") => {
    if (!table || !selection) return;
    const span = tableAxisSpan(table, selection, axis);
    if (!span) return;
    const index = direction === "before" ? span[0] : span[1] + 1;
    if (axis === "row") session.insertTableRow(blockId, index);
    else session.insertTableColumn(blockId, index);
    onDismiss();
  }, [blockId, onDismiss, selection, session, table]);

  const deleteSelection = useCallback((axis: "row" | "column") => {
    if (!table || !selection) return;
    const span = tableAxisSpan(table, selection, axis);
    const items = axis === "row" ? table.rows : table.columns;
    if (!span || span[1] - span[0] + 1 >= items.length) return;
    const commands = items.slice(span[0], span[1] + 1).reverse().map(({ id }) => axis === "row"
      ? { type: "deleteTableRow" as const, blockId, rowId: id }
      : { type: "deleteTableColumn" as const, blockId, columnId: id });
    if (session.applyTableProperties(blockId, JSON.stringify(table), commands)) {
      commitSelection(null);
      onDismiss();
    }
  }, [blockId, commitSelection, onDismiss, selection, session, table]);

  const copySelection = useCallback(async () => {
    if (!table || !selection || clipboardPending.current) return;
    clipboardPending.current = true;
    setClipboardError(null);
    try {
      const cell = cellTextSelection && table.rows.find((row) => row.id === cellTextSelection.rowId)?.cells.find((item) => item.id === cellTextSelection.cellId);
      const content = cell && cellTextSelection ? sliceRichText(cell.content, cellTextSelection.start, cellTextSelection.end) : undefined;
      const images = cell && cellTextSelection ? rangeImages(cell, cellTextSelection.start, cellTextSelection.end, true) : undefined;
      await writeTextClipboard(content ? cellPlainText({ content, images }) : tableSelectionText(table, selection), content, images, session.assetUrl);
      onDismiss();
    } catch {
      setClipboardError("复制失败，请检查剪贴板权限或使用键盘复制。");
    } finally { clipboardPending.current = false; }
  }, [cellTextSelection, onDismiss, selection, session.assetUrl, table]);

  const cutSelection = useCallback(async () => {
    if (!table || !selection || clipboardPending.current) return;
    clipboardPending.current = true;
    setClipboardError(null);
    try {
      const original = JSON.stringify(table);
      const cell = cellTextSelection && table.rows.find((row) => row.id === cellTextSelection.rowId)?.cells.find((item) => item.id === cellTextSelection.cellId);
      const content = cell && cellTextSelection ? sliceRichText(cell.content, cellTextSelection.start, cellTextSelection.end) : undefined;
      const images = cell && cellTextSelection ? rangeImages(cell, cellTextSelection.start, cellTextSelection.end, true) : undefined;
      await writeTextClipboard(content ? cellPlainText({ content, images }) : tableSelectionText(table, selection), content, images, session.assetUrl);
      const current = session.projection.getBlock(blockId)?.data;
      if (current?.type !== "table" || JSON.stringify(current.data) !== original) {
        setClipboardError("表格已变化，已复制原选区，请重新选择后剪切。");
        return;
      }
      if (cell && cellTextSelection) {
        flushSync(() => session.updateTableCell(blockId, cellTextSelection.rowId, cell.id, concatRichText(
          sliceRichText(cell.content, 0, cellTextSelection.start),
          sliceRichText(cell.content, cellTextSelection.end, Array.from(cell.content.text).length),
        ), false, rangeImages(cell, cellTextSelection.start, cellTextSelection.end, false)));
      } else {
        // Cutting contents must preserve the table structure and stable IDs.
        flushSync(() => session.clearTableCells(blockId, selection));
      }
      onDismiss();
    } catch {
      setClipboardError("剪切失败，原内容已保留。请检查剪贴板权限。");
    } finally { clipboardPending.current = false; }
  }, [blockId, cellTextSelection, onDismiss, selection, session, table]);

  const mergeSelection = useCallback(() => {
    if (!table) return;
    const range = mergeableTableRange(table, selection);
    if (!canMerge || !range) return;
    session.mergeTableCells(blockId, range);
    // Keep the persisted merge range selected so Split is immediately the
    // available follow-up action.
    commitSelection({ kind: "range", ...range });
    onDismiss();
  }, [blockId, canMerge, commitSelection, onDismiss, selection, session, table]);

  const pasteSelection = useCallback(async () => {
    if (!table || !selection || clipboardPending.current) return;
    clipboardPending.current = true;
    setClipboardError(null);
    const original = JSON.stringify(table);
    try {
      const { text, html, images, rtf } = await readTextClipboard(selection.kind !== "cell");
      const current = session.projection.getBlock(blockId)?.data;
      if (current?.type !== "table" || JSON.stringify(current.data) !== original) throw new Error("表格已变化，请重新选择后粘贴，原内容已保留");
      const cell = pasteTextSelection && table.rows.find((row) => row.id === pasteTextSelection.rowId)?.cells.find((item) => item.id === pasteTextSelection.cellId);
      if (containsPictureMarkup(html) || images?.length) {
        if (!cell || !pasteTextSelection) throw new Error("请先在目标单元格中放置光标。");
        const { rowId, cellId, start, end } = pasteTextSelection;
        const focus = await session.pasteRichContent(html, {
          start: { blockId, rowId, cellId, offset: start }, end: { blockId, rowId, cellId, offset: end },
        }, images, rtf);
        if (!focus) return;
        onDismiss();
        requestAnimationFrame(() => {
          if (rootRef.current) restoreTableCellTextSelection(rootRef.current, { rowId, cellId, start: focus.offset, end: focus.offset });
        });
        return;
      }
      if (!text) throw new Error("剪贴板中没有可粘贴的文字");
      if (cell && pasteTextSelection && !text.includes("\t")) {
        // Commit the editable DOM before blur/autosave can capture the pre-paste draft.
        flushSync(() => session.updateTableCell(blockId, pasteTextSelection.rowId, cell.id, concatRichText(
          sliceRichText(cell.content, 0, pasteTextSelection.start), { text, runs: [] },
          sliceRichText(cell.content, pasteTextSelection.end, Array.from(cell.content.text).length),
        ), false, rangeImages(cell, pasteTextSelection.start, pasteTextSelection.end, false)));
      } else if (!flushSync(() => session.pasteTableCells(blockId, selection, text))) return;
      onDismiss();
    } catch (error) {
      setClipboardError(error instanceof Error ? error.message : "读取剪贴板失败，原内容已保留。请使用键盘粘贴。");
    } finally { clipboardPending.current = false; }
  }, [blockId, onDismiss, pasteTextSelection, rootRef, selection, session, table]);

  const splitSelection = useCallback(() => {
    if (!splitRange) return;
    session.splitTableCells(blockId, splitRange);
    onDismiss();
  }, [blockId, onDismiss, session, splitRange]);

  const applyBorderPreset = useCallback((
    preset: Parameters<BlockSessionApi["applyTableBorderPreset"]>[2],
    border?: Parameters<BlockSessionApi["applyTableBorderPreset"]>[3],
  ) => {
    if (!selection || !innerEdges) return;
    if (preset === "innerHorizontal" && !innerEdges.horizontal ||
        preset === "innerVertical" && !innerEdges.vertical ||
        preset === "inner" && !innerEdges.horizontal && !innerEdges.vertical) return;
    session.applyTableBorderPreset(blockId, tableCommandSelection(selection), preset, border);
    onDismiss();
  }, [blockId, innerEdges, onDismiss, selection, session]);

  const formatSelection = useCallback((patch: {
    textAttrs?: Record<string, unknown>;
    fillColor?: string | null;
    horizontalAlign?: "left" | "center" | "right";
    verticalAlign?: "top" | "middle" | "bottom";
  }) => {
    if (!selection) return;
    const inlinePatch = cellTextSelection && patch.textAttrs
      ? tableTextAttrsToInlinePatch(patch.textAttrs)
      : null;
    if (cellTextSelection && patch.textAttrs && !inlinePatch) {
      session.reportError("无法应用所选文字的格式。");
      return;
    }
    if (cellTextSelection && inlinePatch) {
      session.patchTableCellInlineRange(
        blockId,
        cellTextSelection.rowId,
        cellTextSelection.cellId,
        { start: cellTextSelection.start, end: cellTextSelection.end },
        inlinePatch,
      );
      requestAnimationFrame(() => {
        if (rootRef.current) restoreTableCellTextSelection(rootRef.current, cellTextSelection);
      });
    } else {
      session.formatTableCells(blockId, tableCommandSelection(selection), patch);
    }
    onDismiss();
  }, [blockId, cellTextSelection, onDismiss, rootRef, selection, session]);

  return {
    clipboardError,
    clearClipboardError: () => setClipboardError(null),
    innerEdges,
    canMerge,
    canSplit: splitRange !== null,
    formatState,
    insertAtSelection,
    deleteSelection,
    copySelection,
    pasteSelection,
    cutSelection,
    mergeSelection,
    splitSelection,
    applyBorderPreset,
    formatSelection,
  };
}
