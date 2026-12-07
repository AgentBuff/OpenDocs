import { documentSelectionRoot, scalarOffsetWithin } from "./blockSelection.js";
import type { TypingCaret } from "../runtime/typingStyle.js";

/** Renderer-owned caret coordinates; never a writable document model. */
export function readTypingCaret(root: HTMLElement | null = documentSelectionRoot()): TypingCaret | null {
  const selection = window.getSelection();
  if (!root || !selection?.rangeCount || !selection.isCollapsed) return null;
  const range = selection.getRangeAt(0);
  const element = range.startContainer instanceof Element ? range.startContainer : range.startContainer.parentElement;
  const editable = element?.closest<HTMLElement>(".block-row__content[contenteditable], [data-table-cell-id][contenteditable]");
  if (!editable || editable.getAttribute("contenteditable") === "false" || !root.contains(editable)) return null;
  const blockId = editable.closest<HTMLElement>("[data-block-id]")?.dataset.blockId;
  if (!blockId) return null;
  return {
    blockId,
    ...(editable.dataset.tableRowId && editable.dataset.tableCellId
      ? { rowId: editable.dataset.tableRowId, cellId: editable.dataset.tableCellId }
      : {}),
    offset: scalarOffsetWithin(editable, range.startContainer, range.startOffset),
    forward: range.startOffset === 0,
  };
}

