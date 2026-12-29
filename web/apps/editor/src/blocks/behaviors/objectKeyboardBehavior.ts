import { continueAfterBlock } from "./blockContinuation.js";
import type { KeyboardEvent } from "react";

import type { DocumentBlock } from "@open-office/schema/artifact";

import type { BlockSessionApi } from "../../hooks/useBlockSession.js";

type CursorEdge = "start" | "end";

function canHostTextCursor(block: DocumentBlock | null): block is DocumentBlock {
  return block !== null
    && block.content !== null
    && block.data.type !== "image"
    && block.data.type !== "table"
    && block.data.type !== "code"
    && block.kind.type !== "divider";
}

function focusEditableBlock(id: string, edge: CursorEdge) {
  const focus = (remainingFrames: number) => requestAnimationFrame(() => {
    const target = document.querySelector<HTMLElement>(`[data-block-id="${id}"] [contenteditable="true"]`);
    if (!target) {
      if (remainingFrames > 0) focus(remainingFrames - 1);
      return;
    }
    target.focus();
    const selection = window.getSelection();
    if (!selection) return;
    const range = document.createRange();
    range.selectNodeContents(target);
    range.collapse(edge === "start");
    selection.removeAllRanges();
    selection.addRange(range);
  });
  // Structural commands and the virtual root list commit in separate React
  // frames. Retrying briefly makes focus recovery deterministic without
  // forcing the renderer to synchronously mutate DOM ownership.
  focus(3);
}

/**
 * Semantic object navigation shared by image and future embedded blocks.
 * There is no object-local model here: sibling resolution is read-only and
 * paragraph insertion delegates to the existing session command boundary.
 */
export function createObjectKeyboardBehavior(blockId: string, session: BlockSessionApi) {
  const moveCursor = (direction: "before" | "after") => {
    const location = session.projection.findLocation(blockId);
    if (!location) return;
    const siblings = location.parentId
      ? session.projection.getBlock(location.parentId)?.children ?? []
      : session.projection.getStructureSnapshot().root;
    const siblingId = siblings[location.index + (direction === "before" ? -1 : 1)];
    const sibling = siblingId ? session.projection.getBlock(siblingId) : null;
    if (canHostTextCursor(sibling)) {
      session.setActiveBlock(sibling.id);
      focusEditableBlock(sibling.id, direction === "before" ? "end" : "start");
      return;
    }
    const cursorId = direction === "before"
      ? session.insertBefore(blockId, { type: "paragraph" })
      : session.insertAfter(blockId, { type: "paragraph" });
    if (!cursorId) return;
    session.setActiveBlock(cursorId);
    focusEditableBlock(cursorId, direction === "before" ? "end" : "start");
  };

  return (event: KeyboardEvent<HTMLElement>) => {
    if (event.defaultPrevented || event.altKey || event.ctrlKey || event.metaKey) return;
    if (session.state.editingLocked || event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
    const target = event.target;
    // The capture-phase object router runs before a drawing handle can
    // claim arrow keys. Preserve native activation for its toolbar too.
    if (target instanceof Element && target.closest('button, input, textarea, select, [contenteditable]:not([contenteditable="false"])')) return;
    if (event.key === "ArrowDown" && !event.shiftKey) {
      event.preventDefault();
      if (!event.repeat) continueAfterBlock(session, blockId, "down");
    } else if (event.key === "Delete" || event.key === "Backspace") {
      // The root router has already required the explicit object selection.
      event.preventDefault();
      session.deleteBlock(blockId);
    } else if (event.key === "ArrowLeft") {
      event.preventDefault();
      moveCursor("before");
    } else if (event.key === "ArrowRight" || event.key === "Enter") {
      event.preventDefault();
      moveCursor("after");
    }
  };
}
