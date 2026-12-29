import { useEffect, useRef } from "react";
import type { SceneElement } from "@open-office/schema/artifact";

import { isLocked } from "./whiteboardTypes.js";
import { randomId } from "../api.js";

const selectionMime = "application/x-agentbuff-whiteboard-selection";

function selectionText(elements: readonly SceneElement[]) {
  return elements.map(el => el.attrs.text || el.attrs.fileName || el.attrs.title || el.attrs.emoji || el.attrs.alt)
    .filter(value => typeof value === "string").join("\n") || "白板对象";
}

function isEditing(event: ClipboardEvent) {
  return event.defaultPrevented || (event.target instanceof Element &&
    !!event.target.closest('textarea, input, select, [contenteditable=true], [role=dialog], [role=textbox]'));
}

interface ClipboardActions {
  blocked: boolean;
  cutBlocked: boolean;
  selected: readonly SceneElement[];
  copied: readonly SceneElement[];
  copy: (cut: boolean) => void;
  paste: () => void;
  insertImages: (files: File[]) => void;
}

/** Only the browser's paste event supplies image bytes. Never request clipboard
 * read access. Object references stay local to the mounted board. */
export function useWhiteboardClipboard({ blocked, cutBlocked, selected, copied, copy, paste, insertImages }: ClipboardActions) {
  const token = useRef("");
  useEffect(() => {
    if (blocked) return;
    const capture = (event: ClipboardEvent) => {
      if (isEditing(event) || !event.clipboardData || !selected.length || window.getSelection()?.toString()) return;
      // Cutting a mixed selection must never delete only the editable subset.
      if (event.type === "cut" && (cutBlocked || selected.some(isLocked))) { event.preventDefault(); return; }
      token.current = randomId();
      event.clipboardData.setData("text/plain", selectionText(selected));
      event.clipboardData.setData(selectionMime, token.current);
      event.preventDefault();
      copy(event.type === "cut");
    };
    const receive = (event: ClipboardEvent) => {
      if (isEditing(event) || !event.clipboardData) return;
      const files = Array.from(event.clipboardData.files).filter(file => file.type.startsWith("image/"));
      if (files.length) {
        event.preventDefault();
        insertImages(files);
      } else if (copied.length && (token.current
        ? event.clipboardData.getData(selectionMime) === token.current
        : event.clipboardData.getData("text/plain") === selectionText(copied))) {
        event.preventDefault();
        paste();
      }
    };
    window.addEventListener("copy", capture);
    window.addEventListener("cut", capture);
    window.addEventListener("paste", receive);
    return () => {
      window.removeEventListener("copy", capture);
      window.removeEventListener("cut", capture);
      window.removeEventListener("paste", receive);
    };
  }, [blocked, cutBlocked, selected, copied, copy, paste, insertImages]);

  return (cut: boolean) => {
    if (blocked || !selected.length || (cut && (cutBlocked || selected.some(isLocked)))) return;
    token.current = "";
    copy(cut);
    // The context menu can still paste the local selection if the browser denies clipboard access.
    void navigator.clipboard?.writeText(selectionText(selected)).catch(() => {});
  };
}
