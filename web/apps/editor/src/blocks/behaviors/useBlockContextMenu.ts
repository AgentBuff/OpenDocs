import { CLEAR_INLINE_FORMAT } from "../inlineFormat.js";
import { readMixedTextRange } from "../../interaction/mixedDocumentSelection.js";
import { useCallback, useContext, useRef, useState, type MouseEvent as ReactMouseEvent, type RefObject } from "react";
import type { RichText } from "@open-office/schema/artifact";

import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import { concatRichText, richTextEquals, sliceRichText } from "../richText.js";
import { scalarOffsetWithin, restoreBlockTextSelection, readBlockTextRange, readBlockTextSelection } from "../../utils/blockSelection.js";
import { containsRichObjects } from "../../interaction/richClipboard.js";
import { readTextClipboard, writeTextClipboard } from "../clipboard.js";
import type { BlockContextMenuTarget } from "../BlockContextMenu.js";
import { DocumentClipboardContext } from "../../interaction/DocumentClipboardContext.js";
import { DocumentContextMenuContext, type DocumentMenuSelection } from "../../interaction/DocumentContextMenuContext.js";
import { clipboardTextParagraphs } from "../../interaction/documentInput.js";
import { focusBlock } from "../focus.js";
import { captureDocumentRange, commitCapturedDocumentCut, type CapturedDocumentRange } from "../../interaction/documentRangeClipboard.js";
import { writeDocumentClipboard } from "../../interaction/documentSelection.js";
import { flushSync } from "react-dom";
import type { BlockTextBoundary } from "./textInputCommands.js";

/** Native text context-menu wiring for ordinary content blocks. */
export function useBlockContextMenu({
  blockId,
  session,
  contentRef,
}: {
  blockId: string;
  session: BlockSessionApi;
  contentRef: RefObject<HTMLDivElement>;
}) {
  const [contextMenu, setContextMenu] = useState<BlockContextMenuTarget | null>(null);
  const captured = useRef<{ text: string; content: RichText | null; start: number; end: number } | null>(null);
  const pending = useRef(false);
  const documentClipboard = useContext(DocumentClipboardContext);
  const documentMenu = useContext(DocumentContextMenuContext);
  const capturedMenuSelection = useRef<DocumentMenuSelection | null>(null);
  const capturedDocument = useRef(false);
  const capturedRange = useRef<ReturnType<typeof readBlockTextRange>>(null);
  const capturedRanges = useRef<ReturnType<typeof readBlockTextSelection>>([]);
  const capturedModel = useRef<string>("");
  const capturedCutRange = useRef<CapturedDocumentRange | null>(null);

  const openContextMenu = useCallback((event: ReactMouseEvent<HTMLElement>) => {
    if ((event.target as Element).closest(".block-row__gutter, .block-row__menu")) return;
    event.preventDefault();
    event.stopPropagation();
    capturedDocument.current = documentClipboard?.isSelected() ?? false;
    capturedRange.current = readBlockTextRange();
    capturedRanges.current = readBlockTextSelection();
    capturedMenuSelection.current = { blockId, range: readMixedTextRange() ?? capturedRange.current, ranges: capturedRanges.current, wholeDocument: capturedDocument.current };
    const model = session.readDocumentModel();
    capturedModel.current = JSON.stringify(model);
    const textRange = capturedRange.current;
    capturedCutRange.current = model && textRange && textRange.start.blockId !== textRange.end.blockId
      ? captureDocumentRange(model, textRange, session.assetUrl) : null;
    if (capturedDocument.current) {
      captured.current = null;
      setContextMenu({ x: event.clientX, y: event.clientY, hasSelection: true, canCut: true, canPaste: true,
        canParagraph: Boolean(documentMenu), canFont: Boolean(documentMenu), canReview: Boolean(documentMenu) });
      return;
    }
    session.setActiveBlock(blockId);
    const selection = window.getSelection();
    const text = selection?.toString() ?? "";
    const hasSelection = text.length > 0 || capturedCutRange.current !== null;
    const canCutLocal = Boolean(
      hasSelection
      && contentRef.current
      && selection?.anchorNode
      && selection?.focusNode
      && contentRef.current.contains(selection.anchorNode)
      && contentRef.current.contains(selection.focusNode),
    );
    const canCut = canCutLocal || capturedCutRange.current !== null;
    const range = canCutLocal && selection?.rangeCount ? selection.getRangeAt(0) : null;
    const content = session.projection.getBlock(blockId)?.content ?? null;
    captured.current = {
      text, content: range ? content : null,
      start: range ? scalarOffsetWithin(contentRef.current!, range.startContainer, range.startOffset) : 0,
      end: range ? scalarOffsetWithin(contentRef.current!, range.endContainer, range.endOffset) : 0,
    };
    setContextMenu({ x: event.clientX, y: event.clientY, hasSelection, canCut, canPaste: capturedRange.current !== null,
      canParagraph: Boolean(documentMenu), canFont: Boolean(documentMenu && textRange),
      canReview: Boolean(documentMenu) });
  }, [blockId, contentRef, documentClipboard, documentMenu, session]);

  const copySelection = useCallback(async () => {
    if (capturedDocument.current && documentClipboard) {
      if (pending.current) return;
      pending.current = true;
      try { if (await documentClipboard.copy()) setContextMenu(null); }
      finally { pending.current = false; }
      return;
    }
    const target = captured.current;
    const selectedRange = capturedCutRange.current;
    if ((!target?.text && !selectedRange) || pending.current) return;
    pending.current = true;
    try {
      if (selectedRange) await writeDocumentClipboard(selectedRange.payload);
      else if (target) await writeTextClipboard(target.text, target.content ? sliceRichText(target.content, target.start, target.end) : undefined);
      setContextMenu(null);
    } catch {
      setContextMenu((menu) => menu && { ...menu, error: "复制失败，请检查剪贴板权限或使用键盘复制。" });
    } finally { pending.current = false; }
  }, [documentClipboard]);

  const cutSelection = useCallback(async () => {
    if (capturedDocument.current && documentClipboard) {
      if (pending.current) return;
      pending.current = true;
      try { if (await documentClipboard.cut()) setContextMenu(null); }
      finally { pending.current = false; }
      return;
    }
    const selectedRange = capturedCutRange.current;
    if (selectedRange) {
      if (pending.current || session.state.editingLocked) return;
      pending.current = true;
      let focus: BlockTextBoundary | null = null;
      try {
        const result = await commitCapturedDocumentCut(selectedRange, {
          write: writeDocumentClipboard, readModel: session.readDocumentModel,
          selectionUnchanged: () => JSON.stringify(readBlockTextRange()) === JSON.stringify(selectedRange.selection),
          replace: (selection) => {
            flushSync(() => {
              focus = session.replaceTextSelection([{ text: "", runs: [] }], selection);
              if (focus) setContextMenu(null);
            });
            return focus !== null;
          },
        });
        if (result !== "applied") {
          setContextMenu((menu) => menu && { ...menu, error: result === "stale" ? "内容或选区已变化，已复制原选区；原文已保留，请重新选择后剪切。" : "当前无法完成剪切，原文已保留。" });
          return;
        }
        const boundary = focus as BlockTextBoundary | null;
        if (boundary) {
          focusBlock(boundary.blockId);
          restoreBlockTextSelection([{ blockId: boundary.blockId, start: boundary.offset, end: boundary.offset }]);
        }
      } catch { setContextMenu((menu) => menu && { ...menu, error: "剪切失败，原文已保留。请检查剪贴板权限。" }); }
      finally { pending.current = false; }
      return;
    }
    const target = captured.current;
    if (!target?.content || target.start === target.end || pending.current) return;
    pending.current = true;
    try {
      const selected = sliceRichText(target.content, target.start, target.end);
      await writeTextClipboard(selected.text, selected);
      // The permission prompt may outlive an edit or undo. Never overwrite it.
      const current = session.projection.getBlock(blockId)?.content;
      if (!current || !richTextEquals(current, target.content)) {
        setContextMenu((menu) => menu && { ...menu, error: "内容已变化，已复制原选区，请重新选择后剪切。" });
        return;
      }
      session.updateContent(blockId, concatRichText(
        sliceRichText(current, 0, target.start),
        sliceRichText(current, target.end, Array.from(current.text).length),
      ), false);
      setContextMenu(null);
      requestAnimationFrame(() => {
        contentRef.current?.focus();
        restoreBlockTextSelection([{ blockId, start: target.start, end: target.start }]);
      });
    } catch {
      setContextMenu((menu) => menu && { ...menu, error: "剪切失败，原文已保留。请检查剪贴板权限。" });
    } finally { pending.current = false; }
  }, [blockId, contentRef, documentClipboard, session]);

  const pasteSelection = useCallback(async (plainOnly = false) => {
    if (pending.current) return;
    pending.current = true;
    try {
      if (capturedDocument.current && documentClipboard) {
        if (await documentClipboard.paste(plainOnly)) setContextMenu(null);
        return;
      }
      const range = capturedRange.current;
      if (!range) return;
      const value = await readTextClipboard(plainOnly);
      if (JSON.stringify(session.readDocumentModel()) !== capturedModel.current) throw new Error("内容已变化，请重新选择后粘贴，原文已保留");
      const target = containsRichObjects(value.html) || value.images?.length
        ? await session.pasteRichContent(value.html, range, value.images, value.rtf)
        : (() => {
            const paragraphs = clipboardTextParagraphs({ getData: type => type === "text/html" ? value.html : value.text });
            if (!paragraphs) throw new Error("剪贴板中没有可粘贴的文字");
            return session.replaceTextSelection(paragraphs, range);
          })();
      // Rich paste reports cancellation and validation errors through the
      // session. Close the menu even when there is no new caret to restore.
      setContextMenu(null);
      if (!target) return;
      requestAnimationFrame(() => {
        focusBlock(target.blockId);
        restoreBlockTextSelection([{ blockId: target.blockId, start: target.offset, end: target.offset }]);
      });
    } catch (error) {
      setContextMenu((menu) => menu && { ...menu, error: error instanceof Error ? error.message : "读取剪贴板失败，原文已保留。请使用键盘粘贴。" });
    } finally { pending.current = false; }
  }, [documentClipboard, session]);

  const clearFormat = useCallback(() => {
    if (capturedDocument.current && documentClipboard) documentClipboard.clearFormat();
    else if (capturedRanges.current.length) session.setInlineAttrs(CLEAR_INLINE_FORMAT, capturedRanges.current);
    setContextMenu(null);
  }, [documentClipboard, session]);

  const insertLink = useCallback(() => {
    const selection = capturedMenuSelection.current;
    if (documentMenu && selection) documentMenu.link(selection);
    setContextMenu(null);
  }, [documentMenu]);

  const openSettings = useCallback((kind: "paragraph" | "font" | "review" | "references") => {
    const selection = capturedMenuSelection.current;
    if (!documentMenu || !selection) return;
    documentMenu[kind](selection);
    setContextMenu(null);
  }, [documentMenu]);

  return { contextMenu, setContextMenu, openContextMenu, copySelection, cutSelection, pasteSelection, clearFormat, insertLink, openSettings };
}
