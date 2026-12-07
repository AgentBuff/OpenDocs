import type { KeyboardEvent } from "react";
import { flushSync } from "react-dom";

import type { DocumentBlock } from "@open-office/schema/artifact";

import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import { focusBlock } from "../focus.js";
import { richTextFromHtml } from "../richText.js";
import { readBlockTextRange, restoreBlockTextSelection } from "../../utils/blockSelection.js";
import { selectedParagraphBlockIds } from "../../toolbar/paragraphCommands.js";

interface ContentBehaviorOptions {
  block: DocumentBlock;
  blockId: string;
  depth: number;
  session: BlockSessionApi;
}

/**
 * Text-entry semantics shared by content-like blocks. It only creates normal
 * document commands through BlockSessionApi; DOM is used solely as the
 * current RichText projection.
 */
export function createContentBehavior({ block, blockId, session }: ContentBehaviorOptions) {
  const list = block.presentation.list;
  const listKind = list?.kind === "ordered" || list?.kind === "bullet" ? list.kind : null;
  // Quotes/callouts retain soft line breaks. Todos are independent checked
  // items, so Enter splits them and an empty item exits without adding a block.
  const containerKind =
    block.kind.type === "quote" || block.kind.type === "callout" || block.kind.type === "todo"
      ? block.kind.type
      : listKind
        ? "list"
        : null;
  return {
    onInput(element: HTMLElement | null) {
      if (element) session.updateContent(blockId, richTextFromHtml(element));
    },
    onKeyDown(event: KeyboardEvent<HTMLDivElement>) {
      if (event.defaultPrevented || event.nativeEvent?.isComposing || event.nativeEvent?.keyCode === 229) return;
      if (event.key === "Tab" && listKind && !event.ctrlKey && !event.metaKey && !event.altKey) {
        const selection = readBlockTextRange();
        if (!selection) return;
        const collapsed = selection.start.blockId === selection.end.blockId && selection.start.offset === selection.end.offset;
        if (selection.start.offset === 0 || !collapsed || event.shiftKey) {
          const model = session.readDocumentModel();
          if (!model) return;
          event.preventDefault();
          session.formatParagraphs(selectedParagraphBlockIds(model, selection, blockId, false), { type: "listIndent", delta: event.shiftKey ? -1 : 1 });
        } else {
          let focus: { blockId: string; offset: number } | null = null;
          flushSync(() => { focus = session.replaceTextSelection([{ text: "\t", runs: [] }], selection); });
          if (focus) {
            event.preventDefault();
            const target = focus as { blockId: string; offset: number };
            focusBlock(target.blockId);
            restoreBlockTextSelection([{ blockId: target.blockId, start: target.offset, end: target.offset }]);
          }
        }
        return;
      }
      if (event.key === "Enter" && !event.shiftKey) {
        const element = event.currentTarget;
        // `block.content.text` can lag the DOM by a render — the user has
        // already typed into the contentEditable, but the engine's snapshot
        // may not have arrived yet. Read the empty signal from the live
        // contenteditable so a quick Enter keeps typing in the same style
        // instead of dropping out to a paragraph.
        const content = richTextFromHtml(element);
        const empty = content.text.trim().length === 0;
        // Never convert the entire preceding quote because its current line is empty.
        if (containerKind === "quote" || containerKind === "callout") return;
        event.preventDefault();
        if (containerKind === "todo" && empty) {
          flushSync(() => { session.formatParagraphs([blockId], { type: "todo" }); });
          focusBlock(blockId);
          restoreBlockTextSelection([{ blockId, start: 0, end: 0 }]);
          return;
        }
        let continuationList: DocumentBlock["presentation"]["list"] | undefined;
        if (containerKind === "list" && listKind) {
          const nextAttrs = { list: { kind: listKind, level: list?.level ?? 0 } };
          continuationList = nextAttrs.list;
        }
        let nextId: string | null = null;
        // Commit the new DOM target before returning from this discrete key.
        // A second rapid Enter must address the new paragraph, not the old caret.
        flushSync(() => { nextId = session.insertParagraphBreak(blockId, content, { exitList: containerKind === "list" && empty, continuationList, ...(containerKind === "todo" ? { continuationKind: "todo" as const } : {}) }); });
        if (nextId) {
          focusBlock(nextId);
          restoreBlockTextSelection([{ blockId: nextId, start: 0, end: 0 }]);
        }
      } else if (event.key === "Backspace" || event.key === "Delete") {
        let focus: { blockId: string; offset: number } | null = null;
        flushSync(() => { focus = session.mergeParagraphBoundary(blockId, richTextFromHtml(event.currentTarget), event.key === "Backspace" ? "backward" : "forward"); });
        if (focus) {
          event.preventDefault();
          const target = focus as { blockId: string; offset: number };
          focusBlock(target.blockId);
          restoreBlockTextSelection([{ blockId: target.blockId, start: target.offset, end: target.offset }]);
        }
      }
    },
  };
}
