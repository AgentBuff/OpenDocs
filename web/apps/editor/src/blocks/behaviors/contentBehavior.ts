import type { KeyboardEvent } from "react";

import type { DocumentBlock } from "@open-office/schema/artifact";

import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import { focusBlock } from "../focus.js";
import { isBlockLevelElement, richTextFromHtml, sliceRichText } from "../richText.js";

/**
 * True when the line the caret sits on has no text — not when the whole block
 * is empty. A quote that grew to `ab` + a blank line must still exit on a
 * second Enter, while `textContent` of that block is still `"ab"`.
 */
function isCurrentLineEmpty(element: HTMLElement): boolean {
  const selection = typeof window === "undefined" ? null : window.getSelection();
  const anchor = selection?.anchorNode ?? null;
  let line: HTMLElement = element;
  for (let node: Node | null = anchor; node && node !== element; node = node.parentNode) {
    if (node instanceof HTMLElement && isBlockLevelElement(node)) {
      line = node;
      break;
    }
  }
  return (line.textContent ?? "").trim().length === 0;
}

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
export function createContentBehavior({ block, blockId, depth, session }: ContentBehaviorOptions) {
  const list = block.presentation.list;
  const listKind = list?.kind === "ordered" || list?.kind === "bullet" ? list.kind : null;
  // Tencent Docs treats quote / callout / todo as well as lists as containers
  // that the user keeps typing inside until they press Enter on an empty
  // block. Heading, paragraph, divider, table, etc. are one-shot and break
  // straight to a paragraph on Enter.
  // The block kind wins over the list presentation: a quote / callout / todo
  // whose list styling was never cleared is still a quote for the purpose
  // of Enter handling.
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
      if (event.defaultPrevented) return;
      if (event.key === "Enter" && !event.shiftKey) {
        const element = event.currentTarget;
        // `block.content.text` can lag the DOM by a render — the user has
        // already typed into the contentEditable, but the engine's snapshot
        // may not have arrived yet. Read the empty signal from the live
        // contenteditable so a quick Enter keeps typing in the same style
        // instead of dropping out to a paragraph.
        const empty = isCurrentLineEmpty(element);
        // Quote / callout / todo grow as a single multi-line block the way
        // Tencent Docs does it: the line break goes into the rich text
        // (`\n`, painted as `<br>`) and the block visually grows. Only an
        // empty line steps back out to a paragraph on Enter.
        if (containerKind === "quote" || containerKind === "callout" || containerKind === "todo") {
          if (empty) {
            event.preventDefault();
            // Drop the blank line the caret was sitting on so exiting does
            // not leave a dangling break behind the text.
            const content = richTextFromHtml(element);
            const trimmed = content.text.replace(/\n+$/, "");
            if (trimmed !== content.text) {
              session.updateContent(blockId, sliceRichText(content, 0, Array.from(trimmed).length));
            }
            session.convertBlock(blockId, { type: "paragraph" });
            const nextId = session.insertAfter(blockId, { type: "paragraph" });
            requestAnimationFrame(() => focusBlock(nextId ?? blockId));
          }
          // Non-empty: let the contentEditable insert a soft line break.
          // Chrome splits into <div> which richTextFromHtml reads back as
          // "\n" and the renderer paints as <br>; do NOT preventDefault so
          // the browser keeps the caret positioned correctly.
          return;
        }
        event.preventDefault();
        if (containerKind === "list" && listKind) {
          if (empty) {
            session.setBlockPresentation(blockId, { listType: null, listLevel: null, indentLevel: null });
          } else {
            const nextAttrs = { list: { kind: listKind, level: list?.level ?? 0 } };
            const nextId = session.insertAfter(blockId, { type: "paragraph" }, nextAttrs);
            if (nextId) requestAnimationFrame(() => focusBlock(nextId));
            return;
          }
        }
        const nextId = session.insertAfter(blockId, { type: "paragraph" });
        if (nextId) requestAnimationFrame(() => focusBlock(nextId));
      } else if (event.key === "Backspace" && !event.currentTarget.textContent && depth === 0) {
        event.preventDefault();
        session.deleteBlock(blockId);
      }
    },
  };
}
