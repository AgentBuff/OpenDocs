import type { KeyboardEvent } from "react";

import type { DocumentBlock, DocumentBlockKind, DocumentCommand } from "@open-office/schema/artifact";

import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import { focusBlock } from "../focus.js";
import { richTextFromHtml } from "../richText.js";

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
        event.preventDefault();
        // `block.content.text` can lag the DOM by a render — the user has
        // already typed into the contentEditable, but the engine's snapshot
        // may not have arrived yet. Read the empty signal from the live
        // contenteditable so a quick Enter keeps typing in the same style
        // instead of dropping out to a paragraph.
        const liveText = event.currentTarget.textContent ?? "";
        const empty = liveText.trim().length === 0;
        if (empty) {
          // Container + empty = drop the container styling and step out.
          if (containerKind === "list") {
            session.setBlockPresentation(blockId, { listType: null, listLevel: null, indentLevel: null });
          } else if (containerKind === "quote" || containerKind === "callout" || containerKind === "todo") {
            session.convertBlock(blockId, { type: "paragraph" });
          } else {
            const nextId = session.insertAfter(blockId, { type: "paragraph" });
            requestAnimationFrame(() => focusBlock(nextId ?? blockId));
            return;
          }
          const nextId = session.insertAfter(blockId, { type: "paragraph" });
          requestAnimationFrame(() => focusBlock(nextId ?? blockId));
          return;
        }
        // Non-empty container: keep typing in the same style.
        let nextKind: DocumentBlockKind = { type: "paragraph" };
        let nextAttrs: Extract<DocumentCommand, { type: "setBlockPresentation" }>['patch'] | undefined = undefined;
        if (containerKind === "list" && listKind) {
          nextAttrs = { list: { kind: listKind, level: list?.level ?? 0 } };
        } else if (containerKind === "quote" || containerKind === "callout" || containerKind === "todo") {
          nextKind = { type: containerKind };
        }
        const nextId = session.insertAfter(blockId, nextKind, nextAttrs);
        if (nextId) requestAnimationFrame(() => focusBlock(nextId));
      } else if (event.key === "Backspace" && !event.currentTarget.textContent && depth === 0) {
        event.preventDefault();
        session.deleteBlock(blockId);
      }
    },
  };
}
