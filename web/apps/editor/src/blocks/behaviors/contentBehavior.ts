import type { KeyboardEvent } from "react";
import { continueAfterBlock } from "./blockContinuation.js";
import { autoNumbering } from "../outlinePresets.js";
import { flushSync } from "react-dom";

import { defaultCodeBlockConfig, type DocumentBlock, type DocumentCommand } from "@open-office/schema/artifact";

import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import { randomId } from "../../api.js";
import { focusBlock } from "../focus.js";
import { richTextFromHtml } from "../richText.js";
import { readBlockTextRange, restoreBlockTextSelection } from "../../utils/blockSelection.js";
import { readDomTextSelection } from "../../interaction/domSelection.js";
import { selectedParagraphBlockIds } from "../../toolbar/paragraphCommands.js";
import {
  detectBlockMarkdownTrigger,
  detectInlineMarkdownShortcut,
  type BlockMarkdownTrigger,
} from "./markdownShortcuts.js";

interface ContentBehaviorOptions {
  block: DocumentBlock;
  blockId: string;
  depth: number;
  session: BlockSessionApi;
  markdownEnabled?: boolean;
}

/**
 * Text-entry semantics shared by content-like blocks. It only creates normal
 * document commands through BlockSessionApi; DOM is used solely as the
 * current RichText projection.
 */
export function createContentBehavior({ block, blockId, session, markdownEnabled = true }: ContentBehaviorOptions) {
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

  const applyBlockTrigger = (trigger: BlockMarkdownTrigger): boolean => {
    const commands: DocumentCommand[] = [];
    if (trigger.type === "list" && trigger.kind==="ordered" && !autoNumbering()) return false;
    if (trigger.type === "divider") {
      // A divider is structural, not a text conversion. Reuse the source
      // paragraph as the editable line after it, in the same undo step.
      const location = session.projection.findLocation(blockId);
      if (!location) return false;
      commands.push(
        { type: "insertDivider", blockId: "block-" + randomId(), parentId: location.parentId, index: location.index },
        { type: "replaceBlockText", blockId, content: { text: "", runs: [] } },
      );
    } else if (trigger.type === "heading") {
      commands.push(
        { type: "convertBlock", blockId, kind: { type: "heading", level: trigger.level } },
        { type: "replaceBlockText", blockId, content: trigger.rest },
      );
    } else if (trigger.type === "list") {
      commands.push(
        { type: "setBlockPresentation", blockId, patch: { list: { kind: trigger.kind, level: 0 } } },
        { type: "replaceBlockText", blockId, content: trigger.rest },
      );
    } else if (trigger.type === "todo") {
      commands.push(
        { type: "convertBlock", blockId, kind: { type: "todo" } },
        { type: "replaceBlockText", blockId, content: trigger.rest },
      );
      if (trigger.checked) {
        commands.push({ type: "setTodoChecked", blockId, checked: true });
      }
    } else if (trigger.type === "quote") {
      commands.push(
        { type: "convertBlock", blockId, kind: { type: "quote" } },
        { type: "replaceBlockText", blockId, content: trigger.rest },
      );
    } else if (trigger.type === "callout") {
      commands.push(
        { type: "convertBlock", blockId, kind: { type: "callout" } },
        { type: "replaceBlockText", blockId, content: trigger.rest },
      );
    } else if (trigger.type === "code") {
      commands.push(
        { type: "convertBlock", blockId, kind: { type: "code" } },
        { type: "setCodeConfig", blockId, config: { ...defaultCodeBlockConfig(), language: trigger.language } },
        { type: "replaceBlockText", blockId, content: { text: "", runs: [] } },
      );
    }

    if (commands.length === 0) return false;
    let applied = false;
    flushSync(() => { applied = session.insertCommandBatch(commands); });
    if (applied) {
      if (trigger.type === "code") {
        session.setActiveBlock(blockId);
        document.querySelector<HTMLTextAreaElement>(`[data-block-id="${CSS.escape(blockId)}"] .code-block__textarea`)?.focus();
      } else {
        focusBlock(blockId);
        restoreBlockTextSelection([{ blockId, start: 0, end: 0 }]);
      }
    }
    return applied;
  };

  return {
    onInput(element: HTMLElement | null, typed: boolean) {
      if (!element) return;
      const content = richTextFromHtml(element);
      if (markdownEnabled && typed) {
        const domSel = readDomTextSelection(element, blockId);
        if (domSel && domSel.range.start === domSel.range.end) {
          // A pasted or imported prefix is literal. Convert only when the
          // typed character just completed the prefix at the current caret.
          const trigger = detectBlockMarkdownTrigger(block.kind, Boolean(listKind), content, "input");
          if (trigger) {
            const prefix = "rest" in trigger ? content.text.length - trigger.rest.text.length : content.text.length;
            if (domSel.range.end === prefix && applyBlockTrigger(trigger)) return;
          }
          const inlineMatch = detectInlineMarkdownShortcut(content, domSel.range.end);
          if (inlineMatch) {
            flushSync(() => { session.updateContent(blockId, inlineMatch.content, false); });
            focusBlock(blockId);
            restoreBlockTextSelection([{ blockId, start: inlineMatch.caretOffset, end: inlineMatch.caretOffset }]);
            session.setInlineAttrs(inlineMatch.clearAttrs);
            return;
          }
        }
      }
      session.updateContent(blockId, content);
    },
    onKeyDown(event: KeyboardEvent<HTMLDivElement>) {
      if (event.defaultPrevented || event.nativeEvent?.isComposing || event.nativeEvent?.keyCode === 229) return;
      if (event.key === "ArrowDown" && !event.metaKey && !event.ctrlKey && !event.altKey && !event.shiftKey
        && (containerKind === "quote" || containerKind === "callout" || block.kind.type === "link")) {
        const caret = readDomTextSelection(event.currentTarget, blockId);
        if (caret && caret.range.start === caret.range.end && caret.range.end === Array.from(richTextFromHtml(event.currentTarget).text).length) {
          event.preventDefault();
          if (!event.repeat) continueAfterBlock(session, blockId, "down");
          return;
        }
      }
      if (event.key === "Enter" && (event.metaKey || event.ctrlKey) && !event.shiftKey && !event.altKey) {
        event.preventDefault();
        let nextId: string | null = null;
        flushSync(() => { nextId = session.insertPageBreakAfter(blockId); });
        if (nextId) {
          focusBlock(nextId);
          restoreBlockTextSelection([{ blockId: nextId, start: 0, end: 0 }]);
        }
        return;
      }
      if (event.key === "Tab" && (listKind || (!event.shiftKey && block.kind.type !== "code")) && !event.ctrlKey && !event.metaKey && !event.altKey) {
        const selection = readBlockTextRange();
        if (!selection) return;
        const collapsed = selection.start.blockId === selection.end.blockId && selection.start.offset === selection.end.offset;
        if (listKind && (selection.start.offset === 0 || !collapsed || event.shiftKey)) {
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
        if (markdownEnabled) {
          const enterTrigger = detectBlockMarkdownTrigger(block.kind, Boolean(listKind), content, "enter");
          if (enterTrigger && (enterTrigger.type === "divider" || enterTrigger.type === "code")) {
            event.preventDefault();
            applyBlockTrigger(enterTrigger);
            return;
          }
        }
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
        const continuationList = containerKind === "list" ? list : undefined;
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
