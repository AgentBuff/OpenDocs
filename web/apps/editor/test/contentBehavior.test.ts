// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";

import type {
  BlockPresentation,
  DocumentBlock,
  DocumentBlockKind,
  InlineRun,
  InlineStyle,
  RichText,
} from "@open-office/schema/artifact";

import { createContentBehavior } from "../src/blocks/behaviors/contentBehavior.js";
import type { BlockSessionApi } from "../src/hooks/useBlockSession.js";

function makePresentation(): BlockPresentation {
  return {
    align: "left",
    list: null,
    indentStart: 0,
    indentEnd: 0,
    firstLineIndent: 0,
    hangingIndent: 0,
    spacingBefore: 0,
    spacingAfter: 0,
    lineHeight: 1,
    namedStyle: null,
    pageBreakBefore: false,
    keepLines: false,
    wordBreak: false,
  };
}

function plainInlineStyle(): InlineStyle {
  return {
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
    fontFamily: null,
    fontSize: null,
    color: null,
    highlight: null,
    verticalAlign: null,
    link: null,
  };
}

function makeBlock(overrides: Partial<DocumentBlock> & { kind: DocumentBlockKind; text?: string; list?: BlockPresentation["list"] }): DocumentBlock {
  const text = overrides.text ?? "";
  const runs: InlineRun[] = text ? [{ start: 0, end: text.length, style: plainInlineStyle() }] : [];
  const richText: RichText = { text, runs };
  const presentation = { ...makePresentation(), list: overrides.list ?? null };
  return {
    id: "block-1",
    children: [],
    content: richText,
    data: { type: "none" },
    ...overrides,
    presentation,
  };
}

function makeSession(spies: Partial<Pick<BlockSessionApi, "insertAfter" | "insertParagraphBreak" | "mergeParagraphBoundary" | "convertBlock" | "setBlockPresentation" | "formatParagraphs" | "deleteBlock" | "updateContent">> = {}): BlockSessionApi {
  return {
    insertAfter: spies.insertAfter ?? (() => "next-id"),
    convertBlock: spies.convertBlock ?? (() => undefined),
    setBlockPresentation: spies.setBlockPresentation ?? (() => undefined),
    formatParagraphs: spies.formatParagraphs ?? (() => true),
    deleteBlock: spies.deleteBlock ?? (() => undefined),
    updateContent: spies.updateContent ?? (() => undefined),
    insertParagraphBreak: spies.insertParagraphBreak ?? (() => "next-id"),
    mergeParagraphBoundary: spies.mergeParagraphBoundary ?? (() => null),
  } as unknown as BlockSessionApi;
}

/**
 * Build an Enter keydown against a real contentEditable.
 *
 * The handler reads the live DOM — not `block.content` — so it can tell an
 * empty block from a block whose last line is empty (`ab<div><br></div>` is
 * what Chrome leaves behind after one Enter). `caret` places the selection
 * where the browser would have put it.
 */
function fireEnter(html: string, caret?: { selector: string; offset?: number }): React.KeyboardEvent<HTMLDivElement> {
  const element = document.createElement("div");
  element.setAttribute("contenteditable", "true");
  element.innerHTML = html;
  document.body.append(element);
  const selection = window.getSelection();
  if (selection) {
    const range = document.createRange();
    if (caret) {
      const target = element.querySelector(caret.selector);
      if (target) range.setStart(target, caret.offset ?? 0);
      else range.selectNodeContents(element);
    } else {
      range.selectNodeContents(element);
      range.collapse(false);
    }
    selection.removeAllRanges();
    selection.addRange(range);
  }
  const preventDefault = vi.fn();
  const event = {
    key: "Enter",
    shiftKey: false,
    defaultPrevented: false,
    preventDefault,
    currentTarget: element,
  };
  return event as unknown as React.KeyboardEvent<HTMLDivElement>;
}

afterEach(() => {
  document.body.innerHTML = "";
});

/**
 * Quote/callout keep soft breaks, while each todo is an independent item.
 * Empty todo Enter changes that item to a paragraph without adding a block.
 */
describe("contentBehavior Enter handling", () => {
  it("grows a non-empty quote with an in-place line break (no new block)", () => {
    const insertAfter = vi.fn(() => "quote-2");
    const convertBlock = vi.fn();
    const session = makeSession({ insertAfter, convertBlock });
    const behavior = createContentBehavior({
      block: makeBlock({ kind: { type: "quote" }, text: "你好" }),
      blockId: "quote-1",
      depth: 0,
      session,
    });
    const event = fireEnter("你好");
    behavior.onKeyDown(event);
    expect(event.preventDefault).not.toHaveBeenCalled();
    expect(insertAfter).not.toHaveBeenCalled();
    expect(convertBlock).not.toHaveBeenCalled();
  });

  it("keeps an empty quote in the quote instead of converting existing content", () => {
    const convertBlock = vi.fn();
    const insertAfter = vi.fn(() => "para-1");
    const updateContent = vi.fn();
    const session = makeSession({ convertBlock, insertAfter, updateContent });
    const behavior = createContentBehavior({
      block: makeBlock({ kind: { type: "quote" } }),
      blockId: "quote-1",
      depth: 0,
      session,
    });
    const event = fireEnter("");
    behavior.onKeyDown(event);
    expect(event.preventDefault).not.toHaveBeenCalled();
    expect(convertBlock).not.toHaveBeenCalled();
    expect(insertAfter).not.toHaveBeenCalled();
    expect(updateContent).not.toHaveBeenCalled();
  });

  it("retains preceding quoted text when Enter is pressed on a trailing blank line", () => {
    const convertBlock = vi.fn();
    const insertAfter = vi.fn(() => "para-1");
    const updateContent = vi.fn();
    const session = makeSession({ convertBlock, insertAfter, updateContent });
    const behavior = createContentBehavior({
      block: makeBlock({ kind: { type: "quote" }, text: "ab\n" }),
      blockId: "quote-1",
      depth: 0,
      session,
    });
    const event = fireEnter("ab<div><br></div>", { selector: "div" });
    behavior.onKeyDown(event);
    expect(event.preventDefault).not.toHaveBeenCalled();
    expect(updateContent).not.toHaveBeenCalled();
    expect(convertBlock).not.toHaveBeenCalled();
    expect(insertAfter).not.toHaveBeenCalled();
  });

  it("grows a non-empty callout with an in-place line break", () => {
    const insertAfter = vi.fn(() => "callout-2");
    const convertBlock = vi.fn();
    const session = makeSession({ insertAfter, convertBlock });
    const behavior = createContentBehavior({
      block: makeBlock({ kind: { type: "callout" }, text: "提醒" }),
      blockId: "callout-1",
      depth: 0,
      session,
    });
    const event = fireEnter("提醒");
    behavior.onKeyDown(event);
    expect(event.preventDefault).not.toHaveBeenCalled();
    expect(insertAfter).not.toHaveBeenCalled();
  });

  it("exits an empty todo back to a paragraph", () => {
    const convertBlock = vi.fn();
    const insertAfter = vi.fn(() => "para-1");
    const formatParagraphs = vi.fn(() => true);
    const session = makeSession({ convertBlock, insertAfter, formatParagraphs });
    const behavior = createContentBehavior({
      block: makeBlock({ kind: { type: "todo" }, data: { type: "todo", data: { checked: false } } }),
      blockId: "todo-1",
      depth: 0,
      session,
    });
    const event = fireEnter("");
    behavior.onKeyDown(event);
    expect(event.preventDefault).toHaveBeenCalled();
    expect(formatParagraphs).toHaveBeenCalledWith(["todo-1"], { type: "todo" });
    expect(convertBlock).not.toHaveBeenCalled();
    expect(insertAfter).not.toHaveBeenCalled();
  });

  it("splits a non-empty todo into a new independent unchecked item", () => {
    const insertAfter = vi.fn(() => "todo-2");
    const insertParagraphBreak = vi.fn(() => "todo-2");
    const session = makeSession({ insertAfter, insertParagraphBreak });
    const behavior = createContentBehavior({
      block: makeBlock({ kind: { type: "todo" }, text: "买牛奶", data: { type: "todo", data: { checked: false } } }),
      blockId: "todo-1",
      depth: 0,
      session,
    });
    const event = fireEnter("买牛奶");
    behavior.onKeyDown(event);
    expect(event.preventDefault).toHaveBeenCalled();
    expect(insertAfter).not.toHaveBeenCalled();
    expect(insertParagraphBreak).toHaveBeenCalledWith("todo-1", { text: "买牛奶", runs: [{ start: 0, end: 3, style: plainInlineStyle() }] }, { exitList: false, continuationList: undefined, continuationKind: "todo" });
  });

  it("preserves the existing list behaviour: empty list → paragraph, non-empty list → another list item", () => {
    const insertParagraphBreak = vi.fn(() => "next-id");
    const session = makeSession({ insertParagraphBreak });

    const emptyBehavior = createContentBehavior({
      block: makeBlock({ kind: { type: "paragraph" }, list: { kind: "bullet", level: 0 } }),
      blockId: "list-empty",
      depth: 0,
      session,
    });
    const emptyEvent = fireEnter("");
    emptyBehavior.onKeyDown(emptyEvent);
    expect(emptyEvent.preventDefault).toHaveBeenCalled();
    expect(insertParagraphBreak).toHaveBeenCalledWith("list-empty", { text: "", runs: [] }, { exitList: true, continuationList: { kind: "bullet", level: 0 } });

    const filledBehavior = createContentBehavior({
      block: makeBlock({ kind: { type: "paragraph" }, text: "第一项", list: { kind: "ordered", level: 0 } }),
      blockId: "list-1",
      depth: 0,
      session,
    });
    insertParagraphBreak.mockClear();
    const filledEvent = fireEnter("第一项");
    filledBehavior.onKeyDown(filledEvent);
    expect(filledEvent.preventDefault).toHaveBeenCalled();
    expect(insertParagraphBreak).toHaveBeenCalledWith(
      "list-1",
      { text: "第一项", runs: [{ start: 0, end: 3, style: plainInlineStyle() }] },
      { exitList: false, continuationList: { kind: "ordered", level: 0 } },
    );
  });

  it("creates a plain paragraph after a heading (heading stays one-shot)", () => {
    const insertParagraphBreak = vi.fn(() => "para-1");
    const session = makeSession({ insertParagraphBreak });
    const behavior = createContentBehavior({
      block: makeBlock({ kind: { type: "heading", level: 1 }, text: "章节" }),
      blockId: "h-1",
      depth: 0,
      session,
    });
    const event = fireEnter("章节");
    behavior.onKeyDown(event);
    expect(event.preventDefault).toHaveBeenCalled();
    expect(insertParagraphBreak).toHaveBeenCalledWith("h-1", { text: "章节", runs: [{ start: 0, end: 2, style: plainInlineStyle() }] }, { exitList: false, continuationList: undefined });
  });

  it.each([{ isComposing: true, keyCode: 13 }, { isComposing: false, keyCode: 229 }])("leaves IME confirmation to the input method (%j)", (nativeEvent) => {
    const insertParagraphBreak = vi.fn();
    const behavior = createContentBehavior({ block: makeBlock({ kind: { type: "paragraph" }, text: "候选" }), blockId: "ime", depth: 0, session: makeSession({ insertParagraphBreak }) });
    const event = fireEnter("候选");
    Object.assign(event, { nativeEvent });
    behavior.onKeyDown(event);
    expect(event.preventDefault).not.toHaveBeenCalled();
    expect(insertParagraphBreak).not.toHaveBeenCalled();
  });

  it("treats a quote with a stale list presentation as a quote, not a list", () => {
    // 块样式→引用块 never strips an existing list, so a quote can carry a
    // leftover bullet / ordered list. A non-empty such block must grow as a
    // multi-line quote, not be treated as a list and split into a new
    // list item.
    const insertAfter = vi.fn(() => "next-id");
    const session = makeSession({ insertAfter });
    const behavior = createContentBehavior({
      block: makeBlock({
        kind: { type: "quote" },
        text: "你好",
        list: { kind: "bullet", level: 0 },
      }),
      blockId: "quote-1",
      depth: 0,
      session,
    });
    const event = fireEnter("你好");
    behavior.onKeyDown(event);
    expect(event.preventDefault).not.toHaveBeenCalled();
    expect(insertAfter).not.toHaveBeenCalled();
  });
});
