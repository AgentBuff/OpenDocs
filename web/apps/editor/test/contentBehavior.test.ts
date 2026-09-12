// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";

import type {
  BlockPresentation,
  DocumentBlock,
  DocumentBlockKind,
  DocumentCommand,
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

function makeSession(spies: Partial<Pick<BlockSessionApi, "insertAfter" | "convertBlock" | "setBlockPresentation" | "deleteBlock" | "updateContent">> = {}): BlockSessionApi {
  return {
    insertAfter: spies.insertAfter ?? (() => "next-id"),
    convertBlock: spies.convertBlock ?? (() => undefined),
    setBlockPresentation: spies.setBlockPresentation ?? (() => undefined),
    deleteBlock: spies.deleteBlock ?? (() => undefined),
    updateContent: spies.updateContent ?? (() => undefined),
  } as unknown as BlockSessionApi;
}

function fireEnter(textContent = ""): React.KeyboardEvent<HTMLDivElement> {
  // The handler reads `key`, `shiftKey`, `preventDefault`, and
  // `currentTarget.textContent` (the live contenteditable) to decide
  // whether the block is empty.
  const preventDefault = vi.fn();
  const event = {
    key: "Enter",
    shiftKey: false,
    defaultPrevented: false,
    preventDefault,
    currentTarget: { textContent },
  };
  return event as unknown as React.KeyboardEvent<HTMLDivElement>;
}

/**
 * Quote / callout / todo (and lists) are containers: pressing Enter on a
 * non-empty block keeps typing in the same style; pressing it on an empty
 * block exits to a plain paragraph. Heading and paragraph stay one-shot.
 */
describe("contentBehavior Enter handling", () => {
  it("continues a non-empty quote with another quote", () => {
    const insertAfter = vi.fn(() => "quote-2");
    const session = makeSession({ insertAfter });
    const behavior = createContentBehavior({
      block: makeBlock({ kind: { type: "quote" }, text: "你好" }),
      blockId: "quote-1",
      depth: 0,
      session,
    });
    behavior.onKeyDown(fireEnter("你好"));
    expect(insertAfter).toHaveBeenCalledWith("quote-1", { type: "quote" }, undefined);
  });

  it("exits an empty quote back to a paragraph", () => {
    const convertBlock = vi.fn();
    const insertAfter = vi.fn(() => "para-1");
    const session = makeSession({ convertBlock, insertAfter });
    const behavior = createContentBehavior({
      block: makeBlock({ kind: { type: "quote" } }),
      blockId: "quote-1",
      depth: 0,
      session,
    });
    behavior.onKeyDown(fireEnter(""));
    expect(convertBlock).toHaveBeenCalledWith("quote-1", { type: "paragraph" });
    expect(insertAfter).toHaveBeenCalledWith("quote-1", { type: "paragraph" });
  });

  it("continues a non-empty callout with another callout", () => {
    const insertAfter = vi.fn(() => "callout-2");
    const session = makeSession({ insertAfter });
    const behavior = createContentBehavior({
      block: makeBlock({ kind: { type: "callout" }, text: "提醒" }),
      blockId: "callout-1",
      depth: 0,
      session,
    });
    behavior.onKeyDown(fireEnter("提醒"));
    expect(insertAfter).toHaveBeenCalledWith("callout-1", { type: "callout" }, undefined);
  });

  it("exits an empty todo back to a paragraph", () => {
    const convertBlock = vi.fn();
    const insertAfter = vi.fn(() => "para-1");
    const session = makeSession({ convertBlock, insertAfter });
    const behavior = createContentBehavior({
      block: makeBlock({ kind: { type: "todo" }, data: { type: "todo", data: { checked: false } } }),
      blockId: "todo-1",
      depth: 0,
      session,
    });
    behavior.onKeyDown(fireEnter(""));
    expect(convertBlock).toHaveBeenCalledWith("todo-1", { type: "paragraph" });
  });

  it("preserves the existing list behaviour: empty list → paragraph, non-empty list → another list item", () => {
    const setBlockPresentation = vi.fn();
    const insertAfter = vi.fn(() => "next-id");
    const session = makeSession({ setBlockPresentation, insertAfter });

    const emptyBehavior = createContentBehavior({
      block: makeBlock({ kind: { type: "paragraph" }, list: { kind: "bullet", level: 0 } }),
      blockId: "list-empty",
      depth: 0,
      session,
    });
    emptyBehavior.onKeyDown(fireEnter(""));
    expect(setBlockPresentation).toHaveBeenCalledWith("list-empty", { listType: null, listLevel: null, indentLevel: null });
    expect(insertAfter).toHaveBeenLastCalledWith("list-empty", { type: "paragraph" });

    const filledBehavior = createContentBehavior({
      block: makeBlock({ kind: { type: "paragraph" }, text: "第一项", list: { kind: "ordered", level: 0 } }),
      blockId: "list-1",
      depth: 0,
      session,
    });
    insertAfter.mockClear();
    filledBehavior.onKeyDown(fireEnter("第一项"));
    expect(insertAfter).toHaveBeenCalledWith(
      "list-1",
      { type: "paragraph" },
      { list: { kind: "ordered", level: 0 } } satisfies Extract<DocumentCommand, { type: "setBlockPresentation" }>["patch"],
    );
  });

  it("creates a plain paragraph after a heading (heading stays one-shot)", () => {
    const insertAfter = vi.fn(() => "para-1");
    const session = makeSession({ insertAfter });
    const behavior = createContentBehavior({
      block: makeBlock({ kind: { type: "heading", level: 1 }, text: "章节" }),
      blockId: "h-1",
      depth: 0,
      session,
    });
    behavior.onKeyDown(fireEnter("章节"));
    expect(insertAfter).toHaveBeenCalledWith("h-1", { type: "paragraph" }, undefined);
  });

  it("treats a quote with a stale list presentation as a quote, not a list", () => {
    // 块样式→引用块 never strips an existing list, so a quote can carry a
    // leftover bullet / ordered list. The container resolution must look at
    // the block kind, not at the list presentation.
    const insertAfter = vi.fn(() => "quote-2");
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
    behavior.onKeyDown(fireEnter("你好"));
    expect(insertAfter).toHaveBeenCalledWith("quote-1", { type: "quote" }, undefined);
  });
});