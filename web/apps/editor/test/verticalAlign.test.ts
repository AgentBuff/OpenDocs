// @vitest-environment jsdom
import { beforeEach, describe, expect, it } from "vitest";

import type { InlineStyle, RichText } from "@open-office/schema/artifact";

import { richTextFromHtml, richTextToDom } from "../src/blocks/richText.js";
import { setRichTextAttrs } from "../src/hooks/useBlockSession.js";
import { action } from "../src/actions/registry.js";
import type { EditorActionContext } from "../src/actions/registry.js";
import { blockToolbarItems } from "../src/toolbar/items.js";
import { readToolbarSelectionState } from "../src/toolbar/selectionState.js";

/**
 * Superscript/subscript is the one inline attribute whose model, engine, DOCX
 * import and DOCX export already existed before the editor could reach it.
 * These tests pin the two halves that were missing: the DOM round trip the
 * renderer owns, and the toolbar affordance the user actually touches.
 */
describe("superscript and subscript", () => {
  describe("rich-text DOM round trip", () => {
    it("renders superscript and subscript as vertical-align and reads them back", () => {
      const content: RichText = {
        text: "x2n",
        runs: [
          { start: 0, end: 1, style: style({}) },
          { start: 1, end: 2, style: style({ verticalAlign: "superscript" }) },
          { start: 2, end: 3, style: style({ verticalAlign: "subscript" }) },
        ],
      };
      const container = document.createElement("div");
      container.append(richTextToDom(content));

      const spans = [...container.querySelectorAll("span")];
      expect(spans.map((span) => span.style.verticalAlign)).toEqual(["", "super", "sub"]);
      expect(richTextFromHtml(container)).toEqual(content);
    });

    it("keeps an unset align unset instead of collapsing it to baseline", () => {
      const content: RichText = { text: "plain", runs: [{ start: 0, end: 5, style: style({}) }] };
      const container = document.createElement("div");
      container.append(richTextToDom(content));
      expect(container.querySelector("span")?.style.verticalAlign).toBe("");
      expect(richTextFromHtml(container).runs[0].style.verticalAlign).toBeNull();
    });

    it("distinguishes an explicit baseline from an unset align", () => {
      const content: RichText = { text: "b", runs: [{ start: 0, end: 1, style: style({ verticalAlign: "baseline" }) }] };
      const container = document.createElement("div");
      container.append(richTextToDom(content));
      expect(container.querySelector("span")?.style.verticalAlign).toBe("baseline");
      expect(richTextFromHtml(container).runs[0].style.verticalAlign).toBe("baseline");
    });

    it("reads a pasted <sup>/<sub> tag even without an inline declaration", () => {
      const container = document.createElement("div");
      container.innerHTML = "<sup>1</sup><sub>2</sub>";
      const parsed = richTextFromHtml(container);
      expect(parsed.runs.map((run) => run.style.verticalAlign))
        .toEqual(["superscript", "subscript"]);
    });
  });

  describe("range writes", () => {
    it("applies and clears the align only inside the selected range", () => {
      const content: RichText = { text: "hello", runs: [] };
      const applied = setRichTextAttrs(content, 1, 4, { verticalAlign: "superscript" });
      expect(applied.runs).toEqual([
        { start: 0, end: 1, style: style({}) },
        { start: 1, end: 4, style: style({ verticalAlign: "superscript" }) },
        { start: 4, end: 5, style: style({}) },
      ]);
      expect(setRichTextAttrs(applied, 1, 4, { verticalAlign: null })).toEqual({
        text: "hello",
        runs: [{ start: 0, end: 5, style: style({}) }],
      });
    });

    it("switches directly between superscript and subscript", () => {
      const content: RichText = { text: "x", runs: [{ start: 0, end: 1, style: style({ verticalAlign: "superscript" }) }] };
      expect(setRichTextAttrs(content, 0, 1, { verticalAlign: "subscript" }).runs[0].style.verticalAlign).toBe("subscript");
    });
  });

  describe("toolbar affordance", () => {
    it("exposes both toggles in the text group", () => {
      const textGroup = blockToolbarItems.filter((item) => item.group === "text");
      expect(textGroup.find((item) => item.id === "superscript")).toMatchObject({
        kind: "toggle",
        action: "superscript",
        label: "上标",
        icon: "superscript",
      });
      expect(textGroup.find((item) => item.id === "subscript")).toMatchObject({
        kind: "toggle",
        action: "subscript",
        label: "下标",
        icon: "subscript",
      });
    });

    it("enables each toggle only for a non-empty text selection", () => {
      expect(action("superscript").isEnabled(context({ hasTextSelection: false }))).toBe(false);
      expect(action("superscript").isEnabled(context({ hasTextSelection: true }))).toBe(true);
      expect(action("subscript").isEnabled(context({ hasTextSelection: true }))).toBe(true);
    });

    it("routes each toggle to the shared vertical-align handler", () => {
      const calls: string[] = [];
      const shared = context({ hasTextSelection: true, onVerticalAlign: (value) => calls.push(value) });
      action("superscript").run(shared);
      action("subscript").run(shared);
      expect(calls).toEqual(["superscript", "subscript"]);
    });
  });

  describe("selection state", () => {
    let page: HTMLElement;

    beforeEach(() => {
      document.body.replaceChildren();
      page = document.createElement("div");
      page.className = "block-editor__page";
      document.body.appendChild(page);
    });

    it("reports the align the selection carries", () => {
      buildBlock(page, [["ab", {}], ["2", { verticalAlign: "superscript" }]]);
      selectText("2");
      expect(readToolbarSelectionState(page).verticalAlign).toBe("superscript");
    });

    it("reports null for a mixed selection and for an unset one", () => {
      buildBlock(page, [["a", {}], ["2", { verticalAlign: "superscript" }]]);
      selectAllText();
      expect(readToolbarSelectionState(page).verticalAlign).toBeNull();

      page.replaceChildren();
      buildBlock(page, [["plain", {}]]);
      selectText("plain");
      expect(readToolbarSelectionState(page).verticalAlign).toBeNull();
    });

    it("detects a pasted <sup> tag that carries no inline style", () => {
      const block = document.createElement("div");
      block.dataset.blockId = "b1";
      const content = document.createElement("div");
      content.className = "block-row__content";
      content.setAttribute("contenteditable", "true");
      content.innerHTML = "x<sup>2</sup>";
      block.appendChild(content);
      page.appendChild(block);
      selectText("2");
      expect(readToolbarSelectionState(page).verticalAlign).toBe("superscript");
    });
  });
});

/** Build one block whose runs mirror what richTextToDom produces. */
function buildBlock(page: HTMLElement, runs: readonly (readonly [string, Partial<InlineStyle>])[]): void {
  const block = document.createElement("div");
  block.dataset.blockId = "b1";
  const content = document.createElement("div");
  content.className = "block-row__content";
  content.setAttribute("contenteditable", "true");
  for (const [text, partial] of runs) {
    const span = document.createElement("span");
    if (partial.verticalAlign === "superscript") span.style.verticalAlign = "super";
    if (partial.verticalAlign === "subscript") span.style.verticalAlign = "sub";
    span.textContent = text;
    content.appendChild(span);
  }
  block.appendChild(content);
  page.appendChild(block);
}

function selectAllText(): void {
  const content = document.querySelector(".block-row__content")!;
  const range = document.createRange();
  range.selectNodeContents(content);
  const selection = window.getSelection()!;
  selection.removeAllRanges();
  selection.addRange(range);
}

/** Select the single text node whose content matches, mimicking a user drag. */
function selectText(text: string): void {
  const walker = document.createTreeWalker(document.querySelector(".block-row__content")!, NodeFilter.SHOW_TEXT);
  let node: Node | null;
  while ((node = walker.nextNode())) {
    if (node.textContent === text) {
      const range = document.createRange();
      range.selectNodeContents(node);
      const selection = window.getSelection()!;
      selection.removeAllRanges();
      selection.addRange(range);
      return;
    }
  }
  throw new Error(`no text node matching ${text}`);
}

function style(partial: Partial<InlineStyle>): InlineStyle {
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
    ...partial,
  };
}

function context(overrides: Partial<EditorActionContext>): EditorActionContext {
  return {
    hasActiveBlock: true,
    hasTextSelection: false,
    canUndo: false,
    canRedo: false,
    onBold: () => {},
    onItalic: () => {},
    onUnderline: () => {},
    onStrike: () => {},
    onVerticalAlign: () => {},
    onFormatPainter: () => {},
    onClearFormat: () => {},
    onFontSizeAdjust: () => {},
    onKind: () => {},
    onAlignment: () => {},
    onList: () => {},
    onTodo: () => {},
    onIndent: () => {},
    onLink: () => {},
    onInsertTable: () => {},
    onInsert: () => {},
    onDelete: () => {},
    onSelectAll: () => {},
    onDeleteSelection: () => {},
    onUndo: () => {},
    onRedo: () => {},
    ...overrides,
  };
}
