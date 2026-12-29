// @vitest-environment jsdom
import { beforeEach, describe, expect, it } from "vitest";

import type { InlineStyle } from "@open-office/schema/artifact";

import { richTextToDom } from "../src/blocks/richText.js";
import { richTextFromHtml } from "../src/blocks/richText.js";
import { isDocumentWideSelection, selectDocumentText } from "../src/utils/selection.js";
import { readToolbarSelectionState } from "../src/toolbar/selectionState.js";
import {
  captureDomTextRange,
  replaceChildrenPreservingSelection,
  restoreDomTextRange,
  readBlockTextRange,
  readBlockTextSelection,
  restoreBlockTextSelection,
  scalarBoundaryAtOffset,
  scalarOffsetWithin,
} from "../src/utils/blockSelection.js";

/**
 * A semantic format command rebuilds the editable subtree from the model. If
 * that rebuild drops the range, the next command in the same gesture silently
 * becomes a no-op, so the renderer has to hand the selection back.
 */
describe("selection preservation across a renderer rebuild", () => {
  beforeEach(() => {
    document.body.innerHTML = "";
    window.getSelection()?.removeAllRanges();
  });

  const mount = (html: string): HTMLDivElement => {
    const root = document.createElement("div");
    root.setAttribute("contenteditable", "true");
    root.innerHTML = html;
    document.body.append(root);
    return root;
  };

  const select = (root: HTMLElement, start: number, end: number) => {
    const text = root.firstChild as Text;
    expect(text).toBeTruthy();
    const range = document.createRange();
    range.setStart(text, start);
    range.setEnd(text, end);
    const selection = window.getSelection();
    selection?.removeAllRanges();
    selection?.addRange(range);
  };

  it("captures a range as root-relative offsets", () => {
    const root = mount("hello world");
    select(root, 6, 11);
    expect(captureDomTextRange(root)).toEqual({ start: 6, end: 11 });
  });

  it("ignores a selection that lives outside the root", () => {
    const root = mount("hello world");
    const other = mount("somewhere else");
    select(other, 0, 4);
    expect(captureDomTextRange(root)).toBeNull();
  });

  it("keeps the selection when the subtree is rebuilt", () => {
    const root = mount("hello world");
    select(root, 6, 11);

    replaceChildrenPreservingSelection(root, () => {
      root.replaceChildren(
        richTextToDom({
          text: "hello world",
          runs: [
            { start: 0, end: 6, style: style({}) },
            { start: 6, end: 11, style: style({ bold: true }) },
          ],
        }),
      );
    });

    const selection = window.getSelection();
    expect(selection?.isCollapsed).toBe(false);
    expect(selection?.toString()).toBe("world");
    expect(root.querySelector("strong")).not.toBeNull();
  });

  it("keeps a collapsed caret when the subtree is rebuilt", () => {
    const root = mount("hello world");
    select(root, 5, 5);

    replaceChildrenPreservingSelection(root, () => {
      root.textContent = "hello world";
    });

    const selection = window.getSelection();
    expect(selection?.isCollapsed).toBe(true);
    expect(captureDomTextRange(root)).toEqual({ start: 5, end: 5 });
  });

  it("restores nothing when there was no selection to keep", () => {
    const root = mount("hello world");
    replaceChildrenPreservingSelection(root, () => {
      root.textContent = "hello world";
    });
    const selection = window.getSelection();
    expect(selection?.rangeCount ?? 0).toBe(0);
    expect(restoreDomTextRange(root, null)).toBeUndefined();
  });

  it.each([
    "<span>a<br>🙂b</span>",
    "<span>a<br>🙂b<br><br></span>",
    "a<div>b</div><div><br></div>",
    "<div><br></div>",
    "a<br>",
  ])("round-trips every scalar boundary with structural breaks: %s", (html) => {
    const root = mount(html);
    const length = Array.from(richTextFromHtml(root).text).length;
    for (let offset = 0; offset <= length; offset += 1) {
      const point = scalarBoundaryAtOffset(root, offset)!;
      expect(scalarOffsetWithin(root, point.node, point.offset), `offset ${offset}`).toBe(offset);
    }
  });

  it("counts a real break even when the DOM boundary is immediately after the BR", () => {
    const root = mount("a<br>b");
    expect(scalarOffsetWithin(root, root, 2)).toBe(2);
  });

  it("keeps the selected second line across consecutive format rerenders", () => {
    const root = mount("a<br>b");
    restoreDomTextRange(root, { start: 2, end: 3 });
    for (const attrs of [{ bold: true }, { bold: true, italic: true }]) {
      replaceChildrenPreservingSelection(root, () => root.replaceChildren(richTextToDom({ text: "a\nb", runs: [
        { start: 0, end: 2, style: style({}) }, { start: 2, end: 3, style: style(attrs) },
      ] })));
      expect(captureDomTextRange(root)).toEqual({ start: 2, end: 3 });
      expect(window.getSelection()?.toString()).toBe("b");
    }
  });

  it("reads and restores full multiline ranges across document sections", () => {
    document.body.innerHTML = '<div class="block-editor__stage"><article class="block-editor__page"><section data-block-id="first"><div class="block-row__content" contenteditable="true">first</div></section><section data-block-id="middle"><div class="block-row__content" contenteditable="true">a<br>b</div></section></article><article class="block-editor__page"><section data-block-id="last"><div class="block-row__content" contenteditable="true"><strong>last</strong></div></section></article></div>';
    selectDocumentText();
    expect(readBlockTextSelection()).toEqual([
      { blockId: "first", start: 0, end: 5 },
      { blockId: "middle", start: 0, end: 3 },
      { blockId: "last", start: 0, end: 4 },
    ]);
    expect(isDocumentWideSelection()).toBe(true);
    restoreBlockTextSelection([{ blockId: "last", start: 0, end: 4 }]);
    expect(readBlockTextSelection()).toEqual([{ blockId: "last", start: 0, end: 4 }]);
    expect(readToolbarSelectionState()).toMatchObject({ hasTextSelection: true, marks: { bold: true } });
    expect(isDocumentWideSelection()).toBe(false);
    restoreBlockTextSelection([{ blockId: "last", start: 2, end: 2 }]);
    expect(readBlockTextRange()).toEqual({ start: { blockId: "last", offset: 2 }, end: { blockId: "last", offset: 2 } });
  });
});

function style(overrides: Partial<InlineStyle>): InlineStyle {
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
    ...overrides,
  };
}

it("restores both ends of a backwards selection when review markup splits successive blocks", () => {
  const first = document.createElement("div");
  const last = document.createElement("div");
  document.body.replaceChildren(first, last);
  first.textContent = "A🙂B";
  last.textContent = "C文D";
  const selection = window.getSelection()!;
  selection.setBaseAndExtent(last.firstChild!, 2, first.firstChild!, 3);
  replaceChildrenPreservingSelection(first, () => { first.innerHTML = "<span>A</span><span>🙂B</span>"; });
  replaceChildrenPreservingSelection(last, () => { last.innerHTML = "<b>C</b><span>文D</span>"; });
  expect(first.contains(selection.focusNode)).toBe(true);
  expect(last.contains(selection.anchorNode)).toBe(true);
  expect(scalarOffsetWithin(first, selection.focusNode!, selection.focusOffset)).toBe(2);
  expect(scalarOffsetWithin(last, selection.anchorNode!, selection.anchorOffset)).toBe(2);
});
