// @vitest-environment jsdom
import { beforeEach, describe, expect, it } from "vitest";

import type { InlineStyle } from "@open-office/schema/artifact";

import { richTextToDom } from "../src/blocks/richText.js";
import {
  captureDomTextRange,
  replaceChildrenPreservingSelection,
  restoreDomTextRange,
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
