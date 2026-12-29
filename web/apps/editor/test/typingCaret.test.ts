// @vitest-environment jsdom
import { beforeEach, describe, expect, it } from "vitest";
import { parseInlineStyle } from "@open-office/schema/artifact";
import { readTypingCaret } from "../src/utils/typingCaret.js";
import { readToolbarSelectionState } from "../src/toolbar/selectionState.js";
import { action, type EditorActionContext } from "../src/actions/registry.js";

beforeEach(() => {
  document.body.innerHTML = '<div class="block-editor__stage"><div data-block-id="body"><div class="block-row__content" contenteditable="true">a🙂b</div></div></div>';
  window.getSelection()?.removeAllRanges();
});

function select(offset: number, end = offset) {
  const node = document.querySelector(".block-row__content")!.firstChild!;
  const range = document.createRange(); range.setStart(node, offset); range.setEnd(node, end);
  window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
}

describe("collapsed text caret formatting", () => {
  it("reads scalar coordinates and displays the pending full style on a collapsed caret", () => {
    select(3);
    expect(readTypingCaret()).toMatchObject({ blockId: "body", offset: 2 });
    const pending = parseInlineStyle({ bold: true, fontSize: 24, color: "#123456" });
    expect(readToolbarSelectionState(undefined, pending)).toMatchObject({ hasTextSelection: false, hasTextCaret: true, marks: { bold: true }, fontSize: 24, color: "#123456" });
  });

  it("accepts an empty editable caret and rejects a range or a locked editable", () => {
    const root = document.querySelector<HTMLElement>(".block-row__content")!;
    root.textContent = "";
    const range = document.createRange(); range.setStart(root, 0); range.collapse(true);
    window.getSelection()?.addRange(range);
    expect(readToolbarSelectionState().hasTextCaret).toBe(true);
    root.setAttribute("contenteditable", "false");
    expect(readTypingCaret()).toBeNull();
    root.setAttribute("contenteditable", "true"); root.textContent = "ab"; select(0, 1);
    expect(readTypingCaret()).toBeNull();
    expect(readToolbarSelectionState()).toMatchObject({ hasTextSelection: true, hasTextCaret: false });
  });

  it("enables inline actions and format painter on a caret but not outside text", () => {
    const context = { hasActiveBlock: true, hasTextSelection: false, hasTextCaret: true } as EditorActionContext;
    for (const id of ["bold", "italic", "underline", "strike", "superscript", "subscript", "clearFormat", "increaseFontSize", "decreaseFontSize"] as const) {
      expect(action(id).isEnabled(context)).toBe(true);
    }
    expect(action("formatPainter").isEnabled(context)).toBe(true);
    expect(action("formatPainter").isEnabled({ ...context, hasTextCaret: false })).toBe(false);
    expect(action("bold").isEnabled({ ...context, hasTextCaret: false })).toBe(false);
  });
});
