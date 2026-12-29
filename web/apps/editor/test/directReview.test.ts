import { expect, it } from "vitest";
import { directSuggestion, extendDeletion, moveReviewCaret, type DirectReview } from "../src/interaction/directReview.js";

function start(text: string, offset: number): DirectReview {
  return {
    anchor: { version: 2, revision: 2, ranges: [{ blockId: "p", start: offset, end: offset }] },
    context: [text],
    value: "",
    changed: false,
  };
}

it("moves and deletes by grapheme while keeping scalar anchors", () => {
  const text = "👨‍👩‍👧‍👧a\u0301猫";
  const initial = start(text, 0);
  const after = moveReviewCaret(initial, "ArrowRight");
  expect(after.anchor.ranges[0].start).toBe(7);
  expect(moveReviewCaret(after, "ArrowLeft")).toEqual(initial);
  expect(extendDeletion(after, true).anchor.ranges[0]).toEqual({ blockId: "p", start: 0, end: 7 });
  const deleted = extendDeletion(initial, false);
  const extended = extendDeletion(deleted, false);
  expect(extended.anchor.ranges[0].end).toBe(9);
  expect(extendDeletion(initial, true)).toBe(initial);
  const end = moveReviewCaret(initial, "End");
  expect(extendDeletion(end, false)).toBe(end);
  expect(directSuggestion(extended)).toMatchObject({ body: "建议删除", replacement: "", modified: true });
});

it("keeps replacement lines aligned with all units and rejects extra lines", () => {
  const edit = start("ABC", 1);
  edit.anchor.ranges[0].end = 3;
  edit.anchor.ranges.push({ blockId: "table", rowId: "r1", cellId: "c1", start: 0, end: 1 });
  edit.context.push("DEF");
  const suggestion = (value: string) => directSuggestion({ ...edit, value, changed: true });
  expect(suggestion("BC\nD").modified).toBe(false);
  expect(suggestion("新")).toMatchObject({ replacement: "新\n", error: null, modified: true });
  expect(suggestion("")).toMatchObject({ replacement: "\n", error: null, modified: true });
  expect(suggestion("a\nb\nc").error).toBeTruthy();
  expect(extendDeletion(edit, false).anchor).toEqual(edit.anchor);
});

it("uses the server UTF-8 byte limit and preserves multiline text for one block", () => {
  const edit = { ...start("", 0), changed: true };
  const value = "🙂".repeat(2500);
  expect(directSuggestion({ ...edit, value })).toMatchObject({ body: "建议插入", modified: true, error: null });
  expect(directSuggestion({ ...edit, value: value + "a" }).error).toBeTruthy();
  expect(directSuggestion({ ...edit, value: "春\n秋" }).replacement).toBe("春\n秋");
  expect(directSuggestion(edit).modified).toBe(false);
});
