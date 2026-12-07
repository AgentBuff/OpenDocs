import { describe, expect, it } from "vitest";
import type { DocumentBlock, DocumentModel } from "@open-office/schema/artifact";
import { buildParagraphFormatCommands, normalizeParagraphPresentationPatch, selectedParagraphBlockIds } from "../src/toolbar/paragraphCommands.js";

function block(id: string, text = id): DocumentBlock {
  return { id, kind: { type: "paragraph" }, content: { text, runs: [] }, data: { type: "none" }, children: [], presentation: {
    align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false,
  } };
}

function fixture(): DocumentModel {
  const first = block("first");
  first.children = ["nested"];
  return { root: ["first", "empty", "last"], blocks: [first, block("last"), block("empty", ""), block("nested")], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } };
}

describe("paragraph action target selection", () => {
  it("follows tree order and retains empty paragraphs inside a native selection", () => {
    expect(selectedParagraphBlockIds(fixture(), { start: { blockId: "first", offset: 2 }, end: { blockId: "last", offset: 2 } }, "last", false)).toEqual(["first", "nested", "empty", "last"]);
  });

  it("excludes a terminal paragraph touched only at offset zero, in either direction", () => {
    for (const selection of [
      { start: { blockId: "first", offset: 2 }, end: { blockId: "last", offset: 0 } },
      { end: { blockId: "first", offset: 2 }, start: { blockId: "last", offset: 0 } },
    ]) expect(selectedParagraphBlockIds(fixture(), selection, "last", false)).toEqual(["first", "nested", "empty"]);
  });

  it("uses the caret's paragraph and falls back to the active block only without a range", () => {
    expect(selectedParagraphBlockIds(fixture(), { start: { blockId: "empty", offset: 0 }, end: { blockId: "empty", offset: 0 } }, "first", false)).toEqual(["empty"]);
    expect(selectedParagraphBlockIds(fixture(), null, "last", false)).toEqual(["last"]);
    expect(selectedParagraphBlockIds(fixture(), null, null, false)).toEqual([]);
    expect(selectedParagraphBlockIds(fixture(), { start: { blockId: "missing", offset: 0 }, end: { blockId: "last", offset: 2 } }, "last", false)).toEqual([]);
  });

  it("includes unmounted tree nodes for logical whole-document selection", () => {
    expect(selectedParagraphBlockIds(fixture(), null, "first", true)).toEqual(["first", "nested", "empty", "last"]);
  });

  it("maps dialog indentation names without leaking them into the protocol", () => {
    expect(normalizeParagraphPresentationPatch({ indentLevel: 2, indentRight: 3, lineHeight: 1.5, align: "right" })).toEqual({ indentStart: 2, indentEnd: 3, lineHeight: 1.5, align: "right" });
  });

  it("does not flatten unknown blocks or produce invalid indentation commands", () => {
    const unknown = { ...block("future"), kind: { type: "future-block", custom: "keep" } };
    expect(buildParagraphFormatCommands([unknown], { type: "todo" })).toEqual([]);
    expect(buildParagraphFormatCommands([block("text")], { type: "indent", delta: Number.NaN })).toEqual([]);
  });
});
