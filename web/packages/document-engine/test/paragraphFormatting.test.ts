import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, type DocumentBlock, type DocumentModel, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { initSync, loadSnapshot } from "../wasm/oo_document_wasm.js";
import { DocumentEngineAdapter, type DocumentEngineSession } from "../src/index.js";
import { buildParagraphFormatCommands, type ParagraphFormatIntent } from "../../../apps/editor/src/toolbar/paragraphCommands.js";

initSync({ module: readFileSync(new URL("../wasm/oo_document_wasm_bg.wasm", import.meta.url)) });
const adapter = new DocumentEngineAdapter({ loadSnapshot });

function block(id: string, text = id): DocumentBlock {
  return { id, kind: { type: "paragraph" }, children: [], data: { type: "none" }, content: { text, runs: [] }, presentation: {
    align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false,
  } };
}

function fixture(blocks: DocumentBlock[]): SnapshotEnvelope {
  return { protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "paragraph-format", revision: 1, kind: "document", payload: { kind: "document", data: { blocks, root: blocks.map(block => block.id), pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } } } } };
}

function model(session: DocumentEngineSession): DocumentModel {
  const payload = session.readSnapshot().artifact.payload;
  if (payload.kind !== "document") throw new Error("not document");
  return payload.data;
}

function applyAndUndo(blocks: DocumentBlock[], intent: ParagraphFormatIntent, verify: (after: DocumentModel) => void) {
  const session = adapter.loadSnapshot(fixture(blocks));
  try {
    const before = model(session);
    session.dispatch({ baseRevision: 1, commands: buildParagraphFormatCommands(before.blocks, intent) });
    const after = model(session);
    expect(session.readSnapshot().artifact.revision).toBe(2);
    verify(after);
    session.undo();
    expect(model(session)).toEqual(before);
    expect(session.canUndo()).toBe(false);
    session.redo();
    expect(model(session)).toEqual(after);
  } finally { session.dispose(); }
}

describe("paragraph formatting through one canonical transaction", () => {
  it("aligns every selected text paragraph, including empty ones, and preserves objects and rich text", () => {
    const first = block("first", "中文🙂");
    first.content!.runs = [{ start: 0, end: 3, style: { bold: true, italic: false, underline: false, strikethrough: false, fontFamily: null, fontSize: 24, color: "#ff0000", highlight: null, verticalAlign: null, link: null } }];
    const divider = { ...block("divider"), kind: { type: "divider" }, content: null };
    applyAndUndo([first, block("empty", ""), divider, block("last")], { type: "presentation", patch: { align: "center", spacingAfter: 8 } }, after => {
      expect(after.blocks.filter(block => block.content).map(block => block.presentation.align)).toEqual(["center", "center", "center"]);
      expect(after.blocks[0].content).toEqual(first.content);
      expect(after.blocks[2]).toEqual(divider);
    });
  });

  it("turns mixed heading, todo and bullet paragraphs into ordered lists as one undo entry", () => {
    const heading = { ...block("heading"), kind: { type: "heading", level: 2 } };
    const todo = { ...block("todo"), kind: { type: "todo" }, data: { type: "todo" as const, data: { checked: true } } };
    const existing = block("existing");
    existing.presentation.list = { kind: "bullet", level: 2 };
    applyAndUndo([heading, todo, existing], { type: "list", kind: "ordered" }, after => {
      expect(after.blocks.map(block => block.kind.type)).toEqual(["paragraph", "paragraph", "paragraph"]);
      expect(after.blocks.map(block => block.presentation.list)).toEqual([{ kind: "ordered", level: 0 }, { kind: "ordered", level: 0 }, { kind: "ordered", level: 2 }]);
      expect(after.blocks.map(block => block.content?.text)).toEqual(["heading", "todo", "existing"]);
    });
  });

  it("toggles an entirely matching list off together, preserving unrelated presentation", () => {
    const blocks = [block("a"), block("b")];
    blocks.forEach((block, level) => { block.presentation.list = { kind: "bullet", level }; block.presentation.spacingAfter = 6; });
    applyAndUndo(blocks, { type: "list", kind: "bullet" }, after => {
      expect(after.blocks.map(block => block.presentation.list)).toEqual([null, null]);
      expect(after.blocks.map(block => block.presentation.spacingAfter)).toEqual([6, 6]);
    });
  });

  it("makes a mixed selection todos and removes list markers without resetting existing completion", () => {
    const list = block("list");
    list.presentation.list = { kind: "ordered", level: 1 };
    const todo = { ...block("todo"), kind: { type: "todo" }, data: { type: "todo" as const, data: { checked: true } } };
    applyAndUndo([list, todo], { type: "todo" }, after => {
      expect(after.blocks.map(block => block.kind.type)).toEqual(["todo", "todo"]);
      expect(after.blocks.map(block => block.presentation.list)).toEqual([null, null]);
      expect(after.blocks.map(block => block.data)).toEqual([{ type: "todo", data: { checked: false } }, { type: "todo", data: { checked: true } }]);
    });
  });

  it("toggles matching todos back into paragraphs in a single undo step", () => {
    const blocks = ["a", "b"].map(id => ({ ...block(id), kind: { type: "todo" }, data: { type: "todo" as const, data: { checked: true } } }));
    applyAndUndo(blocks, { type: "todo" }, after => {
      expect(after.blocks.map(block => [block.kind.type, block.data.type])).toEqual([["paragraph", "none"], ["paragraph", "none"]]);
    });
  });

  it("increments each paragraph by two 11 pt characters and clamps the maximum", () => {
    const blocks = [block("a"), block("b"), block("c")];
    blocks[1].presentation.indentStart = 2;
    blocks[2].presentation.indentStart = 20;
    applyAndUndo(blocks, { type: "indent", delta: 1 }, after => {
      expect(after.blocks.map(block => block.presentation.indentStart)).toEqual([
        expect.closeTo(22 / 18, 5), expect.closeTo(2 + 22 / 18, 5), 20,
      ]);
    });
  });

  it("applies the default preset without toggling the list, and keeps the previous markers in history", () => {
    const blocks = [block("a"), block("b")];
    blocks[0].presentation.list = { kind: "ordered", marker: "chinese", level: 1 };
    blocks[1].presentation.list = { kind: "ordered", marker: "circled", level: 0 };
    applyAndUndo(blocks, { type: "list", kind: "ordered", marker: null }, after => {
      expect(after.blocks.map(block => block.presentation.list)).toEqual([{ kind: "ordered", level: 1 }, { kind: "ordered", level: 0 }]);
      expect(buildParagraphFormatCommands(after.blocks, { type: "list", kind: "ordered", marker: null })).toEqual([]);
    });
  });

  it("does not shrink imported deep lists or reset unrelated markers on mixed selection", () => {
    const first = block("a");
    first.presentation.list = { kind: "ordered", marker: "chinese", level: 12 };
    expect(buildParagraphFormatCommands([first], { type: "listIndent", delta: 1 })).toEqual([]);
    applyAndUndo([first, block("b")], { type: "list", kind: "ordered" }, after => {
      expect(after.blocks[0].presentation.list).toEqual(first.presentation.list);
      expect(after.blocks[1].presentation.list).toEqual({ kind: "ordered", level: 0 });
    });
  });

  it("changes selected list levels and visual indentation together with one undo", () => {
    const blocks = [block("a"), block("b"), block("plain"), block("max")];
    blocks[0].presentation.list = { kind: "bullet", level: 0 };
    blocks[1].presentation.list = { kind: "ordered", level: 2 };
    blocks[1].presentation.indentStart = 2;
    blocks[3].presentation.list = { kind: "bullet", level: 9 };
    blocks[3].presentation.indentStart = 9;
    applyAndUndo(blocks, { type: "listIndent", delta: 1 }, after => {
      expect(after.blocks.map(block => [block.presentation.list?.level ?? null, block.presentation.indentStart])).toEqual([[1, 1], [3, 3], [null, 0], [9, 9]]);
    });
  });
});
