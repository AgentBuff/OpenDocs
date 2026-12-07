import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, type DocumentBlock, type DocumentModel, type InlineStyle, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { initSync, loadSnapshot } from "../wasm/oo_document_wasm.js";
import { DocumentEngineAdapter, type DocumentEngineSession } from "../src/index.js";
import { BlockProjectionStore } from "../../../apps/editor/src/store/blockProjectionStore.js";
import { buildClearDocumentCommands, buildParagraphBreakCommands, buildParagraphMergeCommands, type BlockTextRange } from "../../../apps/editor/src/blocks/behaviors/textInputCommands.js";
import { clearTableCellCommands } from "../../../apps/editor/src/blocks/table/commands.js";

initSync({ module: readFileSync(new URL("../wasm/oo_document_wasm_bg.wasm", import.meta.url)) });
const adapter = new DocumentEngineAdapter({ loadSnapshot });

function block(id: string, text: string): DocumentBlock {
  return {
    id, kind: { type: "paragraph" }, children: [], data: { type: "none" }, content: { text, runs: [] },
    presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
  };
}

function fixture(blocks: DocumentBlock[], root = blocks.map((item) => item.id)): SnapshotEnvelope {
  return { protocolVersion: 1, artifact: {
    format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "text-input", revision: 1, kind: "document",
    payload: { kind: "document", data: { blocks, root, pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } } },
  } };
}

function model(session: DocumentEngineSession): DocumentModel {
  const snapshot = session.readSnapshot();
  if (snapshot.artifact.payload.kind !== "document") throw new Error("not a document");
  return snapshot.artifact.payload.data;
}

function selected(blockId: string, start: number, end = start): BlockTextRange {
  return { start: { blockId, offset: start }, end: { blockId, offset: end } };
}

function assertAtomicHistory(session: DocumentEngineSession, before: DocumentModel, after: DocumentModel) {
  session.undo();
  expect(model(session)).toEqual(before);
  expect(session.canUndo()).toBe(false);
  session.redo();
  expect(model(session)).toEqual(after);
}

describe("keyboard intents applied by the canonical WASM engine", () => {
  it("splits a checked todo at a scalar caret, preserving formatting and creating an unchecked item with one undo", () => {
    const source = block("todo", "甲🙂乙");
    source.kind = { type: "todo" };
    source.data = { type: "todo", data: { checked: true } };
    const style: InlineStyle = { bold: true, italic: false, underline: false, strikethrough: false, fontFamily: null, fontSize: 24, color: null, highlight: null, verticalAlign: null, link: null };
    source.content!.runs = [{ start: 0, end: 3, style }];
    const session = adapter.loadSnapshot(fixture([source]));
    const before = model(session);
    session.dispatch({ baseRevision: 1, commands: buildParagraphBreakCommands({ projection: new BlockProjectionStore(session.readSnapshot()), selection: selected("todo", 2), nextBlockId: "next", continuationKind: "todo" }) });
    const after = model(session);
    expect(after.blocks.map(block => [block.kind.type, block.content?.text, block.data])).toEqual([
      ["todo", "甲🙂", { type: "todo", data: { checked: true } }], ["todo", "乙", { type: "todo", data: { checked: false } }],
    ]);
    expect(after.blocks[1].content?.runs).toEqual([{ start: 0, end: 1, style }]);
    assertAtomicHistory(session, before, after);
    session.dispose();
  });
  it("splits at a scalar caret and keeps both sides' inline styles as one undo entry", () => {
    const source = block("source", "甲🙂abcd");
    const style: InlineStyle = { bold: true, italic: false, underline: false, strikethrough: false, fontFamily: null, fontSize: 24, color: null, highlight: null, verticalAlign: null, link: null };
    source.content!.runs = [{ start: 0, end: 6, style }];
    const session = adapter.loadSnapshot(fixture([source]));
    const before = model(session);
    const commands = buildParagraphBreakCommands({ projection: new BlockProjectionStore(session.readSnapshot()), selection: selected("source", 3), nextBlockId: "next" });
    session.dispatch({ baseRevision: 1, commands });
    const after = model(session);
    expect(after.root).toEqual(["source", "next"]);
    expect(after.blocks.find((item) => item.id === "source")?.content).toMatchObject({ text: "甲🙂a", runs: [{ start: 0, end: 3, style }] });
    expect(after.blocks.find((item) => item.id === "next")?.content).toMatchObject({ text: "bcd", runs: [{ start: 0, end: 3, style }] });
    assertAtomicHistory(session, before, after);
    session.dispose();
  });

  it("replaces a selected range before splitting and preserves a heading's nonempty continuation", () => {
    const source = block("heading", "abcdef");
    source.kind = { type: "heading", level: 2 };
    const session = adapter.loadSnapshot(fixture([source]));
    const before = model(session);
    session.dispatch({ baseRevision: 1, commands: buildParagraphBreakCommands({ projection: new BlockProjectionStore(session.readSnapshot()), selection: selected("heading", 2, 4), nextBlockId: "next" }) });
    const after = model(session);
    expect(after.blocks.map((item) => [item.id, item.content?.text, item.kind])).toEqual([
      ["heading", "ab", { type: "heading", level: 2 }], ["next", "ef", { type: "heading", level: 2 }],
    ]);
    assertAtomicHistory(session, before, after);
    session.dispose();
  });

  it("continues list level and paragraph presentation without an intermediate transaction", () => {
    const source = block("list", "abcdef");
    source.presentation.list = { kind: "ordered", level: 2 };
    source.presentation.indentStart = 2;
    const session = adapter.loadSnapshot(fixture([source]));
    const before = model(session);
    session.dispatch({ baseRevision: 1, commands: buildParagraphBreakCommands({ projection: new BlockProjectionStore(session.readSnapshot()), selection: selected("list", 3), nextBlockId: "next" }) });
    const after = model(session);
    expect(after.blocks.find((item) => item.id === "next")).toMatchObject({ content: { text: "def" }, presentation: { list: { kind: "ordered", level: 2 }, indentStart: 2 } });
    assertAtomicHistory(session, before, after);
    session.dispose();
  });

  it("exits an empty indented list with one undo entry and no leftover continuation indent", () => {
    const source = block("list", "");
    source.presentation.list = { kind: "bullet", level: 2 };
    source.presentation.indentStart = 2;
    const session = adapter.loadSnapshot(fixture([source]));
    const before = model(session);
    session.dispatch({ baseRevision: 1, commands: buildParagraphBreakCommands({ projection: new BlockProjectionStore(session.readSnapshot()), selection: selected("list", 0), nextBlockId: "next", exitList: true }) });
    const after = model(session);
    expect(after.blocks.map((item) => [item.presentation.list, item.presentation.indentStart])).toEqual([[null, 0], [null, 0]]);
    assertAtomicHistory(session, before, after);
    session.dispose();
  });

  it("replaces a cross-block selection including objects while retaining descendants beyond its endpoint", () => {
    const first = block("first", "abc");
    const divider = { ...block("divider", ""), kind: { type: "divider" as const }, content: null };
    const last = block("last", "def");
    last.children = ["child"];
    const session = adapter.loadSnapshot(fixture([first, divider, last, block("child", "retained")], ["first", "divider", "last"]));
    const before = model(session);
    session.dispatch({ baseRevision: 1, commands: buildParagraphBreakCommands({
      projection: new BlockProjectionStore(session.readSnapshot()), nextBlockId: "next",
      selection: { start: { blockId: "first", offset: 1 }, end: { blockId: "last", offset: 2 } },
    }) });
    const after = model(session);
    expect(after.root).toEqual(["first", "next"]);
    expect(after.blocks.find((item) => item.id === "next")).toMatchObject({ children: ["child"], content: { text: "f" } });
    expect(after.blocks.find((item) => item.id === "first")?.content?.text).toBe("a");
    expect(after.blocks.find((item) => item.id === "child")?.content?.text).toBe("retained");
    assertAtomicHistory(session, before, after);
    session.dispose();
  });

  it.each(["backward", "forward"] as const)("merges adjacent paragraphs %s and restores both blocks with one undo", (direction) => {
    const session = adapter.loadSnapshot(fixture([block("first", "abc"), block("last", "🙂def")]));
    const before = model(session);
    const plan = buildParagraphMergeCommands({ projection: new BlockProjectionStore(session.readSnapshot()), selection: direction === "backward" ? selected("last", 0) : selected("first", 3), direction })!;
    expect(plan.focus).toEqual({ blockId: "first", offset: 3 });
    session.dispatch({ baseRevision: 1, commands: plan.commands });
    const after = model(session);
    expect(after.root).toEqual(["first"]);
    expect(after.blocks[0].content?.text).toBe("abc🙂def");
    assertAtomicHistory(session, before, after);
    session.dispose();
  });

  it("moves a merged block's child subtrees before deleting it", () => {
    const last = block("last", "def");
    last.children = ["child"];
    const session = adapter.loadSnapshot(fixture([block("first", "abc"), last, block("child", "retain")], ["first", "last"]));
    const before = model(session);
    const plan = buildParagraphMergeCommands({ projection: new BlockProjectionStore(session.readSnapshot()), selection: selected("last", 0), direction: "backward" })!;
    session.dispatch({ baseRevision: 1, commands: plan.commands });
    const after = model(session);
    expect(after.blocks.find((item) => item.id === "first")?.children).toEqual(["child"]);
    assertAtomicHistory(session, before, after);
    session.dispose();
  });

  it("preserves the suffix's section metadata when a replacement removes its original section start", () => {
    const snapshot = fixture([block("first", "abc"), block("last", "def")]);
    if (snapshot.artifact.payload.kind !== "document") throw new Error("not a document");
    const sections = ["first", "last"].map((startBlockId) => ({ id: `section-${startBlockId}`, startBlockId, pageSetup: null, header: null, footer: null, pageNumbering: null }));
    snapshot.artifact.payload.data.pageSemantics.sections = sections;
    const session = adapter.loadSnapshot(snapshot);
    const before = model(session);
    session.dispatch({ baseRevision: 1, commands: buildParagraphBreakCommands({
      projection: new BlockProjectionStore(session.readSnapshot()), nextBlockId: "next", sections,
      selection: { start: { blockId: "first", offset: 1 }, end: { blockId: "last", offset: 1 } },
    }) });
    const after = model(session);
    expect(after.pageSemantics.sections.map((section) => [section.id, section.startBlockId])).toEqual([["section-first", "first"], ["section-last", "next"]]);
    expect(after.blocks.find((item) => item.id === "next")?.content?.text).toBe("ef");
    assertAtomicHistory(session, before, after);
    session.dispose();
  });

  it("clears a table rectangle atomically without changing its grid or unrelated cells", () => {
    const table = { ...block("table", ""), kind: { type: "table" as const }, content: null, data: { type: "table" as const, data: {
      columns: [{ id: "c1", width: null }, { id: "c2", width: null }],
      rows: ["r1", "r2"].map((id) => ({ id, height: null, cells: ["1", "2"].map((col) => ({ id: `${id}-${col}`, content: { text: `${id}-${col}`, runs: [] } })) })),
      mergedRanges: [],
    } } };
    const session = adapter.loadSnapshot(fixture([table]));
    const before = model(session);
    session.dispatch({ baseRevision: 1, commands: clearTableCellCommands("table", table.data.data, { kind: "column", id: "c2" }) });
    const after = model(session);
    const data = after.blocks[0].data;
    if (data.type !== "table") throw new Error("not a table");
    expect(data.data.rows.map((row) => row.cells.map((cell) => [cell.id, cell.content.text]))).toEqual([
      [["r1-1", "r1-1"], ["r1-2", ""]], [["r2-1", "r2-1"], ["r2-2", ""]],
    ]);
    assertAtomicHistory(session, before, after);
    session.dispose();
  });

  it("clears or replaces a multi-section body and anchored notes while preserving the first header, with one undo", () => {
    const initial = fixture([block("first", "abc"), block("last", "def")]);
    if (initial.artifact.payload.kind !== "document") throw new Error("not a document");
    initial.artifact.payload.data.pageSemantics = {
      sections: ["first", "last"].map((startBlockId) => ({ id: `section-${startBlockId}`, startBlockId, pageSetup: null, header: { default: { segments: [{ type: "text", content: { text: `Header ${startBlockId}`, runs: [] } }] }, firstPage: null, evenPages: null }, footer: null, pageNumbering: null })),
      footnotes: [{ id: "foot", anchor: { blockId: "first", rowId: null, cellId: null, start: 0, end: 1 }, content: [{ text: "Footnote", runs: [] }] }],
      endnotes: [{ id: "end", anchor: { blockId: "last", rowId: null, cellId: null, start: 0, end: 1 }, content: [{ text: "Endnote", runs: [] }] }],
    };
    for (const replacement of [undefined, { text: "replacement", runs: [] }]) {
      const session = adapter.loadSnapshot(initial);
      const before = model(session);
      session.dispatch({ baseRevision: 1, commands: buildClearDocumentCommands(new BlockProjectionStore(session.readSnapshot()), before.pageSemantics, replacement) });
      const after = model(session);
      expect(after.root).toEqual(["first"]);
      expect(after.blocks[0].content?.text).toBe(replacement?.text ?? "");
      expect(after.pageSemantics.footnotes).toEqual([]);
      expect(after.pageSemantics.endnotes).toEqual([]);
      expect(after.pageSemantics.sections).toEqual([before.pageSemantics.sections[0]]);
      assertAtomicHistory(session, before, after);
      session.dispose();
    }
  });
});
