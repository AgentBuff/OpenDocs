import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, type DocumentBlock, type DocumentModel, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { initSync, loadSnapshot } from "../wasm/oo_document_wasm.js";
import { DocumentEngineAdapter } from "../src/index.js";
import { BlockProjectionStore } from "../../../apps/editor/src/store/blockProjectionStore.js";
import { buildDocumentReplacementCommands, buildTextReplacementCommands } from "../../../apps/editor/src/blocks/behaviors/textReplacementCommands.js";

initSync({ module: readFileSync(new URL("../wasm/oo_document_wasm_bg.wasm", import.meta.url)) });
const adapter = new DocumentEngineAdapter({ loadSnapshot });
function block(id: string, text: string): DocumentBlock {
  return { id, kind: { type: "paragraph" }, children: [], content: { text, runs: [] }, data: { type: "none" }, presentation: {
    align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false,
  } };
}
function snapshot(model: DocumentModel): SnapshotEnvelope {
  return { protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "replacement", kind: "document", revision: 1, payload: { kind: "document", data: model } } };
}
function documentModel(blocks: DocumentBlock[], root = blocks.map((item) => item.id)): DocumentModel {
  return { blocks, root, pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } };
}

describe("canonical WASM text selection replacement", () => {
  it("clears an object-first body with a new text root and preserves the first section's page bands", () => {
    const table: DocumentBlock = { ...block("table", ""), kind: { type: "table" }, content: null, data: { type: "table", data: { columns: [{ id: "col", width: null }], rows: [{ id: "row", height: null, cells: [{ id: "cell", content: { text: "first object", runs: [] } }] }], mergedRanges: [] } } };
    const initial = documentModel([table, block("last", "last")]);
    initial.pageSemantics.sections = [{ id: "section", startBlockId: table.id, pageSetup: null, header: { default: { segments: [{ type: "text", content: { text: "header", runs: [] } }] }, firstPage: null, evenPages: null }, footer: null, pageNumbering: null }];
    const engine = adapter.loadSnapshot(snapshot(initial)); const before = engine.readSnapshot().artifact.payload;
    const commands = buildDocumentReplacementCommands(new BlockProjectionStore(engine.readSnapshot()), initial.pageSemantics, [], () => "new-first");
    engine.dispatch({ baseRevision: 1, commands });
    const after = engine.readSnapshot().artifact.payload;
    if (after.kind !== "document") throw new Error("not a document");
    expect(after.data.root).toEqual(["new-first"]);
    expect(after.data.blocks).toMatchObject([{ id: "new-first", kind: { type: "paragraph" }, content: { text: "" } }]);
    expect(after.data.pageSemantics.sections).toEqual([{ ...initial.pageSemantics.sections[0], startBlockId: "new-first" }]);
    engine.undo(); expect(engine.readSnapshot().artifact.payload).toEqual(before); expect(engine.canUndo()).toBe(false);
    engine.dispose();
  });

  it("retains descendants after a nested final endpoint before the original following siblings", () => {
    const first = block("first", "abc"); first.children = ["parent", "sibling"];
    const parent = block("parent", "selected parent"); parent.children = ["last"];
    const last = block("last", "def"); last.children = ["child"];
    const initial = documentModel([first, parent, last, block("child", "after endpoint"), block("sibling", "following sibling")], ["first"]);
    const engine = adapter.loadSnapshot(snapshot(initial)); const before = engine.readSnapshot().artifact.payload;
    const plan = buildTextReplacementCommands({ projection: new BlockProjectionStore(engine.readSnapshot()), selection: { start: { blockId: "first", offset: 1 }, end: { blockId: "last", offset: 1 } }, content: [{ text: "X", runs: [] }], pageSemantics: initial.pageSemantics })!;
    engine.dispatch({ baseRevision: 1, commands: plan.commands });
    const after = engine.readSnapshot().artifact.payload;
    if (after.kind !== "document") throw new Error("not a document");
    expect(after.data.blocks.find((item) => item.id === "first")).toMatchObject({ children: ["child", "sibling"], content: { text: "aXef" } });
    engine.undo(); expect(engine.readSnapshot().artifact.payload).toEqual(before);
    engine.dispose();
  });
  it("replaces a whole body with multiple paragraphs in one undo while retaining its first header", () => {
    const first = block("first", "old"); first.children = ["child"];
    const initial = documentModel([first, block("child", "nested"), block("last", "last")], ["first", "last"]);
    initial.pageSemantics.sections = ["first", "last"].map((startBlockId) => ({ id: startBlockId, startBlockId, pageSetup: null,
      header: { default: { segments: [{ type: "text", content: { text: `header ${startBlockId}`, runs: [] } }] }, firstPage: null, evenPages: null }, footer: null, pageNumbering: null }));
    initial.pageSemantics.endnotes = [{ id: "note", anchor: { blockId: "child", rowId: null, cellId: null, start: 0, end: 1 }, content: [{ text: "note", runs: [] }] }];
    const engine = adapter.loadSnapshot(snapshot(initial));
    const before = engine.readSnapshot().artifact.payload;
    let id = 0;
    const commands = buildDocumentReplacementCommands(new BlockProjectionStore(engine.readSnapshot()), initial.pageSemantics, ["new", "second"].map((text) => ({ text, runs: [] })), () => `new-${++id}`);
    engine.dispatch({ baseRevision: 1, commands });
    const after = engine.readSnapshot().artifact.payload;
    if (after.kind !== "document") throw new Error("not a document");
    expect(after.data.root).toEqual(["first", "new-1"]);
    expect(after.data.blocks.map((item) => item.content?.text)).toEqual(["new", "second"]);
    expect(after.data.pageSemantics.sections).toEqual([initial.pageSemantics.sections[0]]);
    expect(after.data.pageSemantics.endnotes).toEqual([]);
    engine.undo(); expect(engine.readSnapshot().artifact.payload).toEqual(before); expect(engine.canUndo()).toBe(false);
    engine.dispose();
  });
  it.each(["X", ""])("replaces through a table and section boundary with '%s', preserves descendants and remaps unselected note anchors", (inserted) => {
    const first = block("first", "abc");
    const last = block("last", "def"); last.children = ["child"];
    const table: DocumentBlock = { ...block("table", ""), kind: { type: "table" }, content: null, data: { type: "table", data: { columns: [{ id: "col", width: null }], rows: [{ id: "row", height: null, cells: [{ id: "cell", content: { text: "selected table", runs: [] } }] }], mergedRanges: [] } } };
    const initial = documentModel([first, table, last, block("child", "retained")], ["first", "table", "last"]);
    initial.pageSemantics.sections = ["first", "last"].map((startBlockId) => ({ id: startBlockId, startBlockId, pageSetup: null, header: null, footer: null, pageNumbering: null }));
    initial.pageSemantics.footnotes = [
      { id: "prefix", anchor: { blockId: "first", rowId: null, cellId: null, start: 0, end: 1 }, content: [{ text: "before", runs: [] }] },
      { id: "suffix", anchor: { blockId: "last", rowId: null, cellId: null, start: 2, end: 3 }, content: [{ text: "after", runs: [] }] },
      { id: "child-note", anchor: { blockId: "child", rowId: null, cellId: null, start: 0, end: 1 }, content: [{ text: "child note", runs: [] }] },
      { id: "selected", anchor: { blockId: "table", rowId: "row", cellId: "cell", start: 0, end: 1 }, content: [{ text: "deleted", runs: [] }] },
    ];
    const engine = adapter.loadSnapshot(snapshot(initial));
    const before = engine.readSnapshot().artifact.payload;
    const plan = buildTextReplacementCommands({ projection: new BlockProjectionStore(engine.readSnapshot()), selection: { start: { blockId: "first", offset: 1 }, end: { blockId: "last", offset: 1 } }, content: [{ text: inserted, runs: [] }], pageSemantics: initial.pageSemantics })!;
    expect(plan.focus).toEqual({ blockId: "first", offset: 1 + inserted.length });
    engine.dispatch({ baseRevision: 1, commands: plan.commands });
    const after = engine.readSnapshot().artifact.payload;
    if (after.kind !== "document") throw new Error("not a document");
    expect(after.data.root).toEqual(["first"]);
    expect(after.data.blocks.find((item) => item.id === "first")).toMatchObject({ children: ["child"], content: { text: `a${inserted}ef` } });
    expect(after.data.pageSemantics.sections.map((section) => section.id)).toEqual(["first"]);
    expect(after.data.pageSemantics.footnotes.map((note) => [note.id, note.anchor.blockId, note.anchor.start, note.anchor.end])).toEqual([
      ["prefix", "first", 0, 1], ["suffix", "first", 2 + inserted.length, 3 + inserted.length], ["child-note", "child", 0, 1],
    ]);
    engine.undo(); expect(engine.readSnapshot().artifact.payload).toEqual(before); expect(engine.canUndo()).toBe(false);
    engine.redo(); expect(engine.readSnapshot().artifact.payload).toEqual(after);
    engine.dispose();
  });

  it("pastes multiple paragraphs as one batch and retains the last section with its suffix", () => {
    const initial = documentModel([block("first", "abc"), block("last", "def")]);
    initial.pageSemantics.sections = ["first", "last"].map((startBlockId) => ({ id: startBlockId, startBlockId, pageSetup: null, header: null, footer: null, pageNumbering: null }));
    const engine = adapter.loadSnapshot(snapshot(initial));
    const before = engine.readSnapshot().artifact.payload;
    let id = 0;
    const plan = buildTextReplacementCommands({ projection: new BlockProjectionStore(engine.readSnapshot()), selection: { start: { blockId: "first", offset: 1 }, end: { blockId: "last", offset: 2 } }, content: ["X", "Y", "Z"].map((text) => ({ text, runs: [] })), pageSemantics: initial.pageSemantics, createBlockId: () => `new-${++id}` })!;
    engine.dispatch({ baseRevision: 1, commands: plan.commands });
    const after = engine.readSnapshot().artifact.payload;
    if (after.kind !== "document") throw new Error("not a document");
    const byId = new Map(after.data.blocks.map((item) => [item.id, item]));
    expect(after.data.root.map((blockId) => byId.get(blockId)?.content?.text)).toEqual(["aX", "Y", "Zf"]);
    expect(plan.focus).toEqual({ blockId: "new-1", offset: 1 });
    expect(after.data.pageSemantics.sections[1].startBlockId).toBe("new-1");
    engine.undo(); expect(engine.readSnapshot().artifact.payload).toEqual(before); expect(engine.canUndo()).toBe(false);
    engine.redo(); expect(engine.readSnapshot().artifact.payload).toEqual(after);
    engine.dispose();
  });

  it("uses scalar selection offsets and destination inline style for plain inserted text", () => {
    const source = block("source", "甲🙂乙");
    source.content!.runs = [{ start: 0, end: 3, style: { bold: true, italic: false, underline: false, strikethrough: false, fontFamily: null, fontSize: 22, color: null, highlight: null, verticalAlign: null } }];
    const initial = documentModel([source]);
    const engine = adapter.loadSnapshot(snapshot(initial));
    const plan = buildTextReplacementCommands({ projection: new BlockProjectionStore(engine.readSnapshot()), selection: { start: { blockId: "source", offset: 1 }, end: { blockId: "source", offset: 2 } }, content: [{ text: "字", runs: [] }] })!;
    engine.dispatch({ baseRevision: 1, commands: plan.commands });
    const result = engine.readBlock("source");
    expect(result.content?.text).toBe("甲字乙");
    expect(result.content?.runs.every((run) => run.style.bold && run.style.fontSize === 22)).toBe(true);
    engine.dispose();
  });
});
