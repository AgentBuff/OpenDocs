import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, type DocumentBlock, type DocumentModel, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { initSync, loadSnapshot } from "../wasm/oo_document_wasm.js";
import { DocumentEngineAdapter } from "../src/index.js";
import { BlockProjectionStore } from "../../../apps/editor/src/store/blockProjectionStore.js";
import { buildImageSelectionInsertCommands } from "../../../apps/editor/src/blocks/behaviors/imageInsertionCommands.js";

initSync({ module: readFileSync(new URL("../wasm/oo_document_wasm_bg.wasm", import.meta.url)) });
const adapter = new DocumentEngineAdapter({ loadSnapshot });
function block(id: string, text: string): DocumentBlock {
  return { id, kind: { type: "paragraph" }, children: [], content: { text, runs: [] }, data: { type: "none" }, presentation: {
    align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false,
  } };
}
function fixture(model: DocumentModel): SnapshotEnvelope {
  return { protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "image-selection", kind: "document", revision: 1, payload: { kind: "document", data: model } } };
}
function documentModel(blocks: DocumentBlock[], root = blocks.map(block => block.id)): DocumentModel {
  return { blocks, root, pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } };
}
const style = { bold: true, italic: false, underline: false, strikethrough: false, fontFamily: null, fontSize: 24, color: null, highlight: null, verticalAlign: null };

describe("images replace the captured selection as one canonical transaction", () => {
  it("splits a Unicode selection, preserves styled ends, child order and note anchors, and undoes atomically", () => {
    const source = block("source", "甲🙂乙"); source.children = ["child"];
    source.content!.runs = [{ start: 0, end: 3, style }];
    const initial = documentModel([source, block("child", "nested")], ["source"]);
    initial.pageSemantics.footnotes = [{ id: "tail-note", anchor: { blockId: "source", rowId: null, cellId: null, start: 2, end: 3 }, content: [{ text: "note", runs: [] }] }];
    const engine = adapter.loadSnapshot(fixture(initial));
    try {
      const before = engine.readSnapshot().artifact.payload;
      const commands = buildImageSelectionInsertCommands({ projection: new BlockProjectionStore(engine.readSnapshot()), selection: { start: { blockId: "source", offset: 1 }, end: { blockId: "source", offset: 2 } }, pageSemantics: initial.pageSemantics, imageBlockId: "image", suffixBlockId: "suffix", assetId: "asset", alt: "paste" })!;
      engine.dispatch({ baseRevision: 1, commands });
      const after = engine.readSnapshot().artifact.payload;
      if (after.kind !== "document") throw new Error("not document");
      expect(after.data.root).toEqual(["source", "image", "suffix"]);
      expect(engine.readBlock("source")).toMatchObject({ content: { text: "甲", runs: [{ start: 0, end: 1, style }] }, children: [] });
      expect(engine.readBlock("suffix")).toMatchObject({ content: { text: "乙", runs: [{ start: 0, end: 1, style }] }, children: ["child"] });
      expect(after.data.pageSemantics.footnotes[0].anchor).toMatchObject({ blockId: "suffix", start: 0, end: 1 });
      engine.undo(); expect(engine.readSnapshot().artifact.payload).toEqual(before); expect(engine.canUndo()).toBe(false);
      engine.redo(); expect(engine.readSnapshot().artifact.payload).toEqual(after);
    } finally { engine.dispose(); }
  });

  it("replaces cross-block objects while retaining suffix kind, section, descendants and surviving notes", () => {
    const first = block("first", "abc"); first.kind = { type: "heading", level: 2 };
    const divider = { ...block("divider", ""), kind: { type: "divider" }, content: null };
    const last = block("last", "def"); last.kind = { type: "todo" }; last.data = { type: "todo", data: { checked: true } }; last.children = ["child"]; last.presentation.indentStart = 2;
    const initial = documentModel([first, divider, last, block("child", "nested")], ["first", "divider", "last"]);
    initial.pageSemantics.sections = ["first", "last"].map(startBlockId => ({ id: startBlockId, startBlockId, pageSetup: null, header: null, footer: null, pageNumbering: null }));
    initial.pageSemantics.footnotes = [
      { id: "removed", anchor: { blockId: "last", rowId: null, cellId: null, start: 0, end: 1 }, content: [{ text: "selected note", runs: [] }] },
      { id: "suffix-note", anchor: { blockId: "last", rowId: null, cellId: null, start: 2, end: 3 }, content: [{ text: "keep", runs: [] }] },
      { id: "child-note", anchor: { blockId: "child", rowId: null, cellId: null, start: 0, end: 1 }, content: [{ text: "nested", runs: [] }] },
    ];
    const engine = adapter.loadSnapshot(fixture(initial));
    try {
      const before = engine.readSnapshot().artifact.payload;
      engine.dispatch({ baseRevision: 1, commands: buildImageSelectionInsertCommands({ projection: new BlockProjectionStore(engine.readSnapshot()), selection: { start: { blockId: "first", offset: 1 }, end: { blockId: "last", offset: 2 } }, pageSemantics: initial.pageSemantics, imageBlockId: "image", suffixBlockId: "suffix", assetId: "asset", alt: "paste" })! });
      const after = engine.readSnapshot().artifact.payload;
      if (after.kind !== "document") throw new Error("not document");
      expect(after.data.root).toEqual(["first", "image", "suffix"]);
      expect(engine.readBlock("first")).toMatchObject({ kind: { type: "heading", level: 2 }, content: { text: "a" } });
      expect(engine.readBlock("suffix")).toMatchObject({ kind: { type: "todo" }, data: { type: "todo", data: { checked: true } }, presentation: { indentStart: 2 }, content: { text: "f" }, children: ["child"] });
      expect(after.data.pageSemantics.sections.map(section => section.startBlockId)).toEqual(["first", "suffix"]);
      expect(after.data.pageSemantics.footnotes.map(note => [note.id, note.anchor.blockId, note.anchor.start, note.anchor.end])).toEqual([["suffix-note", "suffix", 0, 1], ["child-note", "child", 0, 1]]);
      engine.undo(); expect(engine.readSnapshot().artifact.payload).toEqual(before); expect(engine.canUndo()).toBe(false);
      engine.redo(); expect(engine.readSnapshot().artifact.payload).toEqual(after);
    } finally { engine.dispose(); }
  });

  it("rejects a non-text endpoint without altering any source content", () => {
    const initial = documentModel([block("first", "abc"), { ...block("object", ""), kind: { type: "divider" }, content: null }]);
    expect(buildImageSelectionInsertCommands({ projection: new BlockProjectionStore(fixture(initial)), selection: { start: { blockId: "first", offset: 1 }, end: { blockId: "object", offset: 0 } }, pageSemantics: initial.pageSemantics, imageBlockId: "image", suffixBlockId: "suffix", assetId: "asset", alt: "paste" })).toBeNull();
    expect(initial.blocks[0].content?.text).toBe("abc");
  });
});
