import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, parseInlineStyle, type DocumentBlock, type DocumentModel, type RichText, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { initSync, loadSnapshot } from "../wasm/oo_document_wasm.js";
import { DocumentEngineAdapter, type DocumentEngineSession } from "../src/index.js";
import { TypingStyle } from "../../../apps/editor/src/runtime/typingStyle.js";

initSync({ module: readFileSync(new URL("../wasm/oo_document_wasm_bg.wasm", import.meta.url)) });
const adapter = new DocumentEngineAdapter({ loadSnapshot });

function fixture(content: RichText): SnapshotEnvelope {
  const block: DocumentBlock = {
    id: "body", kind: { type: "paragraph" }, children: [], data: { type: "none" }, content,
    presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
  };
  return { protocolVersion: 1, artifact: {
    format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "typing-attributes", revision: 1, kind: "document",
    payload: { kind: "document", data: { blocks: [block], root: [block.id], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } } },
  } };
}

function model(session: DocumentEngineSession): DocumentModel {
  const payload = session.readSnapshot().artifact.payload;
  if (payload.kind !== "document") throw new Error("not a document");
  return payload.data;
}

describe("typing attributes through the real canonical WASM engine", () => {
  it("presets without a transaction, then persists composed Unicode with every supported attribute", () => {
    const empty = { text: "", runs: [] };
    const session = adapter.loadSnapshot(fixture(empty));
    const before = session.readSnapshot();
    const typing = new TypingStyle();
    const style = typing.patch({ blockId: "body", offset: 0 }, empty, {
      bold: true, italic: true, underline: true, underlineStyle: "dotted", letterSpacing: -0.5, charScale: 115, strikethrough: true, fontFamily: "Arial", fontSize: 24,
      color: "#123456", highlight: "#fedcba", verticalAlign: "subscript",
    });
    expect(session.readSnapshot()).toEqual(before);
    expect(session.canUndo()).toBe(false);
    const content = typing.applyInput({ blockId: "body" }, empty, { text: "输入🙂", runs: [] }, { blockId: "body", offset: 3 });
    session.dispatch({ baseRevision: session.revision(), commands: [{ type: "replaceBlockText", blockId: "body", content }] });
    expect(model(session).blocks[0].content).toEqual({ text: "输入🙂", runs: [{ start: 0, end: 3, style }] });
    const reloaded = adapter.loadSnapshot(JSON.parse(JSON.stringify(session.readSnapshot())) as SnapshotEnvelope);
    expect(model(reloaded)).toEqual(model(session));
    session.undo(); expect(session.readSnapshot().artifact.payload).toEqual(before.artifact.payload);
    session.redo(); expect(model(session).blocks[0].content).toEqual(content);
    reloaded.dispose(); session.dispose();
  });

  it("writes an explicit plain insertion between two bold runs without changing their style", () => {
    const bold = parseInlineStyle({ bold: true });
    const source = { text: "aa", runs: [{ start: 0, end: 2, style: bold }] };
    const session = adapter.loadSnapshot(fixture(source));
    const typing = new TypingStyle();
    typing.patch({ blockId: "body", offset: 1 }, source, { bold: false });
    const content = typing.applyInput({ blockId: "body" }, source, { text: "aaa", runs: [{ start: 0, end: 3, style: bold }] });
    session.dispatch({ baseRevision: session.revision(), commands: [{ type: "replaceBlockText", blockId: "body", content }] });
    expect(model(session).blocks[0].content?.runs.map((run) => [run.start, run.end, run.style.bold])).toEqual([[0, 1, true], [1, 2, false], [2, 3, true]]);
    session.undo(); expect(model(session).blocks[0].content).toEqual(source);
    session.dispose();
  });
});
