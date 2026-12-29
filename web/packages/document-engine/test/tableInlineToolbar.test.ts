import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, parseInlineStyle, type DocumentBlock, type InlineStylePatch, type SnapshotEnvelope, type TableBlock } from "@open-office/schema/artifact";
import { initSync, loadSnapshot } from "../wasm/oo_document_wasm.js";
import { DocumentEngineAdapter, type DocumentEngineSession } from "../src/index.js";
import { tableInlineCommand, type TableInlineTarget } from "../../../apps/editor/src/toolbar/inlineCommands.js";

initSync({ module: readFileSync(new URL("../wasm/oo_document_wasm_bg.wasm", import.meta.url)) });
const adapter = new DocumentEngineAdapter({ loadSnapshot });

function fixture(): SnapshotEnvelope {
  const block: DocumentBlock = {
    id: "table", kind: { type: "table" }, children: [], content: null,
    presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
    data: { type: "table", data: {
      columns: [{ id: "c1", width: null }, { id: "c2", width: null }],
      rows: ["r1", "r2"].map((id) => ({ id, height: null, cells: ["a", "b"].map((suffix) => ({ id: `${id}-${suffix}`, content: { text: "中🙂abc", runs: [] } })) })), mergedRanges: [],
    } },
  };
  return { protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "table-inline", revision: 1, kind: "document", payload: { kind: "document", data: { blocks: [block], root: [block.id], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } } } } };
}

function table(session: DocumentEngineSession): TableBlock {
  const payload = session.readSnapshot().artifact.payload;
  if (payload.kind !== "document" || payload.data.blocks[0].data.type !== "table") throw new Error("not a table");
  return payload.data.blocks[0].data.data;
}

const grid: TableInlineTarget = { blockId: "table", selection: { kind: "row", id: "r1" } };
const attrs: InlineStylePatch = { bold: true, italic: true, underline: true, underlineStyle: "dotted", letterSpacing: -0.5, charScale: 115, strikethrough: true, fontFamily: "SimSun", westernFontFamily: "Arial", fontSize: 24, color: "#123456", highlight: "#fedcba", verticalAlign: "superscript" };
const clear: InlineStylePatch = { bold: null, italic: null, underline: null, underlineStyle: null, letterSpacing: null, charScale: null, strikethrough: null, fontFamily: null, westernFontFamily: null, fontSize: null, color: null, highlight: null, verticalAlign: null };

describe("shared table toolbar commands through canonical WASM", () => {
  it("applies all inline fields to only the scalar native text range and undoes as one intent", () => {
    const session = adapter.loadSnapshot(fixture());
    const before = table(session);
    const target: TableInlineTarget = { blockId: "table", selection: { kind: "cell", rowId: "r1", cellId: "r1-a" }, textRange: { rowId: "r1", cellId: "r1-a", start: 1, end: 3 } };
    session.dispatch({ baseRevision: 1, commands: [tableInlineCommand(target, attrs)] });
    const after = table(session);
    expect(after.rows[0].cells[0].content.runs).toEqual([
      { start: 0, end: 1, style: parseInlineStyle(undefined) }, { start: 1, end: 3, style: parseInlineStyle(attrs) }, { start: 3, end: 5, style: parseInlineStyle(undefined) },
    ]);
    expect(after.rows[0].cells[1]).toEqual(before.rows[0].cells[1]);
    session.undo(); expect(table(session)).toEqual(before);
    session.redo(); expect(table(session)).toEqual(after);
    session.dispose();
  });

  it("sets and clears the same complete inline patch on a stable grid scope without changing other rows", () => {
    const session = adapter.loadSnapshot(fixture());
    const initial = table(session);
    session.dispatch({ baseRevision: 1, commands: [tableInlineCommand(grid, attrs)] });
    const formatted = table(session);
    for (const cell of formatted.rows[0].cells) expect(cell.content.runs[0].style).toEqual(parseInlineStyle(attrs));
    session.dispatch({ baseRevision: session.revision(), commands: [tableInlineCommand(grid, clear)] });
    for (const cell of table(session).rows[0].cells) expect(cell.content.runs[0].style).toEqual(parseInlineStyle(undefined));
    expect(table(session).rows[1]).toEqual(initial.rows[1]);
    session.undo(); expect(table(session)).toEqual(formatted);
    session.dispose();
  });

  it("rejects an invalid grid patch atomically after an earlier valid command in the same batch", () => {
    const session = adapter.loadSnapshot(fixture());
    const before = session.readSnapshot();
    expect(() => session.dispatch({ baseRevision: 1, commands: [tableInlineCommand(grid, { bold: true }), tableInlineCommand(grid, { color: "url(invalid)" })] })).toThrow();
    expect(session.readSnapshot()).toEqual(before);
    expect(session.canUndo()).toBe(false);
    session.dispose();
  });
});
