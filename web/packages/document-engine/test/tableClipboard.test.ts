import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, type DocumentBlock, type SnapshotEnvelope, type TableBlock } from "@open-office/schema/artifact";
import { initSync, loadSnapshot } from "../wasm/oo_document_wasm.js";
import { DocumentEngineAdapter } from "../src/index.js";
import { clearTableCellCommands, parseTableClipboard, pasteTableCellCommands } from "../../../apps/editor/src/blocks/table/commands.js";
import { tableSelectionText, type TableSelection } from "../../../apps/editor/src/blocks/table/model.js";

initSync({ module: readFileSync(new URL("../wasm/oo_document_wasm_bg.wasm", import.meta.url)) });
const adapter = new DocumentEngineAdapter({ loadSnapshot });
function fixture(): SnapshotEnvelope {
  const block: DocumentBlock = {
    id: "table", kind: { type: "table" }, content: null, children: [],
    presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
    data: { type: "table", data: {
      columns: ["c1", "c2"].map((id) => ({ id, width: null })),
      rows: ["r1", "r2"].map((id) => ({ id, height: null, cells: ["1", "2"].map((c) => ({ id: `${id}-${c}`, content: { text: `${id}-${c}`, runs: [] } })) })),
      mergedRanges: [],
    } },
  };
  return { protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "table-clipboard", revision: 1, kind: "document", payload: { kind: "document", data: { blocks: [block], root: [block.id], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } } } } };
}
function table(snapshot: SnapshotEnvelope): TableBlock {
  if (snapshot.artifact.payload.kind !== "document") throw new Error("not document");
  const data = snapshot.artifact.payload.data.blocks[0].data;
  if (data.type !== "table") throw new Error("not table");
  return data.data;
}

describe("canonical table clipboard transactions", () => {
  it("expands both dimensions and restores all IDs and content with one undo", () => {
    const session = adapter.loadSnapshot(fixture());
    const before = table(session.readSnapshot());
    session.dispatch({ baseRevision: 1, commands: pasteTableCellCommands("table", before, { kind: "cell", rowId: "r2", cellId: "r2-2" }, "001\t=SUM(A1)\nTRUE\t🙂") });
    const after = table(session.readSnapshot());
    expect(after.rows.map((row) => row.cells.map((cell) => cell.content.text))).toEqual([
      ["r1-1", "r1-2", ""], ["r2-1", "001", "=SUM(A1)"], ["", "TRUE", "🙂"],
    ]);
    session.undo(); expect(table(session.readSnapshot())).toEqual(before); expect(session.canUndo()).toBe(false);
    session.redo(); expect(table(session.readSnapshot())).toEqual(after);
    session.dispose();
  });
  it("replaces a selected rectangle without losing the grid or unrelated cells", () => {
    const session = adapter.loadSnapshot(fixture());
    const before = table(session.readSnapshot());
    session.dispatch({ baseRevision: 1, commands: pasteTableCellCommands("table", before, { kind: "row", id: "r1" }, "replacement") });
    expect(table(session.readSnapshot()).rows.map((row) => row.cells.map((cell) => [cell.id, cell.content.text]))).toEqual([
      [["r1-1", "replacement"], ["r1-2", ""]], [["r2-1", "r2-1"], ["r2-2", "r2-2"]],
    ]);
    session.undo(); expect(table(session.readSnapshot())).toEqual(before); expect(session.canUndo()).toBe(false);
    session.dispose();
  });
  it("round-trips quoted tabs, newlines, quotes, and trailing empty cells", () => {
    const source = table(fixture());
    source.rows[0].cells[0].content.text = 'first\nline\t"quote"';
    source.rows[0].cells[1].content.text = "";
    expect(parseTableClipboard(tableSelectionText(source, { kind: "all" }))).toEqual([['first\nline\t"quote"', ""], ["r2-1", "r2-2"]]);
    expect(parseTableClipboard('"a\nb"\t001\r\n')).toEqual([["a\nb", "001"]]);
  });
  it("distinguishes an explicit final empty row from an external TSV record terminator", () => {
    expect(parseTableClipboard("A\n")).toEqual([["A"]]);
    expect(parseTableClipboard('A\n""')).toEqual([["A"], [""]]);
    expect(parseTableClipboard('A\n""\r\n')).toEqual([["A"], [""]]);
    expect(parseTableClipboard('""\n""')).toEqual([[""], [""]]);
    expect(parseTableClipboard("A\n\n")).toEqual([["A"], [""]]);
    expect(parseTableClipboard('"a\n"')).toEqual([["a\n"]]);
    expect(parseTableClipboard("")).toEqual([[""]]);
  });
  it("copies a column ending in an empty row and clears the destination's last value in one undoable batch", () => {
    const source = table(fixture());
    source.rows[0].cells[0].content.text = "A";
    source.rows[1].cells[0].content.text = "";
    const clipboard = tableSelectionText(source, { kind: "column", id: "c1" });
    expect(clipboard).toBe('A\n""');
    expect(parseTableClipboard(clipboard)).toEqual([["A"], [""]]);
    const session = adapter.loadSnapshot(fixture());
    const before = table(session.readSnapshot());
    session.dispatch({ baseRevision: 1, commands: pasteTableCellCommands("table", before, { kind: "cell", rowId: "r1", cellId: "r1-1" }, clipboard) });
    const after = table(session.readSnapshot());
    expect(after.rows.map((row) => row.cells.map((cell) => cell.content.text))).toEqual([["A", "r1-2"], ["", "r2-2"]]);
    session.undo(); expect(table(session.readSnapshot())).toEqual(before); expect(session.canUndo()).toBe(false);
    session.redo(); expect(table(session.readSnapshot())).toEqual(after);
    session.dispose();
  });
  it("round-trips single-column empty ranges and all-empty tables", () => {
    const source = table(fixture());
    for (const row of source.rows) for (const cell of row.cells) cell.content.text = "";
    expect(parseTableClipboard(tableSelectionText(source, { kind: "column", id: "c1" }))).toEqual([[""], [""]]);
    expect(parseTableClipboard(tableSelectionText(source, { kind: "range", startRowId: "r1", endRowId: "r2", startColumnId: "c1", endColumnId: "c1" }))).toEqual([[""], [""]]);
    expect(parseTableClipboard(tableSelectionText(source, { kind: "all" }))).toEqual([["", ""], ["", ""]]);
  });
  it("refuses a paste across merges and an oversized grid before producing any commands", () => {
    const source = table(fixture());
    source.mergedRanges = [{ startRowId: "r1", endRowId: "r1", startColumnId: "c1", endColumnId: "c2" }];
    const selected = { kind: "cell" as const, rowId: "r1", cellId: "r1-1" };
    expect(() => pasteTableCellCommands("table", source, selected, "a\tb")).toThrow("合并单元格");
    expect(() => pasteTableCellCommands("table", source, selected, Array(101).fill("a").join("\n"))).toThrow("100 行");
    expect(source.rows[0].cells[0].content.text).toBe("r1-1");
  });
  it("rejects single-field writes and clears through merged backing cells without changing the snapshot or undo history", () => {
    const initial = fixture();
    table(initial).mergedRanges = [{ startRowId: "r1", endRowId: "r1", startColumnId: "c1", endColumnId: "c2" }];
    const session = adapter.loadSnapshot(initial);
    const before = session.readSnapshot();
    const source = table(before);
    const selections: TableSelection[] = [
      { kind: "column", id: "c2" },
      { kind: "column", id: "c1" },
      { kind: "row", id: "r1" },
      { kind: "range", startRowId: "r1", endRowId: "r2", startColumnId: "c2", endColumnId: "c2" },
      { kind: "all" },
      { kind: "cell", rowId: "r1", cellId: "r1-2" },
    ];
    for (const selection of selections) {
      expect(() => session.dispatch({ baseRevision: 1, commands: pasteTableCellCommands("table", source, selection, "X") })).toThrow("合并单元格");
      expect(() => session.dispatch({ baseRevision: 1, commands: clearTableCellCommands("table", source, selection) })).toThrow("合并单元格");
      expect(session.readSnapshot()).toEqual(before);
      expect(session.canUndo()).toBe(false);
    }
    session.dispose();
  });
  it("still permits replacing and clearing a visible merged anchor without touching hidden content", () => {
    const initial = fixture();
    table(initial).mergedRanges = [{ startRowId: "r1", endRowId: "r1", startColumnId: "c1", endColumnId: "c2" }];
    const session = adapter.loadSnapshot(initial);
    const before = table(session.readSnapshot());
    const anchor = { kind: "cell" as const, rowId: "r1", cellId: "r1-1" };
    session.dispatch({ baseRevision: 1, commands: pasteTableCellCommands("table", before, anchor, "X") });
    const afterPaste = table(session.readSnapshot());
    expect(afterPaste.rows[0].cells.map((cell) => cell.content.text)).toEqual(["X", "r1-2"]);
    expect(afterPaste.mergedRanges).toEqual(before.mergedRanges);
    session.undo(); expect(table(session.readSnapshot())).toEqual(before);
    session.dispatch({ baseRevision: session.readSnapshot().artifact.revision, commands: clearTableCellCommands("table", before, anchor) });
    expect(table(session.readSnapshot()).rows[0].cells.map((cell) => cell.content.text)).toEqual(["", "r1-2"]);
    session.undo(); expect(table(session.readSnapshot())).toEqual(before);
    session.dispose();
  });
});
