// @vitest-environment jsdom
import { beforeEach, describe, expect, it } from "vitest";
import { parseInlineStyle, type TableBlock } from "@open-office/schema/artifact";
import { tableInlineCommand, tableInlineStyles, readNativeTableInlineTarget } from "../src/toolbar/inlineCommands.js";
import { readTableToolbarSelectionState, readToolbarSelectionState } from "../src/toolbar/selectionState.js";

const bold = parseInlineStyle({ bold: true, fontFamily: "Arial", fontSize: 24, color: "#123456" });
const table: TableBlock = {
  columns: [{ id: "c1", width: null }, { id: "c2", width: null }],
  rows: [{ id: "r1", height: null, cells: [
    { id: "a", content: { text: "中🙂abc", runs: [{ start: 0, end: 2, style: parseInlineStyle(undefined) }, { start: 2, end: 5, style: bold }] } },
    { id: "b", content: { text: "bold", runs: [{ start: 0, end: 4, style: bold }] } },
  ] }], mergedRanges: [],
};

describe("shared document toolbar targets for table content", () => {
  beforeEach(() => { document.body.innerHTML = ""; window.getSelection()?.removeAllRanges(); });

  it("reads a native cell text selection using scalar offsets and only its selected styles", () => {
    document.body.innerHTML = '<div class="block-editor__stage"><div data-block-id="table"><table><tbody><tr><td contenteditable="true" data-table-row-id="r1" data-table-cell-id="a">中🙂<strong>abc</strong></td></tr></tbody></table></div></div>';
    const node = document.querySelector("strong")!.firstChild!;
    const range = document.createRange(); range.setStart(node, 0); range.setEnd(node, 2);
    window.getSelection()?.addRange(range);
    const target = readNativeTableInlineTarget()!;
    expect(target).toEqual({ blockId: "table", selection: { kind: "cell", rowId: "r1", cellId: "a" }, textRange: { rowId: "r1", cellId: "a", start: 2, end: 4 } });
    expect(readToolbarSelectionState()).toMatchObject({ hasTextSelection: true, hasTextCaret: false, marks: { bold: true } });
    expect(tableInlineStyles(table, target)).toEqual([bold]);
    expect(tableInlineCommand(target, { italic: true })).toEqual({ type: "patchTableCellInlineRange", blockId: "table", rowId: "r1", cellId: "a", range: { start: 2, end: 4 }, patch: { italic: true } });
  });

  it("uses formatTableCells for a logical rectangle and retains all supported inline patch fields", () => {
    const selection = { kind: "range" as const, startRowId: "r1", endRowId: "r1", startColumnId: "c1", endColumnId: "c2" };
    const patch = { fontFamily: "Arial", fontSize: 24, color: "#123456", highlight: null, bold: true, verticalAlign: "superscript" as const };
    expect(tableInlineCommand({ blockId: "table", selection }, patch)).toEqual({ type: "formatTableCells", blockId: "table", selection, patch: { textAttrs: patch } });
    expect(readTableToolbarSelectionState(table, selection)).toMatchObject({ hasTextSelection: true, hasTextCaret: false, marks: { bold: false }, fontFamily: null, fontSize: null, color: null });
    expect(readTableToolbarSelectionState(table, { kind: "column", id: "c2" })).toMatchObject({ marks: { bold: true }, fontFamily: "Arial", fontSize: 24, color: "#123456" });
  });

  it("treats implicit runs as plain and ignores empty cells when reducing existing text", () => {
    const implicit = structuredClone(table);
    implicit.rows[0].cells[0].content = { text: "plain", runs: [] };
    expect(readTableToolbarSelectionState(implicit, { kind: "all" }).marks.bold).toBe(false);
    implicit.rows[0].cells[0].content = { text: "", runs: [] };
    expect(readTableToolbarSelectionState(implicit, { kind: "all" }).marks.bold).toBe(true);
    expect(readTableToolbarSelectionState(implicit, { kind: "row", id: "missing" }).hasTextSelection).toBe(false);
  });

  it("reads persisted empty-cell presets and reports mixed defaults without inventing text", () => {
    const empty = structuredClone(table);
    for (const cell of empty.rows[0].cells) { cell.content = { text: "", runs: [] }; cell.style = { defaultTextStyle: bold }; }
    expect(readTableToolbarSelectionState(empty, { kind: "all" })).toMatchObject({ marks: { bold: true }, fontFamily: "Arial", fontSize: 24 });
    empty.rows[0].cells[1].style = { defaultTextStyle: parseInlineStyle({ bold: false }) };
    expect(readTableToolbarSelectionState(empty, { kind: "all" })).toMatchObject({ marks: { bold: false }, fontFamily: null, fontSize: null });
    expect(empty.rows[0].cells.every(cell => cell.content.text === "" && cell.content.runs.length === 0)).toBe(true);
  });

  it("reports a common color across CSS spellings and retains translucent highlight alpha", () => {
    const colors = structuredClone(table);
    colors.rows[0].cells[0].content = { text: "a", runs: [{ start: 0, end: 1, style: { ...bold, highlight: "#12345680" } }] };
    colors.rows[0].cells[1].content.runs[0].style = { ...bold, color: "rgb(18, 52, 86)", highlight: "rgba(18, 52, 86, 0.5)" };
    expect(readTableToolbarSelectionState(colors, { kind: "all" })).toMatchObject({ color: "#123456", highlight: "#12345680" });
  });
});
