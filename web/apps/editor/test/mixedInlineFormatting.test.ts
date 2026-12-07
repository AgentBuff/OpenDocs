import { expect, it } from "vitest";
import { parseInlineStyle, type DocumentBlock, type DocumentModel } from "@open-office/schema/artifact";
import { mixedInlineRanges, wholeDocumentInlineRanges, inlineRangeCommand, inlineRangeStyles } from "../src/toolbar/mixedInlineFormatting.js";
const paragraph = (id: string, text: string): DocumentBlock => ({ id, kind: { type: "paragraph" }, data: { type: "none" }, children: [], content: { text, runs: [] }, presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false } });
const table: DocumentBlock = { ...paragraph("table", ""), content: null, kind: { type: "table" }, data: { type: "table", data: { columns: [{ id: "c", width: null }], rows: [{ id: "r", height: null, cells: [{ id: "cell", content: { text: "中🙂ab", runs: [] } }] }], mergedRanges: [] } } };
const model: DocumentModel = { root: ["first", "table", "last"], blocks: [paragraph("first", "abc"), table, paragraph("last", "def")], pageSetup: null, pageSemantics: { sections: [], footnotes: [], endnotes: [] }, references: { bookmarks: [], captions: [], crossReferences: [] } };
it("produces precise body and cell semantic patches from a cross-domain scalar selection", () => {
  const ranges = mixedInlineRanges(model, { start: { blockId: "first", offset: 1 }, end: { blockId: "table", rowId: "r", cellId: "cell", offset: 2 } });
  expect(ranges).toEqual([{ blockId: "first", start: 1, end: 3 }, { blockId: "table", rowId: "r", cellId: "cell", start: 0, end: 2 }]);
  expect(ranges.map(range => inlineRangeCommand(range, { bold: true }))).toEqual([
    { type: "patchInlineRange", blockId: "first", range: { start: 1, end: 3 }, patch: { bold: true } },
    { type: "patchTableCellInlineRange", blockId: "table", rowId: "r", cellId: "cell", range: { start: 0, end: 2 }, patch: { bold: true } },
  ]);
});
it("whole-document formatting includes table text and uses its canonical styles", () => {
  const ranges = wholeDocumentInlineRanges(model); expect(ranges).toHaveLength(3);
  expect(ranges[1]).toEqual({ blockId: "table", rowId: "r", cellId: "cell", start: 0, end: 4 });
  expect(inlineRangeStyles(table, ranges[1])).toEqual([parseInlineStyle(undefined)]);
  expect(mixedInlineRanges(model, { start: { blockId: "missing", offset: 0 }, end: { blockId: "table", rowId: "r", cellId: "cell", offset: 2 } })).toEqual([]);
});

it("leaves code-block font semantics to its dedicated renderer", () => {
  const code = { ...paragraph("code", "const x = 1"), kind: { type: "code" as const } };
  const extended = { ...model, root: [...model.root, "code"], blocks: [...model.blocks, code] };
  expect(wholeDocumentInlineRanges(extended).some(range => range.blockId === "code")).toBe(false);
});
