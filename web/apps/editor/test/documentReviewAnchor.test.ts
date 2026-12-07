// @vitest-environment jsdom
import { beforeEach, describe, expect, it } from "vitest";
import type { DocumentBlock, DocumentModel } from "@open-office/schema/artifact";
import { parseDocumentReviewAnchor } from "@open-office/schema/api";
import { reviewAnchorContext, reviewAnchorForRange, reviewQuotedText } from "../src/interaction/documentReviewAnchor.js";
import { emptyReviewDraft, loadReviewDraft, parseReviewDraft, saveReviewDraft } from "../src/interaction/reviewDraftStore.js";
const paragraph = (id: string, text: string): DocumentBlock => ({ id, kind: { type: "paragraph" }, data: { type: "none" }, children: [], content: { text, runs: [] }, presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false } });
const model = (): DocumentModel => ({ blocks: [paragraph("first", "A中🙂Z"), paragraph("empty", ""), paragraph("last", "尾文字")], root: ["first", "empty", "last"], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } });
const selection = { start: { blockId: "first", offset: 1 }, end: { blockId: "last", offset: 2 } };
beforeEach(() => {
  const storage = () => {
    const values = new Map<string, string>();
    return { getItem: (key: string) => values.get(key) ?? null, setItem: (key: string, value: string) => { values.set(key, value); }, removeItem: (key: string) => { values.delete(key); }, clear: () => values.clear(), key: (index: number) => [...values.keys()][index] ?? null, get length() { return values.size; } };
  };
  Object.defineProperty(window, "localStorage", { configurable: true, value: storage() });
  Object.defineProperty(window, "sessionStorage", { configurable: true, value: storage() });
});
describe("review anchors and offline comment drafts", () => {
  it("uses all canonical paragraphs, including empty/unmounted text and Unicode scalar bounds", () => {
    const doc = model(); const anchor = reviewAnchorForRange(doc, selection, 4)!;
    expect(anchor.ranges).toEqual([{ blockId: "first", start: 1, end: 4 }, { blockId: "empty", start: 0, end: 0 }, { blockId: "last", start: 0, end: 2 }]);
    expect(reviewQuotedText(anchor, reviewAnchorContext(doc, anchor)!)).toBe("中🙂Z\n\n尾文");
    expect(reviewAnchorForRange(doc, "document", 4)?.ranges).toHaveLength(3);
    expect(reviewAnchorForRange(doc, { start: selection.end, end: selection.start }, 4)).toBeNull();
  });
  it("rejects missing/reordered/changed-size targets rather than shifting to another paragraph", () => {
    const doc = model(); const anchor = reviewAnchorForRange(doc, selection, 1)!;
    doc.root.reverse(); expect(reviewAnchorContext(doc, anchor)).toBeNull();
    doc.root.reverse(); doc.blocks[0].content!.text = "A"; expect(reviewAnchorContext(doc, anchor)).toBeNull();
    doc.blocks.splice(1, 1); expect(reviewAnchorContext(doc, anchor)).toBeNull();
  });
  it("quotes visible table cells and body text in reading order, including a rectangular column selection", () => {
    const doc = model();
    const rows = ["upper", "lower"].map(id => ({ id, height: null, cells: ["left", "right"].map(col => ({
      id: col + id, content: { text: col === "left" ? "中🙂" : "尾", runs: [] },
    })) }));
    const table = { columns: ["left", "right"].map(id => ({ id, width: null })), rows, mergedRanges: [] };
    doc.blocks[1] = { ...doc.blocks[1], kind: { type: "table" }, content: null, data: { type: "table", data: table } };
    const mixed = reviewAnchorForRange(doc, { start: selection.start, end: { blockId: "empty", rowId: "lower", cellId: "leftlower", offset: 1 } }, 4)!;
    expect(reviewQuotedText(mixed, reviewAnchorContext(doc, mixed)!)).toBe("中🙂Z\n中🙂\n尾\n中");
    const column = parseDocumentReviewAnchor({ version: 2, revision: 4, ranges: rows.map(row => ({ blockId: "empty", rowId: row.id, cellId: row.cells[0].id, start: 0, end: 2 })) });
    expect(reviewAnchorContext(doc, column)).toEqual(["中🙂", "中🙂"]);
    expect(reviewAnchorContext(doc, { ...column, ranges: [...column.ranges].reverse() })).toBeNull();
    doc.blocks[1].data = { type: "table", data: { ...table, mergedRanges: [{ startRowId: "upper", endRowId: "lower", startColumnId: "left", endColumnId: "left" }] } };
    expect(reviewAnchorContext(doc, column)).toBeNull();
  });
  it("strictly parses one v2 contract and rejects duplicate/reversed/mixed-cell anchors", () => {
    const anchor = reviewAnchorForRange(model(), selection, 1)!;
    expect(parseDocumentReviewAnchor(anchor)).toEqual(anchor);
    expect(() => parseDocumentReviewAnchor({ blockId: "first", start: 0, end: 1, revision: 1 })).toThrow("version");
    expect(() => parseDocumentReviewAnchor({ ...anchor, ranges: [] })).toThrow();
    expect(() => parseDocumentReviewAnchor({ ...anchor, ranges: [anchor.ranges[0], anchor.ranges[0]] })).toThrow();
    expect(() => parseDocumentReviewAnchor({ ...anchor, ranges: [{ blockId: "x", start: 3, end: 2 }] })).toThrow();
    expect(() => parseDocumentReviewAnchor({ ...anchor, ranges: [{ blockId: "x", rowId: "row", start: 0, end: 1 }] })).toThrow();
  });
  it("persists the exact pending comment and stable ids across reload without touching an Artifact", () => {
    const doc = model(); const before = JSON.stringify(doc); const anchor = reviewAnchorForRange(doc, selection, 4)!;
    const draft = { ...emptyReviewDraft(), body: "offline comment", anchor, context: reviewAnchorContext(doc, anchor)!, pending: { attempted: true, request: { threadId: "stable-thread", messageId: "stable-message", anchor, body: "offline comment", mentions: [] } } };
    saveReviewDraft("artifact-a", draft); expect(loadReviewDraft("artifact-a")).toEqual(draft); expect(loadReviewDraft("artifact-b")).toBeNull(); expect(JSON.stringify(doc)).toBe(before);
    expect(() => parseReviewDraft({ ...draft, context: [] })).toThrow();
    saveReviewDraft("artifact-a", emptyReviewDraft()); expect(loadReviewDraft("artifact-a")).toBeNull();
  });
});
