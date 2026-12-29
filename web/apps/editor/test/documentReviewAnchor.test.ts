// @vitest-environment jsdom
import { beforeEach, describe, expect, it } from "vitest";
import type { DocumentBlock, DocumentModel } from "@open-office/schema/artifact";
import { parseInlineStyle } from "@open-office/schema/artifact";
import { clearFormat, matchesFormat } from "../src/interaction/reviewFormat.js";
import { reviewProjection, reviewTextRenderer } from "../src/interaction/reviewProjection.js";
import { singleSurfaceClipboard } from "../src/interaction/documentRangeClipboard.js";
import { projectDocumentContent } from "../src/interaction/documentSelection.js";
import { richTextFromHtml, sliceRichText } from "../src/blocks/richText.js";
import { parseDocumentReviewAnchor, type DocumentReviewAnchor, type DocumentReviewThread } from "@open-office/schema/api";
import { reviewAnchorContext, reviewAnchorForRange, reviewQuotedText } from "../src/interaction/documentReviewAnchor.js";
import { emptyReviewDraft, loadReviewDraft, parseReviewDraft, saveReviewDraft } from "../src/interaction/reviewDraftStore.js";
const paragraph = (id: string, text: string): DocumentBlock => ({ id, kind: { type: "paragraph" }, data: { type: "none" }, children: [], content: { text, runs: [] }, presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false } });
const model = (): DocumentModel => ({ blocks: [paragraph("first", "A中🙂Z"), paragraph("empty", ""), paragraph("last", "尾文字")], root: ["first", "empty", "last"], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } });
function suggestion(anchor: DocumentReviewAnchor, originalText: string, replacement: string): DocumentReviewThread {
  return { threadId: "test", artifactId: "doc", authorId: "writer", kind: "suggestion", state: "open", stateVersion: 1,
    anchor, anchorState: "current", baseRevision: anchor.revision, quotedText: originalText, suggestion: { originalText, replacement },
    messages: [], createdAt: "", updatedAt: "" };
}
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
    const thread = suggestion(column, "中🙂\n中🙂", "上\n下");
    const plan = reviewProjection(doc, [thread]);
    const { container } = projectDocumentContent(doc, () => "", doc, false, reviewTextRenderer(plan, "final"));
    expect([...container.querySelectorAll("td")].map(cell => cell.textContent)).toEqual(["上", "尾", "下", "尾"]);
    const cell = { blockId: "empty", rowId: "upper", cellId: "leftupper" };
    const copy = singleSurfaceClipboard(doc, {start:{...cell,offset:1}, end:{...cell,offset:2}});
    expect(copy?.text).toBe("🙂");
    expect(copy?.html).toContain("🙂");
    expect(copy?.html).not.toContain("上");
    expect(rows[0].cells[0].content.text).toBe("中🙂");
    expect(reviewAnchorContext(doc, { ...column, ranges: [...column.ranges].reverse() })).toBeNull();
    doc.blocks[1].data = { type: "table", data: { ...table, mergedRanges: [{ startRowId: "upper", endRowId: "lower", startColumnId: "left", endColumnId: "left" }] } };
    expect(reviewAnchorContext(doc, column)).toBeNull();
    expect(reviewProjection(doc, [thread]).skipped.has("test")).toBe(true);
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

describe("committed review projection", () => {
  const anchor = { version: 2, revision: 4, ranges: [{ blockId: "first", start: 1, end: 3 }] } as const;
  const make = (replacement: string) => suggestion({ ...anchor, ranges: [...anchor.ranges] }, "中🙂", replacement);
  it("combines overlapping independent attributes and keeps the source immutable", () => {
    const doc = model();
    const text = doc.blocks[0].content!;
    const first = make("中🙂");
    first.suggestion!.format = { attribute: "bold", enabled: true, original: "00" };
    const second = suggestion({ version: 2, revision: 4, ranges: [{ blockId: "first", start: 2, end: 4 }] }, "🙂Z", "🙂Z");
    second.threadId = "second";
    second.suggestion!.format = { attribute: "italic", enabled: true, original: "00" };
    const plan = reviewProjection(doc, [first, second]);
    const final = reviewTextRenderer(plan, "final")(text, anchor.ranges[0]);
    expect(final.textContent).toBe(text.text);
    expect(final.querySelector("em strong")?.textContent).toBe("🙂");
    expect(text.runs).toEqual([]);
    expect(reviewProjection(doc, [first, { ...first, threadId: "other" }]).skipped.size).toBe(2);
    expect(reviewProjection(doc, [first, { ...make("改写"), threadId: "replace" }]).skipped.size).toBe(2);
    first.suggestion!.format.original = "01";
    expect(reviewProjection(doc, [first]).skipped.get("test")).toBe("引用文字或格式已变化");
  });

  it("rejects stale, detached, invalid or closed suggestions without substituting text", () => {
    const doc = model();
    const thread = make("next");
    const multi = suggestion(reviewAnchorForRange(doc, selection, 4)!, "中🙂Z\n\n尾文", "missing lines");
    const plan = reviewProjection(doc, [
      { ...thread, threadId: "a", anchorState: "stale" },
      { ...thread, threadId: "b", anchorState: "detached" },
      { ...thread, threadId: "c", suggestion: { originalText: "错", replacement: "新" } },
      { ...thread, threadId: "d", state: "accepted" },
      { ...thread, threadId: "e", state: "rejected" },
      { ...multi, threadId: "f" },
    ]);
    expect(plan.suggestions).toHaveLength(4);
    expect(Object.fromEntries(plan.skipped)).toEqual({
      a: "引用文字已变化", b: "引用已失效", c: "引用文字已变化", f: "替换行数不匹配",
    });
    expect(plan.parts.size).toBe(0);
  });
  it("inherits the first scalar's style, renders replacement text literally and supports deletion", () => {
    const doc = model();
    const text = sliceRichText(doc.blocks[0].content!, 0, 4);
    text.runs[0].style.bold = true;
    doc.blocks[0].content = text;
    const render = (replacement: string) => reviewTextRenderer(reviewProjection(doc, [make(replacement)]), "final")(text, anchor.ranges[0]);
    const literal = render("<b>🌱</b>");
    expect(literal.querySelector("b")).toBeNull();
    expect(literal.querySelector("[data-suggestion] strong")?.textContent).toBe("<b>🌱</b>");
    expect(render("").textContent).toBe("AZ");
    expect(text.text).toBe("A中🙂Z");
  });
  it("leaves both coincident insertions unapplied", () => {
    const doc = model();
    const point = { ...anchor, ranges: [{ blockId: "first", start: 1, end: 1 }] };
    const insert = suggestion(point, "", "a");
    const plan = reviewProjection(doc, [insert, { ...insert, threadId: "other" }]);
    expect(plan.skipped.size).toBe(2);
    expect(reviewTextRenderer(plan, "final")(doc.blocks[0].content!, point.ranges[0]).textContent).toBe("A中🙂Z");
  });
});

it("keeps original soft breaks and literal untrusted text out of editable DOM when showing suggestions", () => {
  const doc = model();
  const content = { text: "甲\n乙🙂\n", runs: [] };
  doc.blocks[0].content = content;
  const anchor = { version: 2 as const, revision: 1, ranges: [{blockId: "first", start: 2, end: 4}] };
  const replacement = '<img src=x>\n"你好"';
  const plan = reviewProjection(doc, [suggestion(anchor, "乙🙂", replacement)]);
  const surface = document.createElement("div");
  surface.append(reviewTextRenderer(plan, "inline")(content, anchor.ranges[0]));
  expect(surface.querySelector("img")).toBeNull();
  expect(surface.querySelector("[data-review-added]")?.getAttribute("data-review-added")).toBe(replacement);
  expect(surface.querySelectorAll("br")).toHaveLength(3);
  expect(richTextFromHtml(surface).text).toBe(content.text);
});

it("aligns an entire range including empty paragraphs without altering the original projection", () => {
  const doc = model();
  const old = structuredClone(doc);
  const ranges = [
    { blockId: "first", start: 2, end: 4 },
    { blockId: "empty", start: 0, end: 0 },
    { blockId: "last", start: 0, end: 1 },
  ];
  const quote = "🙂Z\n\n尾";
  const thread = suggestion({ version: 2, revision: 4, ranges }, quote, quote);
  thread.suggestion!.format = {
    attribute: "paragraphAlignment", value: { align: "center", wordBreak: false },
    original: ranges.map(() => ({ align: "left", wordBreak: false })),
  };
  const plan = reviewProjection(doc, [thread]);
  const render = (mode: "original" | "final") => projectDocumentContent(doc, () => "", doc, false, reviewTextRenderer(plan, mode));
  const paragraphs = (mode: "original" | "final") => Array.from(render(mode).container.querySelectorAll("p"), node => node.style.textAlign);
  expect(paragraphs("original")).toEqual(["left", "left", "left"]);
  expect(paragraphs("final")).toEqual(["center", "center", "center"]);
  expect(doc).toEqual(old);
  doc.blocks[1].presentation.align = "right";
  const changed = reviewProjection(doc, [thread]);
  expect(changed.skipped.get(thread.threadId)).toBe("引用文字或格式已变化");
  expect(changed.parts.size).toBe(0);
});

it("ignores changes to link boundaries but detects metric or font changes under a clear suggestion", () => {
  const link = { type: "external", url: "https://example.com" };
  const style = parseInlineStyle({ letterSpacing: 0, charScale: 100, link });
  const clear = clearFormat([{ start: 0, end: 2, style }])!;
  expect(clear.original[0].style.link).toBeNull();
  const runs = [{ start: 0, end: 1, style: { ...style, link: null } }, { start: 1, end: 2, style }];
  expect(matchesFormat(runs, clear)).toBe(true);
  expect(clearFormat([{ start: 0, end: 2, style: parseInlineStyle({ link }) }])).toBeNull();
  expect(matchesFormat([{ start: 0, end: 2, style: { ...style, charScale: null } }], clear)).toBe(false);
  expect(matchesFormat([{ start: 0, end: 2, style: { ...style, fontSize: 14 } }], clear)).toBe(false);
});
