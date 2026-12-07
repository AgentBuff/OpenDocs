// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import type { DocumentBlock, DocumentModel } from "@open-office/schema/artifact";
import { documentClipboardPayload, projectDocumentContent, documentTextRanges, writeDocumentClipboard } from "../src/interaction/documentSelection.js";
import { clipboardTextParagraphs } from "../src/interaction/documentInput.js";
import { captureDocumentRange, commitCapturedDocumentCut } from "../src/interaction/documentRangeClipboard.js";

const paragraph = (id: string, text: string): DocumentBlock => ({
  id, kind: { type: "paragraph" }, data: { type: "none" }, children: [], content: { text, runs: [] },
  presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
});

afterEach(() => { vi.unstubAllGlobals(); vi.restoreAllMocks(); });

describe("explicit whole-document selection", () => {
  it("links to the original attachment for readers and copies just its portable filename", () => {
    const block = paragraph("attachment", "");
    block.kind = { type: "attachment" };
    block.content = null;
    block.data = { type: "attachment", data: { assetId: "asset-1", fileName: "<预算>.csv", size: 17 } };
    const model: DocumentModel = { root: [block.id], blocks: [block], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } };
    const assetUrl = (id: string) => `/api/artifacts/a/assets/${id}`;
    const { container } = projectDocumentContent(model, assetUrl);
    const link = container.querySelector("a")!;
    expect(link.getAttribute("href")).toBe(assetUrl("asset-1"));
    expect(link.download).toBe("<预算>.csv");
    expect(link.textContent).toBe("<预算>.csv");
    const copied = documentClipboardPayload(model, assetUrl);
    expect(copied.text).toBe("<预算>.csv");
    expect(copied.html).toContain("&lt;预算&gt;.csv");
    expect(copied.html).not.toContain("/assets/");
  });

  it("copies all canonical blocks even when only a small DOM window is mounted", () => {
    const blocks = Array.from({ length: 1000 }, (_, index) => paragraph(`block-${index}`, `Block ${index}`));
    const model: DocumentModel = { blocks, root: blocks.map((block) => block.id), pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } };
    document.body.innerHTML = '<div class="block-editor__stage"><div data-block-id="block-0">Block 0</div></div>';
    const payload = documentClipboardPayload(model, (id) => `/assets/${id}`);
    expect(documentTextRanges(model)).toHaveLength(1000);
    expect(payload.text.split("\n")).toHaveLength(1000);
    expect(payload.text).toContain("Block 999");
    const copy = document.createElement("div"); copy.innerHTML = payload.html;
    expect(copy.querySelectorAll("p")).toHaveLength(1000);
    expect(document.querySelectorAll("[data-block-id]")).toHaveLength(1);
  });

  it("includes table cells and notes that a body cut will remove, without copying page bands", () => {
    const first = paragraph("first", "body");
    const table: DocumentBlock = { ...paragraph("table", ""), content: null, kind: { type: "table" }, data: { type: "table", data: { columns: [{ id: "col", width: null }], rows: [{ id: "row", height: null, cells: [{ id: "cell", content: { text: "cell text", runs: [] } }] }], mergedRanges: [] } } };
    const model: DocumentModel = { root: [first.id, table.id], blocks: [first, table], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: {
      sections: [{ id: "section", startBlockId: first.id, pageSetup: null, header: { default: { segments: [{ type: "text", content: { text: "preserved header", runs: [] } }] }, firstPage: null, evenPages: null }, footer: null, pageNumbering: null }],
      footnotes: [{ id: "note", anchor: { blockId: first.id, rowId: null, cellId: null, start: 0, end: 1 }, content: [{ text: "footnote text", runs: [] }] }], endnotes: [],
    } };
    const payload = documentClipboardPayload(model, (id) => `/assets/${id}`);
    expect(payload.text).toContain("body\ncell text\n脚注：footnote text");
    expect(payload.html).toContain("<td><span");
    expect(payload.html).toContain("footnote text");
    expect(payload.text).not.toContain("preserved header");
  });

  it("propagates a clipboard denial so a caller cannot commit a cut", async () => {
    vi.stubGlobal("ClipboardItem", undefined);
    const writeText = vi.fn().mockRejectedValue(new DOMException("Denied", "NotAllowedError"));
    Object.defineProperty(navigator, "clipboard", { configurable: true, value: { writeText } });
    await expect(writeDocumentClipboard({ text: "source", html: "<p>source</p>" })).rejects.toThrow("Denied");
  });

  it("copies derived caption/reference text from full canonical order without changing source text", () => {
    const blocks = [paragraph("target", "source"), paragraph("caption-one", "第一图"), paragraph("caption-two", "第二图"), paragraph("reference", "参见")];
    const model: DocumentModel = { blocks, root: blocks.map(block => block.id), pageSetup: null, pageSemantics: { sections: [], footnotes: [], endnotes: [] }, references: {
      bookmarks: [], captions: [{ id: "c1", blockId: "caption-one", targetBlockId: "target", label: "图" }, { id: "c2", blockId: "caption-two", targetBlockId: "target", label: "图" }],
      crossReferences: [{ id: "ref", blockId: "reference", targetId: "c2", display: "labelAndNumber" }],
    } };
    const before = JSON.stringify(model);
    const complete = documentClipboardPayload(model, id => id);
    expect(complete.text).toBe("source\n图 1 第一图\n图 2 第二图\n参见 图 2");
    const html = document.createElement("div"); html.innerHTML = complete.html;
    expect(html.querySelectorAll("p")[2].textContent).toBe("图 2 第二图");
    const partial = captureDocumentRange(model, { start: { blockId: "caption-two", offset: 0 }, end: { blockId: "reference", offset: 2 } }, id => id)!;
    expect(partial.payload.text).toBe("图 2 第二图\n参见 图 2");
    expect(captureDocumentRange(model, { start: { blockId: "caption-two", offset: 1 }, end: { blockId: "caption-two", offset: 2 } }, id => id)?.payload.text).toBe("二");
    expect(JSON.stringify(model)).toBe(before);
    model.blocks = model.blocks.filter(block => block.id !== "target"); model.root.shift();
    expect(documentClipboardPayload(model, id => id).text).toContain("参见 引用目标已删除");
  });

  it("parses rich clipboard paragraphs, preserving soft breaks and inline formatting", () => {
    const clipboard = { getData: (type: string) => type === "text/html" ? '<p><strong>first</strong><br>line</p><p></p><p><em>last</em></p>' : "" };
    const paragraphs = clipboardTextParagraphs(clipboard)!;
    expect(paragraphs.map((item) => item.text)).toEqual(["first\nline", "", "last"]);
    expect(paragraphs[0].runs[0].style.bold).toBe(true);
    expect(paragraphs[2].runs[0].style.italic).toBe(true);
  });

  it("keeps plain text paragraph boundaries and refuses an unsupported object paste without deleting source", () => {
    expect(clipboardTextParagraphs({ getData: (type) => type === "text/plain" ? "a\r\n\r\nb\n" : "" })?.map((item) => item.text)).toEqual(["a", "", "b", ""]);
    expect(() => clipboardTextParagraphs({ getData: (type) => type === "text/html" ? '<p>text</p><img src="x">' : "text" })).toThrow("原文已保留");
  });

  it("captures a canonical cross-block clipboard range including an unmounted table, excluding endpoint descendants", () => {
    const first = paragraph("first", "abc"); const last = paragraph("last", "def"); last.children = ["child"];
    const table: DocumentBlock = { ...paragraph("table", ""), content: null, kind: { type: "table" }, data: { type: "table", data: { columns: [{ id: "col", width: null }], rows: [{ id: "row", height: null, cells: [{ id: "cell", content: { text: "unmounted cell", runs: [] } }] }], mergedRanges: [] } } };
    const model: DocumentModel = { blocks: [first, table, last, paragraph("child", "unselected child")], root: [first.id, table.id, last.id], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [
      { id: "selected", anchor: { blockId: first.id, rowId: null, cellId: null, start: 1, end: 2 }, content: [{ text: "selected note", runs: [] }] },
      { id: "retained", anchor: { blockId: first.id, rowId: null, cellId: null, start: 0, end: 1 }, content: [{ text: "retained note", runs: [] }] },
    ], endnotes: [] } };
    document.body.innerHTML = '<div class="block-row__content">abc</div><div class="block-row__content">def</div>';
    const captured = captureDocumentRange(model, { start: { blockId: first.id, offset: 1 }, end: { blockId: last.id, offset: 1 } }, (id) => id)!;
    expect(captured.payload.text).toBe("bc\nunmounted cell\nd\n脚注：selected note");
    expect(captured.payload.html).toContain("<td><span");
    expect(captured.payload.text).not.toContain("unselected child"); expect(captured.payload.text).not.toContain("retained note");
    expect(model.blocks[0].content?.text).toBe("abc");
  });

  it("never invokes the cut transaction before clipboard success or after the model changes during the write", async () => {
    const model: DocumentModel = { blocks: [paragraph("first", "abc"), paragraph("last", "def")], root: ["first", "last"], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } };
    const selection = { start: { blockId: "first", offset: 1 }, end: { blockId: "last", offset: 1 } };
    const captured = captureDocumentRange(model, selection, (id) => id)!;
    const replace = vi.fn(() => true); let release!: () => void; let latest = model;
    const completion = commitCapturedDocumentCut(captured, { write: () => new Promise<void>((resolve) => { release = resolve; }), readModel: () => latest, replace });
    expect(replace).not.toHaveBeenCalled();
    latest = { ...model, blocks: [paragraph("first", "new content"), model.blocks[1]] };
    release(); expect(await completion).toBe("stale"); expect(replace).not.toHaveBeenCalled();
    await expect(commitCapturedDocumentCut(captured, { write: () => Promise.reject(new DOMException("Denied", "NotAllowedError")), readModel: () => model, replace })).rejects.toThrow("Denied");
    expect(replace).not.toHaveBeenCalled();
    expect(await commitCapturedDocumentCut(captured, { write: async () => {}, readModel: () => model, replace, selectionUnchanged: () => false })).toBe("stale");
    expect(replace).not.toHaveBeenCalled();
    expect(await commitCapturedDocumentCut(captured, { write: async () => {}, readModel: () => model, replace })).toBe("applied");
    expect(replace).toHaveBeenCalledTimes(1); expect(replace).toHaveBeenCalledWith(selection);
  });
});
