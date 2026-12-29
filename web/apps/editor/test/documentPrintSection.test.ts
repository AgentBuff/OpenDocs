// @vitest-environment jsdom
import type { DocumentPrintProjection } from "@open-office/schema/api";
import { describe, expect, it } from "vitest";
import { defaultImageTransform, type DocumentBlock, type DocumentModel } from "@open-office/schema/artifact";
import { currentToc, readTocSettings } from "../src/runtime/tocSettings.js";
import { projectDocumentContent, projectPrintSection } from "../src/interaction/documentSelection.js";

const paragraph = (id: string, text = id): DocumentBlock => ({
  id, children: [], content: { text, runs: [] }, kind: { type: "paragraph" }, data: { type: "none" },
  presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0,
    spacingBefore: 0, spacingAfter: 0, lineHeight: 1.5, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
});
const model = (root: string[], blocks: DocumentBlock[]): DocumentModel => ({
  root, blocks, pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] },
  pageSemantics: { sections: [], footnotes: [], endnotes: [] },
});
const assetUrl = (id: string) => `/assets/${id}`;

describe("read-only print section", () => {
  it("projects the complete outline across sections, keeps active settings independent and escapes titles", () => {
    const toc = (id: string, raw: unknown): DocumentBlock => ({ ...paragraph(id), kind: { type: "extension", typeId: "oo.toc" },
      content: null, data: { type: "extension", data: { typeId: "oo.toc", raw } } });
    const front = toc("front", { title: "<目录>", maxLevel: 2, showPageNumbers: false });
    const other = toc("other", {});
    const heading = (id: string, level: number): DocumentBlock => ({ ...paragraph(id), kind: { type: "heading", level } });
    const group = heading("Part 1", 1);
    group.children.push("A#B");
    const doc = model(["front", group.id, "omit", "other"], [other, heading("omit", 3), heading("A#B", 2), group, front]);
    const before = JSON.stringify(doc);
    expect(currentToc(doc, group.id)).toBe(front);
    expect(currentToc(doc, other.id)).toBe(other);
    const flow = projectPrintSection(doc, ["front"], assetUrl, false, []);
    expect(flow.textContent).toBe("<目录>Part 1A#B");
    expect(flow.querySelectorAll("a")).toHaveLength(2);
    expect(flow.querySelector("a[href], [data-toc-number]")).toBeNull();
    const viewer = projectDocumentContent(doc, assetUrl).container;
    expect(viewer.querySelector("p")?.innerHTML).toBe("&lt;目录&gt;");
    expect(viewer.querySelectorAll("a")).toHaveLength(5);
    expect(viewer.querySelectorAll("[id]")).toHaveLength(3);
    for (const link of viewer.querySelectorAll("a")) {
      expect([...viewer.querySelectorAll("[id]")].find(node => node.id === decodeURIComponent(link.hash.slice(1)))?.textContent).toBe(link.textContent);
    }
    expect(JSON.stringify(doc)).toBe(before);
  });

  it("falls back safely for malformed directory hints", () => {
    const defaults = { title: "文档目录", maxLevel: 9, indent: true, showPageNumbers: true };
    for (const raw of [null, [], { title: "  ", maxLevel: 10, indent: 0 }, { title: "x".repeat(49), maxLevel: 1.5, showPageNumbers: "false" }]) {
      expect(readTocSettings(raw)).toEqual(defaults);
    }
  });

  it("uses the canonical section roots, preserving descendant order, list numbering and page controls", () => {
    const a = paragraph("a");
    const b = paragraph("b");
    const child = paragraph("child", "");
    b.children = [child.id];
    a.presentation.list = b.presentation.list = { kind: "ordered", level: 0 };
    Object.assign(b.presentation, { pageBreakBefore: true, keepLines: true, indentStart: 2, indentEnd: 1, spacingBefore: 4, spacingAfter: 8, firstLineIndent: 0.5 });
    const doc = model(["a", "b"], [child, b, a]);
    const flow = projectPrintSection(doc, ["b"], assetUrl, true, []);
    expect([...flow.querySelectorAll("[data-block-id]")].map(block => (block as HTMLElement).dataset.blockId)).toEqual(["b", "child"]);
    const bNode = flow.firstElementChild as HTMLElement;
    expect(bNode.textContent).toBe("2. b");
    expect(bNode.dataset.pageBreakBefore).toBe("true");
    expect(bNode.dataset.keepLines).toBe("true");
    expect(bNode.style.marginInlineStart).toBe("48px");
    expect(bNode.style.marginInlineEnd).toBe("24px");
    expect(bNode.style.paddingTop).toBe("4px");
    expect(bNode.style.paddingBottom).toBe("8px");
    expect(bNode.style.textIndent).toBe("0.5em");
    expect(flow.querySelector("[data-block-id=child] br")).not.toBeNull();
  });

  it("keeps table and image geometry, crop and caption in a physical column flow", () => {
    const group: DocumentBlock = { ...paragraph("cols"), kind: { type: "columns" }, children: ["col1", "col2"], content: null };
    const col = (id: string, child: string): DocumentBlock => ({ ...paragraph(id), kind: { type: "column" }, content: null, children: [child] });
    const grid: DocumentBlock = { ...paragraph("tbl"), kind: { type: "table" }, content: null, data: { type: "table", data: {
      columns: [{ id: "first", width: 160 }], rows: [{ id: "row", height: 53, cells: [{ id: "a", content: { text: "cell", runs: [] } }] }], mergedRanges: [],
    } } };
    const image: DocumentBlock = { ...paragraph("img"), kind: { type: "image" }, content: null, data: { type: "image", data: {
      assetId: "original", alt: "图像", originalAssetId: null, size: { width: 300, height: 120, lockAspectRatio: true },
      transform: { ...defaultImageTransform(), flipHorizontal: true, crop: { top: 0.25, bottom: 0.25, left: 0, right: 0 } },
      placement: { offsetX: 10, offsetY: 0 }, caption: "截图",
    } } };
    grid.presentation.pageBreakBefore = true;
    const doc = model(["cols"], [group, col("col1", "tbl"), grid, col("col2", "img"), image]);
    const flow = projectPrintSection(doc, doc.root, assetUrl, true, [
      { referenceId: "summary", blockId: "tbl", targetBlockId: null, text: "引用失效", placement: "after", valid: false },
    ]);
    expect(flow.querySelector("[data-block-kind=columns] > [data-block-id=col1] > table")?.getAttribute("data-page-break-before")).toBe("true");
    expect(flow.querySelector("col")?.style.width).toBe("160px");
    expect(flow.querySelector("tr")?.style.height).toBe("53px");
    expect(flow.querySelector("td")?.textContent).toBe("cell");
    expect(flow.querySelector("caption")?.textContent).toBe("引用失效");
    expect(flow.querySelector("caption")?.style.captionSide).toBe("bottom");
    const picture = flow.querySelector("[data-block-id=col2] figure img") as HTMLImageElement;
    expect(picture.getAttribute("src")).toBe("/assets/original");
    expect(picture.alt).toBe("图像");
    expect(picture.style.height).toBe("200%");
    expect(picture.style.top).toBe("-50%");
    expect(picture.style.transform).toContain("scaleX(-1)");
    expect(flow.querySelector("figcaption")?.textContent).toBe("截图");
  });

  it("resolves captions against the whole document when their targets are on another page", () => {
    const blocks = ["target", "first caption", "second caption", "reference"].map(id => paragraph(id));
    const doc = model(blocks.map(block => block.id), blocks);
    doc.references.captions = [
      { id: "one", targetBlockId: "target", blockId: "first caption", label: "图" },
      { id: "two", targetBlockId: "target", blockId: "second caption", label: "图" },
    ];
    doc.references.crossReferences = [{ id: "cross", blockId: "reference", targetId: "two", display: "labelAndNumber" }];
    const source = JSON.stringify(doc);
    const resolved: DocumentPrintProjection["generatedReferences"] = [
      { referenceId: "two", targetBlockId: "target", blockId: "second caption", text: "图 2", placement: "before", valid: true },
      { referenceId: "cross", targetBlockId: null, blockId: "reference", text: "引用失效", placement: "after", valid: false },
    ];
    const flow = projectPrintSection(doc, ["second caption", "reference"], assetUrl, false, resolved);
    expect([...flow.children].map(node => node.textContent)).toEqual(["图 2 second caption", "reference 引用失效"]);
    expect(JSON.stringify(doc)).toBe(source);
  });

  it("emits each note only on request and keeps preview links inert alongside the live document", () => {
    const p = paragraph("link", "示例");
    p.kind = { type: "link" }; p.data = { type: "link", data: { url: "https://example.com" } };
    const doc = model([p.id], [p]);
    doc.references.bookmarks.push({ id: "bookmark", blockId: p.id, name: "我的书签" });
    doc.pageSemantics.footnotes.push({ id: "note", anchor: { blockId: p.id, rowId: null, cellId: null, start: 0, end: 1 },
      content: [{ text: "第一段", runs: [] }, { text: "第二段", runs: [] }] });
    const first = projectPrintSection(doc, [p.id], assetUrl, false, []);
    const last = projectPrintSection(doc, [], assetUrl, true, []);
    expect(first.textContent).toBe("示例");
    expect(first.querySelector("a[href], [id]")).toBeNull();
    expect(last.querySelectorAll("ol[aria-label=脚注] > li")).toHaveLength(1);
    expect(last.querySelector("li br")).not.toBeNull();
    const viewer = projectDocumentContent(doc, assetUrl).container;
    expect(viewer.querySelector("#reference-bookmark")).not.toBeNull();
    expect(viewer.querySelector("a")?.href).toBe("https://example.com/");
  });
});

it("keeps deep heading semantics and named defaults in print and clipboard HTML", async () => {
  const { parseRichClipboard, containsParagraphStyles } = await import("../src/interaction/richClipboard.js");
  const heading = paragraph("heading");
  heading.kind = { type: "heading", level: 9 };
  const title = paragraph("title");
  title.presentation.namedStyle = { name: "AgentBuffTitle" };
  const doc = model(["title", "heading"], [title, heading]);
  const preview = projectPrintSection(doc, doc.root, assetUrl, true, []);
  expect(preview.querySelector("h6[aria-level='9']")?.textContent).toBe("heading");
  expect(preview.querySelector("p")?.style.fontSize).toBe("24pt");
  const html = projectDocumentContent(doc, assetUrl, doc, true).container.innerHTML;
  expect(containsParagraphStyles(html)).toBe(true);
  const blocks = await parseRichClipboard(html + '<p data-agentbuff-style="untrusted">third</p>', async () => "unused", () => "id");
  expect(blocks.map(b => b.kind)).toEqual([title.kind, heading.kind, title.kind]);
  expect(blocks.map(b => b.presentation.namedStyle)).toEqual([title.presentation.namedStyle, null, null]);
});
