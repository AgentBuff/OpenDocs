// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { parseDocumentReferences, parseInlineLink, parseInlineStyle, type DocumentModel } from "@open-office/schema/artifact";
import { richTextEquals, richTextFromHtml, richTextToDom } from "../src/blocks/richText.js";
import { resolveDocumentReference } from "../src/interaction/documentReferences.js";

describe("canonical document references and inline links", () => {
  it("round trips partial Unicode hyperlinks without losing other marks or changing text", () => {
    const content = { text: "A中🙂Z", runs: [{ start: 0, end: 1, style: parseInlineStyle({}) }, { start: 1, end: 3, style: parseInlineStyle({ bold: true, link: { type: "external", url: "https://example.org/中文" } }) }, { start: 3, end: 4, style: parseInlineStyle({}) }] };
    const root = document.createElement("div"); root.append(richTextToDom(content));
    expect(root.querySelector("a")?.textContent).toBe("中🙂"); expect(root.querySelector("a")?.rel).toBe("noopener noreferrer");
    expect(richTextEquals(richTextFromHtml(root), content)).toBe(true);
    root.innerHTML = '<a href="javascript:alert(1)">invalid</a>';
    expect(richTextFromHtml(root).runs[0].style.link).toBeNull();
  });
  it("rejects unsafe links and duplicate identities at the boundary", () => {
    for (const url of ["javascript:x", "data:text/html,x", "https://", " https://example.org"]) expect(() => parseInlineLink({ type: "external", url })).toThrow();
    expect(() => parseInlineLink({ type: "reference", targetId: "" })).toThrow();
    expect(() => parseDocumentReferences({ bookmarks: [{ id: "a", blockId: "p", name: "A" }, { id: "b", blockId: "p", name: "A" }], captions: [], crossReferences: [] })).toThrow();
  });
  it("derives caption numbers from tree order and marks deleted targets explicitly", () => {
    const model = { root: ["target", "caption-2", "caption-1"], blocks: ["target", "caption-1", "caption-2"].map(id => ({ id, children: [], content: { text: id, runs: [] } })), references: { bookmarks: [{ id: "bookmark", name: "目标", blockId: "target" }], captions: [{ id: "c1", blockId: "caption-1", targetBlockId: "target", label: "图" }, { id: "c2", blockId: "caption-2", targetBlockId: "target", label: "图" }], crossReferences: [] } } as unknown as DocumentModel;
    expect(resolveDocumentReference(model, "c1", "labelAndNumber")?.text).toBe("图 2");
    expect(resolveDocumentReference(model, "bookmark", "text")?.text).toBe("target");
    model.root = ["target", "caption-1", "caption-2"];
    expect(resolveDocumentReference(model, "c1", "number")?.text).toBe("1");
    model.blocks.shift(); expect(resolveDocumentReference(model, "c1", "number")).toBeNull();
    expect(resolveDocumentReference(model, "bookmark", "text")).toBeNull();
  });
});
