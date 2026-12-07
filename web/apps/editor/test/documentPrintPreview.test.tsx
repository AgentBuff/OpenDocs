// @vitest-environment jsdom
import { act } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, describe, expect, it, vi } from "vitest";
import type { DocumentModel, DocumentHeaderFooter } from "@open-office/schema/artifact";
import type { DocumentPrintSection } from "@open-office/document-engine";
import { DocumentPrintPreview } from "../src/chrome/DocumentPrintPreview.js";
import type { BlockSessionApi } from "../src/hooks/useBlockSession.js";

function modelWithText(text: string): DocumentModel {
  const blocks = ["first", "second"].map(id => ({
    id, kind: { type: "paragraph" }, content: { text: id === "first" ? text : "末节", runs: [] },
    children: [], data: { type: "none" as const },
    presentation: { align: "left" as const, list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0,
      hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null,
      pageBreakBefore: false, keepLines: false, wordBreak: false },
  }));
  return { blocks, root: blocks.map(block => block.id), pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] },
    pageSemantics: { sections: [], footnotes: [], endnotes: [] } };
}

function textBand(text: string) {
  return { segments: [{ type: "text" as const, content: { text, runs: [] } }] };
}

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  document.body.replaceChildren();
});

describe("Document pagination preview", () => {
  it("reads the live model, pages at the section paper height, numbers each sheet and updates after a new revision", async () => {
    vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
    let model = modelWithText("尚未保存的正文");
    const header: DocumentHeaderFooter = { default: textBand("常规"), firstPage: textBand("首页"), evenPages: textBand("偶数页") };
    const footer: DocumentHeaderFooter = { default: { segments: [{ type: "pageNumber" }, ...textBand(" / ").segments, { type: "pageCount" }] }, firstPage: null, evenPages: null };
    const sections: DocumentPrintSection[] = model.root.map((id, index) => ({
      sectionId: id, rootBlockIds: [id], header, footer,
      pageSetup: { width: index ? 390 : 300, height: 180, marginTop: 15, marginBottom: 15, marginLeft: 15, marginRight: 15 },
      pageNumbering: index ? { startAt: 7, format: "decimal" } : { startAt: 1, format: "upperRoman" },
    }));
    // 150 pt of body fits 200 CSS px. jsdom supplies DOM semantics but no physical rectangles.
    vi.spyOn(Element.prototype, "getBoundingClientRect").mockImplementation(function (this: Element) {
      switch (this.getAttribute("data-block-id")) {
        case "first": return new DOMRect(0, 0, 360, 365);
        case "second": return new DOMRect(0, 0, 480, 60);
        default: return new DOMRect();
      }
    });
    const session = {
      readDocumentModel: () => model, printProjection: () => ({ revision: 1, sections, footnotes: [], endnotes: [], generatedReferences: [] }),
      assetUrl: (id: string) => id, state: { revision: 1 }, snapshot: null,
    } as unknown as BlockSessionApi;
    const close = vi.fn();
    const root = createRoot(document.body.appendChild(document.createElement("div")));
    const render = () => act(async () => root.render(<DocumentPrintPreview session={session} onClose={close} />));
    const button = (text: string) => [...document.querySelectorAll("dialog button")].find(item => item.textContent === text) as HTMLButtonElement;
    const next = () => act(() => button("下一页").click());
    const status = () => document.querySelector('dialog [role="status"]')?.textContent;
    const paper = () => document.querySelector<HTMLElement>(".document-preview__paper")!;
    try {
      await render();
      expect(status()).toBe("第 1 / 3 页");
      expect(paper().textContent).toContain("尚未保存的正文");
      expect(paper().textContent).toContain("首页");
      expect(paper().textContent).toContain("I / 3");
      expect(button("上一页").disabled).toBe(true);
      next();
      expect(status()).toBe("第 2 / 3 页");
      expect(paper().textContent).toContain("偶数页");
      expect(paper().textContent).toContain("II / 3");
      next();
      expect(paper().style.width).toBe("520px");
      expect(paper().textContent).toContain("7 / 3");
      expect(button("下一页").disabled).toBe(true);
      expect(document.querySelector("dialog [contenteditable]")).toBeNull();

      model = modelWithText("新的本地修订");
      session.state.revision++;
      await render();
      act(() => { button("上一页").click(); });
      act(() => { button("上一页").click(); });
      expect(paper().textContent).toContain("新的本地修订");
      act(() => button("关闭").click());
      expect(close).toHaveBeenCalledOnce();
    } finally {
      act(() => root.unmount());
    }
  });
});
