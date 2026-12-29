import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";

import { plainPresentationRichText } from "@open-office/schema";

import { stepPresentationSize, patchPresentationParagraphRange, patchPresentationTextRange, PresentationRichText, presentationRangeStyle, preservePresentationText } from "./PresentationRichText.js";

describe("presentation rich text primitives", () => {
  it("steps each style run independently and clamps both ends", () => {
    const mixed = patchPresentationTextRange(plainPresentationRichText("甲😀乙"), 1, 2, { fontSize: 511 });
    expect(presentationRangeStyle(mixed, 0, 3).fontSize).toBeNull();
    const larger = patchPresentationTextRange(mixed, 0, 3, stepPresentationSize(2));
    expect(larger.runs.map(run => run.style.fontSize)).toEqual([14, 512, 14]);
    const smaller = patchPresentationTextRange(larger, 0, 3, stepPresentationSize(-20));
    expect(smaller.runs.map(run => run.style.fontSize)).toEqual([1, 492, 1]);
    expect(presentationRangeStyle(smaller, 3, 3).fontSize).toBe(1);
  });

  it("keeps interior edits linked without extending a target past either end", () => {
    const link = { url: "https://example.org/", tooltip: "了解更多" };
    const marked = patchPresentationTextRange(plainPresentationRichText("甲🎨乙"), 0, 2, {link});
    for (const [text, expected] of [["甲新🎨乙","甲新🎨"], ["新甲🎨乙","甲🎨"], ["甲🎨新乙","甲🎨"], ["另一个乙",""]] as const) {
      const next = preservePresentationText(marked, text);
      expect(next.runs.filter(r => r.style.link).map(r => [...text].slice(r.start, r.end).join("")).join("")).toBe(expected);
    }
    const split = patchPresentationTextRange(marked, 1, 2, {bold:true});
    expect(renderToStaticMarkup(<PresentationRichText body={split} />).match(/<a /g)).toHaveLength(1);
    expect(renderToStaticMarkup(<PresentationRichText body={split} preview />)).not.toContain("<a ");
  });

  it("applies the list only to the paragraph containing the caret", () => {
    const body = plainPresentationRichText("甲😀\n乙");
    for (const caret of [3, 4]) {
      const result = patchPresentationParagraphRange(body, caret, caret, { list: { type: "bullet" } });
      expect(result.paragraphs.map(p => p.list)).toEqual([null, { type: "bullet" }]);
    }
  });

  it("patches Unicode-scalar ranges without splitting CJK or emoji", () => {
    const body = plainPresentationRichText("甲🚀乙");
    const next = patchPresentationTextRange(body, 1, 2, { bold: true });
    expect(next.runs).toHaveLength(3);
    expect(next.runs.map((run) => [run.start, run.end, run.style.bold])).toEqual([
      [0, 1, false], [1, 2, true], [2, 3, false],
    ]);
    expect(presentationRangeStyle(next, 1, 2).bold).toBe(true);
  });

  it("preserves paragraph semantics by paragraph index while text ranges change", () => {
    const body = plainPresentationRichText("一\n二");
    body.paragraphs[1] = { ...body.paragraphs[1]!, alignment: "right", list: { type: "bullet" }, indentLevel: 2 };
    const next = preservePresentationText(body, "甲\n乙丙\n丁");
    expect(next.paragraphs).toEqual([
      { start: 0, end: 2, alignment: "left", list: null, indentLevel: 0 },
      { start: 2, end: 5, alignment: "right", list: { type: "bullet" }, indentLevel: 2 },
      { start: 5, end: 6, alignment: "left", list: null, indentLevel: 0 },
    ]);
  });

  it("applies paragraph formatting only to intersecting paragraphs", () => {
    const body = plainPresentationRichText("one\ntwo\nthree");
    const next = patchPresentationParagraphRange(body, 4, 7, { alignment: "center", list: { type: "ordered", startAt: 3 }, indentLevel: 1 });
    expect(next.paragraphs.map((paragraph) => paragraph.alignment)).toEqual(["left", "center", "left"]);
    expect(next.paragraphs[1]).toMatchObject({ list: { type: "ordered", startAt: 3 }, indentLevel: 1 });
  });

  it("renders consecutive ordered paragraphs with advancing markers", () => {
    const body = plainPresentationRichText("one\ntwo");
    body.paragraphs = body.paragraphs.map((paragraph) => ({ ...paragraph, list: { type: "ordered", startAt: 3 } }));
    const html = renderToStaticMarkup(<PresentationRichText body={body} />);
    expect(html).toContain(">3.</span>");
    expect(html).toContain(">4.</span>");
  });
});
