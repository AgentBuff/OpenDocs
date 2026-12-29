import type { DocumentBlock } from "@open-office/schema/artifact";
import { expect, it } from "vitest";
import { formatRangeCommands, painterPatch, paintParagraph } from "../src/toolbar/formatPainter.js";

function makeBlock(id: string, text: string, kind: DocumentBlock["kind"] = { type: "paragraph" }): DocumentBlock {
  return {
    id,
    kind,
    presentation: {
      align: "left",
      list: null,
      indentStart: 0,
      indentEnd: 0,
      firstLineIndent: 0,
      hangingIndent: 0,
      spacingBefore: 0,
      spacingAfter: 0,
      lineHeight: 1.5,
      namedStyle: null,
      pageBreakBefore: false,
      keepLines: false,
      wordBreak: false,
    },
    content: { text, runs: [] },
    children: [],
    data: { type: "none" },
  };
}

it("copies visual attributes without addresses, readings, enclosures or opaque fields", () => {
  const patch = painterPatch({
    bold: true,
    color: "#112233",
    phonetic: "xi",
    enclosure: { shape: "circle" },
    link: { type: "external", url: "https://example.org" },
    future: 42,
  });
  expect(patch).toMatchObject({ bold: true, color: "#112233", italic: null, highlight: null });
  for (const key of ["link", "phonetic", "enclosure", "future"]) expect(patch).not.toHaveProperty(key);
  expect(painterPatch({ bold: 42 })).toBeNull();
});

it("keeps list indentation, pagination, outline level and named style on the destination", () => {
  const p = makeBlock("p", "x").presentation;
  const source = {
    ...p,
    align: "center" as const,
    firstLineIndent: 2,
    indentStart: 2,
    spacingAfter: 16,
    outlineLevel: 1,
    keepNext: true,
    namedStyle: { name: "标题 1" },
    pageBreakBefore: true,
  };
  const target = { ...p, list: { kind: "ordered" as const, level: 1 }, indentStart: 4 };
  expect(paintParagraph(source, target)).toEqual({ align: "center", spacingAfter: 16 });
  expect(paintParagraph(target, source)).toEqual({ align: "left", spacingAfter: 0 });
  expect(paintParagraph(p, { ...p })).toEqual({});
});

it("measures a full paragraph in Unicode scalars and skips nonempty zero-width endpoints", () => {
  const p = makeBlock("a", "甲🦀乙");
  const range = { blockId: "a", start: 0, end: 3 };
  const clear = (start: number, end: number) =>
    formatRangeCommands([{ ...range, start, end }], () => p, null).map((c) => c.type);
  expect(clear(1, 3)).toEqual(["patchInlineRange"]);
  expect(clear(0, 3)).toEqual(["setBlockPresentation", "patchInlineRange"]);
  expect(clear(3, 3)).toEqual([]);
});

it("skips code and missing blocks, batches partial text and paragraph patches without modifying input", () => {
  const p = makeBlock("a", "甲乙");
  const code = makeBlock("b", "test", { type: "code" });
  const before = structuredClone(p);
  const commands = formatRangeCommands(
    ["a", "b", "c"].map((blockId) => ({ blockId, start: 1, end: 2 })),
    (id) => (id === "a" ? p : id === "b" ? code : null),
    { inline: { bold: true }, paragraph: { ...p.presentation, align: "center" }, repeat: false, source: [] },
  );
  expect(commands).toEqual([
    { type: "setBlockPresentation", blockId: "a", patch: { align: "center" } },
    { type: "patchInlineRange", blockId: "a", range: { start: 1, end: 2 }, patch: { bold: true } },
  ]);
  expect(p).toEqual(before);
});
