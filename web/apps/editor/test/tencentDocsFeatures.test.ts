import { describe, expect, it } from "vitest";
import type { DocumentModel } from "@open-office/schema/artifact";

import { FORMULA_PRESETS, parseLatex, renderLatexToHtml } from "../src/blocks/extension/latexRenderer.js";
import { detectBlockMarkdownTrigger, detectInlineMarkdownShortcut } from "../src/blocks/behaviors/markdownShortcuts.js";
import { buildContentTemplateCommands, CONTENT_TEMPLATES } from "../src/toolbar/contentTemplates.js";
import { BlockProjectionStore } from "../src/store/blockProjectionStore.js";
import { selectionWordStats, updateDocumentStats } from "../src/runtime/wordStats.js";
import { buildPresentationSlides, computeDocumentStats } from "../src/runtime/documentStats.js";

describe("LaTeX formula renderer", () => {
  it("renders fractions, square roots, scripts, Greek letters and matrices", () => {
    const html = renderLatexToHtml("x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}");
    expect(html).toContain("oo-math__frac");
    expect(html).toContain("oo-math__sqrt");
    expect(html).toContain("±");

    const matrix = renderLatexToHtml("\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}");
    expect(matrix).toContain("oo-math__matrix");
    expect(matrix).toContain("(");
  });

  it("renders all built-in Tencent Docs presets safely without XSS", () => {
    expect(FORMULA_PRESETS.length).toBeGreaterThanOrEqual(9);
    for (const preset of FORMULA_PRESETS) {
      expect(parseLatex(preset.latex).length).toBeGreaterThan(0);
      expect(renderLatexToHtml(preset.latex)).not.toBe("");
    }
    const escaped = renderLatexToHtml("\\text{<img src=x onerror=alert(1)>}");
    expect(escaped).not.toContain("<img");
    expect(escaped).toContain("&lt;img");
  });
});

describe("live Markdown shortcuts", () => {
  const plain = (text: string) => ({ text, runs: [] });

  it("detects headings, lists, todos, quotes, callouts, dividers and code fences", () => {
    const h2 = detectBlockMarkdownTrigger({ type: "paragraph" }, false, plain("## 二级标题"), "input");
    expect(h2).toMatchObject({ type: "heading", level: 2, rest: { text: "二级标题" } });

    const bullet = detectBlockMarkdownTrigger({ type: "paragraph" }, false, plain("- 第一项"), "input");
    expect(bullet).toMatchObject({ type: "list", kind: "bullet", rest: { text: "第一项" } });

    const ordered = detectBlockMarkdownTrigger({ type: "paragraph" }, false, plain("1. 步骤一"), "input");
    expect(ordered).toMatchObject({ type: "list", kind: "ordered", rest: { text: "步骤一" } });

    const todo = detectBlockMarkdownTrigger({ type: "paragraph" }, false, plain("[x] 已完成"), "input");
    expect(todo).toMatchObject({ type: "todo", checked: true, rest: { text: "已完成" } });

    const quote = detectBlockMarkdownTrigger({ type: "paragraph" }, false, plain("> 引用语"), "input");
    expect(quote).toMatchObject({ type: "quote", rest: { text: "引用语" } });

    const callout = detectBlockMarkdownTrigger({ type: "paragraph" }, false, plain("!! 重要提示"), "input");
    expect(callout).toMatchObject({ type: "callout", rest: { text: "重要提示" } });

    expect(detectBlockMarkdownTrigger({ type: "paragraph" }, false, plain("---"), "enter")).toEqual({
      type: "divider",
    });
    expect(detectBlockMarkdownTrigger({ type: "paragraph" }, false, plain("```ts"), "enter")).toEqual({
      type: "code",
      language: "typescript",
    });
  });

  it("does not trigger block conversions on headings or existing lists", () => {
    expect(detectBlockMarkdownTrigger({ type: "heading", level: 1 }, false, plain("# 标题"), "input")).toBeNull();
    expect(detectBlockMarkdownTrigger({ type: "paragraph" }, true, plain("- 列表"), "input")).toBeNull();
  });

  it("detects inline bold, italic and strikethrough shortcuts", () => {
    const bold = detectInlineMarkdownShortcut(plain("你好 **世界**"), 9);
    expect(bold?.content.text).toBe("你好 世界");
    expect(bold?.content.runs.find((r) => r.style.bold)).toMatchObject({ start: 3, end: 5, style: { bold: true } });
    expect(bold?.caretOffset).toBe(5);
    expect(bold?.clearAttrs).toEqual({ bold: false });

    const strike = detectInlineMarkdownShortcut(plain("~~旧方案~~"), 7);
    expect(strike?.content.text).toBe("旧方案");
    expect(strike?.content.runs.find((r) => r.style.strikethrough)).toMatchObject({ start: 0, end: 3, style: { strikethrough: true } });
    expect(strike?.clearAttrs).toEqual({ strikethrough: false });

    const italic = detectInlineMarkdownShortcut(plain("*重点*"), 4);
    expect(italic?.content.text).toBe("重点");
    expect(italic?.content.runs.find((r) => r.style.italic)).toMatchObject({ start: 0, end: 2, style: { italic: true } });
    expect(italic?.clearAttrs).toEqual({ italic: false });
  });
});

describe("content block templates", () => {
  it("builds atomic insertBlock batches for every template", () => {
    let seq = 0;
    const nextId = (prefix: string) => `${prefix}-${++seq}`;
    for (const template of CONTENT_TEMPLATES) {
      const { commands, firstBlockId } = buildContentTemplateCommands(template.id, null, 2, nextId);
      expect(commands.length).toBeGreaterThanOrEqual(3);
      expect(commands[0].type).toBe("insertBlock");
      if (commands[0].type === "insertBlock") {
        expect(commands[0].block.id).toBe(firstBlockId);
        expect(commands[0].index).toBe(2);
      }
    }
  });
});

describe("document statistics and presentation slide splitting", () => {
  const sampleModel: DocumentModel = {
    root: ["h1", "p1", "todo1", "todo2", "h2", "formula1", "p2"],
    blocks: [
      {
        id: "h1",
        kind: { type: "heading", level: 1 },
        presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1.5, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
        content: { text: "季度规划 Q1", runs: [] },
        children: [],
        data: { type: "none" },
      },
      {
        id: "p1",
        kind: { type: "paragraph" },
        presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1.5, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
        content: { text: "核心目标：完成 Open Office 在线文档。", runs: [] },
        children: [],
        data: { type: "none" },
      },
      {
        id: "todo1",
        kind: { type: "todo" },
        presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1.5, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
        content: { text: "实现公式块", runs: [] },
        children: [],
        data: { type: "todo", data: { checked: true } },
      },
      {
        id: "todo2",
        kind: { type: "todo" },
        presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1.5, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
        content: { text: "端到端验收", runs: [] },
        children: [],
        data: { type: "todo", data: { checked: false } },
      },
      {
        id: "h2",
        kind: { type: "heading", level: 2 },
        presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1.5, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
        content: { text: "关键指标", runs: [] },
        children: [],
        data: { type: "none" },
      },
      {
        id: "formula1",
        kind: { type: "extension", typeId: "oo.formula" },
        presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1.5, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
        content: null,
        children: [],
        data: { type: "extension", data: { typeId: "oo.formula", raw: { latex: "E = mc^2" } } },
      },
      {
        id: "p2",
        kind: { type: "paragraph" },
        presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1.5, namedStyle: null, pageBreakBefore: true, keepLines: false, wordBreak: false },
        content: { text: "分页后的附录内容", runs: [] },
        children: [],
        data: { type: "none" },
      },
    ],
    pageSetup: null,
    pageSemantics: { sections: [], footnotes: [], endnotes: [] },
    references: { bookmarks: [], captions: [], crossReferences: [] },
  };

  it.each([
    ["", 0, 0, 0, 0],
    ["Hello,world!", 1, 1, 12, 12],
    ["，。！？；：", 6, 0, 6, 6],
    ["🙂", 1, 1, 1, 1],
    ["! ? , . ...", 5, 0, 11, 7],
    ["ABC中文123🙂xyz", 4, 4, 12, 12],
    ["甲段开头\n乙段中间", 8, 8, 9, 8],
    ["甲段开头\n乙段中间\n\n丙段末尾", 12, 12, 15, 12],
  ] as const)("matches four observed document counts for %s", (text, words, wordsWithoutPunctuation, charsWithSpaces, charsWithoutSpaces) => {
    const original = computeDocumentStats(sampleModel);
    const replacement = { ...sampleModel.blocks[0], content: { text, runs: [] } };
    const model = { ...sampleModel, root: [replacement.id], blocks: [replacement] };
    const stats = computeDocumentStats(model);
    expect(stats).toMatchObject({ words, wordsWithoutPunctuation, charsWithSpaces, charsWithoutSpaces });
    expect(updateDocumentStats(original, sampleModel.blocks, model.blocks)).toEqual(stats);
    expect(updateDocumentStats(stats, model.blocks, sampleModel.blocks)).toEqual(original);
    expect(updateDocumentStats(stats, model.blocks, [])).toEqual(computeDocumentStats(null));
  });

  it("counts a CRLF as one soft break and paragraph boundaries as zero characters", () => {
    const paragraphs = ["中文，Ab ab AB。", "测试 Abc 123!"].map((text, i) => ({
      ...sampleModel.blocks[0], id: "p" + i, content: { text, runs: [] },
    }));
    const initial = computeDocumentStats({ ...sampleModel, blocks: paragraphs, root: paragraphs.map(p => p.id) });
    expect(initial).toMatchObject({ words: 11, wordsWithoutPunctuation: 9, charsWithSpaces: 23, charsWithoutSpaces: 19 });
    const combined = [{ ...paragraphs[0], content: { text: paragraphs.map(p => p.content.text).join("\r\n"), runs: [] } }];
    const next = updateDocumentStats(initial, paragraphs, combined);
    expect(next).toMatchObject({ words: 11, wordsWithoutPunctuation: 9, charsWithSpaces: 24, charsWithoutSpaces: 19 });
    expect(updateDocumentStats(next, combined, paragraphs)).toEqual(initial);
  });

  it("counts the visible prefix at offset zero, preserving Unicode offsets and empty caret behavior", () => {
    const initial = sampleModel.blocks[0];
    const blocks = ["甲🙂乙", "", "丙"].map((text, i) => ({
      ...initial, id: "p" + i, content: { text, runs: [] },
      presentation: { ...initial.presentation, list: { kind: "bullet" as const, level: 0 } },
    }));
    const projection = new BlockProjectionStore();
    projection.applyChange({ blocks, root: blocks.map(b => b.id), revision: 1 });
    const counts = (start: number, end: number) => selectionWordStats([{ blockId: "p0", start, end }], projection);
    expect(counts(0, 0)).toBeNull();
    expect(counts(0, 2)).toMatchObject({ words: 3, wordsWithoutPunctuation: 3, charsWithSpaces: 4, charsWithoutSpaces: 3 });
    expect(counts(1, 2)).toMatchObject({ words: 1, charsWithSpaces: 1 });
    expect(selectionWordStats([
      { blockId: "p0", start: 2, end: 3 }, { blockId: "p1", start: 0, end: 0 }, { blockId: "p2", start: 0, end: 0 },
    ], projection)).toMatchObject({ words: 2, charsWithSpaces: 3 });
  });

  it("renumbers untouched siblings across the decimal digit boundary in both directions", () => {
    const initial = sampleModel.blocks[0];
    const numbered = Array.from({ length: 10 }, (_, i) => ({
      ...initial, id: "p" + i, content: { text: "字", runs: [] },
      presentation: { ...initial.presentation, list: { kind: "ordered" as const, level: 0 } },
    }));
    const root = numbered.map(block => block.id);
    const projection = new BlockProjectionStore();
    projection.applyChange({ root, blocks: numbered, revision: 1 });
    const first = numbered[0];
    const plain = { ...first, presentation: { ...first.presentation, list: null } };
    const original = computeDocumentStats({ ...sampleModel, root, blocks: numbered });
    expect(original).toMatchObject({ words: 20, charsWithSpaces: 41, charsWithoutSpaces: 31 });
    const update = (revision: number, block: typeof first | typeof plain, stats: typeof original) => {
      const before = projection.getOrdinals();
      const previous = projection.getBlock(first.id)!;
      const affected = projection.applyChange({ revision, blocks: [block] });
      return updateDocumentStats(stats, [previous], [block], { before, after: projection.getOrdinals(), affected, projection });
    };
    const shortened = update(2, plain, original);
    expect(shortened).toMatchObject({ words: 19, charsWithSpaces: 37, charsWithoutSpaces: 28 });
    expect(shortened).toEqual(computeDocumentStats({ ...sampleModel, root, blocks: [plain, ...numbered.slice(1)] }));
    expect(update(3, first, shortened)).toEqual(original);
  });

  it("computes accurate word counts, block counts and todo progress", () => {
    const stats = computeDocumentStats(sampleModel);
    expect(stats.words).toBeGreaterThan(20);
    expect(stats.headings).toBe(2);
    expect(stats.formulas).toBe(1);
    expect(stats.todosTotal).toBe(2);
    expect(stats.todosCompleted).toBe(1);
    expect(stats.readingMinutes).toBe(1);
  });

  it("splits documents into presentation slides by H1/H2 and pageBreakBefore", () => {
    const slides = buildPresentationSlides("测试汇报", sampleModel);
    // Cover + h1 slide + h2 slide + pageBreak slide = 4 slides
    expect(slides.length).toBe(4);
    expect(slides[0].isCover).toBe(true);
    expect(slides[1].title).toBe("季度规划 Q1");
    expect(slides[2].title).toBe("关键指标");
    expect(slides[2].items[0].kind).toBe("formula");
    expect(slides[3].items[0]).toMatchObject({ kind: "paragraph", text: "分页后的附录内容" });
  });
});
