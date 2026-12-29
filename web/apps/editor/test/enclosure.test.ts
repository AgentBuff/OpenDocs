// @vitest-environment jsdom
import { describe, it, expect } from "vitest";
import { parseInlineStyle } from "@open-office/schema/artifact";
import {
  richTextFromHtml,
  richTextToDom,
  richTextToClipboardDom,
  richTextScalarLength,
} from "../src/blocks/richText.js";
import { enclosureCommand, enclosureInput } from "../src/toolbar/enclosure.js";

const enclosure = { shape: "diamond", size: "enlarge", pair: true } as const;
const range = { blockId: "sample", start: 0, end: 2 };
const base = {
  text: "印2",
  runs: [
    { start: 0, end: 2, style: parseInlineStyle({ bold: true, enclosure }) },
  ],
};
describe("带圈字符", () => {
  it("只接收一个 Unicode 标量和可选的第二位数字", () => {
    expect(
      ["🙂1甲", "AB", "印2", "12", "1a", "\n", "\u0000", " "].map(
        enclosureInput,
      ),
    ).toEqual(["🙂1", "A", "印2", "12", "1", "", "", ""]);
  });
  it("无更改时不创建事务，移除圈号保留正文样式", () => {
    const target = { content: base, range };
    expect(enclosureCommand(target, "印2", enclosure)).toBeNull();
    expect(enclosureCommand(target, "印2", null)).toMatchObject({
      type: "patchInlineRange",
      patch: { enclosure: null },
    });
    expect(enclosureCommand(target, "ABC", enclosure)).toBeNull();
  });
  it("合圈时不覆盖第二个字符的独立格式", () => {
    const content = {
      text: "21",
      runs: [
        { start: 0, end: 1, style: parseInlineStyle({ bold: true }) },
        { start: 1, end: 2, style: parseInlineStyle({ italic: true }) },
      ],
    };
    expect(enclosureCommand({ content, range }, "21", enclosure)).toBeNull();
  });
  it("注音和圈号共存时原字在编辑和复制时只出现一次", () => {
    const content = {
      ...base,
      runs: [
        {
          start: 0,
          end: 2,
          style: parseInlineStyle({ bold: true, enclosure, phonetic: "yìn" }),
        },
      ],
    };
    for (const serialize of [richTextToDom, richTextToClipboardDom]) {
      const host = document.createElement("div");
      host.append(serialize(content));
      expect(host.querySelectorAll(".ab-enclosure").length).toBe(1);
      const result = richTextFromHtml(host);
      expect(result.text).toBe("印2");
      expect(result.runs[0].style).toMatchObject({
        bold: true,
        enclosure,
        phonetic: "yìn",
      });
      if (serialize === richTextToDom)
        expect(richTextScalarLength(host)).toBe(2);
    }
  });
  it("不采纳伪造的形状或与基字不一致的剪贴板格式", () => {
    const host = document.createElement("div");
    for (const [shape, text] of [
      ["pentagon", "印2"],
      ["diamond", "改"],
    ]) {
      host.innerHTML =
        '<span data-enclosure="' +
        shape +
        '" data-enclosure-size="shrink" data-enclosure-base="印2">' +
        text +
        "</span>";
      const result = richTextFromHtml(host);
      expect(result.text).toBe(text);
      expect(result.runs.every((r) => !r.style.enclosure)).toBe(true);
    }
  });
});
