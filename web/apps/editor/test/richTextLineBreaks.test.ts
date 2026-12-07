// @vitest-environment jsdom
import { describe, expect, it } from "vitest";

import type { InlineStyle, RichText } from "@open-office/schema/artifact";

import { richTextEquals, richTextFromHtml, richTextToDom } from "../src/blocks/richText.js";
import { scalarOffsetWithin } from "../src/utils/blockSelection.js";

function plainStyle(): InlineStyle {
  return {
    bold: false,
    italic: false,
    underline: false,
    strikethrough: false,
    fontFamily: null,
    fontSize: null,
    color: null,
    highlight: null,
    verticalAlign: null,
  };
}

function host(html: string): HTMLDivElement {
  const element = document.createElement("div");
  element.innerHTML = html;
  return element;
}

function parse(html: string): RichText {
  return richTextFromHtml(host(html));
}

function render(text: string): HTMLDivElement {
  const element = document.createElement("div");
  const content: RichText = {
    text,
    runs: text ? [{ start: 0, end: Array.from(text).length, style: plainStyle() }] : [],
  };
  element.append(richTextToDom(content));
  return element;
}

/**
 * Chrome's default paragraph separator is `div`, so Enter inside a
 * contentEditable produces `a<div>b</div>` — and `textContent` of that is
 * `"ab"`. Without block-aware parsing every Enter in a quote / callout / todo
 * silently glued the two lines together in the model.
 */
describe("richText line breaks", () => {
  it("treats implicit and explicit default runs as the same edit", () => {
    expect(richTextEquals(parse("hello"), { text: "hello", runs: [] })).toBe(true);
    expect(richTextEquals(parse("<strong>hello</strong>"), { text: "hello", runs: [] })).toBe(false);
    expect(richTextEquals(parse("hello"), { text: "hello", runs: [
      { start: 0, end: 2, style: plainStyle() }, { start: 2, end: 5, style: plainStyle() },
    ] })).toBe(true);
  });
  it("reads a browser-inserted <div> split as a line break", () => {
    expect(parse("ab<div>c</div>").text).toBe("ab\nc");
  });

  it("drops the padding <br> that keeps an empty trailing line visible", () => {
    // `ab` + Enter: Chrome leaves `ab<div><br></div>`. The trailing <br> is
    // chrome, not content, so it must not become a second newline.
    expect(parse("ab<div><br></div>").text).toBe("ab\n");
    expect(parse("ab<br><br>").text).toBe("ab\n");
  });

  it("keeps every real line break", () => {
    expect(parse("a<br>b").text).toBe("a\nb");
    expect(parse("a<div><br></div><div>b</div>").text).toBe("a\n\nb");
  });

  it("leaves single-line content untouched", () => {
    expect(parse("hello").text).toBe("hello");
    expect(parse("<strong>hi</strong>").text).toBe("hi");
  });

  it("round-trips text through the DOM", () => {
    for (const text of ["ab", "ab\n", "ab\nc", "ab\n\nc", "a\n"]) {
      expect(richTextFromHtml(render(text)).text).toBe(text);
    }
  });

  it("emits a padding <br> so a trailing empty line survives the round trip", () => {
    expect(render("ab\n").innerHTML).toBe("<span data-run-start=\"0\">ab<br></span><br>");
  });
});

describe("scalarOffsetWithin", () => {
  it("counts a <br> as one character so offsets match the model", () => {
    // Range.toString() would report 1 here, losing the break.
    const element = host("a<br>b");
    const secondLine = element.lastChild as Text;
    expect(scalarOffsetWithin(element, secondLine, 0)).toBe(2);
    expect(scalarOffsetWithin(element, secondLine, 1)).toBe(3);
  });

  it("counts a browser-inserted <div> as one character", () => {
    const element = host("ab<div>c</div>");
    const inner = element.querySelector("div")?.firstChild as Text;
    expect(scalarOffsetWithin(element, inner, 0)).toBe(3);
  });
});
