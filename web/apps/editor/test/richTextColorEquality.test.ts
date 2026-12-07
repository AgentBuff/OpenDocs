// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { parseInlineStyle, type RichText } from "@open-office/schema/artifact";
import { richTextEquals, richTextFromHtml, richTextToDom } from "../src/blocks/richText.js";

describe("canonical formatting versus CSSOM spelling", () => {
  it.each(["#123456", "#ABC", "#12345680", "#abcd"])("does not create a draft when the renderer serializes %s as rgb/rgba", (color) => {
    const content: RichText = { text: "text", runs: [{ start: 0, end: 4, style: parseInlineStyle({ color, highlight: color }) }] };
    const root = document.createElement("div"); root.replaceChildren(richTextToDom(content));
    expect(richTextEquals(richTextFromHtml(root), content)).toBe(true);
  });

  it("still detects color, alpha, and inherited-versus-explicit changes", () => {
    const content = (color: string | null): RichText => ({ text: "text", runs: [{ start: 0, end: 4, style: parseInlineStyle({ color }) }] });
    expect(richTextEquals(content("#123456"), content("rgb(18, 52, 87)"))).toBe(false);
    expect(richTextEquals(content("#12345680"), content("rgba(18, 52, 86, 0.25)"))).toBe(false);
    expect(richTextEquals(content("rgba(0, 0, 0, 0)"), content(null))).toBe(false);
  });
});
