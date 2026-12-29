// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { parseInlineStyle, type RichText } from "@open-office/schema/artifact";
import { formattedSlice, toggleFormat, clearFormat } from "../src/interaction/reviewFormat.js";
import { richTextEquals, richTextFromHtml, richTextToDom } from "../src/blocks/richText.js";

describe("canonical formatting versus CSSOM spelling", () => {
  it.each(["#123456", "#ABC", "#12345680", "#abcd"])("does not create a draft when the renderer serializes %s as rgb/rgba", (color) => {
    const content: RichText = { text: "text", runs: [{ start: 0, end: 4, style: parseInlineStyle({ color, highlight: color }) }] };
    const root = document.createElement("div"); root.replaceChildren(richTextToDom(content));
    expect(richTextEquals(richTextFromHtml(root), content)).toBe(true);
  });

  it("keeps the parent highlight through a visual tab leader and reads subsequent input", () => {
    const root = document.createElement("div");
    root.innerHTML = '<span style="background-color: #123456"><span data-doc-tab style="background:transparent">\t</span>丙</span>';
    const content = richTextFromHtml(root);
    expect(content.text).toBe("\t丙");
    expect(content.runs).toHaveLength(1);
    expect(content.runs[0]?.style.highlight).toBe("rgb(18, 52, 86)");
  });

  it("keeps Western glyph spans view-only across newlines, emoji and decomposed letters", () => {
    const text = "中A\u0301B，中文🙂\nπ12%カナ。";
    const style = parseInlineStyle({fontFamily:"SimSun", westernFontFamily:"Arial", underline:true, charScale:120});
    const content = {text,runs:[{start:0,end:Array.from(text).length,style}]};
    const root = document.createElement("div");
    root.append(richTextToDom(content));
    expect(Array.from(root.querySelectorAll("[data-font-script]"), el=>el.textContent)).toEqual(["A\u0301B","π12%"]);
    expect(root.querySelectorAll("[data-run-start]")).toHaveLength(1);
    const copy = document.createElement("div");
    copy.innerHTML = root.innerHTML;
    const parsed = richTextFromHtml(copy);
    expect(parsed.runs).toHaveLength(1);
    expect(richTextEquals(parsed,content)).toBe(true);
    expect(richTextEquals(parsed,{text,runs:content.runs.map(r=>({...r,style:{...style,westernFontFamily:null}}))})).toBe(false);
  });

  it.each(["allCaps","smallCaps"])("retains independent colored lines and %s without rewriting the source", fontCaps => {
    for (const underlineStyle of ["solid","thick","dotDash","doubleWavy"]) {
      const style = parseInlineStyle({ fontCaps, underline:true, underlineStyle, underlineColor:"#bcdeff", color:"#123456", strikethrough:true, doubleStrike:true });
      const content = { text:"Ab🙂", runs:[{start:0,end:3,style}] };
      const root = document.createElement("div");
      root.append(richTextToDom(content));
      const actual = richTextFromHtml(root);
      expect(actual.text).toBe(content.text);
      expect(richTextEquals(actual,content)).toBe(true);
      expect(richTextEquals(actual,{...content,runs:[{start:0,end:3,style:{...style,doubleStrike:false}}]})).toBe(false);
    }
  });

  it("projects removal and clearing without retaining hidden effects or changing source case", () => {
    const style = parseInlineStyle({fontCaps:"allCaps", underline:true, underlineColor:"#123456", strikethrough:true, doubleStrike:true});
    const source = {text:"aB",runs:[{start:0,end:2,style}]};
    const projected = formattedSlice(source, [toggleFormat(source.runs,"underline"), toggleFormat(source.runs,"strikethrough")]);
    expect(parseInlineStyle(projected.runs[0].style)).toEqual(parseInlineStyle({fontCaps:"allCaps"}));
    expect(formattedSlice(source,[clearFormat(source.runs)!])).toEqual({text:"aB",runs:[{start:0,end:2,style:parseInlineStyle({})}]});
    expect(source.runs[0].style.doubleStrike).toBe(true);
  });

  it("preserves compound underlines and subpixel spacing through DOM normalization", () => {
    for (const underlineStyle of ["thick", "dotDash", "dotDotDash"]) {
      for (const [letterSpacing, charScale] of [[Math.fround(2 / 15), 200], [Math.fround(-1000 / 15), 1]]) {
        const style = parseInlineStyle({ underline: true, underlineStyle, letterSpacing, charScale, highlight: "#ffff00" });
        const content = { text: "前🙂后", runs: [{ start: 0, end: 3, style }] };
        const root = document.createElement("div");
        root.append(richTextToDom(content));
        const parsed = richTextFromHtml(root);
        expect(parsed.runs[0].style).toMatchObject({ underlineStyle, letterSpacing, charScale });
        expect(richTextEquals(parsed, content)).toBe(true);
      }
    }
  });

  it("keeps new metrics in DOM round trips and distinguishes adjacent character widths", () => {
    const style = parseInlineStyle({ underline: true, underlineStyle: "wavy", letterSpacing: -0.5, charScale: 120 });
    const content = { text: "前🙂后", runs: [
      { start: 0, end: 1, style }, { start: 1, end: 3, style: { ...style, charScale: 85 } },
    ] };
    const root = document.createElement("div");
    root.append(richTextToDom(content));
    const parsed = richTextFromHtml(root);
    expect(parsed).toEqual(content);
    expect(richTextEquals(parsed, content)).toBe(true);
    for (const change of [{ underlineStyle: "double" as const }, { letterSpacing: 0 }, { charScale: 85 }]) {
      const copy = structuredClone(parsed);
      Object.assign(copy.runs[0].style, change);
      expect(richTextEquals(copy, content)).toBe(false);
    }
  });

  it("preserves explicit normal width without adding a layout wrapper", () => {
    const content: RichText = { text: "a", runs: [{ start: 0, end: 1, style: parseInlineStyle({ charScale: 100 }) }] };
    const root = document.createElement("div");
    root.append(richTextToDom(content));
    expect(root.querySelectorAll("span")).toHaveLength(1);
    expect(richTextFromHtml(root)).toEqual(content);
  });

  it("still detects color, alpha, and inherited-versus-explicit changes", () => {
    const content = (color: string | null): RichText => ({ text: "text", runs: [{ start: 0, end: 4, style: parseInlineStyle({ color }) }] });
    expect(richTextEquals(content("#123456"), content("rgb(18, 52, 87)"))).toBe(false);
    expect(richTextEquals(content("#12345680"), content("rgba(18, 52, 86, 0.25)"))).toBe(false);
    expect(richTextEquals(content("rgba(0, 0, 0, 0)"), content(null))).toBe(false);
  });
});
