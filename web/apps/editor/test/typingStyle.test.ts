import { describe, expect, it } from "vitest";
import { parseInlineStyle, type RichText } from "@open-office/schema/artifact";
import { TypingStyle, inlineStyleAtCaret } from "../src/runtime/typingStyle.js";

const plain = (text: string): RichText => ({ text, runs: [] });
const caret = (offset = 0) => ({ blockId: "body", offset });

describe("ephemeral typing attributes", () => {
  it("sets a full validated preset without touching empty canonical content", () => {
    const source = plain("");
    const typing = new TypingStyle();
    const preset = typing.patch(caret(), source, {
      bold: true, italic: true, underline: true, strikethrough: true,
      fontFamily: "Arial", fontSize: 24, color: "#123456", highlight: "#fedcba", verticalAlign: "superscript",
    });
    expect(source).toEqual({ text: "", runs: [] });
    const next = typing.applyInput(caret(), source, plain("中🙂"), caret(2));
    expect(next).toEqual({ text: "中🙂", runs: [{ start: 0, end: 2, style: preset }] });
    expect(typing.read(caret(2))).toEqual(preset);
  });

  it("merges fractional spacing across a snapshot round trip, keeping distinct values separate", () => {
    for (const [spacing, count] of [[0.33333334, 1], [0.33334, 2], [null, 2]] as const) {
      const typing = new TypingStyle();
      typing.patch(caret(), plain(""), { letterSpacing: 1 / 3, italic: true });
      const saved = typing.applyInput(caret(), plain(""), plain("XY"), caret(2));
      saved.runs[0]!.style.letterSpacing = spacing;
      const next = typing.applyInput(caret(2), saved, plain("XYZ"), caret(3));
      expect(next.runs).toHaveLength(count);
      expect(next.runs[0]).toMatchObject({ start: 0, end: count === 1 ? 3 : 2, style: { letterSpacing: spacing } });
    }
  });

  it("keeps original case and clears dependent decorations for pending typing", () => {
    const typing = new TypingStyle();
    const source = plain("");
    const preset = typing.patch(caret(), source, { fontCaps:"allCaps", underline:true, underlineColor:"#abcdef", underlineStyle:"doubleWavy", strikethrough:true,doubleStrike:true });
    const content = typing.applyInput(caret(), source, plain("Ab🙂"), caret(3));
    expect(content).toEqual({text:"Ab🙂", runs:[{start:0,end:3,style:preset}]});
    const next = typing.patch(caret(3), content, { underline:false,strikethrough:null });
    expect(next.fontCaps).toBe("allCaps");
    expect(next.underlineColor).toBeUndefined();
    expect(next.underlineStyle).toBeUndefined();
    expect(next.doubleStrike).toBeFalsy();
  });

  it("anchors repeated characters at the actual scalar caret and preserves surrounding runs", () => {
    const typing = new TypingStyle();
    const source = { text: "a🙂aa", runs: [{ start: 0, end: 4, style: parseInlineStyle({ italic: true }) }] };
    typing.patch(caret(2), source, { bold: true });
    const next = typing.applyInput(caret(), source, { text: "a🙂aaa", runs: [{ start: 0, end: 5, style: parseInlineStyle({ italic: true }) }] }, caret(3));
    expect(next.runs.map((run) => [run.start, run.end, run.style.bold, run.style.italic])).toEqual([
      [0, 2, false, true], [2, 3, true, true], [3, 5, false, true],
    ]);
  });

  it("turns a mark off for inserted text while retaining both neighboring bold fragments", () => {
    const typing = new TypingStyle();
    const source = { text: "ab", runs: [{ start: 0, end: 2, style: parseInlineStyle({ bold: true }) }] };
    typing.patch(caret(1), source, { bold: null });
    const next = typing.applyInput(caret(), source, { text: "axb", runs: [{ start: 0, end: 3, style: parseInlineStyle({ bold: true }) }] }, caret(2));
    expect(next.runs.map((run) => [run.start, run.end, run.style.bold])).toEqual([[0, 1, true], [1, 2, false], [2, 3, true]]);
  });

  it("clears a preset on caret movement, noncollapsed selection, or another table cell", () => {
    const typing = new TypingStyle();
    for (const moved of [caret(1), null, { ...caret(), rowId: "row", cellId: "cell" }]) {
      typing.patch(caret(), plain("ab"), { bold: true });
      expect(typing.read(moved)).toBeNull();
      expect(typing.applyInput(caret(), plain("ab"), plain("xab"))).toEqual(plain("xab"));
    }
  });

  it("retains a preset across a contiguous deletion, then applies it to replacement input", () => {
    const typing = new TypingStyle();
    typing.patch(caret(2), plain("abc"), { underline: true });
    expect(typing.applyInput(caret(), plain("abc"), plain("ac"), caret(1))).toEqual(plain("ac"));
    expect(typing.read(caret(1))?.underline).toBe(true);
    const next = typing.applyInput(caret(), plain("ac"), plain("a中c"), caret(2));
    expect(next.runs).toContainEqual({ start: 1, end: 2, style: parseInlineStyle({ underline: true }) });
  });

  it("retains canonical attributes when compositionend is followed by a duplicate raw DOM input", () => {
    const typing = new TypingStyle();
    typing.patch(caret(), plain(""), { bold: true });
    const composed = typing.applyInput(caret(), plain(""), plain("中文🙂"), caret(3));
    expect(typing.applyInput(caret(), composed, plain("中文🙂"), caret(3))).toEqual(composed);
  });

  it("keeps consecutive native inputs in one styled run", () => {
    const typing = new TypingStyle();
    typing.patch(caret(), plain(""), { bold: true });
    const first = typing.applyInput(caret(), plain(""), plain("B"), caret(1));
    const next = typing.applyInput(caret(), first, { text: "BO", runs: [{ start: 0, end: 2, style: parseInlineStyle({ bold: true }) }] }, caret(2));
    expect(next.runs).toEqual([{ start: 0, end: 2, style: parseInlineStyle({ bold: true }) }]);
  });

  it("retains canonical surrounding colors when the DOM normalizes their CSS spelling", () => {
    const typing = new TypingStyle();
    const style = parseInlineStyle({ color: "#123456", highlight: "#fedcba" });
    const source = { text: "a", runs: [{ start: 0, end: 1, style }] };
    typing.patch(caret(1), source, {});
    const dom = { text: "ab", runs: [{ start: 0, end: 2, style: { ...style, color: "rgb(18, 52, 86)", highlight: "rgb(254, 220, 186)" } }] };
    expect(typing.applyInput(caret(), source, dom, caret(2)).runs).toEqual([{ start: 0, end: 2, style }]);
  });

  it("rejects invalid attributes before accepting input and retains the last valid preset", () => {
    const typing = new TypingStyle();
    const style = typing.patch(caret(), plain(""), { italic: true });
    expect(() => typing.patch(caret(), plain(""), { fontSize: 0 })).toThrow();
    expect(() => typing.patch(caret(), plain(""), { color: "url(bad)" })).toThrow();
    expect(typing.peek()).toEqual(style);
  });

  it("uses forward affinity at the beginning of a run and previous style at its end", () => {
    const source = { text: "ab", runs: [{ start: 0, end: 1, style: parseInlineStyle({ bold: true }) }, { start: 1, end: 2, style: parseInlineStyle({ italic: true }) }] };
    expect(inlineStyleAtCaret(source, { offset: 1, forward: true }).italic).toBe(true);
    expect(inlineStyleAtCaret(source, { offset: 1, forward: false }).bold).toBe(true);
    expect(inlineStyleAtCaret(plain(""), { offset: 0 })).toEqual(parseInlineStyle(undefined));
  });
});
