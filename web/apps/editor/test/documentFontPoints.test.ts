// @vitest-environment jsdom
import { clipboardTextParagraphs } from "../src/interaction/documentInput.js";
import { parseRichClipboard } from "../src/interaction/richClipboard.js";
import { describe, expect, it } from "vitest";
import { parseInlineStyle } from "@open-office/schema/artifact";
import { richTextFromHtml, richTextToDom } from "../src/blocks/richText.js";
import { alignTextRuns } from "../src/blocks/paragraphLayout.js";
import { fontPoints } from "../src/blocks/fontPoints.js";

describe("document font size units", () => {
  it("reads absolute lengths and resolves nested relative sizes without mistaking them for points", () => {
    const node = document.createElement("div");
    node.innerHTML =
      '<span style="font-size:16px">甲<span style="font-size:125%">乙</span><span style="font-size:0.5em">丙</span></span><span style="font-size:10.5pt">丁</span>';
    expect(richTextFromHtml(node).runs.map((r) => r.style.fontSize)).toEqual([
      12, 15, 6, 10.5,
    ]);
    for (const css of ["1in", "6pc", "25.4mm", "2.54cm", "96px", "72pt"])
      expect(fontPoints(css)).toBeCloseTo(72);
    for (const css of [
      "0pt",
      "-1pt",
      "513pt",
      "25%",
      "2em",
      "1rem",
      "large",
      "calc(1px + 2em)",
    ])
      expect(fontPoints(css)).toBeNull();
  });
  it("preserves point precision, spacing and the original font when an imported run follows its line", () => {
    const size = Math.fround(20 / 3);
    const style = parseInlineStyle({
      fontFamily: "等线",
      fontSize: size,
      verticalAlign: "baseline",
      letterSpacing: 1.5,
    });
    const root = document.createElement("div");
    root.append(
      richTextToDom({ text: "中A", runs: [{ start: 0, end: 2, style }] }),
    );
    alignTextRuns(root, "bottom");
    const span = root.querySelector("span")!;
    expect(span.style.fontSize).toMatch(/pt$/);
    expect(span.style.letterSpacing).toBe("1.5px");
    expect(span.style.verticalAlign).toBe("bottom");
    expect(richTextFromHtml(root).runs[0].style).toMatchObject({
      fontFamily: "等线",
      fontSize: size,
      verticalAlign: "baseline",
      letterSpacing: 1.5,
    });
    span.style.fontSize = "14px";
    span.style.fontFamily = "Arial";
    span.style.verticalAlign = "super";
    expect(richTextFromHtml(root).runs[0].style).toMatchObject({
      fontFamily: "Arial",
      fontSize: 10.5,
      verticalAlign: "superscript",
    });
  });
});

it("keeps paragraph and cell sizes in both paste paths, without hard-coding named styles", async () => {
  const html =
    '<div style="font-size:16px"><p>甲<span style="font-size:125%">乙</span></p><p style="font-size:10.5pt">丙</p></div>';
  const paragraphs = clipboardTextParagraphs({ getData: () => html });
  const blocks = await parseRichClipboard(
    html +
      '<table style="font-size:18pt"><tr><td style="font-size:50%">格</td></tr></table><p data-agentbuff-style="AgentBuffTitle" style="font-size:24pt">标题</p>',
    async () => "",
  );
  expect(paragraphs).toEqual(blocks.slice(0, 2).map((b) => b.content));
  expect(
    paragraphs?.flatMap((p) => p.runs.map((r) => r.style.fontSize)),
  ).toEqual([12, 15, 10.5]);
  const table = blocks[2].data;
  if (table.type !== "table") throw Error("missing table");
  expect(table.data.rows[0].cells[0].content.runs[0].style.fontSize).toBe(9);
  expect(blocks[3].presentation.namedStyle?.name).toBe("AgentBuffTitle");
  expect(blocks[3].content?.runs[0].style.fontSize).toBeNull();
});
