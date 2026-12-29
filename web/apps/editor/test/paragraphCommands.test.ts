import { numberedLists } from "../src/blocks/outlinePresets.js";
import { parseInlineStyle } from "@open-office/schema/artifact";
import {outlineCommands,outlineSuggestions} from "../src/toolbar/smartOutline.js";
import { describe, expect, it } from "vitest";
import type { DocumentBlock, DocumentModel } from "@open-office/schema/artifact";
import { buildParagraphFormatCommands, normalizeParagraphPresentationPatch, selectedParagraphBlockIds } from "../src/toolbar/paragraphCommands.js";

function block(id: string, text = id): DocumentBlock {
  return { id, kind: { type: "paragraph" }, content: { text, runs: [] }, data: { type: "none" }, children: [], presentation: {
    align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false,
  } };
}

function fixture(): DocumentModel {
  const first = block("first");
  first.children = ["nested"];
  return { root: ["first", "empty", "last"], blocks: [first, block("last"), block("empty", ""), block("nested")], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } };
}

describe("paragraph action target selection", () => {
  it("follows tree order and retains empty paragraphs inside a native selection", () => {
    expect(selectedParagraphBlockIds(fixture(), { start: { blockId: "first", offset: 2 }, end: { blockId: "last", offset: 2 } }, "last", false)).toEqual(["first", "nested", "empty", "last"]);
  });

  it("excludes a terminal paragraph touched only at offset zero, in either direction", () => {
    for (const selection of [
      { start: { blockId: "first", offset: 2 }, end: { blockId: "last", offset: 0 } },
      { end: { blockId: "first", offset: 2 }, start: { blockId: "last", offset: 0 } },
    ]) expect(selectedParagraphBlockIds(fixture(), selection, "last", false)).toEqual(["first", "nested", "empty"]);
  });

  it("uses the caret's paragraph and falls back to the active block only without a range", () => {
    expect(selectedParagraphBlockIds(fixture(), { start: { blockId: "empty", offset: 0 }, end: { blockId: "empty", offset: 0 } }, "first", false)).toEqual(["empty"]);
    expect(selectedParagraphBlockIds(fixture(), null, "last", false)).toEqual(["last"]);
    expect(selectedParagraphBlockIds(fixture(), null, null, false)).toEqual([]);
    expect(selectedParagraphBlockIds(fixture(), { start: { blockId: "missing", offset: 0 }, end: { blockId: "last", offset: 2 } }, "last", false)).toEqual([]);
  });

  it("includes unmounted tree nodes for logical whole-document selection", () => {
    expect(selectedParagraphBlockIds(fixture(), null, "first", true)).toEqual(["first", "nested", "empty", "last"]);
  });

  it("restarts a selected outline on a numbering change while preserving signed base indents", () => {
    const decimal = numberedLists.find(item => item.name === "逐级数字")!;
    const flat = numberedLists.find(item => item.name === "逐级数字平齐")!;
    const chapter = numberedLists.find(item => item.name === "章节条款")!;
    const outline = [0, 1, 2, 0].map((level, i) => {
      const item = block(String(i));
      item.presentation.list = { kind: "ordered", level, levels: structuredClone(decimal.levels) };
      item.presentation.indentStart = level - 0.5;
      return item;
    });
    const change = (targets: DocumentBlock[], levels = chapter.levels, restartOnFormatChange = true) =>
      buildParagraphFormatCommands(targets, { type: "list", kind: "ordered", levels, restartOnFormatChange })
        .map(command => {
          if (command.type !== "setBlockPresentation") throw Error(command.type);
          return [command.patch.list?.level, command.patch.indentStart];
        });
    const kept = [[0,undefined],[1,undefined],[2,undefined],[0,undefined]];
    expect(change(outline)).toEqual([[0,undefined],[0,-0.5],[0,-0.5],[0,undefined]]);
    expect(change(outline, flat.levels)).toEqual(kept);
    expect(change(outline, decimal.levels)).toEqual([]);
    expect(change(outline, chapter.levels, false)).toEqual(kept);
    expect(change(outline.slice(1, 3))).toEqual(kept.slice(1, 3));
    expect(change([...outline,block("extra")])).toEqual([...kept,[0,undefined]]);
    for (const item of outline) item.presentation.list!.levels![0].pattern = "附件%1";
    expect(change(outline)).toEqual(kept);
  });

  it("retains signed offsets through list steps, list removal and both toolbar limits", () => {
    const p = block("signed");
    p.presentation.indentStart = -1.5;
    p.presentation.list = { kind: "ordered", level: 0 };
    expect(buildParagraphFormatCommands([p], { type: "listIndent", delta: -1 })).toEqual([]);
    expect(buildParagraphFormatCommands([p], { type: "listIndent", delta: 1 })).toMatchObject([
      { patch: { indentStart: -0.5, list: { level: 1 } } },
    ]);
    p.presentation.list = { kind: "ordered", level: 1 };
    p.presentation.indentStart = -0.5;
    expect(buildParagraphFormatCommands([p], { type: "removeList" })).toMatchObject([
      { patch: { indentStart: -1.5, list: null } },
    ]);
  });

  it("advances by two characters at each paragraph's opening size, independently of list levels", () => {
    const normal = block("a"), large = block("b"), list = block("c");
    large.content!.runs = [{ start: 0, end: 1, style: { ...parseInlineStyle(undefined), fontSize: 24 } }];
    list.presentation.list = { kind: "ordered", level: 1 };
    const result = buildParagraphFormatCommands([normal, large, list], { type: "indent", delta: 1 });
    expect(result).toMatchObject([
      { blockId: "a", patch: { indentStart: 22 / 18 } },
      { blockId: "b", patch: { indentStart: 48 / 18 } },
      { blockId: "c", patch: { indentStart: 1, list: { level: 2 } } },
    ]);
  });

  it("only outdent floors at zero, suppressing no-op writes and floating point drift", () => {
    const p = block("p");
    for (const [start, delta, expected] of [[-3.5, 1, -1.5], [-1.5, -1, 0], [1.5, 1, 3.5], [1.5, -1, 0], [3.5, -1, 1.5]]) {
      p.presentation.indentStart = start * 11 / 18;
      expect(buildParagraphFormatCommands([p], { type: "indent", delta })).toMatchObject([
        { patch: { indentStart: expect.closeTo(expected * 11 / 18, 6) } },
      ]);
    }
    p.presentation.indentStart = 19.5;
    expect(buildParagraphFormatCommands([p], { type: "indent", delta: 1 })).toMatchObject([{ patch: { indentStart: 20 } }]);
    for (const [start, delta] of [[20, 1], [0, -1], [-2, 0]]) {
      p.presentation.indentStart = start;
      expect(buildParagraphFormatCommands([p], { type: "indent", delta })).toEqual([]);
    }
  });

  it("maps dialog indentation names without leaking them into the protocol", () => {
    expect(normalizeParagraphPresentationPatch({ indentLevel: 2, indentRight: 3, lineHeight: 1.5, align: "right" })).toEqual({ indentStart: 2, indentEnd: 3, lineHeight: 1.5, align: "right" });
  });

  it("does not flatten unknown blocks or produce invalid indentation commands", () => {
    const unknown = { ...block("future"), kind: { type: "future-block", custom: "keep" } };
    expect(buildParagraphFormatCommands([unknown], { type: "todo" })).toEqual([]);
    expect(buildParagraphFormatCommands([block("text")], { type: "indent", delta: Number.NaN })).toEqual([]);
  });
});

it("uses named styles as reversible paragraph defaults while keeping links and direct runs", () => {
  const a = block("a");
  const b = block("b");
  const link = { ...block("link"), kind: { type: "link" as const } };
  b.kind = { type: "heading", level: 9 };
  Object.assign(a.presentation, { namedStyle: { name: "AgentBuffTitle" }, outlineLevel: 1, align: "center", spacingBefore: 4, spacingAfter: 4 });
  const intent = { type: "style", kind: { type: "paragraph" }, namedStyle: "AgentBuffTitle" } as const;
  expect(buildParagraphFormatCommands([a, b, link, b], intent)).toEqual([
    { type: "convertBlock", blockId: "b", kind: { type: "paragraph" } },
    { type: "setBlockPresentation", blockId: "b", patch: { namedStyle: { name: "AgentBuffTitle" }, align: "center", outlineLevel: 1, spacingBefore: 4, spacingAfter: 4 } },
  ]);
  expect(buildParagraphFormatCommands([a], { type: "style", kind: { type: "paragraph" } })).toEqual([
    { type: "setBlockPresentation", blockId: "a", patch: { namedStyle: null, align: "justify", outlineLevel: null } },
  ]);
});

it("keeps a caret transient and applies character styles to exact scalar ranges, including full blocks", () => {
  const target = block("p", "甲🌱乙");
  const intent = {type: "style", kind: { type: "paragraph" }, namedStyle: "AgentBuffBookTitle"} as const;
  expect(buildParagraphFormatCommands([target], intent)).toEqual([]);
  for (const end of [2, 3]) {
    const commands = buildParagraphFormatCommands([target], { ...intent, inlineRanges: [{ blockId: "p", start: 0, end }] });
    expect(commands).toMatchObject([{type:"patchInlineRange",blockId:"p",range:{start:0,end},patch:{bold:true,italic:true}}]);
  }
});

it("leaves a structural heading and changes only selected characters in the same batch", () => {
  const target = block("p", "本期工作");
  target.kind = {type:"heading",level:1};
  const commands = buildParagraphFormatCommands([target], {
    type: "style", kind: { type: "paragraph" }, namedStyle: "AgentBuffEmphasis",
    inlineRanges: [{ blockId: "p", start: 1, end: 4 }],
  });
  expect(commands).toMatchObject([
    {type:"convertBlock",blockId:"p",kind:{type:"paragraph"}},
    {type:"setBlockPresentation",blockId:"p",patch:{align:"justify"}},
    {type:"patchInlineRange",blockId:"p",range:{start:1,end:4},patch:{bold:false,italic:true}},
  ]);
});

describe("smart outline preview", () => {
  it("uses tree order, ignores protected choices, existing headings, lists and code", () => {
    const model = fixture();
    const first = model.blocks[0];
    first.content = { text: "第一章 路线", runs: [] };
    model.blocks[3].content = { text: "１．２．３　沿河步道", runs: [] };
    model.blocks[1].content = { text: "参考文献", runs: [] };
    model.blocks[1].presentation.outlineLevel = 0;
    for (const [id, kind] of [["code", "code"], ["headed", "heading"], ["list", "paragraph"]] as const) {
      const b = block(id, "# 章节");
      b.kind = kind === "heading" ? {type:kind,level:2} : {type:kind};
      if (id === "list") b.presentation.list = {kind:"ordered",level:0};
      model.root.push(id);
      model.blocks.push(b);
    }
    const before = structuredClone(model);
    const rows = outlineSuggestions(model);
    expect(rows.map(r=>[r.blockId,r.level])).toEqual([["first",1],["nested",3]]);
    rows[0].level=0;
    expect(outlineCommands(rows)).toEqual([{type:"setBlockPresentation",blockId:"nested",patch:{outlineLevel:3}}]);
    expect(model).toEqual(before);
  });

  it("distinguishes sentences and dates from short standalone headings", () => {
    const texts = ["摘要","走访记录","沿河片区的社区居民介绍说，去年步道改造以后，周末到河边散步的人日渐增多。",
      "2026.09.12","1.23","第3章 不应把整段说明当作标题。","### 附表","（三）路口","1.3.4.5.6.7.8.9.10 末级","Chapter II Results"];
    const blocks=texts.map((text,i)=>block(String(i),text));
    expect(outlineSuggestions({...fixture(),blocks,root:blocks.map(b=>b.id)}).map(r=>[r.blockId,r.level]))
      .toEqual([["0",1],["1",1],["6",3],["7",2],["8",9],["9",1]]);
  });
});

describe("ruler tab stop transactions", () => {
  const stop=(positionTwips:number,leader:"none"|"dot"="none")=>({positionTwips,align:"decimal" as const,leader});
  it("moves only matching stops, preserving distinct leaders and unrelated positions",()=>{
    const [a,b,c]=["a","b","c"].map(id=>block(id));
    a!.presentation.tabStops=[stop(500),stop(800,"dot"),stop(1000)];
    b!.presentation.tabStops=[stop(800),stop(1200)];
    c!.presentation.tabStops=[stop(600)];
    const before=structuredClone([a,b,c]);
    const commands=buildParagraphFormatCommands([a!,b!,c!,a!],{type:"tabStop",action:"move",from:800,to:1000});
    expect(commands).toEqual([
      {type:"setBlockPresentation",blockId:"a",patch:{tabStops:[stop(500),stop(1000,"dot")]}},
      {type:"setBlockPresentation",blockId:"b",patch:{tabStops:[stop(1000),stop(1200)]}},
    ]);
    expect([a,b,c]).toEqual(before);
    expect(buildParagraphFormatCommands([a!,b!],{type:"tabStop",action:"move",from:800,to:800})).toEqual([]);
    expect(buildParagraphFormatCommands([c!],{type:"tabStop",action:"remove",from:600})).toMatchObject([{patch:{tabStops:[]}}]);
  });
  it("rejects invalid or over-limit additions for the entire selection",()=>{
    const a=block("a"),b=block("b");
    b.presentation.tabStops=Array.from({length:64},(_,i)=>stop(i+1));
    const add=(n:number)=>buildParagraphFormatCommands([a,b],{type:"tabStop",action:"add",stop:stop(n,"dot")});
    for (const n of [0,10.5,65,31681]) expect(add(n)).toEqual([]);
    expect(add(1)).toHaveLength(2);
  });
});
