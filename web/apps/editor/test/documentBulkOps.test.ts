import { samePageGroups } from "../src/runtime/editablePages.js";
import { adjustmentScope } from "../src/toolbar/adjustScope.js";
import * as dictionary from "pinyin-pro";
import { bracketCommands } from "../src/toolbar/phonetic.js";
import { describe, expect, it } from "vitest";
import type { DocumentBlock, DocumentModel } from "@open-office/schema/artifact";

import { buildContentTemplateCommands, CONTENT_TEMPLATES } from "../src/toolbar/contentTemplates.js";
import { displayFontLabel } from "../src/typography/fonts.js";
import {
  BUILTIN_FORMULAS,
  GB9704_PAGE_SETUP,
  OFFICIAL_AGENCIES,
  OFFICIAL_COLOPHONS,
  OFFICIAL_DIVIDERS,
  OFFICIAL_DOC_TEMPLATES,
  OFFICIAL_LETTERHEADS,
  buildFixProofreadCommands,
  buildFullDocAdjustCommands,
  buildStylePaneCommands,
  buildGb9704FormatCommands,
  buildOfficialAgencyBlocks,
  buildOfficialColophonBlocks,
  buildOfficialDividerBlock,
  buildOfficialDocTemplateCommands,
  buildOfficialLetterheadBlocks,
  runDocumentProofread,
  transformTextCase,
  translateTextLocally,
} from "../src/toolbar/documentBulkOps.js";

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

function makeModel(blocks: DocumentBlock[]): DocumentModel {
  return {
    root: blocks.map((b) => b.id),
    blocks,
    pageSetup: null,
    references: { bookmarks: [], captions: [], crossReferences: [] },
    pageSemantics: { sections: [], footnotes: [], endnotes: [] },
  };
}

describe("documentBulkOps & Tencent Ribbon capabilities", () => {
  it("unifies the Western override with the body font without rewriting headings", () => {
    const model = makeModel([makeBlock("title","标题",{type:"heading",level:1}),makeBlock("body","正文 A")]);
    const {commands} = buildFullDocAdjustCommands(model, "unifyBodyTypography");
    expect(commands.filter(cmd => cmd.type === "patchInlineRange")).toMatchObject([
      {blockId:"body",patch:{fontFamily:expect.any(String),westernFontFamily:null}},
    ]);
  });

  it("applies first-line two-char indent to paragraphs only", () => {
    const model = makeModel([
      makeBlock("h1", "标题", { type: "heading", level: 1 }),
      makeBlock("p1", "第一段正文"),
      makeBlock("p2", "第二段正文"),
    ]);
    const { commands } = buildFullDocAdjustCommands(model, "firstLineIndent2");
    expect(commands).toHaveLength(2);
    expect(commands.every((c) => c.type === "setBlockPresentation" && c.patch.firstLineIndent === 2)).toBe(true);
  });

  it("trims leading spaces, deletes empty paragraphs while preserving >= 1 root, and adds CJK/Latin spacing", () => {
    const model = makeModel([
      makeBlock("p1", "   　中文ABC测试123"),
      makeBlock("p2", "   "),
      makeBlock("p3", ""),
    ]);

    const trimmed = buildFullDocAdjustCommands(model, "trimLeadingSpaces");
    expect(trimmed.commands[0]).toMatchObject({
      type: "replaceBlockText",
      blockId: "p1",
      content: { text: "　中文ABC测试123" },
    });

    const spaced = buildFullDocAdjustCommands(model, "cjkLatinSpacing");
    expect(spaced.commands).toEqual([{
      type: "setBlockPresentation", blockId: "p1",
      patch: { autoSpaceLatin: true, autoSpaceDigits: true },
    }]);
    Object.assign(model.blocks[0]!.presentation, { autoSpaceLatin: true, autoSpaceDigits: true });
    expect(buildFullDocAdjustCommands(model, "cjkLatinSpacing").commands).toHaveLength(0);

    // Ensure blocks with existing full-length runs (like DOM-parsed blocks) extend runs cleanly when text grows.
    const styledBlock = makeBlock("p-styled", "测试open-office2026文档");
    styledBlock.content = {
      text: "测试open-office2026文档",
      runs: [{
        start: 0,
        end: Array.from("测试open-office2026文档").length,
        style: {
          bold: true, italic: false, underline: false, strikethrough: false,
          fontFamily: null, fontSize: null, color: null, highlight: null, verticalAlign: null, link: null,
        },
      }],
    };
    const styledSpaced = buildFullDocAdjustCommands(makeModel([styledBlock]), "insertCjkSpaces");
    expect(styledSpaced.commands[0]?.type).toBe("replaceBlockText");
    if (styledSpaced.commands[0]?.type === "replaceBlockText") {
      expect(styledSpaced.commands[0].content.text).toBe("测试 open-office2026 文档");
      expect(styledSpaced.commands[0].content.runs).toHaveLength(1);
      expect(styledSpaced.commands[0].content.runs[0].end).toBe(Array.from("测试 open-office2026 文档").length);
    }

    const deleted = buildFullDocAdjustCommands(model, "deleteEmptyParagraphs");
    expect(deleted.commands).toHaveLength(2);

    const allEmpty = makeModel([makeBlock("only", "   ")]);
    expect(buildFullDocAdjustCommands(allEmpty, "deleteEmptyParagraphs").commands).toHaveLength(0);
  });

  it("converts fullwidth/halfwidth, punctuation, and letter casing cleanly", () => {
    expect(transformTextCase("hello world", "upper")).toBe("HELLO WORLD");
    expect(transformTextCase("HELLO WORLD", "title")).toBe("Hello World");
    expect(transformTextCase("ＡＢＣ１２３！", "fullToHalf")).toBe("ABC123!");
    expect(transformTextCase("ABC", "halfToFull")).toBe("ＡＢＣ");
    expect(transformTextCase("123AB一二", "circled")).toBe("①②③ⒶⒷ㊀㊁");
    expect(translateTextLocally("会议纪要：核心目标", "zh-en")).toContain("Meeting Minutes");
    expect(translateTextLocally("Meeting Minutes", "en-zh")).toContain("会议纪要");

    const breakModel = makeModel([makeBlock("b1", "第一行\n第二行"), makeBlock("b2", "下一段")]);
    expect(buildFullDocAdjustCommands(breakModel, "breaksToParagraphs").commands.length).toBeGreaterThanOrEqual(2);
    expect(buildFullDocAdjustCommands(breakModel, "insertBlankParagraphs").commands).toHaveLength(1);
    expect(displayFontLabel("-apple-system, BlinkMacSystemFont, \"PingFang SC\", sans-serif")).toBe("默认字体");
    expect(displayFontLabel("ui-monospace, SFMono-Regular, Menlo, monospace")).toBe("等宽字体");
    expect(displayFontLabel("FangSong, STFangsong, serif")).toBe("仿宋");
    expect(displayFontLabel("Songti SC, SimSun, serif")).toBe("宋体");
    expect(displayFontLabel("\"Noto Sans SC\", sans-serif")).toBe("思源黑体");
    expect(displayFontLabel("")).toBe("默认字体");

    const model = makeModel([makeBlock("p1", "你好，世界！版本 1.5 测试。")]);
    const toEn = buildFullDocAdjustCommands(model, "zhToEnPunct");
    expect(toEn.commands[0]).toMatchObject({
      type: "replaceBlockText",
      content: { text: "你好,世界!版本 1.5 测试." },
    });
  });

  it("provides all 9 built-in formulas and resume content template", () => {
    expect(BUILTIN_FORMULAS).toHaveLength(9);
    expect(BUILTIN_FORMULAS.every((f) => f.label.length > 0 && f.latex.length > 0)).toBe(true);
    expect(CONTENT_TEMPLATES.some((t) => t.id === "resume")).toBe(true);
    const resume = buildContentTemplateCommands("resume", null, 0);
    expect(resume.commands.length).toBeGreaterThanOrEqual(6);
  });

  it("generates all 4 GB/T 9704 red-header templates, 7 letterheads, 4 dividers, agencies, colophons, and one-click GB format", () => {
    for (const tpl of OFFICIAL_DOC_TEMPLATES) {
      const res = buildOfficialDocTemplateCommands(tpl.id, null, 0);
      expect(res.commands.length).toBeGreaterThanOrEqual(8);
      expect(res.firstBlockId).toBeTruthy();
    }
    for (const lh of OFFICIAL_LETTERHEADS) {
      expect(buildOfficialLetterheadBlocks(lh.id).length).toBeGreaterThanOrEqual(2);
    }
    for (const div of OFFICIAL_DIVIDERS) {
      const block = buildOfficialDividerBlock(div.id);
      expect(block.content?.text.length).toBeGreaterThan(5);
    }
    for (const ag of OFFICIAL_AGENCIES) {
      expect(buildOfficialAgencyBlocks(ag.id)).toHaveLength(2);
    }
    for (const col of OFFICIAL_COLOPHONS) {
      expect(buildOfficialColophonBlocks(col.id).length).toBeGreaterThanOrEqual(3);
    }

    const model = makeModel([
      makeBlock("h1", "关于开展专项工作的通知", { type: "heading", level: 1 }),
      makeBlock("p1", "正文第一段内容"),
    ]);
    const formatted = buildGb9704FormatCommands(model);
    expect(formatted.commands[0]).toEqual({ type: "setPageSetup", pageSetup: GB9704_PAGE_SETUP });
    expect(formatted.commands.some((c) => c.type === "setBlockPresentation" && c.blockId === "p1" && c.patch.firstLineIndent === 2)).toBe(true);
  });

  it("detects typos, duplicate punctuation, duplicate chars, unmatched brackets, and fixes them atomically", () => {
    const model = makeModel([
      makeBlock("p1", "请先登陆账号，，这真的是的的好方案（补充说明   "),
    ]);
    const issues = runDocumentProofread(model);
    expect(issues.some((i) => i.kind === "typo" && i.suggestion === "登录账号")).toBe(true);
    expect(issues.some((i) => i.kind === "punctuation" && i.wrong === "，，")).toBe(true);
    expect(issues.some((i) => i.kind === "duplicate" && i.wrong === "的的")).toBe(true);
    expect(issues.some((i) => i.kind === "bracket")).toBe(true);
    expect(issues.some((i) => i.kind === "whitespace")).toBe(true);

    const fixable = issues.filter((i) => i.kind === "typo" || i.kind === "punctuation" || i.kind === "duplicate");
    const commands = buildFixProofreadCommands(model, fixable);
    expect(commands).toHaveLength(1);
    expect(commands[0]).toMatchObject({
      type: "replaceBlockText",
      blockId: "p1",
    });
    if (commands[0].type === "replaceBlockText") {
      expect(commands[0].content.text).toContain("登录账号，这真的是的好方案");
    }
  });
});

it("clears built-in quick styles on empty paragraphs without dropping imported references", () => {
  const title = makeBlock("title", "");
  Object.assign(title.presentation, { align: "justify", spacingBefore: 4, spacingAfter: 4, lineHeight: 1 });
  title.presentation.namedStyle = { name: "AgentBuffTitle" };
  const imported = makeBlock("imported", "");
  imported.presentation.namedStyle = { name: "ImportedStyle" };
  expect(buildFullDocAdjustCommands(makeModel([title, imported]), "clearAllFormat").commands)
    .toEqual([{ type: "setBlockPresentation", blockId: title.id, patch: { namedStyle: null } }]);
});

it("样式窗格直接清除全文命名样式并保留行距，全文调整另行恢复段落布局", () => {
  const title = makeBlock("title", "标题");
  Object.assign(title.presentation, { namedStyle: { name: "AgentBuffTitle" }, lineHeight: 1.65, spacingAfter: 6 });
  const model = makeModel([title, makeBlock("body", "正文")]);
  expect(buildStylePaneCommands(model, "clear").commands).toEqual([
    { type: "setBlockPresentation", blockId: "title", patch: { namedStyle: null } },
  ]);
  expect(buildStylePaneCommands(model, "unify").commands.map(c => "blockId" in c && c.blockId))
    .toEqual(["title", "title", "body", "body"]);
  expect(buildFullDocAdjustCommands(model, "clearAllFormat").commands[0]).toMatchObject({
    patch: { namedStyle: null, lineHeight: 1, spacingAfter: 4 },
  });
});

describe("全文调整的结构和文本边界", () => {
  it("移除首行缩进保留左右和悬挂，清除格式恢复两端对齐与单倍段距", () => {
    const first = makeBlock("a", "甲段开头");
    const second = makeBlock("b", "乙段中间");
    Object.assign(first.presentation, { indentStart: 2, indentEnd: 3, firstLineIndent: 2, align: "center", pageBreakBefore: true });
    Object.assign(second.presentation, { indentStart: 2, indentEnd: 3, hangingIndent: 2 });
    const model = makeModel([first, second]);
    expect(buildFullDocAdjustCommands(model, "removeIndents").commands).toEqual([
      { type: "setBlockPresentation", blockId: "a", patch: { firstLineIndent: 0 } },
    ]);
    const scope = adjustmentScope(model, {kind:"none"}, {start:{blockId:"a", offset:0},end:{blockId:"a",offset:4}});
    expect(buildFullDocAdjustCommands(model, "clearAllFormat", undefined, scope).commands).toEqual([
      {type:"setBlockPresentation",blockId:"a",patch:{align:"justify", indentStart:0, indentEnd:0, firstLineIndent:0, lineHeight:1, spacingBefore:4, spacingAfter:4}},
    ]);
  });
  it("跨段只操作选区内的 Unicode 标量，脚注跟随文字，末端零偏移不包含下一段", () => {
    const model = makeModel([makeBlock("a", "🙂 甲 乙!"),makeBlock("b","丙 丁! 戊"),makeBlock("c","己 庚!")]);
    model.pageSemantics.footnotes.push({id:"n",anchor:{blockId:"b",start:5,end:6,rowId:null,cellId:null},content:[{text:"脚注",runs:[]}]});
    const scope = adjustmentScope(model,{kind:"none"},{start:{blockId:"a",offset:2},end:{blockId:"b",offset:4}});
    const plan = buildFullDocAdjustCommands(model,"trimAllSpaces",undefined,scope);
    expect(plan.confirmation).toBeUndefined();
    expect(plan.commands).toMatchObject([
      {blockId:"a",content:{text:"🙂 甲乙!"}},
      {blockId:"b",content:{text:"丙丁! 戊"}},
      {type:"upsertNote",note:{anchor:{start:4,end:5}}},
    ]);
    const through = adjustmentScope(model,{kind:"none"},{start:{blockId:"a",offset:2},end:{blockId:"c",offset:0}});
    expect(buildFullDocAdjustCommands(model,"firstLineIndent2",undefined,through).commands).toHaveLength(2);
    expect(buildFullDocAdjustCommands(model,"trimAllSpaces",undefined,new Map()).commands).toEqual([]);
  });
  it("只拆选中的软换行，不触及未选中的空段和空行", () => {
    const model = makeModel([makeBlock("p","甲\n乙\n丙"),makeBlock("a",""),makeBlock("b","丁\n戊")]);
    const scope = adjustmentScope(model,{kind:"none"},{start:{blockId:"p",offset:2},end:{blockId:"p",offset:4}});
    expect(buildFullDocAdjustCommands(model,"breaksToParagraphs",undefined,scope).commands).toMatchObject([
      {type:"replaceBlockText",blockId:"p",content:{text:"甲\n乙"}},
      {type:"insertBlock",block:{content:{text:"丙"}}},
    ]);
    expect(buildFullDocAdjustCommands(model,"deleteEmptyParagraphs",undefined,scope).commands).toHaveLength(0);
  });
  it("一个链接内部样式断开按一处计，跨目标以及间隔后的同地址分别计数", () => {
    const block = makeBlock("p","abcdef");
    const link = {type:"external" as const,url:"https://example.org/demo"};
    block.content!.runs = [link,link,null,link,{type:"reference" as const,targetId:"anchor"}].map((value,start)=>({
      start,end:start+1,style:{bold:start===1,italic:false,underline:false,strikethrough:false,fontFamily:null,fontSize:null,color:null,highlight:null,verticalAlign:null,link:value},
    }));
    const model = makeModel([block]);
    const plan=buildFullDocAdjustCommands(model,"removeAllLinks");
    expect(plan.confirmation).toEqual({title:"移除超链接",quantity:"3 处超链接",action:"移除"});
    const scope=adjustmentScope(model,{kind:"none"},{start:{blockId:"p",offset:0},end:{blockId:"p",offset:2}});
    const selected=buildFullDocAdjustCommands(model,"removeAllLinks",undefined,scope);
    expect(selected.confirmation).toBeUndefined();
    expect(selected.commands).toMatchObject([{type:"patchInlineRange",range:{start:0,end:2},patch:{link:null}}]);
  });
  it("局部选区不拆半个 CRLF，完整选中时只拆为两段", () => {
    const model = makeModel([makeBlock("p", "🙂甲\r\n乙")]);
    const split = (start: number, end: number) => buildFullDocAdjustCommands(model, "breaksToParagraphs", undefined,
      adjustmentScope(model, { kind: "none" }, { start: { blockId: "p", offset: start }, end: { blockId: "p", offset: end } }),
    ).commands;
    expect(split(2, 3)).toEqual([]);
    expect(split(3, 4)).toEqual([]);
    expect(split(2, 4)).toMatchObject([{ content: { text: "🙂甲" } }, { block: { content: { text: "乙" } } }]);
  });
  it("分页确认按整页计数，版式变化后即使页数和段数相同也拒绝旧分页", () => {
    const model = makeModel(["正文", "", "　", "", "末页"].map((text, i) => makeBlock(String(i), text)));
    const pages = [["0"], ["1", "2"], ["3"], ["4"]];
    const result = buildFullDocAdjustCommands(model, "deleteBlankPages", pages);
    expect(result.confirmation).toEqual({ title: "删除空白页", quantity: "2 处空白页" });
    expect(result.commands).toHaveLength(3);
    expect(samePageGroups(pages, pages.map(group => [...group]))).toBe(true);
    expect(samePageGroups(pages, [["0"], ["1"], ["2", "3"], ["4"]])).toBe(false);
    expect(samePageGroups(pages, [])).toBe(false);
    expect(buildFullDocAdjustCommands(model, "deleteBlankPages", [model.root]).confirmation).toBeUndefined();
  });
  it("拒绝缺失、错序或重复的分页结果，全空文档保留第一页", () => {
    const model = makeModel(["a", "b", "c"].map((id) => makeBlock(id, "　")));
    for (const pages of [[], [["a", "b"]], [["b", "a"], ["c"]], [["a"], [], ["b", "c"]], [["a", "b"], ["b"]]]) {
      expect(buildFullDocAdjustCommands(model, "deleteBlankPages", pages).commands).toEqual([]);
    }
    expect(buildFullDocAdjustCommands(model, "deleteBlankPages", [["a", "b"], ["c"]]).commands).toEqual([
      { type: "deleteBlock", blockId: "c" },
    ]);
  });
  it("跳过书签、注释、分节起点、有子节点及显式分页的空段", () => {
    const model = makeModel(["a", "b", "c", "d", "e", "f", "child"].map((id) => makeBlock(id, "")));
    model.references.bookmarks.push({ id: "mark", name: "测试", blockId: "a" });
    model.pageSemantics.endnotes.push({
      id: "note",
      anchor: { blockId: "b", rowId: null, cellId: null, start: 0, end: 0 },
      content: [{ text: "注", runs: [] }],
    });
    model.pageSemantics.sections.push({
      id: "sec",
      startBlockId: "c",
      header: null,
      footer: null,
      pageSetup: null,
      pageNumbering: null,
    });
    model.blocks[3]!.children.push(model.root.pop()!);
    model.blocks[6]!.content!.text = "内容";
    model.blocks[4]!.presentation.pageBreakBefore = true;
    expect(buildFullDocAdjustCommands(model, "deleteEmptyParagraphs").commands).toEqual([
      { type: "deleteBlock", blockId: "f" },
    ]);
    expect(
      buildFullDocAdjustCommands(model, "deleteBlankPages", [["a"], ["b"], ["c"], ["d"], ["e", "f"]]).commands,
    ).toEqual([
      { type: "deleteBlock", blockId: "e" },
      { type: "deleteBlock", blockId: "f" },
    ]);
  });
  it("相邻链接间新增的空格不属于任一链接，扩展汉字使用 Unicode 标量偏移", () => {
    const block = makeBlock("p", "𠀀A");
    const style = {
      bold: true,
      italic: false,
      underline: false,
      strikethrough: false,
      fontFamily: null,
      fontSize: null,
      color: null,
      highlight: null,
      verticalAlign: null,
    };
    block.content!.runs = [0, 1].map((start) => ({
      start,
      end: start + 1,
      style: { ...style, link: { type: "external", url: "https://example.org/" + start } },
    }));
    const result = buildFullDocAdjustCommands(makeModel([block]), "insertCjkSpaces");
    expect(result.commands[0]).toMatchObject({
      content: {
        text: "𠀀 A",
        runs: [
          { start: 0, end: 1, style: { link: { url: "https://example.org/0" } } },
          { start: 1, end: 2, style: { link: null } },
          { start: 2, end: 3, style: { link: { url: "https://example.org/1" } } },
        ],
      },
    });
  });
  it("保留英文单词边界、换行和数字小数点，配对转换引号", () => {
    const model = makeModel([makeBlock("p", "　\t\n  中文  Hello  world  甲\n")]);
    expect(buildFullDocAdjustCommands(model, "trimLeadingSpaces").commands).toEqual([]);
    expect(buildFullDocAdjustCommands(model, "trimAllSpaces").commands[0]).toMatchObject({
      content: { text: "　\t\n中文Hello world甲\n" },
    });
    const quotes = makeModel([makeBlock("q", "\"don't\", '3.14'.")]);
    expect(buildFullDocAdjustCommands(quotes, "enToZhPunct").commands[0]).toMatchObject({
      content: { text: "“don‘t”， ’3.14‘。" },
    });
  });
  it("按删除的半角空格数提示，保留英数边界、制表符和不换行空格", () => {
    const text = "　 甲 乙　丙 A B  C 2 3 A 1 2 B it's 1,234 09:15 hi.there x-y ./<>;:?!@#$%&*+=~|_{} １２３ａｂＡＢ。．，：；【】《》";
    const model = makeModel([makeBlock("a", text), makeBlock("b", "中\t文\u00a0排版")]);
    const result = buildFullDocAdjustCommands(model, "trimAllSpaces");
    expect(result.confirmation?.quantity).toBe("6 个空格");
    expect(result.commands).toMatchObject([{ content: {
      text: "　甲乙　丙A B C 2 3 A 1 2 B it's 1,234 09:15 hi.there x-y./<>;:?!@#$%&*+=~|_{}１２３ａｂＡＢ。．，：；【】《》",
    } }]);
    expect(buildFullDocAdjustCommands(model, "trimLeadingSpaces").confirmation).toBeUndefined();
  });
  it("全文的符号宽度与选区的字符宽度独立，保留数字和小数点，转换网址和邮箱中的可见标点", () => {
    const address = "https://example.org/a-b?x=2";
    const model = makeModel([makeBlock("a", "１ＡZ 3.14 1,234 09:15 hi.there ./<>;:?!@#$%&*+=~|_{} " + address + " ab@c.org")]);
    expect(buildFullDocAdjustCommands(model, "halfToFullWidth").commands[0]).toMatchObject({
      content: { text: "１ＡZ　3.14　1，234　09：15　hi．there　．／＜＞；：？！＠＃＄％＆＊＋＝～｜＿｛｝　https：／／example．org／a－b？x＝2　ab＠c．org" },
    });
    expect(transformTextCase("A1.2", "halfToFull")).toBe("Ａ１．２");
    expect(transformTextCase("Ａ１．２", "fullToHalf")).toBe("A1.2");
    const punct = makeModel([makeBlock("a", "<标题> x-y " + address)]);
    expect(buildFullDocAdjustCommands(punct, "enToZhPunct").commands[0]).toMatchObject({
      content: { text: "《标题》 x—y https：//example。org/a—b？x=2" },
    });
    expect(buildFullDocAdjustCommands(makeModel([makeBlock("a", "１２３ａｂＡＢ。．，：；【】《》")]), "zhToEnPunct").commands[0])
      .toMatchObject({ content: { text: "１２３ａｂＡＢ.．,:;[]<>" } });
  });
  it("嵌套段落保留首尾空行，不重复分页，跨行注释保留原文", () => {
    const model = makeModel([makeBlock("p", "A\nB"), makeBlock("child", "\r\n🙂\n\n")]);
    model.blocks[0]!.children.push(model.root.pop()!);
    model.blocks[1]!.presentation.pageBreakBefore = true;
    model.pageSemantics.footnotes.push({
      id: "note",
      anchor: { blockId: "p", rowId: null, cellId: null, start: 0, end: 3 },
      content: [{ text: "注", runs: [] }],
    });
    const result = buildFullDocAdjustCommands(model, "breaksToParagraphs");
    expect(result.summary).toContain("跳过 1 个");
    expect(result.commands).toMatchObject([
      { type: "replaceBlockText", blockId: "child", content: { text: "" } },
      ...["🙂", "", ""].map((text, i) => ({
        type: "insertBlock",
        parentId: "p",
        index: i + 1,
        block: { content: { text }, presentation: { pageBreakBefore: false } },
      })),
    ]);
  });
});

it("uses contextual readings and tones in bracket annotations", () => {
  for (const [text, expected] of [
    ["测试文档", "测(cè)试(shì)文(wén)档(dàng)"],
    ["今天天气真好","今(jīn)天(tiān)天(tiān)气(qì)真(zhēn)好(hǎo)"],
    ["人工智能协同办公","人(rén)工(gōng)智(zhì)能(néng)协(xié)同(tóng)办(bàn)公(gōng)"],
  ]) {
    const [command] = bracketCommands([{content:{text,runs:[]},range:{blockId:"a",start:0,end:text.length}}], dictionary);
    expect(command).toMatchObject({type:"replaceBlockText",content:{text:expected}});
  }
});
