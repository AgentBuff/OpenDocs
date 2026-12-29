import { describe, it, expect } from "vitest";
import { draftCommands, keywordMatch, polishResume, wordCounts, documentText } from "../src/plugins/pluginText.js";
import { chartValues } from "../src/plugins/graphics.js";
import { makeBlock } from "../src/toolbar/documentBulkOps.js";
import { buildPastedImageInsertCommands } from "../src/hooks/useBlockSession.js";

describe("本地文档插件", () => {
  it("词云按频率排序，英文忽略大小写且保留技能标点", () => {
    expect(wordCounts("北京 React REACT C++ C# Node.js 北京 123 the", "北京")).toEqual([
      { word: "React", count: 2 },
      { word: "C++", count: 1 },
      { word: "C#", count: 1 },
      { word: "Node.js", count: 1 },
    ]);
  });
  it("岗位覆盖率去重，C、C#、C++ 不互相命中", () => {
    expect(keywordMatch("C# Node.js ReactJS", "C C++ C# node.js React C#")).toMatchObject({
      found: ["C#", "node.js"],
      missing: ["C", "C++", "React"],
      ratio: 40,
    });
    expect(keywordMatch("a", "")).toMatchObject({ summary: "" });
  });
  it("简历优化保留否定、换行和量化信息，重复运行不再改写", () => {
    const text = polishResume("  * 本人负责  排版，降低 30% 成本  \r\n\r\n\r\n我没有开发权限。");
    expect(text).toBe("• 负责排版，降低 30% 成本\n\n我没有开发权限。");
    expect(polishResume(text)).toBe(text);
  });
  it("图表接受带空格的标签、负值和零，拒绝无意义的图", () => {
    expect(chartValues("North West\t-4.5\n南区，0", "柱形图")).toEqual([
      { name: "North West", n: -4.5 },
      { name: "南区", n: 0 },
    ]);
    for (const bad of ["A,NaN", "A", "A,", "A,Infinity", "A,0\nB,-1", "A,0", "A,1,2"])
      expect(() => chartValues(bad, "环形图")).toThrow();
    expect(() => chartValues("A,1", "折线图")).toThrow();
  });
  it("只按文档树的顺序读取文本，包含嵌套内容", () => {
    const block = (id: string) => makeBlock(id, { type: "paragraph" }, { text: id, runs: [] });
    expect(
      documentText({
        blocks: [block("b"), block("c"), { ...block("a"), children: ["c"] }],
        root: ["a", "b"],
        pageSetup: null,
        pageSemantics: { sections: [], footnotes: [], endnotes: [] },
        references: { bookmarks: [], captions: [], crossReferences: [] },
      }),
    ).toBe("a\nc\nb");
  });
  it("合同和两个空白签名区在同一父节点连续插入，不提前写入签署日期", () => {
    let id = 0;
    const cmds = draftCommands(
      { text: "第一行\n\n第三行", contract: { title: "测试协议", first: "A", second: "B" } },
      { index: 1, parentId: "p" },
      () => String(++id),
    );
    expect(cmds).toHaveLength(8);
    cmds.forEach((cmd, i) =>
      expect(cmd).toMatchObject({ type: "insertBlock", index: i + 2, parentId: "p" }),
    );
    const inserted = cmds.flatMap(cmd => cmd.type === "insertBlock" ? [cmd.block] : []);
    expect(new Set(inserted.map(b => b.id)).size).toBe(8);
    expect(inserted.slice(0, 6).map(b => b.content?.text)).toEqual(["测试协议", "甲方：A", "乙方：B", "第一行", "", "第三行"]);
    expect(cmds.slice(-2)).toMatchObject(
      ["A", "B"].map((signer) => ({ block: { data: { data: { raw: { signer, signedAt: "", strokes: [] } } } } })),
    );
    expect(() => draftCommands({ text: "\n" }, { index: 1, parentId: null })).toThrow();
  });
  it("插件插图保留空的分页锚点，不继承分页或标题级别", () => {
    const source = makeBlock(
      "target",
      { type: "heading", level: 1 },
      { text: "", runs: [] },
      { pageBreakBefore: true },
    );
    const commands = buildPastedImageInsertCommands({
      source,
      index: 1,
      parentId: "parent",
      assetId: "png",
      alt: "预览",
      imageBlockId: "image",
      insertAfter: true,
    });
    expect(commands).toMatchObject([
      {
        type: "insertBlock",
        parentId: "parent",
        index: 2,
        block: { presentation: { pageBreakBefore: false }, kind: { type: "image" } },
      },
    ]);
  });
});
