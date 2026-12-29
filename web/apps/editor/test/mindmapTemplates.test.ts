import { describe, expect, it } from "vitest";
import type { MindmapModel, MindmapNode } from "@open-office/schema/artifact";

import {
  MINDMAP_QUICK_NODE_STYLES,
  MINDMAP_THEMES,
  mindmapBranchColors,
  quickStyleToNodePatch,
} from "../src/mindmap/appearance.js";
import {
  buildDuplicateMindmapCommands,
  buildMindmapTemplateCommands,
  buildStarterMindmapCommands,
  collectMindmapAssetIds,
  MINDMAP_TEMPLATES,
  parseMarkdownToMindmapCommands,
} from "../src/mindmap/mindmapTemplates.js";

const baseStyle = {
  shape: "roundedRectangle" as const,
  fillColor: null,
  borderColor: null,
  textColor: null,
  borderWidth: 1,
  textAlign: "start" as const,
  minWidth: 96,
  maxWidth: 320,
};

function makeNode(id: string, parentId: string | null, text: string, assetId?: string): MindmapNode {
  return {
    id,
    parentId,
    content: { text, runs: [] },
    style: { ...baseStyle },
    supplement: {
      note: null,
      hyperlink: null,
      image: assetId ? { assetId, alt: "图", width: null, height: null } : null,
      markers: [],
    },
    attrs: {},
    collapsed: false,
  };
}

describe("mindmap templates, Markdown importer, themes & duplication", () => {
  it("provides 16 themes, 16 quick styles, and rainbow branch palette override", () => {
    expect(MINDMAP_THEMES.length).toBeGreaterThanOrEqual(16);
    expect(MINDMAP_QUICK_NODE_STYLES).toHaveLength(16);
    const patch = quickStyleToNodePatch(MINDMAP_QUICK_NODE_STYLES[1]!);
    expect(patch.fillColor).toBe("#2458d3");
    expect(patch.textColor).toBe("#ffffff");

    const model: MindmapModel = {
      settings: { layout: "logicalRight", themeId: "graphite", connector: { shape: "curve", color: null, width: 2, dashed: false } },
      root: "r",
      nodes: [makeNode("r", null, "中心"), makeNode("a", "r", "A"), makeNode("b", "r", "B")],
      edges: [],
      summaries: [],
      boundaries: [],
      formulas: [],
    };
    const mono = mindmapBranchColors(model, false);
    const rainbow = mindmapBranchColors(model, true);
    expect(mono.get("a")).toBe(mono.get("b"));
    expect(rainbow.get("a")).not.toBe(rainbow.get("b"));
  });

  it("builds Tencent-style starter map and all 8 free templates with valid parent-before-child commands", () => {
    const starter = buildStarterMindmapCommands(null);
    const addStarter = starter.commands.filter((c) => c.typeId === "mindmap.addNode");
    expect(addStarter).toHaveLength(4);
    expect((addStarter[0]!.payload as { nodeId: string; parentId: string | null }).nodeId).toBe(starter.rootId);
    expect((addStarter[0]!.payload as { parentId: string | null }).parentId).toBeNull();

    expect(MINDMAP_TEMPLATES).toHaveLength(8);
    for (const tpl of MINDMAP_TEMPLATES) {
      const built = buildMindmapTemplateCommands(tpl.id, "old-root");
      expect(built.commands[0]).toEqual({ typeId: "mindmap.deleteNode", payload: { type: "deleteNode", nodeId: "old-root" } });
      expect(built.commands[1]!.typeId).toBe("mindmap.setSettings");
      const seen = new Set<string>();
      for (const cmd of built.commands.filter((c) => c.typeId === "mindmap.addNode")) {
        const p = cmd.payload as { nodeId: string; parentId: string | null };
        if (p.parentId !== null) expect(seen.has(p.parentId)).toBe(true);
        seen.add(p.nodeId);
      }
      expect(seen.has(built.rootId)).toBe(true);
      expect(seen.size).toBeGreaterThanOrEqual(5);
    }
  });

  it("parses Markdown headings and indented bullet lists into hierarchical mindmap commands", () => {
    const md = `
# 产品路线
## 架构升级
- Rust 引擎
  - 增量投影
- WASM 绑定
## 体验打磨
1. 大纲模式
2. 快捷键
`;
    const parsed = parseMarkdownToMindmapCommands(md, null);
    expect(parsed.nodeCount).toBe(8);
    expect(parsed.rootId).toBeTruthy();

    const adds = parsed.commands
      .filter((c) => c.typeId === "mindmap.addNode")
      .map((c) => c.payload as { nodeId: string; parentId: string | null; content: { text: string } });
    expect(adds).toHaveLength(8);

    const byText = new Map(adds.map((a) => [a.content.text, a]));
    expect(byText.get("产品路线")?.parentId).toBeNull();
    expect(byText.get("架构升级")?.parentId).toBe(byText.get("产品路线")?.nodeId);
    expect(byText.get("Rust 引擎")?.parentId).toBe(byText.get("架构升级")?.nodeId);
    expect(byText.get("增量投影")?.parentId).toBe(byText.get("Rust 引擎")?.nodeId);
    expect(byText.get("大纲模式")?.parentId).toBe(byText.get("体验打磨")?.nodeId);
  });

  it("duplicates full MindmapModels with remapped node, asset, edge, summary, boundary, and formula IDs", () => {
    const model: MindmapModel = {
      settings: { layout: "mindMap", themeId: "ocean", connector: { shape: "curve", color: null, width: 2, dashed: false } },
      root: "root",
      nodes: [
        makeNode("child-a", "root", "分支A", "asset-1"),
        makeNode("root", null, "中心"),
        makeNode("child-b", "root", "分支B"),
      ],
      edges: [{ id: "e1", sourceId: "child-a", targetId: "child-b", label: { text: "依赖", runs: [] }, style: { shape: "curve", color: "#722ed1", width: 2, dashed: true }, attrs: {} }],
      summaries: [{ id: "s1", startNodeId: "child-a", endNodeId: "child-b", content: { text: "总结", runs: [] } }],
      boundaries: [{ id: "b1", rootNodeId: "child-a", label: { text: "重点", runs: [] } }],
      formulas: [{ id: "f1", nodeId: "child-b", source: "a^2+b^2=c^2", display: "inline" }],
    };

    expect(collectMindmapAssetIds(model)).toEqual(["asset-1"]);
    const cmds = buildDuplicateMindmapCommands(model, new Map([["asset-1", "asset-copy-9"]]), "dup");

    // Root must be added before children even though input array had child-a first
    const addNodes = cmds.filter((c) => c.typeId === "mindmap.addNode").map((c) => c.payload as { nodeId: string; parentId: string | null });
    expect(addNodes[0]!.parentId).toBeNull();
    expect(addNodes[1]!.parentId).toBe(addNodes[0]!.nodeId);
    expect(addNodes[2]!.parentId).toBe(addNodes[0]!.nodeId);

    const suppCmd = cmds.find((c) => c.typeId === "mindmap.setNodeSupplement" && (c.payload as { supplement: { image: { assetId: string } | null } }).supplement.image !== null);
    expect((suppCmd?.payload as { supplement: { image: { assetId: string } } }).supplement.image.assetId).toBe("asset-copy-9");
    expect(cmds.some((c) => c.typeId === "mindmap.addEdge")).toBe(true);
    expect(cmds.some((c) => c.typeId === "mindmap.addSummary")).toBe(true);
    expect(cmds.some((c) => c.typeId === "mindmap.addBoundary")).toBe(true);
    expect(cmds.some((c) => c.typeId === "mindmap.addFormula")).toBe(true);
  });
});
