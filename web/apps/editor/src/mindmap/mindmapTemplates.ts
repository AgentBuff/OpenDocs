import { authFetch } from "../auth/index.js";
import { startFileDownload } from "../interaction/fileDownload.js";
import type { MindmapLayoutKind, MindmapModel, MindmapNode } from "@open-office/schema/artifact";
import type { MindmapCommandInput } from "./model.js";

export type MindmapTemplateCategory = "all" | "planning" | "work" | "study" | "analysis";

export interface MindmapTemplateDescriptor {
  readonly id:
    | "product-plan"
    | "meeting-notes"
    | "okr-tree"
    | "book-notes"
    | "swot-map"
    | "project-wbs"
    | "fishbone-rca"
    | "timeline-launch";
  readonly title: string;
  readonly subtitle: string;
  readonly category: Exclude<MindmapTemplateCategory, "all">;
  readonly badge: string;
  readonly layout: MindmapLayoutKind;
  readonly themeId: string;
}

export const MINDMAP_TEMPLATES: readonly MindmapTemplateDescriptor[] = [
  { id: "product-plan", title: "产品规划路线图", subtitle: "需求洞察、核心功能、研发排期与上线验证", category: "planning", badge: "产品规划", layout: "mindMap", themeId: "ocean" },
  { id: "okr-tree", title: "季度 OKR 目标拆解", subtitle: "目标 O → 关键结果 KR → 行动计划与优先级", category: "work", badge: "目标管理", layout: "logicalRight", themeId: "rainbow" },
  { id: "meeting-notes", title: "高效会议纪要", subtitle: "会议背景、核心议题、决策结论与待办责任人", category: "work", badge: "日常办公", layout: "logicalRight", themeId: "forest" },
  { id: "project-wbs", title: "项目 WBS 任务分解", subtitle: "组织架构视图呈现立项、设计、开发、测试交付", category: "planning", badge: "项目管理", layout: "organization", themeId: "sky-cyan" },
  { id: "book-notes", title: "读书笔记精华", subtitle: "核心观点、经典金句、知识关联与行动启发", category: "study", badge: "学习成长", layout: "mindMap", themeId: "scholar" },
  { id: "swot-map", title: "SWOT 战略分析", subtitle: "优势、劣势、机会、威胁四维结构化复盘", category: "analysis", badge: "战略分析", layout: "mindMap", themeId: "sunset" },
  { id: "fishbone-rca", title: "鱼骨图根因分析", subtitle: "人、机、料、法、环多维度定位问题根源", category: "analysis", badge: "鱼骨图", layout: "fishbone", themeId: "crimson-ink" },
  { id: "timeline-launch", title: "版本发布时间轴", subtitle: "按里程碑阶段清晰展示研发与发布关键节点", category: "planning", badge: "时间轴", layout: "timelineHorizontal", themeId: "aurora-green" },
];

interface SeedNode {
  text: string;
  markers?: string[];
  note?: string;
  children?: SeedNode[];
}

const TEMPLATE_SEEDS: Record<MindmapTemplateDescriptor["id"], SeedNode> = {
  "product-plan": {
    text: "2026 产品规划路线图",
    children: [
      {
        text: "用户洞察与痛点",
        markers: ["💡"],
        children: [
          { text: "高频多端协同场景" },
          { text: "大文档与离线编辑性能" },
        ],
      },
      {
        text: "Q1 核心能力交付",
        markers: ["P1", "🔥"],
        children: [
          { text: "在线文档 / 表格 / PPT 全面对标" },
          { text: "智能白板与思维导图引擎升级" },
        ],
      },
      {
        text: "Q2 增长与生态",
        markers: ["P2"],
        children: [
          { text: "免费模板中心与导入兼容" },
          { text: "开放 API 与插件生态" },
        ],
      },
      {
        text: "上线验收指标",
        markers: ["🎯"],
        children: [
          { text: "首屏渲染 < 300ms" },
          { text: "零数据丢失与 100% 撤销一致" },
        ],
      },
    ],
  },
  "okr-tree": {
    text: "Q4 季度 OKR 目标拆解",
    children: [
      {
        text: "O1：打造行业标杆级在线办公套件",
        markers: ["P1"],
        children: [
          { text: "KR1：核心编辑功能免费覆盖率 ≥ 95%", markers: ["◕"] },
          { text: "KR2：全端自动化测试通过率 100%", markers: ["✅"] },
        ],
      },
      {
        text: "O2：显著提升团队协作与分享效率",
        markers: ["P2"],
        children: [
          { text: "KR1：支持大纲/导图/演示一键切换", markers: ["✅"] },
          { text: "KR2：多格式导出（PNG/SVG/PDF/MD/HTML）零报错", markers: ["◕"] },
        ],
      },
      {
        text: "O3：构建可持续演进的规范架构",
        markers: ["P3"],
        children: [
          { text: "KR1：Rust + WASM 单一事实引擎覆盖全部 Artifact", markers: ["✅"] },
        ],
      },
    ],
  },
  "meeting-notes": {
    text: "产品评审会议纪要",
    children: [
      { text: "会议概况", children: [{ text: "时间：每周二 14:00" }, { text: "参会：产品 / 研发 / 设计" }] },
      { text: "核心决议", markers: ["✅"], children: [{ text: "优先交付思维导图大纲模式与 Markdown 互转" }, { text: "统一全站 46px 顶栏与快捷键体系" }] },
      { text: "待办行动项", markers: ["🔥"], children: [{ text: "完成 Rust HTML 导出与浏览器端到端验收", markers: ["P1"] }, { text: "补充模板库并验证暗黑模式对比度", markers: ["P2"] }] },
    ],
  },
  "project-wbs": {
    text: "项目 WBS 交付分解",
    children: [
      { text: "1. 立项与调研", children: [{ text: "竞品功能矩阵" }, { text: "架构评审" }] },
      { text: "2. 交互与视觉", children: [{ text: "工具栏与格式面板" }, { text: "主题色板规范" }] },
      { text: "3. 核心研发", children: [{ text: "Rust 引擎与导出" }, { text: "前端画布与大纲" }] },
      { text: "4. 质量保障", children: [{ text: "单元与集成测试" }, { text: "真机浏览器全链路验收" }] },
    ],
  },
  "book-notes": {
    text: "《高效能人士的七个习惯》",
    children: [
      { text: "个人领域（独立）", children: [{ text: "积极主动：扩大影响圈" }, { text: "以终为始：明确使命宣言" }, { text: "要事第一：聚焦重要不紧急" }] },
      { text: "公众领域（互赖）", children: [{ text: "双赢思维" }, { text: "知彼解己：同理心倾听" }, { text: "统合综效：1+1>2" }] },
      { text: "持续更新", markers: ["⭐"], children: [{ text: "身体 / 智力 / 情感 / 精神四维磨锯" }] },
    ],
  },
  "swot-map": {
    text: "SWOT 战略分析",
    children: [
      { text: "S · 优势 (Strengths)", markers: ["👍"], children: [{ text: "自研 Rust + WASM 规范事务引擎" }, { text: "全套件统一数据契约与离线能力" }] },
      { text: "W · 劣势 (Weaknesses)", markers: ["⚠️"], children: [{ text: "第三方生态模板积累仍在起步期" }] },
      { text: "O · 机会 (Opportunities)", markers: ["🚀"], children: [{ text: "企业私有化部署与高安全本地办公需求增长" }] },
      { text: "T · 威胁 (Threats)", markers: ["🔥"], children: [{ text: "成熟云办公巨头的产品惯性与迁移成本" }] },
    ],
  },
  "fishbone-rca": {
    text: "线上响应延迟根因分析",
    children: [
      { text: "网络链路", children: [{ text: "跨区 RTT 抖动" }, { text: "长连接重连风暴" }] },
      { text: "计算瓶颈", children: [{ text: "全量重排未走增量投影" }, { text: "大文件同步序列化阻塞" }] },
      { text: "存储 IO", children: [{ text: "快照写入未批处理" }, { text: "冷数据缺少缓存" }] },
      { text: "发布流程", children: [{ text: "缺少压测门禁" }] },
    ],
  },
  "timeline-launch": {
    text: "V2.0 版本发布时间轴",
    children: [
      { text: "阶段一 · 架构定型", markers: ["✅"], children: [{ text: "完成 Schema 与 WASM 边界冻结" }] },
      { text: "阶段二 · 核心对齐", markers: ["✅"], children: [{ text: "文档 / 表格 / PPT / 白板 / 导图齐头并进" }] },
      { text: "阶段三 · 灰测打磨", markers: ["◔"], children: [{ text: "性能压测与边界用例修复" }] },
      { text: "阶段四 · 正式发布", markers: ["🚀"], children: [{ text: "开放文档站点与示例模板库" }] },
    ],
  },
};

function makeUid(prefix: string, seq: number): string {
  return `${prefix}-${Date.now().toString(36)}-${seq}-${Math.random().toString(36).slice(2, 6)}`;
}

function appendTreeCommands(
  seed: SeedNode,
  parentId: string | null,
  index: number,
  commands: MindmapCommandInput[],
  nextId: (prefix: string) => string,
): string {
  const nodeId = nextId("mm");
  commands.push({
    typeId: "mindmap.addNode",
    payload: {
      type: "addNode",
      nodeId,
      parentId,
      content: { text: seed.text, runs: [] },
      attrs: {},
      index,
    },
  });
  if ((seed.markers && seed.markers.length > 0) || seed.note) {
    commands.push({
      typeId: "mindmap.setNodeSupplement",
      payload: {
        type: "setNodeSupplement",
        nodeId,
        supplement: {
          note: seed.note ? { text: seed.note, runs: [] } : null,
          hyperlink: null,
          image: null,
          markers: seed.markers ?? [],
        },
      },
    });
  }
  (seed.children ?? []).forEach((child, childIdx) => {
    appendTreeCommands(child, nodeId, childIdx, commands, nextId);
  });
  return nodeId;
}

/** Build Tencent-style starter map for a brand-new blank Mindmap: 中心主题 + 3 分支主题. */
export function buildStarterMindmapCommands(
  existingRootId?: string | null,
): { commands: MindmapCommandInput[]; rootId: string } {
  let seq = 0;
  const nextId = (prefix: string) => makeUid(prefix, ++seq);
  const commands: MindmapCommandInput[] = [];
  if (existingRootId) {
    commands.push({ typeId: "mindmap.deleteNode", payload: { type: "deleteNode", nodeId: existingRootId } });
  }
  commands.push({
    typeId: "mindmap.setSettings",
    payload: {
      type: "setSettings",
      settings: {
        layout: "logicalRight",
        themeId: "ocean",
        connector: { shape: "curve", color: null, width: 2, dashed: false },
      },
    },
  });
  const rootId = appendTreeCommands(
    {
      text: "中心主题",
      children: [{ text: "分支主题 1" }, { text: "分支主题 2" }, { text: "分支主题 3" }],
    },
    null,
    0,
    commands,
    nextId,
  );
  return { commands, rootId };
}

/** Build canonical semantic commands to populate a Mindmap from any of the 8 free templates. */
export function buildMindmapTemplateCommands(
  templateId: MindmapTemplateDescriptor["id"],
  existingRootId?: string | null,
): { commands: MindmapCommandInput[]; rootId: string } {
  const descriptor = MINDMAP_TEMPLATES.find((t) => t.id === templateId) ?? MINDMAP_TEMPLATES[0]!;
  const seed = TEMPLATE_SEEDS[descriptor.id];
  let seq = 0;
  const nextId = (prefix: string) => makeUid(prefix, ++seq);
  const commands: MindmapCommandInput[] = [];
  if (existingRootId) {
    commands.push({ typeId: "mindmap.deleteNode", payload: { type: "deleteNode", nodeId: existingRootId } });
  }
  commands.push({
    typeId: "mindmap.setSettings",
    payload: {
      type: "setSettings",
      settings: {
        layout: descriptor.layout,
        themeId: descriptor.themeId,
        connector: { shape: "curve", color: null, width: 2, dashed: false },
      },
    },
  });
  const rootId = appendTreeCommands(seed, null, 0, commands, nextId);
  return { commands, rootId };
}

/**
 * Parse Markdown headings (`#`, `##`, `###`...) and indented bullet lists
 * (`-`, `*`, `+`, `1.`) into canonical `mindmap.addNode` commands.
 * Matches Tencent Docs' `Markdown转思维导图` capability.
 */
export function parseMarkdownToMindmapCommands(
  markdown: string,
  existingRootId?: string | null,
): { commands: MindmapCommandInput[]; rootId: string | null; nodeCount: number } {
  const rawLines = markdown
    .split(/\r?\n/)
    .map((line) => line.replace(/\t/g, "  "))
    .filter((line) => line.trim().length > 0 && !line.trim().startsWith("```"));

  if (rawLines.length === 0) {
    return { commands: [], rootId: null, nodeCount: 0 };
  }

  interface ParsedItem {
    level: number;
    text: string;
  }

  const parsed: ParsedItem[] = [];
  let lastHeadingLevel = 0;

  for (const line of rawLines) {
    const headingMatch = line.match(/^\s*(#{1,6})\s+(.+)$/);
    if (headingMatch) {
      const lvl = headingMatch[1]!.length;
      lastHeadingLevel = lvl;
      parsed.push({ level: lvl, text: headingMatch[2]!.trim() });
      continue;
    }
    const bulletMatch = line.match(/^(\s*)(?:[-*+]|\d+\.)\s+(.+)$/);
    if (bulletMatch) {
      const indentLevel = Math.floor(bulletMatch[1]!.length / 2);
      const base = lastHeadingLevel > 0 ? lastHeadingLevel + 1 : 2;
      parsed.push({ level: base + indentLevel, text: bulletMatch[2]!.trim() });
      continue;
    }
    const trimmed = line.trim();
    if (trimmed) {
      parsed.push({ level: parsed.length === 0 ? 1 : (lastHeadingLevel || 1) + 1, text: trimmed });
    }
  }

  if (parsed.length === 0) {
    return { commands: [], rootId: null, nodeCount: 0 };
  }

  let seq = 0;
  const nextId = (prefix: string) => makeUid(prefix, ++seq);
  const commands: MindmapCommandInput[] = [];
  if (existingRootId) {
    commands.push({ typeId: "mindmap.deleteNode", payload: { type: "deleteNode", nodeId: existingRootId } });
  }

  // Ensure a single root exists at the top.
  const minLevel = parsed[0]!.level;
  const rootItem = parsed[0]!;
  const rootId = nextId("md");
  commands.push({
    typeId: "mindmap.addNode",
    payload: {
      type: "addNode",
      nodeId: rootId,
      parentId: null,
      content: { text: rootItem.text, runs: [] },
      attrs: {},
      index: 0,
    },
  });

  const stack: Array<{ level: number; id: string }> = [{ level: minLevel, id: rootId }];
  const childCounts = new Map<string, number>();

  for (let i = 1; i < parsed.length; i += 1) {
    const item = parsed[i]!;
    const effectiveLevel = Math.max(minLevel + 1, item.level);
    while (stack.length > 1 && stack[stack.length - 1]!.level >= effectiveLevel) {
      stack.pop();
    }
    const parentId = stack[stack.length - 1]!.id;
    const idx = childCounts.get(parentId) ?? 0;
    childCounts.set(parentId, idx + 1);
    const nodeId = nextId("md");
    commands.push({
      typeId: "mindmap.addNode",
      payload: {
        type: "addNode",
        nodeId,
        parentId,
        content: { text: item.text, runs: [] },
        attrs: {},
        index: idx,
      },
    });
    stack.push({ level: effectiveLevel, id: nodeId });
  }

  return { commands, rootId, nodeCount: parsed.length };
}

/** Collect all image asset IDs referenced on a MindmapModel for full-fidelity duplication. */
export function collectMindmapAssetIds(model: MindmapModel): string[] {
  const seen = new Set<string>();
  for (const node of model.nodes) {
    const assetId = node.supplement.image?.assetId?.trim();
    if (assetId) seen.add(assetId);
  }
  return [...seen];
}

/** Build canonical semantic commands to clone an entire MindmapModel into a fresh mindmap artifact. */
export function buildDuplicateMindmapCommands(
  model: MindmapModel,
  assetIdMap: ReadonlyMap<string, string> = new Map(),
  idPrefix = `dup-${Date.now()}`,
): MindmapCommandInput[] {
  const commands: MindmapCommandInput[] = [
    {
      typeId: "mindmap.setSettings",
      payload: { type: "setSettings", settings: JSON.parse(JSON.stringify(model.settings)) },
    },
  ];

  if (!model.root || model.nodes.length === 0) return commands;

  // Topologically order nodes parent-before-child so every addNode validates cleanly.
  const byId = new Map<string, MindmapNode>(model.nodes.map((n) => [n.id, n]));
  const childrenMap = new Map<string, MindmapNode[]>();
  for (const node of model.nodes) {
    if (node.parentId) {
      const list = childrenMap.get(node.parentId) ?? [];
      list.push(node);
      childrenMap.set(node.parentId, list);
    }
  }

  const ordered: Array<{ node: MindmapNode; siblingIndex: number }> = [];
  const visit = (nodeId: string, siblingIndex: number) => {
    const node = byId.get(nodeId);
    if (!node) return;
    ordered.push({ node, siblingIndex });
    (childrenMap.get(nodeId) ?? []).forEach((child, idx) => visit(child.id, idx));
  };
  visit(model.root, 0);

  const idMap = new Map<string, string>();
  ordered.forEach(({ node }, idx) => {
    idMap.set(node.id, `${idPrefix}-n-${idx}`);
  });

  for (const { node, siblingIndex } of ordered) {
    const mappedId = idMap.get(node.id)!;
    const mappedParent = node.parentId ? idMap.get(node.parentId) ?? null : null;
    commands.push({
      typeId: "mindmap.addNode",
      payload: {
        type: "addNode",
        nodeId: mappedId,
        parentId: mappedParent,
        content: node.content ? JSON.parse(JSON.stringify(node.content)) : null,
        attrs: JSON.parse(JSON.stringify(node.attrs ?? {})),
        index: siblingIndex,
      },
    });
    commands.push({
      typeId: "mindmap.setNodeStyle",
      payload: { type: "setNodeStyle", nodeId: mappedId, style: JSON.parse(JSON.stringify(node.style)) },
    });
    const supp = JSON.parse(JSON.stringify(node.supplement)) as MindmapNode["supplement"];
    if (supp.image?.assetId && assetIdMap.has(supp.image.assetId)) {
      supp.image.assetId = assetIdMap.get(supp.image.assetId)!;
    }
    commands.push({
      typeId: "mindmap.setNodeSupplement",
      payload: { type: "setNodeSupplement", nodeId: mappedId, supplement: supp },
    });
    if (node.collapsed) {
      commands.push({
        typeId: "mindmap.setNodeCollapsed",
        payload: { type: "setNodeCollapsed", nodeId: mappedId, collapsed: true },
      });
    }
  }

  model.edges.forEach((edge, idx) => {
    const sourceId = idMap.get(edge.sourceId);
    const targetId = idMap.get(edge.targetId);
    if (!sourceId || !targetId) return;
    commands.push({
      typeId: "mindmap.addEdge",
      payload: {
        type: "addEdge",
        edge: { ...JSON.parse(JSON.stringify(edge)), id: `${idPrefix}-e-${idx}`, sourceId, targetId },
      },
    });
  });

  model.summaries.forEach((summary, idx) => {
    const startNodeId = idMap.get(summary.startNodeId);
    const endNodeId = idMap.get(summary.endNodeId);
    if (!startNodeId || !endNodeId) return;
    commands.push({
      typeId: "mindmap.addSummary",
      payload: {
        type: "addSummary",
        summary: { ...JSON.parse(JSON.stringify(summary)), id: `${idPrefix}-s-${idx}`, startNodeId, endNodeId },
      },
    });
  });

  model.boundaries.forEach((boundary, idx) => {
    const rootNodeId = idMap.get(boundary.rootNodeId);
    if (!rootNodeId) return;
    commands.push({
      typeId: "mindmap.addBoundary",
      payload: {
        type: "addBoundary",
        boundary: { ...JSON.parse(JSON.stringify(boundary)), id: `${idPrefix}-b-${idx}`, rootNodeId },
      },
    });
  });

  model.formulas.forEach((formula, idx) => {
    const nodeId = idMap.get(formula.nodeId);
    if (!nodeId) return;
    commands.push({
      typeId: "mindmap.addFormula",
      payload: {
        type: "addFormula",
        formula: { ...JSON.parse(JSON.stringify(formula)), id: `${idPrefix}-f-${idx}`, nodeId },
      },
    });
  });

  return commands;
}

/** Rasterize the server-exported Mindmap SVG into a crisp 2× HiDPI PNG download. */
async function withMapImage<T>(svgUrl: string, use: (image: HTMLImageElement) => Promise<T>): Promise<T> {
  const response = await authFetch(svgUrl);
  if (!response.ok) throw new Error("导图导出失败");
  const url = URL.createObjectURL(new Blob([await response.text()], { type: "image/svg+xml;charset=utf-8" }));
  try {
    const image = new Image();
    image.src = url;
    await image.decode();
    if (!image.naturalWidth || !image.naturalHeight) throw new Error("导图尺寸无效");
    return await use(image);
  } finally {
    URL.revokeObjectURL(url);
  }
}

export async function printMindmap(svgUrl: string, title: string) {
  await withMapImage(svgUrl, async (image) => {
    image.className = "mm-print-page";
    image.alt = title;
    document.body.append(image);
    try {
      window.print();
    } finally {
      image.remove();
    }
  });
}

export async function exportMindmapSvgToPng(svgUrl: string, fileName: string): Promise<boolean> {
  try {
    return await withMapImage(svgUrl, async (image) => {
      const { naturalWidth: width, naturalHeight: height } = image;
      const scale = Math.min(8000 / width, 6000 / height, Math.max(2, 1600 / Math.max(width, height)));
      const canvas = document.createElement("canvas");
      canvas.width = Math.max(1, Math.round(width * scale));
      canvas.height = Math.max(1, Math.round(height * scale));
      const ctx = canvas.getContext("2d");
      if (!ctx) return false;
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.drawImage(image, 0, 0, canvas.width, canvas.height);
      const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, "image/png"));
      if (!blob) return false;
      const link = document.createElement("a");
      link.href = URL.createObjectURL(blob);
      link.download = (fileName || "mindmap") + ".png";
      document.body.append(link);
      try {
        startFileDownload(link);
      } finally {
        link.remove();
        window.setTimeout(() => URL.revokeObjectURL(link.href), 2000);
      }
      return true;
    });
  } catch {
    return false;
  }
}
