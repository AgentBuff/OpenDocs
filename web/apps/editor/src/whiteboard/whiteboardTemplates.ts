import { startFileDownload } from "../interaction/fileDownload.js";
import { authFetch } from "../auth/index.js";
import type { SceneElement, WhiteboardModel } from "@open-office/schema/artifact";
import type { SemanticCommandInput } from "@open-office/sdk";

export type WhiteboardTemplateCategory = "all" | "diagram" | "research" | "brainstorm" | "planning";

export interface WhiteboardTemplateDescriptor {
  readonly id:
    | "flowchart"
    | "swot"
    | "kanban"
    | "brainstorm"
    | "user-journey"
    | "sequence"
    | "mindmap-branch"
    | "table-block";
  readonly title: string;
  readonly subtitle: string;
  readonly category: Exclude<WhiteboardTemplateCategory, "all">;
  readonly badge: string;
}

export const WHITEBOARD_TEMPLATES: readonly WhiteboardTemplateDescriptor[] = [
  { id: "flowchart", title: "业务流程图", subtitle: "开始 → 处理 → 条件判断 → 双分支 → 结束", category: "diagram", badge: "流程图" },
  { id: "swot", title: "SWOT 分析画布", subtitle: "优势 / 劣势 / 机会 / 威胁四象限战略评估", category: "research", badge: "调研分析" },
  { id: "kanban", title: "优先级看板 (Kanban)", subtitle: "待处理 / 进行中 / 已完成三列泳道与任务便签", category: "planning", badge: "产品规划" },
  { id: "brainstorm", title: "8 分钟头脑风暴", subtitle: "中心议题发散 + 多色创意便签集群", category: "brainstorm", badge: "头脑风暴" },
  { id: "user-journey", title: "用户旅程地图", subtitle: "认知 → 注册 → 激活 → 留存全链路触点与痛点", category: "research", badge: "用户研究" },
  { id: "sequence", title: "系统时序图", subtitle: "客户端 / 网关 / 引擎三方交互消息时序", category: "diagram", badge: "架构图" },
  { id: "mindmap-branch", title: "思维导图分支", subtitle: "4 个可编辑分支，按 Tab 继续添加子节点", category: "brainstorm", badge: "思维导图" },
  { id: "table-block", title: "结构化表格", subtitle: "可直接编辑单元格的 4×4 协作评审表", category: "planning", badge: "表格块" },
];

function uid(prefix: string, seq: number): string {
  return `${prefix}-${Date.now().toString(36)}-${seq}-${Math.random().toString(36).slice(2, 6)}`;
}

function makeEl(
  id: string,
  typeId: string,
  x: number,
  y: number,
  width: number,
  height: number,
  attrs: Record<string, unknown>,
): SceneElement {
  return {
    id,
    typeId,
    transform: { x, y, width, height, rotation: 0 },
    attrs,
    children: [],
  };
}

/**
 * Generate a clean, pre-laid-out batch of `whiteboard.addElement` commands
 * anchored at `(originX, originY)` in world coordinates.
 */
export function buildWhiteboardTemplateCommands(
  templateId: WhiteboardTemplateDescriptor["id"],
  startIndex: number,
  originX = 120,
  originY = 100,
): { commands: SemanticCommandInput[]; createdIds: string[] } {
  let seq = 0;
  const nextId = (tag: string) => uid(tag, ++seq);
  const elements: SceneElement[] = [];

  if (templateId === "flowchart") {
    const fId = nextId("frame");
    const n1 = nextId("n");
    const n2 = nextId("n");
    const n3 = nextId("n");
    const n4 = nextId("n");
    const n5 = nextId("n");
    elements.push(
      makeEl(fId, "whiteboard.frame", originX, originY, 920, 420, { title: "业务流程图", fill: "#ffffff", stroke: "#d0d7e6" }),
      makeEl(n1, "whiteboard.shape", originX + 40, originY + 150, 140, 72, { shape: "roundedRect", text: "提交需求", fill: "#e8f0ff", stroke: "#2458d3", strokeWidth: 2, fontSize: 15, bold: true }),
      makeEl(n2, "whiteboard.shape", originX + 240, originY + 140, 150, 92, { shape: "diamond", text: "评审通过?", fill: "#fff7e8", stroke: "#ff7d00", strokeWidth: 2, fontSize: 15, bold: true }),
      makeEl(n3, "whiteboard.shape", originX + 470, originY + 60, 160, 76, { shape: "rectangle", text: "进入研发排期", fill: "#e8ffea", stroke: "#00b42a", strokeWidth: 2, fontSize: 15 }),
      makeEl(n4, "whiteboard.shape", originX + 470, originY + 250, 160, 76, { shape: "rectangle", text: "退回补充方案", fill: "#ffece8", stroke: "#f53f3f", strokeWidth: 2, fontSize: 15 }),
      makeEl(n5, "whiteboard.shape", originX + 710, originY + 150, 150, 72, { shape: "roundedRect", text: "上线验收", fill: "#f5e8ff", stroke: "#722ed1", strokeWidth: 2, fontSize: 15, bold: true }),
      makeEl(nextId("c"), "whiteboard.connector", originX + 180, originY + 186, 60, 4, { fromElementId: n1, toElementId: n2, routing: "straight", stroke: "#4e5969", strokeWidth: 2, endArrow: "arrow", startArrow: "none" }),
      makeEl(nextId("c"), "whiteboard.connector", originX + 390, originY + 98, 80, 88, { fromElementId: n2, toElementId: n3, routing: "elbow", stroke: "#00b42a", strokeWidth: 2, endArrow: "arrow", startArrow: "none", label: "通过" }),
      makeEl(nextId("c"), "whiteboard.connector", originX + 390, originY + 186, 80, 100, { fromElementId: n2, toElementId: n4, routing: "elbow", stroke: "#f53f3f", strokeWidth: 2, endArrow: "arrow", startArrow: "none", label: "驳回" }),
      makeEl(nextId("c"), "whiteboard.connector", originX + 630, originY + 98, 80, 88, { fromElementId: n3, toElementId: n5, routing: "curved", stroke: "#2458d3", strokeWidth: 2, endArrow: "arrow", startArrow: "none" }),
    );
  } else if (templateId === "swot") {
    const fId = nextId("frame");
    elements.push(
      makeEl(fId, "whiteboard.frame", originX, originY, 860, 560, { title: "SWOT 战略分析", fill: "#ffffff", stroke: "#d0d7e6" }),
      makeEl(nextId("q"), "whiteboard.shape", originX + 24, originY + 24, 396, 246, { shape: "roundedRect", text: "S · 优势 (Strengths)", fill: "#e8ffea", stroke: "#00b42a", strokeWidth: 1.5, fontSize: 16, bold: true, align: "left", verticalAlign: "top" }),
      makeEl(nextId("q"), "whiteboard.shape", originX + 440, originY + 24, 396, 246, { shape: "roundedRect", text: "W · 劣势 (Weaknesses)", fill: "#ffece8", stroke: "#f53f3f", strokeWidth: 1.5, fontSize: 16, bold: true, align: "left", verticalAlign: "top" }),
      makeEl(nextId("q"), "whiteboard.shape", originX + 24, originY + 290, 396, 246, { shape: "roundedRect", text: "O · 机会 (Opportunities)", fill: "#e8f3ff", stroke: "#165dff", strokeWidth: 1.5, fontSize: 16, bold: true, align: "left", verticalAlign: "top" }),
      makeEl(nextId("q"), "whiteboard.shape", originX + 440, originY + 290, 396, 246, { shape: "roundedRect", text: "T · 威胁 (Threats)", fill: "#fff7e8", stroke: "#ff7d00", strokeWidth: 1.5, fontSize: 16, bold: true, align: "left", verticalAlign: "top" }),
      makeEl(nextId("s"), "whiteboard.sticky", originX + 48, originY + 78, 165, 138, { text: "核心自研 Rust + WASM 文档引擎，本地零延迟", fill: "#fff3a8", fontSize: 14 }),
      makeEl(nextId("s"), "whiteboard.sticky", originX + 232, originY + 78, 165, 138, { text: "多文档统一工作台，无缝切换协作", fill: "#d3f9d8", fontSize: 14 }),
      makeEl(nextId("s"), "whiteboard.sticky", originX + 464, originY + 78, 165, 138, { text: "第三方生态插件尚在建设初期", fill: "#ffd6e7", fontSize: 14 }),
      makeEl(nextId("s"), "whiteboard.sticky", originX + 48, originY + 344, 165, 138, { text: "企业私有化与本地安全办公需求快速增长", fill: "#d0ebff", fontSize: 14 }),
      makeEl(nextId("s"), "whiteboard.sticky", originX + 464, originY + 344, 165, 138, { text: "头部云文档生态迁移成本较高", fill: "#ffe8cc", fontSize: 14 }),
    );
  } else if (templateId === "kanban") {
    elements.push(
      makeEl(nextId("f"), "whiteboard.frame", originX, originY, 280, 480, { title: "待处理 · Backlog", fill: "#f8fafc", stroke: "#cbd5e1" }),
      makeEl(nextId("f"), "whiteboard.frame", originX + 308, originY, 280, 480, { title: "进行中 · In Progress", fill: "#f0f7ff", stroke: "#93c5fd" }),
      makeEl(nextId("f"), "whiteboard.frame", originX + 616, originY, 280, 480, { title: "已完成 · Done", fill: "#f0fdf4", stroke: "#86efac" }),
      makeEl(nextId("s"), "whiteboard.sticky", originX + 24, originY + 32, 232, 124, { text: "P0 · 完善多端协同权限与离线同步测试", fill: "#ffd6e7", fontSize: 14, bold: true }),
      makeEl(nextId("s"), "whiteboard.sticky", originX + 24, originY + 176, 232, 124, { text: "P1 · 补充 Mermaid 时序图导入示例", fill: "#fff3a8", fontSize: 14 }),
      makeEl(nextId("s"), "whiteboard.sticky", originX + 332, originY + 32, 232, 124, { text: "P0 · 智能白板全套画布工具与分区演示", fill: "#d0ebff", fontSize: 14, bold: true }),
      makeEl(nextId("s"), "whiteboard.sticky", originX + 640, originY + 32, 232, 124, { text: "✓ 文档 / 表格 / PPT 全面对标上线", fill: "#d3f9d8", fontSize: 14 }),
    );
  } else if (templateId === "brainstorm") {
    const center = nextId("center");
    const s1 = nextId("s");
    const s2 = nextId("s");
    const s3 = nextId("s");
    const s4 = nextId("s");
    elements.push(
      makeEl(nextId("f"), "whiteboard.frame", originX, originY, 860, 520, { title: "8 分钟头脑风暴", fill: "#ffffff", stroke: "#d0d7e6" }),
      makeEl(center, "whiteboard.shape", originX + 330, originY + 200, 200, 110, { shape: "ellipse", text: "核心增长议题\nQ4 产品突破点", fill: "#2458d3", stroke: "#1d39c4", color: "#ffffff", fontSize: 16, bold: true }),
      makeEl(s1, "whiteboard.sticky", originX + 56, originY + 52, 190, 130, { text: "创意 1：一键把白板分区转为演示 PPT", fill: "#fff3a8", fontSize: 14 }),
      makeEl(s2, "whiteboard.sticky", originX + 614, originY + 52, 190, 130, { text: "创意 2：内置行业免费模板库，降低空白页门槛", fill: "#d3f9d8", fontSize: 14 }),
      makeEl(s3, "whiteboard.sticky", originX + 56, originY + 336, 190, 130, { text: "创意 3：支持 Mermaid 文本秒变可编辑架构图", fill: "#d0ebff", fontSize: 14 }),
      makeEl(s4, "whiteboard.sticky", originX + 614, originY + 336, 190, 130, { text: "创意 4：多人实时贴纸投票与便签评论", fill: "#ffd6e7", fontSize: 14 }),
      makeEl(nextId("c"), "whiteboard.connector", originX + 246, originY + 117, 84, 138, { fromElementId: center, toElementId: s1, routing: "curved", stroke: "#94a3b8", strokeWidth: 2, endArrow: "arrow", startArrow: "none" }),
      makeEl(nextId("c"), "whiteboard.connector", originX + 530, originY + 117, 84, 138, { fromElementId: center, toElementId: s2, routing: "curved", stroke: "#94a3b8", strokeWidth: 2, endArrow: "arrow", startArrow: "none" }),
      makeEl(nextId("c"), "whiteboard.connector", originX + 246, originY + 255, 84, 146, { fromElementId: center, toElementId: s3, routing: "curved", stroke: "#94a3b8", strokeWidth: 2, endArrow: "arrow", startArrow: "none" }),
      makeEl(nextId("c"), "whiteboard.connector", originX + 530, originY + 255, 84, 146, { fromElementId: center, toElementId: s4, routing: "curved", stroke: "#94a3b8", strokeWidth: 2, endArrow: "arrow", startArrow: "none" }),
    );
  } else if (templateId === "user-journey") {
    const stages = [
      { title: "1. 发现与认知", color: "#e8f0ff", stroke: "#2458d3", sticky: "通过模板推荐了解产品，期待 30 秒上手" },
      { title: "2. 首次创建", color: "#e8ffea", stroke: "#00b42a", sticky: "打开空白白板或免费模板，快速拖放图形" },
      { title: "3. 团队协作", color: "#fff7e8", stroke: "#ff7d00", sticky: "分享链接邀请同事添加便签与评论反馈" },
      { title: "4. 沉淀与分享", color: "#f5e8ff", stroke: "#722ed1", sticky: "一键导出高清 PNG/SVG 或开启分区演示" },
    ];
    elements.push(makeEl(nextId("f"), "whiteboard.frame", originX, originY, 960, 440, { title: "用户旅程地图", fill: "#ffffff", stroke: "#d0d7e6" }));
    const stageIds: string[] = [];
    stages.forEach((st, idx) => {
      const id = nextId("st");
      stageIds.push(id);
      const sx = originX + 28 + idx * 230;
      elements.push(
        makeEl(id, "whiteboard.shape", sx, originY + 42, 206, 72, { shape: "roundedRect", text: st.title, fill: st.color, stroke: st.stroke, strokeWidth: 2, fontSize: 15, bold: true }),
        makeEl(nextId("s"), "whiteboard.sticky", sx + 8, originY + 150, 190, 150, { text: st.sticky, fill: idx % 2 === 0 ? "#fff3a8" : "#d0ebff", fontSize: 14 }),
      );
      if (idx > 0) {
        elements.push(makeEl(nextId("c"), "whiteboard.connector", sx - 24, originY + 78, 24, 2, { fromElementId: stageIds[idx - 1], toElementId: id, routing: "straight", stroke: "#64748b", strokeWidth: 2, endArrow: "arrow", startArrow: "none" }));
      }
    });
  } else if (templateId === "sequence") {
    const a1 = nextId("a");
    const a2 = nextId("a");
    const a3 = nextId("a");
    elements.push(
      makeEl(nextId("f"), "whiteboard.frame", originX, originY, 820, 460, { title: "系统交互时序图", fill: "#ffffff", stroke: "#d0d7e6" }),
      makeEl(a1, "whiteboard.shape", originX + 60, originY + 36, 150, 56, { shape: "roundedRect", text: "浏览器编辑器", fill: "#e8f0ff", stroke: "#2458d3", strokeWidth: 2, fontSize: 14, bold: true }),
      makeEl(a2, "whiteboard.shape", originX + 335, originY + 36, 150, 56, { shape: "roundedRect", text: "API 事务网关", fill: "#e8ffea", stroke: "#00b42a", strokeWidth: 2, fontSize: 14, bold: true }),
      makeEl(a3, "whiteboard.shape", originX + 610, originY + 36, 150, 56, { shape: "cylinder", text: "Snapshot 存储", fill: "#f5e8ff", stroke: "#722ed1", strokeWidth: 2, fontSize: 14, bold: true }),
      makeEl(nextId("l"), "whiteboard.connector", originX + 135, originY + 92, 2, 320, { x1: originX + 135, y1: originY + 92, x2: originX + 135, y2: originY + 412, routing: "straight", stroke: "#cbd5e1", strokeWidth: 2, strokeStyle: "dashed", endArrow: "none", startArrow: "none" }),
      makeEl(nextId("l"), "whiteboard.connector", originX + 410, originY + 92, 2, 320, { x1: originX + 410, y1: originY + 92, x2: originX + 410, y2: originY + 412, routing: "straight", stroke: "#cbd5e1", strokeWidth: 2, strokeStyle: "dashed", endArrow: "none", startArrow: "none" }),
      makeEl(nextId("l"), "whiteboard.connector", originX + 685, originY + 92, 2, 320, { x1: originX + 685, y1: originY + 92, x2: originX + 685, y2: originY + 412, routing: "straight", stroke: "#cbd5e1", strokeWidth: 2, strokeStyle: "dashed", endArrow: "none", startArrow: "none" }),
      makeEl(nextId("m"), "whiteboard.connector", originX + 135, originY + 150, 275, 4, { x1: originX + 135, y1: originY + 150, x2: originX + 410, y2: originY + 150, routing: "straight", stroke: "#2458d3", strokeWidth: 2, endArrow: "arrow", startArrow: "none", label: "提交语义命令" }),
      makeEl(nextId("m"), "whiteboard.connector", originX + 410, originY + 230, 275, 4, { x1: originX + 410, y1: originY + 230, x2: originX + 685, y2: originY + 230, routing: "straight", stroke: "#00b42a", strokeWidth: 2, endArrow: "arrow", startArrow: "none", label: "写入不可变快照" }),
      makeEl(nextId("m"), "whiteboard.connector", originX + 135, originY + 320, 275, 4, { x1: originX + 410, y1: originY + 320, x2: originX + 135, y2: originY + 320, routing: "straight", stroke: "#722ed1", strokeWidth: 2, strokeStyle: "dashed", endArrow: "arrow", startArrow: "none", label: "返回 revision+1" }),
    );
  } else if (templateId === "mindmap-branch") {
    const branches = ["用户需求", "功能规划", "视觉设计", "发布验收"].map((text, i) =>
      makeEl(nextId("mmb"), "whiteboard.topic", originX + 330, originY + 52 + i * 96, 172, 48, { text }));
    const root = makeEl(nextId("mm"), "whiteboard.topic", originX + 60, originY + 192, 176, 56, { text: "年度产品规划" });
    elements.push(
      { ...root, children: branches.map(el => el.id) },
      ...branches,
      makeEl(nextId("f"), "whiteboard.frame", originX, originY, 760, 440, { title: "思维导图", fill: "#ffffff", stroke: "#d0d7e6" }),
    );
  } else {
    elements.push(
      makeEl(nextId("tbl"), "whiteboard.table", originX, originY, 640, 240, {
        headerFill: "#eef3ff",
        cells: [
          ["模块", "负责人", "优先级", "当前状态"],
          ["智能白板画布", "前端架构组", "P0", "已完成"],
          ["矢量导出引擎", "Rust 内核组", "P0", "已上线"],
          ["模板与 Mermaid", "体验设计组", "P1", "进行中"],
        ],
      }),
    );
  }

  return {
    commands: elements.map((element, idx) => ({
      typeId: "whiteboard.addElement",
      payload: { type: "addElement", element, index: startIndex + idx },
    })),
    createdIds: elements.map((e) => e.id),
  };
}

/**
 * Parse basic Mermaid flowchart / graph syntax (`A[Label] --> B{Decision}`,
 * `A -->|Yes| C((Done))`) into canonical whiteboard elements + connectors.
 */
export function parseMermaidToWhiteboardCommands(
  source: string,
  startIndex: number,
  originX = 120,
  originY = 100,
): { commands: SemanticCommandInput[]; nodeCount: number; edgeCount: number } {
  const nodes = new Map<string, { label: string; shape: string }>();
  const edges: Array<{ from: string; to: string; label: string; arrow: boolean }> = [];
  const shapes = [
    ["((", "))", "ellipse"], ["([", "])", "roundedRect"], ["(", ")", "roundedRect"],
    ["[", "]", "rectangle"], ["{", "}", "diamond"],
  ] as const;
  let direction = "TD";
  let header = false;
  for (const [lineNumber, line] of source.split(/\r?\n/).entries()) {
    let rest = line.trim();
    function invalid(reason: string): never {
      throw new Error("第 " + (lineNumber + 1) + " 行，" + reason);
    }
    function consume(length: number) { rest = rest.slice(length).trimStart(); }
    function node() {
      const key = /^[\p{L}\p{N}_]+(?:-[\p{L}\p{N}_]+)*/u.exec(rest)?.[0];
      if (!key) return invalid("缺少节点或节点标识无效");
      consume(key.length);
      const shape = shapes.find(([open]) => rest.startsWith(open));
      if (!shape) {
        if (!nodes.has(key)) nodes.set(key, { label: key, shape: "rectangle" });
        return key;
      }
      const [open, close, kind] = shape;
      consume(open.length);
      const quoted = rest.startsWith('"');
      const delimiter = quoted ? '"' + close : close;
      const end = rest.indexOf(delimiter, quoted ? 1 : 0);
      if (end < 0) return invalid("节点 " + key + " 的括号或引号不匹配");
      const label = rest.slice(quoted ? 1 : 0, end).trim();
      if (!label || (!quoted && /[[\]{}()]/.test(label))) return invalid("请检查节点文字，含括号的文字请使用双引号");
      nodes.set(key, { label, shape: kind });
      consume(end + delimiter.length);
      return key;
    }
    while (rest && !rest.startsWith("%%")) {
      const declaration = /^(?:graph|flowchart)\s+(LR|RL|TD|TB|BT)\b/i.exec(rest);
      if (declaration) {
        if (header || nodes.size) invalid("只支持一张流程图，请将方向声明放在开头");
        header = true;
        direction = declaration[1]!.toUpperCase();
        consume(declaration[0].length);
      } else {
        let from = node();
        while (rest && !rest.startsWith(";") && !rest.startsWith("%%")) {
          const arrow = /^(-->|---|==>|-\.->|\.-+->)/.exec(rest)?.[0];
          if (!arrow) return invalid("无法识别连线或语句，请使用 A --> B 或 A -->|标签| B");
          consume(arrow.length);
          let label = "";
          if (rest.startsWith("|")) {
            const end = rest.indexOf("|", 1);
            if (end < 1) invalid("连线标签缺少结束符 |");
            label = rest.slice(1, end).trim();
            consume(end + 1);
          }
          const to = node();
          edges.push({ from, to, label, arrow: arrow !== "---" });
          from = to;
        }
      }
      if (rest.startsWith(";")) consume(1);
      else if (rest && !rest.startsWith("%%")) invalid("请用分号或换行分隔语句");
    }
  }
  const isHorizontal = direction === "LR" || direction === "RL";
  const reverse = direction === "RL" || direction === "BT";
  if (!nodes.size) throw new Error("请添加流程图节点，例如 A[开始] --> B[结束]");

  // Traverse each component once, including cycles disconnected from all roots.
  const outgoing = new Map<string, string[]>();
  const incoming = new Set<string>();
  for (const { from, to } of edges) {
    const list = outgoing.get(from) ?? [];
    list.push(to);
    outgoing.set(from, list);
    incoming.add(to);
  }
  const level = new Map<string, number>();
  const visit = (queue: string[]) => {
    for (const key of queue) level.set(key, 0);
    for (let i = 0; i < queue.length; i++) {
      const key = queue[i]!;
      for (const next of outgoing.get(key) ?? []) {
        if (level.has(next)) continue;
        level.set(next, level.get(key)! + 1);
        queue.push(next);
      }
    }
  };
  visit([...nodes.keys()].filter(key => !incoming.has(key)));
  for (const key of nodes.keys()) if (!level.has(key)) visit([key]);

  const layers = new Map<number, string[]>();
  for (const [key, lvl] of level.entries()) {
    const arr = layers.get(lvl) ?? [];
    arr.push(key);
    layers.set(lvl, arr);
  }

  let seq = 0;
  const keyToId = new Map<string, string>();
  const elements: SceneElement[] = [];
  const palette = [
    { fill: "#e8f0ff", stroke: "#2458d3" },
    { fill: "#e8ffea", stroke: "#00b42a" },
    { fill: "#fff7e8", stroke: "#ff7d00" },
    { fill: "#f5e8ff", stroke: "#722ed1" },
  ];

  const sortedLayers = [...layers.entries()].sort((a, b) => a[0] - b[0]);
  sortedLayers.forEach(([lvl, keys]) => {
    const colors = palette[lvl % palette.length]!;
    keys.forEach((key, laneIdx) => {
      const info = nodes.get(key)!;
      const id = uid("mmd", ++seq);
      keyToId.set(key, id);
      const depth = reverse ? sortedLayers.length - 1 - lvl : lvl;
      const x = isHorizontal ? originX + depth * 250 : originX + laneIdx * 230;
      const y = isHorizontal ? originY + laneIdx * 140 : originY + depth * 150;
      const w = info.shape === "ellipse" ? 130 : 176;
      const h = info.shape === "diamond" ? 96 : info.shape === "ellipse" ? 90 : 72;
      elements.push(
        makeEl(id, "whiteboard.shape", x, y, w, h, {
          shape: info.shape,
          text: info.label,
          fill: colors.fill,
          stroke: colors.stroke,
          strokeWidth: 2,
          fontSize: 15,
          bold: lvl === 0,
        }),
      );
    });
  });

  edges.forEach((edge) => {
    const fromId = keyToId.get(edge.from);
    const toId = keyToId.get(edge.to);
    if (!fromId || !toId) return;
    elements.push(
      makeEl(uid("mmdc", ++seq), "whiteboard.connector", originX, originY, 100, 40, {
        fromElementId: fromId,
        toElementId: toId,
        routing: "curved",
        stroke: "#4e5969",
        strokeWidth: 2,
        endArrow: edge.arrow ? "arrow" : "none",
        startArrow: "none",
        ...(edge.label ? { label: edge.label } : {}),
      }),
    );
  });

  return {
    commands: elements.map((element, idx) => ({
      typeId: "whiteboard.addElement",
      payload: { type: "addElement", element, index: startIndex + idx },
    })),
    nodeCount: nodes.size,
    edgeCount: edges.length,
  };
}

/** Rasterize the server-exported SVG into a high-DPI PNG download in the browser. */
export async function exportWhiteboardSvgToPng(svgUrl: string, fileName: string, frame?: SceneElement["transform"]): Promise<boolean> {
  let url: string | undefined;
  try {
    const response = await authFetch(svgUrl, { cache: "no-store" });
    if (!response.ok) return false;
    let source = await response.text();
    if (frame) {
      // Render the chosen world-space viewport at its native size. Clipping the
      // vector source before rasterization also handles very large boards.
      const { x, y, width, height } = frame;
      if (width <= 0 || height <= 0 || frame.rotation) return false;
      const root = new DOMParser().parseFromString(source, "image/svg+xml").documentElement;
      if (root.localName !== "svg") return false;
      const scale = Math.min(1, 7200 / width, 5200 / height);
      root.setAttribute("viewBox", [x, y, width, height].join(" "));
      root.setAttribute("width", String(Math.max(1, Math.round(width * scale))));
      root.setAttribute("height", String(Math.max(1, Math.round(height * scale))));
      source = new XMLSerializer().serializeToString(root);
    }
    url = URL.createObjectURL(new Blob([source], { type: "image/svg+xml;charset=utf-8" }));
    const img = new Image();
    img.src = url;
    await img.decode();
    const w = img.naturalWidth || 1200, h = img.naturalHeight || 760;
    const scale = frame ? 1 : Math.min(3600 / w, 2600 / h, Math.max(1, 800 / w, 500 / h));
    const canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(w * scale)) * (frame ? 1 : 2);
    canvas.height = Math.max(1, Math.round(h * scale)) * (frame ? 1 : 2);
    const ctx = canvas.getContext("2d");
    if (!ctx) return false;
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
    const png = await new Promise<Blob | null>(resolve => canvas.toBlob(resolve, "image/png"));
    if (!png) return false;
    const a = document.createElement("a");
    a.href = URL.createObjectURL(png);
    a.download = (fileName || "whiteboard").replace(/[/\\:*?"<>|]/g, "_") + ".png";
    startFileDownload(a);
    window.setTimeout(() => URL.revokeObjectURL(a.href), 30000);
    return true;
  } catch {
    return false;
  } finally {
    if (url) URL.revokeObjectURL(url);
  }
}

export function isWhiteboardEmpty(model: WhiteboardModel | null): boolean {
  return !model || model.elements.length === 0;
}
