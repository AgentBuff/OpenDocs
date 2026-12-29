import type { BlockPresentation, DocumentBlock, DocumentCommand } from "@open-office/schema/artifact";

export interface ContentTemplateDescriptor {
  id: "meeting-notes" | "daily-report" | "milestone" | "task-list" | "work-plan" | "resume";
  title: string;
  subtitle: string;
}

export const CONTENT_TEMPLATES: readonly ContentTemplateDescriptor[] = [
  { id: "meeting-notes", title: "会议纪要", subtitle: "议题、参会信息表与行动待办" },
  { id: "daily-report", title: "工作日报", subtitle: "今日完成、明日计划与风险提醒" },
  { id: "milestone", title: "项目里程碑", subtitle: "倒计时卡片与阶段进度表" },
  { id: "task-list", title: "任务清单", subtitle: "结构化待办事项分组" },
  { id: "work-plan", title: "工作计划", subtitle: "核心目标高亮块与排期表" },
  { id: "resume", title: "个人简历", subtitle: "基本信息、核心优势、工作经历与教育背景" },
];

const DEFAULT_PRESENTATION: BlockPresentation = {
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
};

function makePresentation(overrides: Partial<BlockPresentation> = {}): BlockPresentation {
  return { ...DEFAULT_PRESENTATION, ...overrides };
}

function makeRichText(text: string, bold = false) {
  if (!bold || !text) return { text, runs: [] };
  return {
    text,
    runs: [{
      start: 0,
      end: Array.from(text).length,
      style: {
        bold: true,
        italic: false,
        underline: false,
        strikethrough: false,
        fontFamily: null,
        fontSize: null,
        color: null,
        highlight: null,
        verticalAlign: null,
      },
    }],
  };
}

function makeTableBlock(
  id: string,
  nextId: (prefix: string) => string,
  rows: readonly (readonly string[])[],
): DocumentBlock {
  const columnCount = Math.max(1, ...rows.map((r) => r.length));
  const columns = Array.from({ length: columnCount }, () => ({ id: nextId("column"), width: null }));
  return {
    id,
    kind: { type: "table" },
    presentation: makePresentation(),
    content: null,
    children: [],
    data: {
      type: "table",
      data: {
        columns,
        rows: rows.map((cells, rowIdx) => ({
          id: nextId("row"),
          height: null,
          cells: columns.map((_, colIdx) => ({
            id: nextId("cell"),
            content: makeRichText(cells[colIdx] ?? "", rowIdx === 0),
          })),
        })),
        mergedRanges: [],
      },
    },
  };
}

function formatOffsetDate(daysAhead: number): string {
  const d = new Date(Date.now() + daysAhead * 86_400_000);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

export function buildContentTemplateCommands(
  templateId: ContentTemplateDescriptor["id"],
  parentId: string | null,
  startIndex: number,
  nextId: (prefix: string) => string = (prefix) => `${prefix}-${globalThis.crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(16).slice(2)}`}`,
): { commands: DocumentCommand[]; firstBlockId: string } {
  const blocks: DocumentBlock[] = [];
  const today = formatOffsetDate(0);

  const heading = (level: 2 | 3, text: string): DocumentBlock => ({
    id: nextId("block"),
    kind: { type: "heading", level },
    presentation: makePresentation(),
    content: makeRichText(text),
    children: [],
    data: { type: "none" },
  });

  const bullet = (text: string): DocumentBlock => ({
    id: nextId("block"),
    kind: { type: "paragraph" },
    presentation: makePresentation({ list: { kind: "bullet", level: 0 } }),
    content: makeRichText(text),
    children: [],
    data: { type: "none" },
  });

  const todo = (text: string, checked = false): DocumentBlock => ({
    id: nextId("block"),
    kind: { type: "todo" },
    presentation: makePresentation(),
    content: makeRichText(text),
    children: [],
    data: { type: "todo", data: { checked } },
  });

  const callout = (text: string): DocumentBlock => ({
    id: nextId("block"),
    kind: { type: "callout" },
    presentation: makePresentation(),
    content: makeRichText(text),
    children: [],
    data: { type: "none" },
  });

  switch (templateId) {
    case "meeting-notes":
      blocks.push(
        heading(2, `会议纪要 · ${today}`),
        makeTableBlock(nextId("block"), nextId, [
          ["会议主题", "项目周会 / 方案评审"],
          ["会议时间", today],
          ["参会人员", "@产品 @研发 @设计"],
          ["会议记录", "请填写记录人"],
        ]),
        heading(3, "一、核心结论与议题"),
        bullet("明确本阶段核心目标与验收标准"),
        bullet("对齐关键接口与依赖交付时间"),
        heading(3, "二、行动项（Action Items）"),
        todo("输出需求评审最终版文档（负责人：待定）"),
        todo("确认联调时间并同步测试计划（负责人：待定）"),
      );
      break;

    case "daily-report":
      blocks.push(
        heading(2, `工作日报 · ${today}`),
        heading(3, "今日完成"),
        todo("完成核心模块设计与开发", true),
        todo("跟进线上问题定位与验证", false),
        heading(3, "明日计划"),
        bullet("推进联调与自动化测试用例补充"),
        bullet("整理本周进度并同步团队"),
        callout("风险与需要协助：暂无阻塞风险，如有依赖变更请及时同步。"),
      );
      break;

    case "milestone":
      blocks.push(
        heading(2, "项目里程碑"),
        {
          id: nextId("block"),
          kind: { type: "extension", typeId: "oo.countdown" },
          presentation: makePresentation(),
          content: null,
          children: [],
          data: {
            type: "extension",
            data: {
              typeId: "oo.countdown",
              raw: { title: "距离正式发布里程碑", targetDate: formatOffsetDate(14) },
            },
          },
        },
        makeTableBlock(nextId("block"), nextId, [
          ["阶段", "关键产出", "负责人", "目标日期", "状态"],
          ["M1 需求冻结", "PRD 与交互原型定稿", "产品", formatOffsetDate(3), "进行中"],
          ["M2 研发提测", "核心功能联调完成", "研发", formatOffsetDate(10), "未开始"],
          ["M3 正式发布", "验收通过并灰度上线", "全员", formatOffsetDate(14), "未开始"],
        ]),
      );
      break;

    case "task-list":
      blocks.push(
        heading(2, "任务清单"),
        callout("勾选复选框可实时更新任务完成度，可在底部字数统计中查看进度。"),
        todo("【高优先级】确认核心需求范围与排期"),
        todo("【高优先级】完成关键路径自测与验收"),
        todo("【常规】补充文档说明与使用指南"),
      );
      break;

    case "work-plan":
      blocks.push(
        heading(2, "阶段工作计划"),
        callout("核心目标：聚焦高价值交付，按周追踪关键指标与里程碑达成率。"),
        makeTableBlock(nextId("block"), nextId, [
          ["周次", "重点事项", "预期成果", "验收人"],
          ["第 1 周", "方案设计与架构评审", "评审文档通过", "技术负责人"],
          ["第 2 周", "核心功能开发与单测", "测试覆盖达标", "模块负责人"],
          ["第 3 周", "集成联调与上线发布", "稳定上线运行", "项目负责人"],
        ]),
        heading(3, "关键风险与预案"),
        bullet("预留 15% 缓冲时间应对跨团队依赖"),
      );
      break;

    case "resume":
      blocks.push(
        heading(2, "个人简历 · 张明"),
        makeTableBlock(nextId("block"), nextId, [
          ["求职意向", "高级前端 / 全栈研发工程师", "期望城市", "深圳 / 上海"],
          ["联系电话", "138-0000-0000", "电子邮箱", "zhangming@example.com"],
          ["工作年限", "6 年研发经验", "学历背景", "计算机科学与技术 · 本科"],
        ]),
        heading(3, "核心优势"),
        callout("深耕文档协作与富文本架构设计，具备 Rust/WASM + React/TypeScript 全栈交付与高性能渲染调优经验。"),
        heading(3, "工作经历"),
        bullet("2023.03 - 至今 · 某科技公司 · 资深前端架构师：主导在线协同文档内核升级，首屏加载耗时降低 48%。"),
        bullet("2020.07 - 2023.02 · 某互联网公司 · 高级研发工程师：负责表格与演示文稿模块从 0 到 1 建设。"),
        heading(3, "项目成果与技能清单"),
        bullet("技术栈：TypeScript、React、Rust、WebAssembly、Canvas/SVG、Node.js。"),
        bullet("开源贡献：主导多个企业级组件库与自动化测试工具链建设。"),
      );
      break;
  }

  const commands: DocumentCommand[] = blocks.map((block, offset) => ({
    type: "insertBlock",
    block,
    parentId,
    index: startIndex + offset,
  }));

  return { commands, firstBlockId: blocks[0].id };
}
