import { startFileDownload } from "../interaction/fileDownload.js";
import { sourceWindow } from "./imageCrop.js";
import { authFetch } from "../auth/index.js";
import type {
  ColorRef,
  PresentationV5ChartSpec,
  PresentationV5Node,
  PresentationV5RichText,
  PresentationV5Slide,
  PresentationV5SlideTransition,
  PresentationV5Transform,
} from "@open-office/schema";
import type { PresentationSlideProjection } from "@open-office/schema/api";
import type { SemanticCommandInput } from "@open-office/sdk";
import { api } from "../api.js";
import { createElement } from "react";
import { flushSync } from "react-dom";
import { createRoot } from "react-dom/client";
import { presentationLinkInfo } from "./presentationLinkInfo.js";
import { PresentationChartSvg } from "./PresentationChartSvg.js";
import {
  createSlideCommand,
  createTableNode,
  deckThemeCommand,
  insertNodeCommand,
  slideBackgroundCommand,
  slideNotesCommand,
  slideTransitionCommand,
} from "./commands.js";
import { patchPresentationTextRange, preservePresentationText, withPresentationFont } from "./PresentationRichText.js";
import { colorCss, endpointPoint, paintColor, presentationPaintOrder, slideBackgroundCss } from "./presentationGeometry.js";

/* ======================== Color & RichText Helpers ======================== */

export function hexToColorRef(hex: string): ColorRef {
  const clean = hex.trim().replace(/^#/, "");
  const full = clean.length === 3 ? clean.split("").map((c) => c + c).join("") : clean;
  const r = parseInt(full.slice(0, 2), 16);
  const g = parseInt(full.slice(2, 4), 16);
  const b = parseInt(full.slice(4, 6), 16);
  return {
    type: "rgba",
    value: {
      r: Number.isFinite(r) ? r : 36,
      g: Number.isFinite(g) ? g : 88,
      b: Number.isFinite(b) ? b : 211,
      a: 255,
    },
  };
}

export function styledRichText(
  text: string,
  options: {
    fontSize?: number;
    bold?: boolean;
    italic?: boolean;
    color?: string;
    fontFamily?: string | null;
    alignment?: "left" | "center" | "right" | "justify";
    list?: "bullet" | "ordered" | null;
  } = {},
): PresentationV5RichText {
  const chars = [...text];
  const len = chars.length;
  const paragraphs: PresentationV5RichText["paragraphs"] = [];
  let start = 0;
  for (let i = 0; i < len; i += 1) {
    if (chars[i] === "\n") {
      paragraphs.push({
        start,
        end: i + 1,
        alignment: options.alignment ?? "left",
        list: options.list === "bullet" ? { type: "bullet" } : options.list === "ordered" ? { type: "ordered", startAt: 1 } : null,
        indentLevel: 0,
      });
      start = i + 1;
    }
  }
  if (start < len) {
    paragraphs.push({
      start,
      end: len,
      alignment: options.alignment ?? "left",
      list: options.list === "bullet" ? { type: "bullet" } : options.list === "ordered" ? { type: "ordered", startAt: 1 } : null,
      indentLevel: 0,
    });
  }
  return {
    text,
    runs: len > 0
      ? [{
          start: 0,
          end: len,
          style: {
            bold: options.bold ?? false,
            italic: options.italic ?? false,
            underline: false,
            strikethrough: false,
            fontFamily: options.fontFamily ?? null,
            fontSize: options.fontSize ?? 18,
            color: options.color ? hexToColorRef(options.color) : null,
          },
        }]
      : [],
    paragraphs,
  };
}

function makeTextNode(
  id: string,
  orderKey: string,
  name: string,
  transform: PresentationV5Transform,
  body: PresentationV5RichText,
  verticalAlign: "top" | "middle" | "bottom" = "middle",
): PresentationV5Node {
  return {
    id,
    parentId: null,
    orderKey,
    name,
    altText: null,
    layoutPlaceholderId: null,
    transform,
    visible: true,
    locked: false,
    opacity: 1,
    kind: {
      type: "text",
      data: {
        frame: {
          body,
          verticalAlign,
          padding: { top: 64_000, right: 80_000, bottom: 64_000, left: 80_000 },
          autoFit: "shrinkText",
        },
      },
    },
  };
}

function makeRectNode(
  id: string,
  orderKey: string,
  name: string,
  transform: PresentationV5Transform,
  fillHex: string,
  strokeHex?: string,
): PresentationV5Node {
  return {
    id,
    parentId: null,
    orderKey,
    name,
    altText: null,
    layoutPlaceholderId: null,
    transform,
    visible: true,
    locked: false,
    opacity: 1,
    kind: {
      type: "shape",
      data: {
        geometry: "rectangle",
        style: {
          fill: { type: "solid", value: hexToColorRef(fillHex) },
          stroke: strokeHex ? { color: hexToColorRef(strokeHex), width: 1 } : null,
        },
      },
    },
  };
}

function makeChartNode(
  id: string,
  orderKey: string,
  name: string,
  transform: PresentationV5Transform,
  spec: PresentationV5ChartSpec,
): PresentationV5Node {
  return {
    id,
    parentId: null,
    orderKey,
    name,
    altText: null,
    layoutPlaceholderId: null,
    transform,
    visible: true,
    locked: false,
    opacity: 1,
    kind: { type: "chart", data: { spec } },
  };
}

function uid(prefix: string, seq: number): string {
  const rand = globalThis.crypto?.randomUUID?.().slice(0, 8) ?? `${Date.now().toString(36)}-${seq}`;
  return `${prefix}-${rand}-${seq}`;
}

/* ======================== Free Themes & Color Palettes ======================== */

export interface PresentationThemePreset {
  readonly id: string;
  readonly name: string;
  readonly previewGradient: string;
  readonly background: string;
  readonly surface: string;
  readonly accent: string;
  readonly accent2: string;
  readonly titleColor: string;
  readonly bodyColor: string;
  readonly mutedColor: string;
  readonly palette: readonly string[];
}

export const PRESENTATION_THEMES: readonly PresentationThemePreset[] = [
  {
    id: "business-blue",
    name: "商务深蓝",
    previewGradient: "linear-gradient(135deg,#1d4ed8,#3b82f6)",
    background: "#f8fafc",
    surface: "#eef2ff",
    accent: "#2458d3",
    accent2: "#17a88b",
    titleColor: "#0f172a",
    bodyColor: "#334155",
    mutedColor: "#64748b",
    palette: ["#2458d3", "#17a88b", "#3b82f6", "#f59f00", "#ef4444", "#8b5cf6"],
  },
  {
    id: "vibrant-coral",
    name: "活力暖橙",
    previewGradient: "linear-gradient(135deg,#ea580c,#fb923c)",
    background: "#fffaf5",
    surface: "#fff1e6",
    accent: "#e8590c",
    accent2: "#f59f00",
    titleColor: "#291810",
    bodyColor: "#5c3d2e",
    mutedColor: "#8c624d",
    palette: ["#e8590c", "#f59f00", "#e64980", "#228be6", "#12b886", "#7950f2"],
  },
  {
    id: "fresh-emerald",
    name: "自然翠绿",
    previewGradient: "linear-gradient(135deg,#0f766e,#34d399)",
    background: "#f4fbf8",
    surface: "#e6f7f0",
    accent: "#0f8b6d",
    accent2: "#2f9e44",
    titleColor: "#0b2e26",
    bodyColor: "#284b42",
    mutedColor: "#547a70",
    palette: ["#0f8b6d", "#2f9e44", "#15aabf", "#fab005", "#4c6ef5", "#e64980"],
  },
  {
    id: "midnight-slate",
    name: "极客深蓝",
    previewGradient: "linear-gradient(135deg,#0f172a,#4f46e5)",
    background: "#111827",
    surface: "#1e293b",
    accent: "#6366f1",
    accent2: "#22d3ee",
    titleColor: "#f8fafc",
    bodyColor: "#cbd5e1",
    mutedColor: "#94a3b8",
    palette: ["#6366f1", "#22d3ee", "#34d399", "#fbbf24", "#f472b6", "#a78bfa"],
  },
  {
    id: "editorial-violet",
    name: "雅致紫韵",
    previewGradient: "linear-gradient(135deg,#6d28d9,#a855f7)",
    background: "#faf8ff",
    surface: "#f1ebff",
    accent: "#6d28d9",
    accent2: "#db2777",
    titleColor: "#1e1033",
    bodyColor: "#43345c",
    mutedColor: "#75658f",
    palette: ["#6d28d9", "#db2777", "#3b82f6", "#14b8a6", "#f59e0b", "#64748b"],
  },
  {
    id: "minimal-graphite",
    name: "极简石墨",
    previewGradient: "linear-gradient(135deg,#1e293b,#64748b)",
    background: "#ffffff",
    surface: "#f1f5f9",
    accent: "#1e293b",
    accent2: "#4f5ee8",
    titleColor: "#0f172a",
    bodyColor: "#334155",
    mutedColor: "#64748b",
    palette: ["#1e293b", "#4f5ee8", "#475569", "#0ca678", "#d97706", "#e11d48"],
  },
];

/* ======================== Single-Slide Layout Templates ======================== */

export type SlideLayoutTemplateId = "cover" | "agenda" | "title-body" | "two-column" | "chart-data" | "closing";

export interface SlideLayoutTemplateDescriptor {
  readonly id: SlideLayoutTemplateId;
  readonly label: string;
  readonly description: string;
}

export const SLIDE_LAYOUT_TEMPLATES: readonly SlideLayoutTemplateDescriptor[] = [
  { id: "cover", label: "封面页", description: "大标题、副标题与底部装饰条" },
  { id: "agenda", label: "目录页", description: "4 项结构化议程卡片" },
  { id: "title-body", label: "标题与正文", description: "标准页眉与项目符号要点" },
  { id: "two-column", label: "双栏对比", description: "左右卡片对比分析" },
  { id: "chart-data", label: "数据图表页", description: "左侧关键结论 + 右侧可视化图表" },
  { id: "closing", label: "致谢结束页", description: "居中致谢主标题与联系方式" },
];

export function buildLayoutSlideCommands(
  slideId: string,
  slideName: string,
  slideIndex: number,
  layoutId: SlideLayoutTemplateId,
  theme: PresentationThemePreset,
  pageSpec: { width: number; height: number },
  customCopy?: { title?: string; subtitle?: string; points?: string[]; leftTitle?: string; leftBody?: string; rightTitle?: string; rightBody?: string; notes?: string },
): SemanticCommandInput[] {
  const W = pageSpec.width;
  const H = pageSpec.height;
  const cmds: SemanticCommandInput[] = [
    createSlideCommand(slideId, `tpl-${Date.now()}-${slideIndex}`, slideIndex, slideName),
    slideBackgroundCommand(slideId, { type: "solid", value: hexToColorRef(theme.background) }),
  ];

  const nodes: PresentationV5Node[] = [];
  let seq = 1;
  const push = (node: PresentationV5Node) => nodes.push(node);

  if (layoutId === "cover") {
    push(makeRectNode(uid("bar", seq++), `a${seq}`, "顶部装饰条", { x: 0, y: 0, width: W, height: H * 0.045, rotation: 0 }, theme.accent));
    push(makeRectNode(uid("accent", seq++), `a${seq}`, "左侧竖条", { x: W * 0.08, y: H * 0.28, width: W * 0.012, height: H * 0.34, rotation: 0 }, theme.accent2));
    push(makeTextNode(
      uid("title", seq++),
      `a${seq}`,
      "主标题",
      { x: W * 0.115, y: H * 0.25, width: W * 0.78, height: H * 0.24, rotation: 0 },
      styledRichText(customCopy?.title ?? "2026 年度项目汇报与规划", { fontSize: 40, bold: true, color: theme.titleColor }),
    ));
    push(makeTextNode(
      uid("sub", seq++),
      `a${seq}`,
      "副标题",
      { x: W * 0.115, y: H * 0.49, width: W * 0.72, height: H * 0.14, rotation: 0 },
      styledRichText(customCopy?.subtitle ?? "数据驱动增长 · 协同提效方案 · 汇报人 / 日期", { fontSize: 18, color: theme.mutedColor }),
    ));
  } else if (layoutId === "agenda") {
    push(makeTextNode(
      uid("head", seq++),
      `a${seq}`,
      "页面标题",
      { x: W * 0.06, y: H * 0.07, width: W * 0.88, height: H * 0.12, rotation: 0 },
      styledRichText(customCopy?.title ?? "目录 · CONTENTS", { fontSize: 28, bold: true, color: theme.titleColor }),
    ));
    const items = customCopy?.points ?? ["01  核心业务进展与达成", "02  关键指标数据分析", "03  重点方案对比评估", "04  下阶段行动计划"];
    items.slice(0, 4).forEach((item, idx) => {
      const col = idx % 2;
      const row = Math.floor(idx / 2);
      const cx = W * (0.06 + col * 0.46);
      const cy = H * (0.25 + row * 0.33);
      push(makeRectNode(uid("card", seq++), `a${seq}`, `目录卡片 ${idx + 1}`, { x: cx, y: cy, width: W * 0.42, height: H * 0.26, rotation: 0 }, theme.surface, theme.accent));
      push(makeTextNode(
        uid("item", seq++),
        `a${seq}`,
        `目录项 ${idx + 1}`,
        { x: cx + W * 0.025, y: cy + H * 0.03, width: W * 0.37, height: H * 0.2, rotation: 0 },
        styledRichText(item, { fontSize: 19, bold: true, color: theme.titleColor }),
      ));
    });
  } else if (layoutId === "title-body") {
    push(makeRectNode(uid("strip", seq++), `a${seq}`, "标题装饰", { x: W * 0.06, y: H * 0.19, width: W * 0.12, height: H * 0.012, rotation: 0 }, theme.accent));
    push(makeTextNode(
      uid("head", seq++),
      `a${seq}`,
      "标题",
      { x: W * 0.06, y: H * 0.06, width: W * 0.88, height: H * 0.12, rotation: 0 },
      styledRichText(customCopy?.title ?? "核心结论与执行要点", { fontSize: 28, bold: true, color: theme.titleColor }),
    ));
    const bodyText = (customCopy?.points ?? [
      "聚焦高价值目标场景，交付周期缩短 35%",
      "核心模块自动化测试覆盖率提升至 98% 以上",
      "跨团队协作文档与数据看板实现全链路贯通",
      "下一周期重点推进性能调优与客户增长转化",
    ]).join("\n");
    push(makeTextNode(
      uid("body", seq++),
      `a${seq}`,
      "正文内容",
      { x: W * 0.06, y: H * 0.25, width: W * 0.88, height: H * 0.62, rotation: 0 },
      styledRichText(bodyText, { fontSize: 19, color: theme.bodyColor, list: "bullet" }),
      "top",
    ));
  } else if (layoutId === "two-column") {
    push(makeTextNode(
      uid("head", seq++),
      `a${seq}`,
      "标题",
      { x: W * 0.06, y: H * 0.06, width: W * 0.88, height: H * 0.12, rotation: 0 },
      styledRichText(customCopy?.title ?? "方案对比与优势分析", { fontSize: 28, bold: true, color: theme.titleColor }),
    ));
    push(makeRectNode(uid("lbox", seq++), `a${seq}`, "左栏卡片", { x: W * 0.06, y: H * 0.22, width: W * 0.42, height: H * 0.66, rotation: 0 }, theme.surface, theme.accent));
    push(makeTextNode(
      uid("lt", seq++),
      `a${seq}`,
      "左栏标题",
      { x: W * 0.08, y: H * 0.25, width: W * 0.38, height: H * 0.1, rotation: 0 },
      styledRichText(customCopy?.leftTitle ?? "现状挑战", { fontSize: 21, bold: true, color: theme.accent }),
    ));
    push(makeTextNode(
      uid("lb", seq++),
      `a${seq}`,
      "左栏正文",
      { x: W * 0.08, y: H * 0.37, width: W * 0.38, height: H * 0.46, rotation: 0 },
      styledRichText(customCopy?.leftBody ?? "多端文档格式割裂，协作同步慢\n手工汇总报表耗时且易出错\n演示讲义与数据无法联动更新", { fontSize: 16, color: theme.bodyColor, list: "bullet" }),
      "top",
    ));
    push(makeRectNode(uid("rbox", seq++), `a${seq}`, "右栏卡片", { x: W * 0.52, y: H * 0.22, width: W * 0.42, height: H * 0.66, rotation: 0 }, theme.surface, theme.accent2));
    push(makeTextNode(
      uid("rt", seq++),
      `a${seq}`,
      "右栏标题",
      { x: W * 0.54, y: H * 0.25, width: W * 0.38, height: H * 0.1, rotation: 0 },
      styledRichText(customCopy?.rightTitle ?? "升级方案", { fontSize: 21, bold: true, color: theme.accent2 }),
    ));
    push(makeTextNode(
      uid("rb", seq++),
      `a${seq}`,
      "右栏正文",
      { x: W * 0.54, y: H * 0.37, width: W * 0.38, height: H * 0.46, rotation: 0 },
      styledRichText(customCopy?.rightBody ?? "统一文档/表格/PPT 多引擎底座\n百余函数与透视表秒级统计分析\n一键导出 PPTX/HTML/PNG 交付", { fontSize: 16, color: theme.bodyColor, list: "bullet" }),
      "top",
    ));
  } else if (layoutId === "chart-data") {
    push(makeTextNode(
      uid("head", seq++),
      `a${seq}`,
      "标题",
      { x: W * 0.06, y: H * 0.06, width: W * 0.88, height: H * 0.12, rotation: 0 },
      styledRichText(customCopy?.title ?? "季度业绩与核心数据表现", { fontSize: 28, bold: true, color: theme.titleColor }),
    ));
    push(makeRectNode(uid("kpi", seq++), `a${seq}`, "指标摘要卡片", { x: W * 0.06, y: H * 0.22, width: W * 0.3, height: H * 0.64, rotation: 0 }, theme.surface, theme.accent));
    push(makeTextNode(
      uid("kpitext", seq++),
      `a${seq}`,
      "核心指标",
      { x: W * 0.08, y: H * 0.26, width: W * 0.26, height: H * 0.56, rotation: 0 },
      styledRichText(customCopy?.subtitle ?? "+42.8%\n年度营收同比增长\n\nQ4 达成率 118%，核心产品线续费率稳步创新高。", { fontSize: 17, bold: true, color: theme.titleColor }),
      "top",
    ));
    push(makeChartNode(
      uid("chart", seq++),
      `a${seq}`,
      "业绩图表",
      { x: W * 0.4, y: H * 0.22, width: W * 0.54, height: H * 0.64, rotation: 0 },
      {
        chartType: "column",
        title: "2026 各季度营收趋势（万元）",
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [
          { name: "实际达成", values: [128, 165, 198, 246], color: hexToColorRef(theme.accent) },
          { name: "季度目标", values: [110, 145, 175, 210], color: hexToColorRef(theme.accent2) },
        ],
      },
    ));
  } else {
    push(makeRectNode(uid("bar", seq++), `a${seq}`, "底部装饰条", { x: 0, y: H * 0.94, width: W, height: H * 0.06, rotation: 0 }, theme.accent));
    push(makeTextNode(
      uid("thanks", seq++),
      `a${seq}`,
      "致谢主标题",
      { x: W * 0.12, y: H * 0.32, width: W * 0.76, height: H * 0.22, rotation: 0 },
      styledRichText(customCopy?.title ?? "感谢聆听 · THANK YOU", { fontSize: 42, bold: true, color: theme.titleColor, alignment: "center" }),
    ));
    push(makeTextNode(
      uid("contact", seq++),
      `a${seq}`,
      "致谢副标题",
      { x: W * 0.18, y: H * 0.56, width: W * 0.64, height: H * 0.14, rotation: 0 },
      styledRichText(customCopy?.subtitle ?? "欢迎交流与提问 · AgentBuff Office 在线演示", { fontSize: 18, color: theme.mutedColor, alignment: "center" }),
    ));
  }

  nodes.forEach((node, idx) => {
    cmds.push(insertNodeCommand(slideId, node, idx));
  });
  if (customCopy?.notes) {
    cmds.push(slideNotesCommand(slideId, customCopy.notes));
  }
  return cmds;
}

/* ======================== Multi-Slide Free Deck Templates ======================== */

export interface DeckTemplateDescriptor {
  readonly id: "business-report" | "product-launch" | "weekly-review" | "training-share";
  readonly title: string;
  readonly subtitle: string;
  readonly slideCount: number;
  readonly themeId: string;
}

export const DECK_TEMPLATES: readonly DeckTemplateDescriptor[] = [
  { id: "business-report", title: "商业汇报与项目总结", subtitle: "5 页完整结构：封面 + 目录 + 业绩图表 + 方案对比 + 致谢", slideCount: 5, themeId: "business-blue" },
  { id: "product-launch", title: "产品发布与方案路演", subtitle: "5 页暗夜极客风：封面 + 痛点方案 + 矩阵表格 + 增长曲线 + 致谢", slideCount: 5, themeId: "midnight-slate" },
  { id: "weekly-review", title: "团队周会与复盘报告", subtitle: "4 页清爽高效：封面 + 本周重点 + 进度表 + 致谢", slideCount: 4, themeId: "fresh-emerald" },
  { id: "training-share", title: "教育培训与知识分享", subtitle: "4 页暖橙活力：封面 + 课程大纲 + 核心知识点 + Q&A", slideCount: 4, themeId: "vibrant-coral" },
];

export function buildDeckTemplateCommands(
  templateId: DeckTemplateDescriptor["id"],
  startSlideIndex: number,
  pageSpec: { width: number; height: number },
): { commands: SemanticCommandInput[]; firstSlideId: string } {
  const descriptor = DECK_TEMPLATES.find((d) => d.id === templateId) ?? DECK_TEMPLATES[0]!;
  const theme = PRESENTATION_THEMES.find((t) => t.id === descriptor.themeId) ?? PRESENTATION_THEMES[0]!;
  const commands: SemanticCommandInput[] = [
    deckThemeCommand({ id: theme.id, name: theme.name }),
  ];

  const slideIdAt = (offset: number) => uid("slide", startSlideIndex + offset + 1);
  const firstSlideId = slideIdAt(0);

  if (templateId === "business-report") {
    commands.push(
      ...buildLayoutSlideCommands(firstSlideId, "封面页", startSlideIndex, "cover", theme, pageSpec, {
        title: "2026 年度业务总结与战略规划",
        subtitle: "商业汇报 · 核心增长复盘与下阶段路线图",
        notes: "开场向与会嘉宾介绍本年度整体营收和战略目标。",
      }),
      ...buildLayoutSlideCommands(slideIdAt(1), "目录页", startSlideIndex + 1, "agenda", theme, pageSpec, {
        title: "汇报议程",
        points: ["01  年度业务总览", "02  季度营收图表分析", "03  核心竞争力对比", "04  下阶段行动计划"],
      }),
      ...buildLayoutSlideCommands(slideIdAt(2), "数据图表页", startSlideIndex + 2, "chart-data", theme, pageSpec, {
        notes: "重点强调 Q4 达成率 118%，远超预期目标。",
      }),
      ...buildLayoutSlideCommands(slideIdAt(3), "双栏对比", startSlideIndex + 3, "two-column", theme, pageSpec),
      ...buildLayoutSlideCommands(slideIdAt(4), "致谢页", startSlideIndex + 4, "closing", theme, pageSpec),
    );
  } else if (templateId === "product-launch") {
    const sTable = slideIdAt(2);
    commands.push(
      ...buildLayoutSlideCommands(firstSlideId, "发布会封面", startSlideIndex, "cover", theme, pageSpec, {
        title: "新一代智能协同办公平台发布",
        subtitle: "文档 · 表格 · 演示一体化引擎架构演进",
        notes: "开场演示产品核心定位与架构亮点。",
      }),
      ...buildLayoutSlideCommands(slideIdAt(1), "痛点与解法", startSlideIndex + 1, "two-column", theme, pageSpec, {
        title: "重构云端办公体验",
        leftTitle: "传统工具瓶颈",
        rightTitle: "全新平台突破",
      }),
      createSlideCommand(sTable, `tpl-tbl-${Date.now()}`, startSlideIndex + 2, "核心能力矩阵"),
      slideBackgroundCommand(sTable, { type: "solid", value: hexToColorRef(theme.background) }),
      insertNodeCommand(
        sTable,
        makeTextNode(
          uid("th", 1),
          "a1",
          "标题",
          { x: pageSpec.width * 0.06, y: pageSpec.height * 0.06, width: pageSpec.width * 0.88, height: pageSpec.height * 0.12, rotation: 0 },
          styledRichText("核心能力对比矩阵", { fontSize: 28, bold: true, color: theme.titleColor }),
        ),
        0,
      ),
      insertNodeCommand(
        sTable,
        createTableNode(
          uid("tbl", 2),
          "a2",
          4,
          4,
          [
            ["能力维度", "在线文档", "在线表格", "在线 PPT"],
            ["核心引擎", "Block Tree", "100+ 公式引擎", "v5 Scene Graph"],
            ["离线协作", "增量事务同步", "本地 WASM 求值", "双窗演讲者视图"],
            ["标准导出", "DOCX / MD / HTML", "XLSX / CSV / HTML", "PPTX / HTML / PNG"],
          ],
          { x: pageSpec.width * 0.06, y: pageSpec.height * 0.22, width: pageSpec.width * 0.88, height: pageSpec.height * 0.62, rotation: 0 },
        ),
        1,
      ),
      ...buildLayoutSlideCommands(slideIdAt(3), "增长数据", startSlideIndex + 3, "chart-data", theme, pageSpec, {
        title: "活跃团队与转化增长曲线",
      }),
      ...buildLayoutSlideCommands(slideIdAt(4), "致谢页", startSlideIndex + 4, "closing", theme, pageSpec),
    );
  } else if (templateId === "weekly-review") {
    const sTable = slideIdAt(2);
    commands.push(
      ...buildLayoutSlideCommands(firstSlideId, "周会封面", startSlideIndex, "cover", theme, pageSpec, {
        title: "产品研发团队周会复盘",
        subtitle: "第 49 周进度同步 · 风险识别 · 下周计划",
      }),
      ...buildLayoutSlideCommands(slideIdAt(1), "本周重点进展", startSlideIndex + 1, "title-body", theme, pageSpec, {
        title: "本周核心里程碑达成",
      }),
      createSlideCommand(sTable, `tpl-wk-${Date.now()}`, startSlideIndex + 2, "任务进度看板"),
      slideBackgroundCommand(sTable, { type: "solid", value: hexToColorRef(theme.background) }),
      insertNodeCommand(
        sTable,
        makeTextNode(
          uid("wh", 1),
          "a1",
          "标题",
          { x: pageSpec.width * 0.06, y: pageSpec.height * 0.06, width: pageSpec.width * 0.88, height: pageSpec.height * 0.12, rotation: 0 },
          styledRichText("下周重点排期表", { fontSize: 28, bold: true, color: theme.titleColor }),
        ),
        0,
      ),
      insertNodeCommand(
        sTable,
        createTableNode(
          uid("wtbl", 2),
          "a2",
          4,
          4,
          [
            ["工作项", "负责人", "目标日期", "当前状态"],
            ["PPT 模板与主题库上线", "林晓", "12-12", "已完成"],
            ["放映激光笔与图表渲染", "陈默", "12-13", "进行中"],
            ["多格式导出回归验证", "周宁", "12-14", "待验证"],
          ],
          { x: pageSpec.width * 0.06, y: pageSpec.height * 0.22, width: pageSpec.width * 0.88, height: pageSpec.height * 0.58, rotation: 0 },
        ),
        1,
      ),
      ...buildLayoutSlideCommands(slideIdAt(3), "结束页", startSlideIndex + 3, "closing", theme, pageSpec),
    );
  } else {
    commands.push(
      ...buildLayoutSlideCommands(firstSlideId, "课程封面", startSlideIndex, "cover", theme, pageSpec, {
        title: "现代高效可视化表达实战",
        subtitle: "信息分层 · 视觉引导 · 结构化叙事方法论",
      }),
      ...buildLayoutSlideCommands(slideIdAt(1), "课程大纲", startSlideIndex + 1, "agenda", theme, pageSpec, {
        title: "课程模块导览",
        points: ["01  金字塔表达原则", "02  版式留白与对齐", "03  数据图表选型指南", "04  现场演讲与控场技巧"],
      }),
      ...buildLayoutSlideCommands(slideIdAt(2), "核心概念", startSlideIndex + 2, "title-body", theme, pageSpec, {
        title: "好演示的三个黄金准则",
        points: [
          "一页只讲一个核心观点，结论前置",
          "用图表与对比卡片替代大段纯文字堆砌",
          "统一全文字体、主色与辅助色，保持呼吸感留白",
        ],
      }),
      ...buildLayoutSlideCommands(slideIdAt(3), "Q&A 致谢", startSlideIndex + 3, "closing", theme, pageSpec, {
        title: "Q&A 互动交流",
        subtitle: "感谢参与本次分享，欢迎随时提问探讨",
      }),
    );
  }

  return { commands, firstSlideId };
}

/* ======================== Batch Utilities (Theme, Unify Font, Transitions, Footer, Find/Replace) ======================== */

// Apply a palette only to its target slides. Imported custom RGB colors stay
// intact unless they match a role in the slide's current preset.
export function buildApplyThemeCommands(
  slides: readonly Pick<PresentationV5Slide, "id" | "background" | "nodes">[],
  theme: PresentationThemePreset,
  scope: "current" | "all",
  activeSlideId: string | null,
): SemanticCommandInput[] {
  const commands: SemanticCommandInput[] = scope === "all" ? [deckThemeCommand({ id: theme.id, name: theme.name })] : [];
  const matches = (color: ColorRef, hex: string) => colorCss(color) === colorCss(hexToColorRef(hex));
  for (const slide of slides) {
    const slideId = slide.id;
    if (scope === "current" && slideId !== activeSlideId) continue;
    const bg = slide.background;
    const previous = bg?.type === "solid" ? PRESENTATION_THEMES.find(p => matches(bg.value, p.background)) : undefined;
    const mapColor = (color: ColorRef | null, fallback: string): ColorRef => {
      if (!color) return hexToColorRef(fallback);
      if (color.type === "theme") {
        if (color.value === "text") return hexToColorRef(theme.bodyColor);
        if (color.value === "background") return hexToColorRef(theme.background);
        const slot = Number(color.value.replace("accent", "")) - 1;
        return theme.palette[slot] ? hexToColorRef(theme.palette[slot]!) : color;
      }
      if (previous) {
        for (const role of ["accent", "accent2", "surface", "titleColor", "bodyColor", "mutedColor", "background"] as const) {
          if (matches(color, previous[role])) return hexToColorRef(theme[role]);
        }
        const slot = previous.palette.findIndex(hex => matches(color, hex));
        if (slot >= 0) return hexToColorRef(theme.palette[slot]!);
      }
      return color;
    };
    const mapText = (body: PresentationV5RichText) => patchPresentationTextRange(body, 0, [...body.text].length,
      style => ({ color: mapColor(style.color, theme.bodyColor) }));
    commands.push(slideBackgroundCommand(slideId, { type: "solid", value: hexToColorRef(theme.background) }));
    for (const node of slide.nodes) {
      if (node.locked) continue;
      const target = { slideId, nodeId: node.id };
      const kind = node.kind;
      if (kind.type === "shape") {
        const { fill, stroke } = kind.data.style;
        const style = {
          fill: fill.type === "solid" ? { ...fill, value: mapColor(fill.value, theme.accent) } : fill,
          stroke: stroke && { ...stroke, color: mapColor(stroke.color, theme.accent) },
        };
        if (JSON.stringify(kind.data.style) !== JSON.stringify(style)) {
          commands.push({ typeId: "presentation.setShapeStyle", payload: { type: "setShapeStyle", ...target, style } });
        }
      } else if (kind.type === "text") {
        const body = mapText(kind.data.frame.body);
        if (JSON.stringify(body.runs) !== JSON.stringify(kind.data.frame.body.runs)) {
          commands.push({ typeId: "presentation.setTextContent", payload: { type: "setTextContent", ...target, body } });
        }
      } else if (kind.type === "chart") {
        const spec = kind.data.spec;
        const series = spec.series.map((s, i) => ({ ...s, color: mapColor(s.color, theme.palette[i % theme.palette.length]!) }));
        if (JSON.stringify(spec.series) !== JSON.stringify(series)) {
          commands.push({ typeId: "presentation.setChartSpec", payload: { type: "setChartSpec", ...target, spec: { ...spec, series } } });
        }
      }
    }
  }
  return commands;
}

export function buildUnifyFontCommands(
  slides: readonly PresentationV5Slide[],
  fontFamily: string,
): SemanticCommandInput[] {
  const commands: SemanticCommandInput[] = [];
  for (const slide of slides) {
    for (const node of slide.nodes) {
      if (node.locked) continue;
      if (node.kind.type === "text" && node.kind.data.frame.body.text.length > 0) {
        commands.push({
          typeId: "presentation.setTextContent",
          payload: {
            type: "setTextContent",
            slideId: slide.id,
            nodeId: node.id,
            body: withPresentationFont(node.kind.data.frame.body, fontFamily),
          },
        });
      } else if (node.kind.type === "table") {
        for (const cell of node.kind.data.cells) {
          if (cell.content.text.length > 0) {
            commands.push({
              typeId: "presentation.setTableCellContent",
              payload: {
                type: "setTableCellContent",
                slideId: slide.id,
                nodeId: node.id,
                row: cell.row,
                column: cell.column,
                content: withPresentationFont(cell.content, fontFamily),
              },
            });
          }
        }
      }
    }
  }
  return commands;
}

export function buildBatchTransitionCommands(
  slideIds: readonly string[],
  transition: PresentationV5SlideTransition | null,
): SemanticCommandInput[] {
  return slideIds.map((slideId) => slideTransitionCommand(slideId, transition));
}

export type FooterAlignment = "left" | "center" | "right";

export function footerLabel(title: string, number: number) {
  const prefix = (title.trim() ? title.trim() + "  |  " : "") + "第 ";
  const start = Array.from(prefix).length;
  return { text: prefix + number + " 页", slideNumber: { start, end: start + String(number).length } };
}

export function buildSlideFooterCommands(
  slideId: string,
  pageSpec: { width: number; height: number },
  title: string,
  nodeIndex: number,
  number: number,
  alignment: FooterAlignment = "right",
): SemanticCommandInput[] {
  const { text, slideNumber } = footerLabel(title, number);
  const node = makeTextNode(
    uid("footer", nodeIndex),
    `footer-${Date.now()}`,
    "页脚",
    { x: pageSpec.width * 0.04, y: pageSpec.height * 0.91, width: pageSpec.width * 0.92,
      height: pageSpec.height * 0.065, rotation: 0 },
    styledRichText(text, { fontSize: 12, color: "#64748b", alignment }),
  );
  if (node.kind.type !== "text") throw new Error("页脚需要文本框");
  return [insertNodeCommand(slideId, {
    ...node, kind: { type: "text", data: { ...node.kind.data, slideNumber } },
  }, nodeIndex)];
}

export interface PresentationSearchMatch {
  readonly slideId: string;
  readonly slideIndex: number;
  readonly slideName: string;
  readonly nodeId: string;
  readonly kind: "text" | "table" | "chart";
  readonly row?: number;
  readonly column?: number;
  readonly snippet: string;
  readonly body?: PresentationV5RichText;
  readonly chartSpec?: PresentationV5ChartSpec;
}

export function findPresentationMatches(
  slides: readonly PresentationV5Slide[],
  query: string,
  matchCase = false,
): PresentationSearchMatch[] {
  const trimmed = query.trim();
  if (!trimmed) return [];
  const needle = matchCase ? trimmed : trimmed.toLowerCase();
  const matches: PresentationSearchMatch[] = [];

  slides.forEach((slide, slideIndex) => {
    for (const node of slide.nodes) {
      if (node.kind.type === "text") {
        const text = node.kind.data.frame.body.text;
        const hay = matchCase ? text : text.toLowerCase();
        if (hay.includes(needle)) {
          matches.push({
            slideId: slide.id,
            slideIndex,
            slideName: slide.name || `幻灯片 ${slideIndex + 1}`,
            nodeId: node.id,
            kind: "text",
            snippet: text.replace(/\s+/g, " ").slice(0, 64),
            body: node.kind.data.frame.body,
          });
        }
      } else if (node.kind.type === "table") {
        for (const cell of node.kind.data.cells) {
          const text = cell.content.text;
          const hay = matchCase ? text : text.toLowerCase();
          if (hay.includes(needle)) {
            matches.push({
              slideId: slide.id,
              slideIndex,
              slideName: slide.name || `幻灯片 ${slideIndex + 1}`,
              nodeId: node.id,
              kind: "table",
              row: cell.row,
              column: cell.column,
              snippet: text.replace(/\s+/g, " ").slice(0, 64),
              body: cell.content,
            });
          }
        }
      } else if (node.kind.type === "chart" && node.kind.data.spec.title) {
        const text = node.kind.data.spec.title;
        const hay = matchCase ? text : text.toLowerCase();
        if (hay.includes(needle)) {
          matches.push({
            slideId: slide.id,
            slideIndex,
            slideName: slide.name || `幻灯片 ${slideIndex + 1}`,
            nodeId: node.id,
            kind: "chart",
            snippet: `[图表] ${text.replace(/\s+/g, " ").slice(0, 56)}`,
            chartSpec: node.kind.data.spec,
          });
        }
      }
    }
  });
  return matches;
}

export function buildReplacePresentationCommands(
  matches: readonly PresentationSearchMatch[],
  query: string,
  replacement: string,
  matchCase = false,
): SemanticCommandInput[] {
  const trimmed = query.trim();
  if (!trimmed || matches.length === 0) return [];
  const escaped = trimmed.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const pattern = new RegExp(escaped, matchCase ? "g" : "gi");
  const commands: SemanticCommandInput[] = [];
  for (const m of matches) {
    if (m.kind === "chart" && m.chartSpec?.title) {
      const nextTitle = m.chartSpec.title.replace(pattern, () => replacement);
      if (nextTitle === m.chartSpec.title) continue;
      commands.push({
        typeId: "presentation.setChartSpec",
        payload: { type: "setChartSpec", slideId: m.slideId, nodeId: m.nodeId, spec: { ...m.chartSpec, title: nextTitle } },
      });
      continue;
    }
    if (!m.body) continue;
    const nextText = m.body.text.replace(pattern, () => replacement);
    if (nextText === m.body.text) continue;
    const nextBody = preservePresentationText(m.body, nextText);
    if (m.kind === "text") {
      commands.push({
        typeId: "presentation.setTextContent",
        payload: { type: "setTextContent", slideId: m.slideId, nodeId: m.nodeId, body: nextBody },
      });
    } else if (m.row != null && m.column != null) {
      commands.push({
        typeId: "presentation.setTableCellContent",
        payload: { type: "setTableCellContent", slideId: m.slideId, nodeId: m.nodeId, row: m.row, column: m.column, content: nextBody },
      });
    }
  }
  return commands;
}

/* ======================== Client-Side High-Res PNG Export (生成图片) ======================== */

export async function exportSlideToPng(
  slide: PresentationSlideProjection,
  pageSpec: { width: number; height: number },
  artifactId: string,
  fileName: string,
): Promise<boolean> {
  const outW = 1920;
  const outH = Math.round(outW * (pageSpec.height / Math.max(1, pageSpec.width)));
  const scale = outW / pageSpec.width;
  const canvas = document.createElement("canvas");
  canvas.width = outW;
  canvas.height = outH;
  const ctx = canvas.getContext("2d");
  if (!ctx) return false;

  ctx.fillStyle = slideBackgroundCss(slide.background) ?? "#ffffff";
  ctx.fillRect(0, 0, outW, outH);

  const nodes = presentationPaintOrder(slide.nodes ?? []);
  for (const node of nodes) {
    if (node.kind.type === "group") continue;
    const { x, y, width, height, rotation } = node.transform;
    ctx.save();
    ctx.globalAlpha = node.opacity;
    if (node.kind.type === "connector") {
      const start = endpointPoint(node.kind.data.start, nodes, {});
      const end = endpointPoint(node.kind.data.end, nodes, {});
      ctx.strokeStyle = "#405a7d";
      ctx.lineWidth = 3;
      ctx.beginPath();
      ctx.moveTo(start.x * scale, start.y * scale);
      ctx.lineTo(end.x * scale, end.y * scale);
      ctx.stroke();
      ctx.restore();
      continue;
    }

    ctx.translate((x + width / 2) * scale, (y + height / 2) * scale);
    ctx.rotate((rotation * Math.PI) / 180);
    ctx.translate((-width * scale) / 2, (-height * scale) / 2);
    const w = width * scale;
    const h = height * scale;

    if (node.kind.type === "shape") {
      const fill = paintColor(node.kind.data.style.fill);
      const stroke = colorCss(node.kind.data.style.stroke?.color);
      if (fill) ctx.fillStyle = fill;
      if (stroke) {
        ctx.strokeStyle = stroke;
        ctx.lineWidth = Math.max(2, (node.kind.data.style.stroke?.width ?? 1) * 2);
      }
      if (node.kind.data.geometry === "ellipse") {
        ctx.beginPath();
        ctx.ellipse(w / 2, h / 2, w / 2, h / 2, 0, 0, Math.PI * 2);
        if (fill) ctx.fill();
        if (stroke) ctx.stroke();
      } else if (node.kind.data.geometry === "line" || node.kind.data.geometry === "arrow") {
        ctx.strokeStyle = stroke ?? "#2458d3";
        ctx.lineWidth = Math.max(3, (node.kind.data.style.stroke?.width ?? 2) * 2);
        ctx.beginPath();
        ctx.moveTo(0, h / 2);
        ctx.lineTo(w, h / 2);
        ctx.stroke();
        if (node.kind.data.geometry === "arrow") {
          const head = Math.min(28, Math.max(12, w / 6));
          ctx.beginPath();
          ctx.moveTo(w, h / 2);
          ctx.lineTo(w - head, h / 2 - head * 0.6);
          ctx.moveTo(w, h / 2);
          ctx.lineTo(w - head, h / 2 + head * 0.6);
          ctx.stroke();
        }
      } else {
        if (fill) ctx.fillRect(0, 0, w, h);
        if (stroke) ctx.strokeRect(0, 0, w, h);
      }
    } else if (node.kind.type === "text") {
      const body = node.kind.data.frame.body;
      const firstRun = body.runs[0]?.style;
      const fontSizePx = Math.round((firstRun?.fontSize ?? 18) * 12700 * scale);
      const weight = firstRun?.bold ? "700" : "400";
      const italic = firstRun?.italic ? "italic " : "";
      const family = firstRun?.fontFamily ?? "'PingFang SC', 'Microsoft YaHei', sans-serif";
      ctx.font = `${italic}${weight} ${Math.max(14, fontSizePx)}px ${family}`;
      ctx.fillStyle = colorCss(firstRun?.color) ?? "#192033";
      const align = body.paragraphs[0]?.alignment ?? "left";
      ctx.textAlign = align === "center" ? "center" : align === "right" ? "right" : "left";
      ctx.textBaseline = "top";
      const lines = body.text.split("\n");
      const lineH = Math.max(18, fontSizePx * 1.38);
      const totalH = lines.length * lineH;
      const startY =
        node.kind.data.frame.verticalAlign === "top"
          ? 14
          : node.kind.data.frame.verticalAlign === "bottom"
            ? Math.max(14, h - totalH - 14)
            : Math.max(14, (h - totalH) / 2);
      const tx = align === "center" ? w / 2 : align === "right" ? w - 16 : 16;
      lines.forEach((line, idx) => {
        const prefix = body.paragraphs[idx]?.list?.type === "bullet" ? "• " : body.paragraphs[idx]?.list?.type === "ordered" ? `${idx + 1}. ` : "";
        ctx.fillText(prefix + line, tx, startY + idx * lineH, Math.max(20, w - 32));
      });
    } else if (node.kind.type === "table") {
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, w, h);
      const cellW = w / Math.max(1, node.kind.data.columns);
      const cellH = h / Math.max(1, node.kind.data.rows);
      for (const cell of node.kind.data.cells) {
        const cx = cell.column * cellW;
        const cy = cell.row * cellH;
        const cw = cell.columnSpan * cellW;
        const ch = cell.rowSpan * cellH;
        const bg = paintColor(cell.style.fill);
        if (bg) {
          ctx.fillStyle = bg;
          ctx.fillRect(cx, cy, cw, ch);
        }
        ctx.strokeStyle = "#cbd5e1";
        ctx.lineWidth = 1.5;
        ctx.strokeRect(cx, cy, cw, ch);
        ctx.fillStyle = "#192033";
        ctx.font = `${cell.row === 0 ? "700" : "400"} 22px 'PingFang SC', sans-serif`;
        ctx.textAlign = cell.style.horizontalAlign === "center" ? "center" : cell.style.horizontalAlign === "right" ? "right" : "left";
        ctx.textBaseline = "middle";
        const tx = cell.style.horizontalAlign === "center" ? cx + cw / 2 : cell.style.horizontalAlign === "right" ? cx + cw - 12 : cx + 12;
        ctx.fillText(cell.content.text, tx, cy + ch / 2, Math.max(10, cw - 24));
      }
    } else if (node.kind.type === "chart") {
      // Rasterize the same SVG used in the editor, including negative axes,
      // line plots, horizontal bars and single-slice pies.
      const spec = node.kind.data.spec;
      const container = document.createElement("div");
      const root = createRoot(container);
      try {
        flushSync(() => root.render(createElement(PresentationChartSvg, { spec })));
        const svg = container.querySelector("svg")!;
        svg.style.width = w + "px";
        svg.style.height = h + "px";
        const xml = new XMLSerializer().serializeToString(svg);
        const url = URL.createObjectURL(new Blob([xml], { type: "image/svg+xml" }));
        try {
          ctx.drawImage(await loadImageElement(url), 0, 0, w, h);
        } finally {
          URL.revokeObjectURL(url);
        }
      } finally {
        root.unmount();
      }
    } else if (node.kind.type === "embed") {
      const { label, details } = presentationLinkInfo(node.kind.data.source, node.name, artifactId);
      ctx.fillStyle = "#f4f8ff";
      ctx.strokeStyle = "#c8d7ef";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.roundRect(0, 0, w, h, Math.min(16, w / 2, h / 2));
      ctx.fill();
      ctx.stroke();
      ctx.clip();
      ctx.textBaseline = "middle";
      ctx.fillStyle = "#174c9b";
      ctx.font = `600 ${Math.min(w * 0.055, h * 0.29)}px sans-serif`;
      ctx.fillText(label, w * 0.05, h * 0.34, w * 0.9);
      ctx.fillStyle = "#586c8d";
      ctx.font = `${Math.min(w * 0.043, h * 0.22)}px sans-serif`;
      ctx.fillText(details, w * 0.05, h * 0.7, w * 0.9);
    } else if (node.kind.type === "image") {
      const { assetId, crop, flipH, flipV, caption } = node.kind.data;
      const path = api.assetUrl(artifactId, assetId);
      const url = path.startsWith("/api/") ? URL.createObjectURL(await (await authFetch(path)).blob()) : path;
      try {
        const img = await loadImageElement(url);
        const source = sourceWindow(crop);
        ctx.save();
        ctx.translate(flipH ? w : 0, flipV ? h : 0);
        ctx.scale(flipH ? -1 : 1, flipV ? -1 : 1);
        ctx.drawImage(img, source.left * img.naturalWidth, source.top * img.naturalHeight,
          source.width * img.naturalWidth, source.height * img.naturalHeight, 0, 0, w, h);
        ctx.restore();
        if (caption) {
          const bar = Math.min(44, h);
          ctx.fillStyle = "rgba(23,33,49,.65)";
          ctx.fillRect(0, h - bar, w, bar);
          ctx.fillStyle = "#fff";
          ctx.font = `${bar / 2}px sans-serif`;
          ctx.textBaseline = "middle";
          ctx.textAlign = "left";
          ctx.fillText(caption, 10, h - bar / 2, Math.max(0, w - 20));
        }
      } finally {
        if (path.startsWith("/api/")) URL.revokeObjectURL(url);
      }
    }
    ctx.restore();
  }

  return new Promise((resolve) => {
    canvas.toBlob((blob) => {
      if (!blob) {
        resolve(false);
        return;
      }
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${fileName || "slide"}.png`;
      document.body.appendChild(a);
      startFileDownload(a);
      a.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 2000);
      resolve(true);
    }, "image/png");
  });
}

function loadImageElement(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.crossOrigin = "anonymous";
    img.onload = () => resolve(img);
    img.onerror = reject;
    img.src = src;
  });
}
