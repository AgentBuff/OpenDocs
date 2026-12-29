import type { MindmapLayoutKind, MindmapModel, MindmapNodeShape, MindmapNodeStyle } from "@open-office/schema/artifact";

export interface MindmapThemePreset {
  readonly id: string;
  readonly name: string;
  readonly category: "default" | "art" | "colorful";
  readonly root: string;
  readonly branches: readonly string[];
  readonly canvasBg: string;
  readonly darkCanvas?: boolean;
}

export const MINDMAP_THEMES: readonly MindmapThemePreset[] = [
  // Default / Classic (preserving original 6 canonical IDs for backwards compatibility)
  { id: "ocean", name: "纯色经典蓝", category: "default", root: "#2458d3", branches: ["#3b71e8", "#24928c", "#8b5cf6", "#e07a32"], canvasBg: "#ffffff" },
  { id: "forest", name: "青竹森绿", category: "default", root: "#217a5e", branches: ["#2e906f", "#689844", "#2b8698", "#b38735"], canvasBg: "#ffffff" },
  { id: "sunset", name: "暖杏落日", category: "default", root: "#c9622a", branches: ["#d97736", "#c04d6f", "#8a6bc0", "#769142"], canvasBg: "#ffffff" },
  { id: "violet", name: "暮光魅紫", category: "default", root: "#724cc2", branches: ["#855dd6", "#4676c4", "#bd4d93", "#3d948e"], canvasBg: "#ffffff" },
  { id: "graphite", name: "极简商务灰", category: "default", root: "#384152", branches: ["#576275", "#576275", "#576275", "#576275"], canvasBg: "#ffffff" },
  { id: "rainbow", name: "彩虹灵感", category: "default", root: "#2c3a4f", branches: ["#2468f2", "#f57c00", "#00a870", "#9c4dff", "#e53935", "#0097a7"], canvasBg: "#ffffff" },
  // Art & Editorial (Tencent Docs free presets)
  { id: "crimson-ink", name: "红黑经典", category: "art", root: "#c92a2a", branches: ["#2b2f3a", "#c92a2a", "#495057", "#a61e4d"], canvasBg: "#ffffff" },
  { id: "moonlight", name: "海上升明月", category: "art", root: "#1d3557", branches: ["#457b9d", "#2a9d8f", "#e9c46a", "#e76f51"], canvasBg: "#f6f9fc" },
  { id: "evening-glow", name: "为霞尚晚", category: "art", root: "#a63a50", branches: ["#d46a6a", "#e8985e", "#6d597a", "#355070"], canvasBg: "#fffaf7" },
  { id: "chalkboard", name: "黑板报", category: "art", root: "#2f9e44", branches: ["#ffd43b", "#74c0fc", "#ffa8a8", "#b197fc"], canvasBg: "#212a27", darkCanvas: true },
  { id: "scholar", name: "书香雅致", category: "art", root: "#5c4033", branches: ["#8d6e63", "#5d737e", "#7c9473", "#c48f65"], canvasBg: "#faf7f0" },
  // Colorful (Tencent Docs 多彩 free presets)
  { id: "aurora-green", name: "极光绿", category: "colorful", root: "#009e60", branches: ["#00b478", "#00a3c4", "#70b842", "#0077b6"], canvasBg: "#ffffff" },
  { id: "french-rose", name: "法式洋红", category: "colorful", root: "#d6336c", branches: ["#e64980", "#ae3ec9", "#f76707", "#4c6ef5"], canvasBg: "#ffffff" },
  { id: "sky-cyan", name: "天青拂晓", category: "colorful", root: "#0284c7", branches: ["#0ea5e9", "#06b6d4", "#6366f1", "#14b8a6"], canvasBg: "#f8fbff" },
  { id: "marigold", name: "金盏日出", category: "colorful", root: "#e67700", branches: ["#f08c00", "#e8590c", "#fab005", "#2b8a3e"], canvasBg: "#fffdf7" },
  { id: "walnut", name: "胡桃木", category: "colorful", root: "#6b4423", branches: ["#8b5e3c", "#a47148", "#5f7161", "#bc6c25"], canvasBg: "#fcf9f4" },
];

export const MINDMAP_CANVAS_BACKGROUNDS = [
  { id: "white", label: "纯白", value: "#ffffff" },
  { id: "mist", label: "雾灰", value: "#f6f8fc" },
  { id: "cream", label: "暖米", value: "#faf7f0" },
  { id: "ice", label: "淡蓝", value: "#f0f6ff" },
  { id: "mint", label: "薄荷", value: "#f1fbf5" },
  { id: "rose", label: "浅粉", value: "#fff5f7" },
  { id: "slate", label: "深岩", value: "#1a1f2c" },
  { id: "chalk", label: "黑板", value: "#212a27" },
] as const;

export interface QuickNodeStylePreset {
  readonly id: string;
  readonly label: string;
  readonly fillColor: string;
  readonly borderColor: string;
  readonly textColor: string;
  readonly borderWidth: number;
  readonly shape: MindmapNodeShape;
}

/** 16 Tencent Docs-aligned Quick Node Styles (2 pages × 8 cards). */
export const MINDMAP_QUICK_NODE_STYLES: readonly QuickNodeStylePreset[] = [
  // Page 1
  { id: "qs-clean", label: "简约白", fillColor: "#ffffff", borderColor: "#d0d7e6", textColor: "#1d2129", borderWidth: 1, shape: "roundedRectangle" },
  { id: "qs-blue", label: "主题蓝", fillColor: "#2458d3", borderColor: "#2458d3", textColor: "#ffffff", borderWidth: 1, shape: "roundedRectangle" },
  { id: "qs-green", label: "翡翠绿", fillColor: "#00a870", borderColor: "#00a870", textColor: "#ffffff", borderWidth: 1, shape: "roundedRectangle" },
  { id: "qs-orange", label: "活力橙", fillColor: "#ff7d00", borderColor: "#ff7d00", textColor: "#ffffff", borderWidth: 1, shape: "roundedRectangle" },
  { id: "qs-outline-dark", label: "黑框白底", fillColor: "#ffffff", borderColor: "#1d2129", textColor: "#1d2129", borderWidth: 1.5, shape: "roundedRectangle" },
  { id: "qs-soft-blue", label: "浅蓝标签", fillColor: "#e8f0ff", borderColor: "#93b4ff", textColor: "#1d3f9c", borderWidth: 1, shape: "roundedRectangle" },
  { id: "qs-red", label: "警示红", fillColor: "#e53935", borderColor: "#e53935", textColor: "#ffffff", borderWidth: 1, shape: "roundedRectangle" },
  { id: "qs-ink", label: "曜石黑", fillColor: "#1d2129", borderColor: "#1d2129", textColor: "#ffffff", borderWidth: 1, shape: "roundedRectangle" },
  // Page 2
  { id: "qs-purple", label: "丁香紫", fillColor: "#722ed1", borderColor: "#722ed1", textColor: "#ffffff", borderWidth: 1, shape: "pill" },
  { id: "qs-soft-green", label: "浅绿卡片", fillColor: "#e8ffea", borderColor: "#6ee7b7", textColor: "#047857", borderWidth: 1, shape: "roundedRectangle" },
  { id: "qs-soft-amber", label: "浅黄高亮", fillColor: "#fff7e6", borderColor: "#fcd34d", textColor: "#92400e", borderWidth: 1, shape: "roundedRectangle" },
  { id: "qs-soft-pink", label: "浅粉便签", fillColor: "#fff0f6", borderColor: "#f9a8d4", textColor: "#9d174d", borderWidth: 1, shape: "roundedRectangle" },
  { id: "qs-cyan", label: "天青胶囊", fillColor: "#0284c7", borderColor: "#0284c7", textColor: "#ffffff", borderWidth: 1, shape: "pill" },
  { id: "qs-underline", label: "下划线风", fillColor: "transparent", borderColor: "#2458d3", textColor: "#1d2129", borderWidth: 2, shape: "underline" },
  { id: "qs-diamond", label: "判断菱形", fillColor: "#fff7e8", borderColor: "#ff7d00", textColor: "#9a3412", borderWidth: 1.5, shape: "diamond" },
  { id: "qs-ellipse", label: "椭圆胶囊", fillColor: "#f3e8ff", borderColor: "#a855f7", textColor: "#581c87", borderWidth: 1.5, shape: "ellipse" },
];

export const MINDMAP_LAYOUT_CARDS: readonly {
  readonly kind: MindmapLayoutKind;
  readonly label: string;
  readonly group: string;
}[] = [
  { kind: "mindMap", label: "左右分布", group: "思维导图" },
  { kind: "logicalRight", label: "右侧分布", group: "逻辑结构" },
  { kind: "logicalLeft", label: "左侧分布", group: "逻辑结构" },
  { kind: "organization", label: "组织结构", group: "组织架构" },
  { kind: "catalog", label: "目录组织", group: "树状结构" },
  { kind: "timelineHorizontal", label: "水平时间轴", group: "时间轴" },
  { kind: "timelineVertical", label: "垂直时间轴", group: "时间轴" },
  { kind: "fishbone", label: "鱼骨图", group: "原因分析" },
];

export const MINDMAP_FONT_SIZES = [12, 13, 14, 15, 16, 18, 20, 24, 28, 36, 48] as const;

export const MINDMAP_SWATCH_COLORS = [
  "#ffffff",
  "#f4f6fa",
  "#e8f0ff",
  "#e8ffea",
  "#fff7e6",
  "#ffece8",
  "#f3e8ff",
  "#2458d3",
  "#00a870",
  "#ff7d00",
  "#f53f3f",
  "#722ed1",
  "#0284c7",
  "#1d2129",
] as const;

export const MINDMAP_MARKER_GROUPS = [
  {
    label: "优先级 (⌘⌥1–9)",
    items: ["P1", "P2", "P3", "P4", "P5", "1️⃣", "2️⃣", "3️⃣", "4️⃣", "5️⃣"],
  },
  {
    label: "任务进度",
    items: ["⭕", "◔", "◑", "◕", "✅", "⏳", "🚫", "🔄"],
  },
  {
    label: "旗帜与星标",
    items: ["🚩", "⚑", "⭐", "🌟", "🔥", "💡", "🎯", "📌"],
  },
  {
    label: "表情与提醒",
    items: ["👍", "❤️", "🎉", "⚠️", "❓", "💬", "🚀", "🏆"],
  },
] as const;

export function mindmapTheme(id: string | null | undefined): MindmapThemePreset {
  return MINDMAP_THEMES.find((preset) => preset.id === id) ?? MINDMAP_THEMES[0]!;
}

/** Palette inheritance is a view projection; explicit node styles remain authoritative. */
export function mindmapBranchColors(model: MindmapModel | null, forceRainbow = false) {
  const colors = new Map<string, string>();
  if (!model) return colors;
  const preset = mindmapTheme(model.settings.themeId);
  const rainbowBranches = ["#2468f2", "#f57c00", "#00a870", "#9c4dff", "#e53935", "#0097a7"];
  const palette = forceRainbow ? rainbowBranches : preset.branches;
  const children = new Map<string, string[]>();
  for (const node of model.nodes) {
    if (!node.parentId) continue;
    const siblings = children.get(node.parentId) ?? [];
    siblings.push(node.id);
    children.set(node.parentId, siblings);
  }
  if (!model.root) return colors;
  colors.set(model.root, preset.root);
  const queue = (children.get(model.root) ?? []).map((id, index) => ({ id, color: palette[index % palette.length]! }));
  for (let at = 0; at < queue.length; at++) {
    const { id, color } = queue[at]!;
    colors.set(id, color);
    for (const child of children.get(id) ?? []) queue.push({ id: child, color });
  }
  return colors;
}

export function nodeThemeColors(depth: number, accent: string, mode: "light" | "dark" | "highContrast") {
  const surface = mode === "dark" ? "#22262e" : "#ffffff";
  const text = mode === "dark" ? "#e3e7ef" : "#303640";
  if (mode === "highContrast") {
    return { fillColor: depth === 0 ? "#111111" : surface, borderColor: "#555555", textColor: depth === 0 ? "#ffffff" : "#111111" };
  }
  const mix = (weight: number) =>
    "#" +
    [1, 3, 5]
      .map((at) =>
        Math.round(parseInt(accent.slice(at, at + 2), 16) * weight + parseInt(surface.slice(at, at + 2), 16) * (1 - weight))
          .toString(16)
          .padStart(2, "0"),
      )
      .join("");
  return {
    fillColor: depth === 0 ? accent : depth === 1 ? mix(0.1) : surface,
    borderColor: depth === 0 ? accent : mix(depth === 1 ? 0.38 : 0.28),
    textColor: depth === 0 ? "#ffffff" : text,
  };
}

export function quickStyleToNodePatch(preset: QuickNodeStylePreset): Partial<MindmapNodeStyle> {
  return {
    fillColor: preset.fillColor === "transparent" ? null : preset.fillColor,
    borderColor: preset.borderColor,
    textColor: preset.textColor,
    borderWidth: preset.borderWidth,
    shape: preset.shape,
  };
}
