/** One asset-backed font catalog for every artifact editor. */
import assets from "./font-assets.json";
export type FontAsset = typeof assets[number];
export const FONT_ASSETS: readonly FontAsset[] = assets;
export interface FontOption { value: string; label: string; disabled?: boolean }
export const FONT_GROUP_CHINESE = "oo-font-group-chinese";
export const FONT_GROUP_LATIN = "oo-font-group-latin";
export const FONT_GROUP_MONO = "oo-font-group-mono";
export const FONT_LABELS: Record<string, string> = {
  'noto-sans-sc': '思源黑体', 'noto-serif-sc': '思源宋体',
  'noto-sans-tc': '思源黑体（繁体）', 'noto-serif-tc': '思源宋体（繁体）',
  'zcool-xiaowei': '站酷小薇体', 'zcool-qingke-huangyou': '站酷庆科黄油体', 'zcool-kuaile': '站酷快乐体',
  'ma-shan-zheng': '马善政楷书', 'long-cang': '龙藏体', 'zhi-mang-xing': '志莽行书',
  'liu-jian-mao-cao': '刘建毛草', 'lxgw-wenkai-tc': '霞鹜文楷（繁体）',
};
export function fontValue(font: FontAsset): string {
  const family = font.family.includes(' ') ? `"${font.family}"` : font.family;
  const generic = font.category === 'monospace' ? 'monospace' : font.category === 'serif' ? 'serif' : 'sans-serif';
  return `${family}, ${generic}`;
}

const SYSTEM_DEFAULT_TOKENS = new Set([
  "-apple-system",
  "blinkmacsystemfont",
  "system-ui",
  "ui-sans-serif",
  "sans-serif",
  "serif",
]);

const SYSTEM_MONO_TOKENS = new Set([
  "ui-monospace",
  "sfmono-regular",
  "menlo",
  "monaco",
  "consolas",
  "monospace",
]);

const FRIENDLY_FONT_NAMES: Record<string, string> = {
  "pingfang sc": "苹方",
  "pingfang tc": "苹方",
  "hiragino sans gb": "冬青黑体",
  "microsoft yahei": "微软雅黑",
  "微软雅黑": "微软雅黑",
  "fangsong": "仿宋",
  "stfangsong": "仿宋",
  "fangsong_gb2312": "仿宋",
  "仿宋": "仿宋",
  "songti sc": "宋体",
  "simsun": "宋体",
  "stsong": "宋体",
  "nsimsun": "宋体",
  "宋体": "宋体",
  "heiti sc": "黑体",
  "simhei": "黑体",
  "stheiti": "黑体",
  "黑体": "黑体",
  "kaiti sc": "楷体",
  "kaiti": "楷体",
  "stkaiti": "楷体",
  "楷体": "楷体",
  "方正小标宋": "方正小标宋",
  "方正小标宋_gbk": "方正小标宋",
};

/** Maps raw CSS/computed font stacks (including `-apple-system`) to clean human-readable labels. */
export function displayFontLabel(value: string | null | undefined): string {
  const raw = (value ?? "").trim();
  if (!raw) return "默认字体";
  const primary = raw.split(",")[0]?.trim().replace(/^['"]|['"]$/g, "") ?? "";
  if (!primary) return "默认字体";
  const lower = primary.toLowerCase();
  if (SYSTEM_DEFAULT_TOKENS.has(lower)) return "默认字体";
  if (SYSTEM_MONO_TOKENS.has(lower)) return "等宽字体";
  const asset = FONT_ASSETS.find((font) => font.family.toLowerCase() === lower);
  if (asset) return FONT_LABELS[asset.id] ?? asset.family;
  if (FRIENDLY_FONT_NAMES[lower]) return FRIENDLY_FONT_NAMES[lower];
  return primary;
}

const chinese = (font: FontAsset) => font.subsets.some(subset => subset.includes("chinese") || subset === "japanese" || subset === "korean");
const option = (font: FontAsset): FontOption => ({ value: fontValue(font), label: FONT_LABELS[font.id] ?? font.family });
export const FONT_OPTIONS: readonly FontOption[] = [
  { value: "", label: "字体" },
  { value: FONT_GROUP_CHINESE, label: "中文与东亚文字", disabled: true },
  ...FONT_ASSETS.filter(chinese).map(option),
  { value: FONT_GROUP_LATIN, label: "西文与其他文字", disabled: true },
  ...FONT_ASSETS.filter(font => !chinese(font) && font.category !== "monospace").map(option),
  { value: FONT_GROUP_MONO, label: "等宽", disabled: true },
  ...FONT_ASSETS.filter(font => !chinese(font) && font.category === "monospace").map(option),
];
