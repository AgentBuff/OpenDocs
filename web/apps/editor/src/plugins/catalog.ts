// Local capabilities. Partner product names only belong in the comparison report.
export const plugins = {
  cloud: ["词云助手", "按正文或自选文字的词频生成词云", "云"],
  ticker: ["弹幕动图", "生成滚动字幕 GIF，可调速度和配色", "动"],
  sticker: ["表情贴纸", "搜索表情并配上文字，生成透明贴纸", "贴"],
  audio: ["本地音频", "试听并插入自己的音频文件", "音"],
  photo: ["制作证件照", "按一寸或二寸规格裁剪照片，调整位置和底色", "照"],
  contract: ["电子合同", "插入可编辑的合同正文和双方手写签名区", "签"],
  qr: ["二维码", "将网址或文本转成二维码", "码"],
  polish: ["简历优化", "整理项目符号、空格和表述，预览修改结果", "简"],
  match: ["简历分析匹配", "对照岗位要求，检查简历关键词覆盖情况", "析"],
  chart: ["数据图表", "粘贴两列数据，生成柱形图、折线图或环形图", "图"],
} as const;
export type PluginId = keyof typeof plugins;
export type PluginView = PluginId | "manage" | "browse";
export const ids = Object.keys(plugins) as PluginId[];
const pref = "agentbuff.docs.hiddenPlugins.v1";
export function readHidden(): PluginId[] {
  try {
    const stored: unknown = JSON.parse(localStorage.getItem(pref) ?? "[]");
    return Array.isArray(stored) ? ids.filter((key) => stored.includes(key)) : [];
  } catch {
    return [];
  }
}
export function saveHidden(keys: PluginId[]) {
  try {
    localStorage.setItem(pref, JSON.stringify(keys));
    return true;
  } catch {
    return false;
  }
}
