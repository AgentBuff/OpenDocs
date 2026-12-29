import { startFileDownload } from "../interaction/fileDownload.js";
import { drawingTabLines, drawTabLeader, type DrawingLeader } from "../runtime/drawingTabs.js";
import { drawingLines } from "../runtime/drawingText.js";
import { anchorOffset,zIndex } from "../blocks/shapes/floating.js";
import { connections, route } from "../blocks/shapes/connections.js";
import { drawShape, shapeSettings, shapeSvg, type ShapeSettings } from "../blocks/shapes/shapeView.js";
import { targetKey } from "../interaction/mixedDocumentSelection.js";
import type { AdjustmentScope } from "./adjustScope.js";
import {clearProse, spaceText, transformProse} from "./adjustText.js";
import {emptyBlockCommands, splitParagraphCommands} from "./adjustStructure.js";
import { effectiveOutlineLevel, readTocSettings } from "../runtime/tocSettings.js";
import { listLabel, listOrdinals } from "../blocks/listMarkers.js";
import type {
  ArtifactPageSetup,
  BlockPresentation,
  DocumentBlock,
  DocumentCommand,
  DocumentModel,
  InlineRun,
  InlineStyle,
  RichText,
} from "@open-office/schema/artifact";

export type FullDocAdjustOp =
  | "firstLineIndent2"
  | "clearAllFormat"
  | "trimLeadingSpaces"
  | "trimAllSpaces"
  | "removeIndents"
  | "deleteEmptyParagraphs"
  | "deleteBlankPages"
  | "removeAllLinks"
  | "fullToHalfWidth"
  | "halfToFullWidth"
  | "zhToEnPunct"
  | "enToZhPunct"
  | "cjkLatinSpacing"
  | "insertCjkSpaces"
  | "addParagraphSpacing"
  | "unifyBodyTypography"
  | "breaksToParagraphs"
  | "insertBlankParagraphs";

export type TextCaseMode = "upper" | "lower" | "title" | "fullToHalf" | "halfToFull" | "circled";

export interface BuiltinFormulaPreset {
  id: string;
  label: string;
  latex: string;
}

export const BUILTIN_FORMULAS: readonly BuiltinFormulaPreset[] = [
  { id: "circle-area", label: "圆的面积", latex: "A = \\pi r^2" },
  { id: "binomial", label: "二项式定理", latex: "(x + a)^n = \\sum_{k=0}^{n} \\binom{n}{k} x^k a^{n-k}" },
  { id: "pythagorean", label: "勾股定理", latex: "a^2 + b^2 = c^2" },
  { id: "quadratic", label: "二次公式", latex: "x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}" },
  { id: "fourier", label: "傅立叶级数", latex: "f(x) = a_0 + \\sum_{n=1}^{\\infty} \\left(a_n \\cos\\frac{n\\pi x}{L} + b_n \\sin\\frac{n\\pi x}{L}\\right)" },
  { id: "taylor", label: "泰勒展开式", latex: "e^x = 1 + \\frac{x}{1!} + \\frac{x^2}{2!} + \\frac{x^3}{3!} + \\cdots" },
  { id: "euler", label: "欧拉恒等式", latex: "e^{i\\pi} + 1 = 0" },
  { id: "trig", label: "三角恒等式", latex: "\\sin^2\\theta + \\cos^2\\theta = 1" },
  { id: "integral", label: "定积分公式", latex: "\\int_{a}^{b} f(x)\\,dx = F(b) - F(a)" },
];

export type OfficialDocTemplateId = "notice" | "request" | "minutes" | "letter";
export type OfficialLetterheadId =
  | "up-single"
  | "up-joint"
  | "down-single"
  | "down-joint"
  | "letter"
  | "order"
  | "minutes";
export type OfficialDividerId = "red-line" | "lower-letter-line" | "upper-letter-line" | "red-star-line";
export type OfficialAgencyId = "single" | "joint";
export type OfficialColophonId = "single" | "multi";

export interface OfficialDocPresetMeta<T extends string = string> {
  id: T;
  title: string;
  subtitle: string;
  accent?: string;
}

export const OFFICIAL_DOC_TEMPLATES: readonly OfficialDocPresetMeta<OfficialDocTemplateId>[] = [
  { id: "notice", title: "党政通知", subtitle: "红头版头 · 发文字号 · 标准正文 · 落款版记", accent: "#D92027" },
  { id: "request", title: "上行请示", subtitle: "签发人版头 · 事由正文 · 妥否请批示", accent: "#D92027" },
  { id: "minutes", title: "会议纪要", subtitle: "纪要红头 · 议题决议 · 出席与抄送版记", accent: "#C62828" },
  { id: "letter", title: "正式公函", subtitle: "信函红头 · 商洽正文 · 函复致敬", accent: "#D92027" },
];

export const OFFICIAL_LETTERHEADS: readonly OfficialDocPresetMeta<OfficialLetterheadId>[] = [
  { id: "up-single", title: "上行文（单机关）", subtitle: "发文机关标志 + 发文字号 + 签发人" },
  { id: "up-joint", title: "上行文（多机关）", subtitle: "联合发文机关 + 签发人并列排版" },
  { id: "down-single", title: "下行文（单机关）", subtitle: "居中红头机关标志 + 居中发文字号" },
  { id: "down-joint", title: "下行文（多机关）", subtitle: "多机关联合发文标志 + 统一字号" },
  { id: "letter", title: "信函格式版头", subtitle: "函头机关名称 + 编号 + 红色武文线" },
  { id: "order", title: "命令（令）版头", subtitle: "机关名称 + 第 X 号令" },
  { id: "minutes", title: "纪要格式版头", subtitle: "会议纪要红头 + 第 X 期" },
];

export const OFFICIAL_DIVIDERS: readonly OfficialDocPresetMeta<OfficialDividerId>[] = [
  { id: "red-line", title: "普通红色分隔线", subtitle: "公文标准红色通栏横线" },
  { id: "red-star-line", title: "五角星分隔线 ★", subtitle: "GB/T 9704 版头红色五角星双线" },
  { id: "upper-letter-line", title: "上粗下细函线", subtitle: "信函版头上武文分隔线" },
  { id: "lower-letter-line", title: "下细上粗版记线", subtitle: "公文末尾版记分隔线" },
];

export const OFFICIAL_AGENCIES: readonly OfficialDocPresetMeta<OfficialAgencyId>[] = [
  { id: "single", title: "单个发文机关", subtitle: "落款机关名称 + 成文日期" },
  { id: "joint", title: "联合发文机关", subtitle: "主发与会签机关规范排列 + 成文日期" },
];

export const OFFICIAL_COLOPHONS: readonly OfficialDocPresetMeta<OfficialColophonId>[] = [
  { id: "single", title: "单行版记", subtitle: "印发机关 + 印发日期" },
  { id: "multi", title: "多行版记（含抄送）", subtitle: "抄送机关 + 印发机关与日期" },
];

export interface ProofreadIssue {
  id: string;
  blockId: string;
  kind: "punctuation" | "typo" | "duplicate" | "bracket" | "whitespace";
  label: string;
  wrong: string;
  suggestion: string;
  excerpt: string;
  start: number;
  end: number;
}

const DEFAULT_INLINE_STYLE: InlineStyle = {
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  fontFamily: null,
  fontSize: null,
  color: null,
  highlight: null,
  verticalAlign: null,
  link: null,
};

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

function styledText(text: string, style: Partial<InlineStyle> = {}): RichText {
  const chars = Array.from(text);
  const hasStyle = Object.values(style).some((v) => v !== undefined && v !== null && v !== false);
  if (!hasStyle || chars.length === 0) return { text, runs: [] };
  return {
    text,
    runs: [{ start: 0, end: chars.length, style: { ...DEFAULT_INLINE_STYLE, ...style } }],
  };
}

function defaultId(prefix: string): string {
  return `${prefix}-${globalThis.crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(16).slice(2)}`}`;
}

export function fullToHalfWidthText(input: string): string {
  let out = "";
  for (const ch of input) {
    const code = ch.charCodeAt(0);
    if (code === 0x3000) out += " ";
    else if (code >= 0xff01 && code <= 0xff5e) out += String.fromCharCode(code - 0xfee0);
    else out += ch;
  }
  return out;
}

export function halfToFullWidthText(input: string): string {
  let out = "";
  for (const ch of input) {
    const code = ch.charCodeAt(0);
    if (code === 0x20) out += "\u3000";
    else if (code >= 0x21 && code <= 0x7e) out += String.fromCharCode(code + 0xfee0);
    else out += ch;
  }
  return out;
}

const ZH_TO_EN_MAP: Record<string, string> = {
  "，": ",",
  "。": ".",
  "！": "!",
  "？": "?",
  "；": ";",
  "：": ":",
  "（": "(",
  "）": ")",
  "【": "[",
  "】": "]",
  "“": "\"",
  "”": "\"",
  "‘": "'",
  "’": "'",
  "、": ",",
  "《": "<",
  "》": ">",
  "—": "-",
};

const EN_TO_ZH_MAP: Record<string, string> = {
  ",": "，",
  "!": "！",
  "?": "？",
  ";": "；",
  ":": "：",
  "(": "（",
  ")": "）",
  "[": "【",
  "]": "】",
  "<": "《",
  ">": "》",
  "-": "—",
};

// The ribbon's whole-document operation leaves letters and digits unchanged.
// Selection and current paragraph conversions still support the entire ASCII range.
function punctuationWidth(input: string, full: boolean) {
  return full
    ? input.replace(/[\x20-\x2f\x3a-\x40\x5b-\x60\x7b-\x7e]/g, (ch, i: number) =>
        isDecimalPoint(input, i) ? ch : halfToFullWidthText(ch))
    : input.replace(/[\u3000\uff01-\uff0f\uff1a-\uff20\uff3b-\uff40\uff5b-\uff5e]/g, fullToHalfWidthText);
}

function isDecimalPoint(text: string, i: number) {
  return text[i] === "." && /\d/.test(text[i - 1] ?? "") && /\d/.test(text[i + 1] ?? "");
}

export function zhToEnPunctuation(input: string): string {
  return Array.from(input).map((ch) => ZH_TO_EN_MAP[ch] ?? ch).join("");
}

export function enToZhPunctuation(input: string): string {
  let out = "";
  let doubleOpen = false, singleOpen = false;
  for (let i = 0; i < input.length; i += 1) {
    const ch = input[i];
    if (ch === "." && !isDecimalPoint(input, i)) {
      out += "。";
    } else if (ch === '"') {
      out += doubleOpen ? "”" : "“";
      doubleOpen = !doubleOpen;
    } else if (ch === "'") {
      out += singleOpen ? "’" : "‘";
      singleOpen = !singleOpen;
    } else {
      out += EN_TO_ZH_MAP[ch] ?? ch;
    }
  }
  return out;
}

export function addCjkLatinSpacing(input: string): string {
  return spaceText({text: input, runs: []}, "cjkLatinSpacing").content.text;
}

const CIRCLED_DIGITS: Record<string, string> = {
  "0": "⓪", "1": "①", "2": "②", "3": "③", "4": "④", "5": "⑤", "6": "⑥", "7": "⑦", "8": "⑧", "9": "⑨",
  "一": "㊀", "二": "㊁", "三": "㊂", "四": "㊃", "五": "㊄", "六": "㊅", "七": "㊆", "八": "㊇", "九": "㊈", "十": "㊉",
};

export function convertToCircledChars(input: string): string {
  return Array.from(input).map((ch) => {
    if (CIRCLED_DIGITS[ch]) return CIRCLED_DIGITS[ch];
    const code = ch.charCodeAt(0);
    if (code >= 65 && code <= 90) return String.fromCodePoint(0x24b6 + (code - 65));
    if (code >= 97 && code <= 122) return String.fromCodePoint(0x24d0 + (code - 97));
    return ch;
  }).join("");
}

export function transformTextCase(text: string, mode: TextCaseMode): string {
  switch (mode) {
    case "upper":
      return text.toUpperCase();
    case "lower":
      return text.toLowerCase();
    case "title":
      return text.replace(/\b([a-zA-Z])([a-zA-Z]*)/g, (_, first: string, rest: string) => `${first.toUpperCase()}${rest.toLowerCase()}`);
    case "fullToHalf":
      return fullToHalfWidthText(text);
    case "halfToFull":
      return halfToFullWidthText(text);
    case "circled":
      return convertToCircledChars(text);
  }
}

/** Preserve inline run styling cleanly while keeping runs valid for Rust oo-document ([0..nextLen]). */
export function remapRunsAfterTransform(content: RichText, nextText: string, trimmedLeading = 0): RichText {
  const nextLen = Array.from(nextText).length;
  if (nextLen === 0 || content.runs.length === 0) return { text: nextText, runs: [] };
  const hasVisibleStyle = content.runs.some((run) => (
    run.style.bold
    || run.style.italic
    || run.style.underline
    || run.style.letterSpacing != null || run.style.snapToGrid != null || run.style.charScale != null || run.style.underlineStyle != null
    || run.style.strikethrough || run.style.enclosure != null || run.style.phonetic != null || run.style.fontCaps != null
    || run.style.fontFamily !== null || run.style.westernFontFamily != null
    || run.style.fontSize !== null
    || run.style.color !== null
    || run.style.highlight !== null
    || run.style.shading != null
    || run.style.verticalAlign !== null
    || Boolean(run.style.link)
  ));
  if (!hasVisibleStyle) return { text: nextText, runs: [] };

  const runs: InlineRun[] = [];
  for (const run of content.runs) {
    const start = Math.max(0, Math.min(nextLen, run.start - trimmedLeading));
    const end = Math.max(start, Math.min(nextLen, run.end - trimmedLeading));
    if (end > start) runs.push({ start, end, style: { ...run.style } });
  }
  if (runs.length === 0) return { text: nextText, runs: [] };
  // Ensure trailing newly-inserted characters stay covered by the last run with no uncovered gap.
  if (runs[0].start > 0) runs[0].start = 0;
  const last = runs[runs.length - 1];
  if (last.end < nextLen) last.end = nextLen;
  return { text: nextText, runs };
}

function isTextBlock(block: DocumentBlock): boolean {
  return block.content !== null && (
    block.kind.type === "paragraph"
    || block.kind.type === "heading"
    || block.kind.type === "quote"
    || block.kind.type === "callout"
    || block.kind.type === "todo"
  );
}

// These two buttons act immediately on the whole document. Clearing styles
// in the pane keeps paragraph layout, including the spacing set by Unify.
export function buildStylePaneCommands(model: DocumentModel, action: "unify" | "clear") {
  return action === "unify"
    ? buildFullDocAdjustCommands(model, "unifyBodyTypography")
    : clearProse(model.blocks, model.blocks.filter(isTextBlock), "styles");
}

export function buildFullDocAdjustCommands(
  model: DocumentModel,
  op: FullDocAdjustOp,
  pages?: readonly (readonly string[])[],
  scope?: AdjustmentScope,
): { commands: DocumentCommand[]; summary: string; confirmation?: { title: string; quantity: string; action?: "移除"; tail?: readonly string[] } } {
  const commands: DocumentCommand[] = [];
  const included = (blockId:string) => !scope || scope.has(targetKey({blockId}));
  const textBlocks = model.blocks.filter(block => isTextBlock(block) && included(block.id));

  switch (op) {
    case "firstLineIndent2": {
      let count = 0;
      for (const block of textBlocks) {
        if (block.kind.type === "paragraph" && !block.presentation.list && (block.presentation.firstLineIndent !== 2 || block.presentation.hangingIndent)) {
          commands.push({ type: "setBlockPresentation", blockId: block.id, patch: { firstLineIndent: 2, hangingIndent: 0 } });
          count += 1;
        }
      }
      return { commands, summary: count > 0 ? `已为 ${count} 个正文段落设置首行缩进两字符` : "没有可调整的正文段落" };
    }

    case "removeIndents": {
      for (const block of textBlocks) {
        if (!block.presentation.firstLineIndent) continue;
        commands.push({
          type: "setBlockPresentation",
          blockId: block.id,
          patch: { firstLineIndent: 0 },
        });
      }
      return { commands, summary: `已移除 ${commands.length} 个段落的首行缩进` };
    }

    case "clearAllFormat":
    case "removeAllLinks":
      return clearProse(model.blocks, textBlocks, op === "removeAllLinks" ? "links" : "format", scope);
    case "deleteEmptyParagraphs":
      return emptyBlockCommands(model, undefined, scope);
    case "deleteBlankPages":
      return emptyBlockCommands(model, pages ?? [], scope);
    case "trimLeadingSpaces":
      return transformProse(model, textBlocks, op, "删除段前空格", scope);
    case "trimAllSpaces":
      return transformProse(model, textBlocks, op, "删除文中空格", scope);
    case "cjkLatinSpacing": {
      // Layout only. Real spaces would change copied text and annotation offsets.
      for (const block of textBlocks) {
        const text = block.content?.text ?? "";
        if (!/\p{Script=Han}/u.test(text) || !/[\p{Script=Latin}\p{Nd}]/u.test(text)) continue;
        if (block.presentation.autoSpaceLatin && block.presentation.autoSpaceDigits) continue;
        commands.push({
          type: "setBlockPresentation", blockId: block.id,
          patch: { autoSpaceLatin: true, autoSpaceDigits: true },
        });
      }
      return { commands, summary: commands.length ? "已开启中英文自动间距，正文文字不变" : "没有需要调整中英文间距的段落" };
    }
    case "insertCjkSpaces":
      return transformProse(model, textBlocks, "cjkLatinSpacing", "中英文之间插入空格", scope);
    case "fullToHalfWidth":
      return transformProse(model, textBlocks, text => punctuationWidth(text, false), "全角转换为半角", scope);
    case "halfToFullWidth":
      return transformProse(model, textBlocks, text => punctuationWidth(text, true), "半角转换为全角", scope);
    case "zhToEnPunct":
      return transformProse(model, textBlocks, zhToEnPunctuation, "中文符号转换为英文", scope);
    case "enToZhPunct":
      return transformProse(model, textBlocks, enToZhPunctuation, "英文符号转换为中文", scope);

    case "addParagraphSpacing": {
      for (const block of textBlocks) {
        commands.push({
          type: "setBlockPresentation",
          blockId: block.id,
          patch: { spacingAfter: 6, lineHeight: 1.6 },
        });
      }
      return { commands, summary: `已优化 ${commands.length} 个段落的行距与段后间距` };
    }

    case "unifyBodyTypography": {
      let count = 0;
      for (const block of textBlocks) {
        if (block.kind.type !== "paragraph") continue;
        commands.push({
          type: "setBlockPresentation",
          blockId: block.id,
          patch: { lineHeight: 1.65, spacingAfter: 6 },
        });
        const len = Array.from(block.content?.text ?? "").length;
        const range = scope?.get(targetKey({ blockId: block.id }));
        if (len > 0 && (!range || range.end > range.start)) {
          commands.push({
            type: "patchInlineRange",
            blockId: block.id,
            range: range ? {start: range.start, end: range.end} : { start: 0, end: len },
            patch: { fontFamily: "PingFang SC, Microsoft YaHei, sans-serif", westernFontFamily: null, fontSize: 11 },
          });
        }
        count += 1;
      }
      return { commands, summary: count > 0 ? `已统一 ${count} 个正文段落的字体、字号与行距` : "没有可统一的正文段落" };
    }

    case "breaksToParagraphs":
      return splitParagraphCommands(model, (content, source) =>
        makeBlock(defaultId("block"), { type: "paragraph" }, content, { ...source.presentation, pageBreakBefore: false }), scope);

    case "insertBlankParagraphs": {
      const byId = new Map(model.blocks.map(block => [block.id, block]));
      let added = 0;
      let offset = 0;
      for (let i = 0; i < model.root.length - 1; i += 1) {
        const curr = byId.get(model.root[i]!);
        const next = byId.get(model.root[i + 1]!);
        const currText = curr?.content?.text.trim() ?? "";
        const nextText = next?.content?.text.trim() ?? "";
        if (currText && nextText && curr && next && included(curr.id) && included(next.id) && isTextBlock(curr) && isTextBlock(next)) {
          commands.push({
            type: "insertBlock",
            block: makeBlock(defaultId("block"), { type: "paragraph" }, { text: "", runs: [] }),
            parentId: null,
            index: i + 1 + offset,
          });
          offset += 1;
          added += 1;
        }
      }
      return { commands, summary: added > 0 ? `已在段落之间插入 ${added} 个空段` : "当前文档段落间无需额外插入空段" };
    }
  }
}

const BILINGUAL_PHRASE_MAP: ReadonlyArray<[string, string]> = [
  ["会议纪要", "Meeting Minutes"],
  ["工作日报", "Daily Work Report"],
  ["工作计划", "Work Plan"],
  ["项目里程碑", "Project Milestone"],
  ["任务清单", "Task Checklist"],
  ["个人简历", "Curriculum Vitae"],
  ["核心目标", "Core Objective"],
  ["行动项", "Action Items"],
  ["负责人", "Owner"],
  ["截止日期", "Due Date"],
  ["进行中", "In Progress"],
  ["已完成", "Completed"],
  ["待评审", "Pending Review"],
  ["已阻塞", "Blocked"],
  ["通知", "Notice"],
  ["请示", "Request for Approval"],
  ["公函", "Official Letter"],
  ["各部门", "All Departments"],
  ["关于做好", "Regarding the Implementation of"],
  ["重点工作", "Key Initiatives"],
  ["文档", "Document"],
  ["协同编辑", "Collaborative Editing"],
  ["人工智能", "Artificial Intelligence"],
];

export function translateTextLocally(source: string, direction: "zh-en" | "en-zh"): string {
  const trimmed = source.trim();
  if (!trimmed) return "";
  let out = trimmed;
  if (direction === "zh-en") {
    for (const [zh, en] of BILINGUAL_PHRASE_MAP) {
      out = out.split(zh).join(en);
    }
    if (out === trimmed) {
      return `[EN Translation] ${trimmed}`;
    }
    return out;
  }
  for (const [zh, en] of BILINGUAL_PHRASE_MAP) {
    out = out.replace(new RegExp(en.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "gi"), zh);
  }
  if (out === trimmed) {
    return `[中文译文] ${trimmed}`;
  }
  return out;
}

export function makeBlock(
  id: string,
  kind: DocumentBlock["kind"],
  content: RichText | null,
  presentation: Partial<BlockPresentation> = {},
): DocumentBlock {
  return {
    id,
    kind,
    presentation: makePresentation(presentation),
    content,
    children: [],
    data: { type: "none" },
  };
}

function todayZh(): string {
  const now = new Date();
  return `${now.getFullYear()}年${now.getMonth() + 1}月${now.getDate()}日`;
}

export function buildOfficialDividerBlock(
  dividerId: OfficialDividerId,
  nextId: (prefix: string) => string = defaultId,
): DocumentBlock {
  const red = "#D92027";
  switch (dividerId) {
    case "red-star-line":
      return makeBlock(
        nextId("block"),
        { type: "paragraph" },
        styledText("━━━━━━━━━━━━━━━━━━  ★  ━━━━━━━━━━━━━━━━━━", { color: red, bold: true, fontSize: 12 }),
        { align: "center", spacingBefore: 4, spacingAfter: 10, lineHeight: 1.2 },
      );
    case "upper-letter-line":
      return makeBlock(
        nextId("block"),
        { type: "paragraph" },
        styledText("════════════════════════════════════════════", { color: red, bold: true, fontSize: 11 }),
        { align: "center", spacingBefore: 2, spacingAfter: 8, lineHeight: 1.1 },
      );
    case "lower-letter-line":
      return makeBlock(
        nextId("block"),
        { type: "paragraph" },
        styledText("────────────────────────────────────────────", { color: "#1F2329", fontSize: 10 }),
        { align: "center", spacingBefore: 6, spacingAfter: 4, lineHeight: 1.1 },
      );
    case "red-line":
    default:
      return makeBlock(
        nextId("block"),
        { type: "paragraph" },
        styledText("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━", { color: red, bold: true, fontSize: 12 }),
        { align: "center", spacingBefore: 4, spacingAfter: 8, lineHeight: 1.2 },
      );
  }
}

export function buildOfficialLetterheadBlocks(
  letterheadId: OfficialLetterheadId,
  nextId: (prefix: string) => string = defaultId,
): DocumentBlock[] {
  const red = "#D92027";
  const year = new Date().getFullYear();
  switch (letterheadId) {
    case "up-single":
      return [
        makeBlock(nextId("block"), { type: "paragraph" }, styledText("××单位文件", { fontFamily: "Songti SC, SimSun, serif", fontSize: 28, bold: true, color: red }), { align: "center", spacingAfter: 8, lineHeight: 1.3 }),
        makeBlock(nextId("block"), { type: "paragraph" }, styledText(`×政请〔${year}〕12号　　　　　　　　　　签发人：张某某`, { fontFamily: "FangSong, STFangsong, serif", fontSize: 16 }), { align: "center", spacingAfter: 4, lineHeight: 1.5 }),
        buildOfficialDividerBlock("red-star-line", nextId),
      ];
    case "up-joint":
      return [
        makeBlock(nextId("block"), { type: "paragraph" }, styledText("××办公室  ××委员会文件", { fontFamily: "Songti SC, SimSun, serif", fontSize: 24, bold: true, color: red }), { align: "center", spacingAfter: 8, lineHeight: 1.3 }),
        makeBlock(nextId("block"), { type: "paragraph" }, styledText(`×联请〔${year}〕8号　　　　　　　签发人：张某某  李某某`, { fontFamily: "FangSong, STFangsong, serif", fontSize: 16 }), { align: "center", spacingAfter: 4, lineHeight: 1.5 }),
        buildOfficialDividerBlock("red-star-line", nextId),
      ];
    case "down-joint":
      return [
        makeBlock(nextId("block"), { type: "paragraph" }, styledText("××局  ××办公室文件", { fontFamily: "Songti SC, SimSun, serif", fontSize: 26, bold: true, color: red }), { align: "center", spacingAfter: 8, lineHeight: 1.3 }),
        makeBlock(nextId("block"), { type: "paragraph" }, styledText(`×联发〔${year}〕16号`, { fontFamily: "FangSong, STFangsong, serif", fontSize: 16 }), { align: "center", spacingAfter: 4, lineHeight: 1.5 }),
        buildOfficialDividerBlock("red-star-line", nextId),
      ];
    case "letter":
      return [
        makeBlock(nextId("block"), { type: "paragraph" }, styledText("××机构函", { fontFamily: "Songti SC, SimSun, serif", fontSize: 26, bold: true, color: red }), { align: "center", spacingAfter: 6, lineHeight: 1.3 }),
        buildOfficialDividerBlock("upper-letter-line", nextId),
        makeBlock(nextId("block"), { type: "paragraph" }, styledText(`×函〔${year}〕21号`, { fontFamily: "FangSong, STFangsong, serif", fontSize: 16 }), { align: "right", spacingAfter: 8, lineHeight: 1.5 }),
      ];
    case "order":
      return [
        makeBlock(nextId("block"), { type: "paragraph" }, styledText("××机构命令", { fontFamily: "Songti SC, SimSun, serif", fontSize: 28, bold: true, color: red }), { align: "center", spacingAfter: 8, lineHeight: 1.3 }),
        makeBlock(nextId("block"), { type: "paragraph" }, styledText("第 1 号", { fontFamily: "FangSong, STFangsong, serif", fontSize: 16 }), { align: "center", spacingAfter: 6, lineHeight: 1.5 }),
        buildOfficialDividerBlock("red-line", nextId),
      ];
    case "minutes":
      return [
        makeBlock(nextId("block"), { type: "paragraph" }, styledText("××专题会议纪要", { fontFamily: "Songti SC, SimSun, serif", fontSize: 28, bold: true, color: red }), { align: "center", spacingAfter: 6, lineHeight: 1.3 }),
        makeBlock(nextId("block"), { type: "paragraph" }, styledText(`〔${year}〕第 6 期`, { fontFamily: "FangSong, STFangsong, serif", fontSize: 16 }), { align: "center", spacingAfter: 4, lineHeight: 1.5 }),
        buildOfficialDividerBlock("red-line", nextId),
      ];
    case "down-single":
    default:
      return [
        makeBlock(nextId("block"), { type: "paragraph" }, styledText("××单位文件", { fontFamily: "Songti SC, SimSun, serif", fontSize: 28, bold: true, color: red }), { align: "center", spacingAfter: 8, lineHeight: 1.3 }),
        makeBlock(nextId("block"), { type: "paragraph" }, styledText(`×办发〔${year}〕18号`, { fontFamily: "FangSong, STFangsong, serif", fontSize: 16 }), { align: "center", spacingAfter: 4, lineHeight: 1.5 }),
        buildOfficialDividerBlock("red-star-line", nextId),
      ];
  }
}

export function buildOfficialAgencyBlocks(
  agencyId: OfficialAgencyId,
  nextId: (prefix: string) => string = defaultId,
): DocumentBlock[] {
  const dateStr = todayZh();
  if (agencyId === "joint") {
    return [
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("××单位办公室    ××综合管理部", { fontFamily: "FangSong, STFangsong, serif", fontSize: 16 }), { align: "right", spacingBefore: 16, lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText(dateStr, { fontFamily: "FangSong, STFangsong, serif", fontSize: 16 }), { align: "right", spacingAfter: 12, lineHeight: 1.75 }),
    ];
  }
  return [
    makeBlock(nextId("block"), { type: "paragraph" }, styledText("××单位办公室", { fontFamily: "FangSong, STFangsong, serif", fontSize: 16 }), { align: "right", spacingBefore: 16, lineHeight: 1.75 }),
    makeBlock(nextId("block"), { type: "paragraph" }, styledText(dateStr, { fontFamily: "FangSong, STFangsong, serif", fontSize: 16 }), { align: "right", spacingAfter: 12, lineHeight: 1.75 }),
  ];
}

export function buildOfficialColophonBlocks(
  colophonId: OfficialColophonId,
  nextId: (prefix: string) => string = defaultId,
): DocumentBlock[] {
  const dateStr = todayZh();
  if (colophonId === "multi") {
    return [
      buildOfficialDividerBlock("lower-letter-line", nextId),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("抄送：各相关部门，各直属单位，存档。", { fontFamily: "FangSong, STFangsong, serif", fontSize: 14 }), { firstLineIndent: 1, spacingAfter: 4, lineHeight: 1.6 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText(`××单位办公室　　　　　　　　　　　　　　${dateStr}印发`, { fontFamily: "FangSong, STFangsong, serif", fontSize: 14 }), { firstLineIndent: 1, spacingAfter: 4, lineHeight: 1.6 }),
      buildOfficialDividerBlock("lower-letter-line", nextId),
    ];
  }
  return [
    buildOfficialDividerBlock("lower-letter-line", nextId),
    makeBlock(nextId("block"), { type: "paragraph" }, styledText(`××单位办公室　　　　　　　　　　　　　　${dateStr}印发`, { fontFamily: "FangSong, STFangsong, serif", fontSize: 14 }), { firstLineIndent: 1, spacingAfter: 4, lineHeight: 1.6 }),
    buildOfficialDividerBlock("lower-letter-line", nextId),
  ];
}

export function buildOfficialDocTemplateCommands(
  templateId: OfficialDocTemplateId,
  parentId: string | null,
  startIndex: number,
  nextId: (prefix: string) => string = defaultId,
): { commands: DocumentCommand[]; firstBlockId: string } {
  const fangsong = "FangSong, STFangsong, serif";
  const songti = "Songti SC, SimSun, serif";
  const heiti = "Heiti SC, SimHei, sans-serif";
  const blocks: DocumentBlock[] = [];

  if (templateId === "notice") {
    blocks.push(
      ...buildOfficialLetterheadBlocks("down-single", nextId),
      makeBlock(nextId("block"), { type: "heading", level: 1 }, styledText("关于做好 2026 年度重点工作推进落实的通知", { fontFamily: songti, fontSize: 22, bold: true }), { align: "center", spacingBefore: 10, spacingAfter: 12, lineHeight: 1.4 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("各部门、各直属单位：", { fontFamily: fangsong, fontSize: 16 }), { spacingAfter: 6, lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("为进一步规范内部管理流程，确保全年目标任务高质量如期完成，经研究决定，现就有关事项通知如下：", { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, align: "justify", lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("一、明确责任分工，狠抓任务落实", { fontFamily: heiti, fontSize: 16, bold: true }), { firstLineIndent: 2, spacingBefore: 6, lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("各单位主要负责人要切实履行第一责任人职责，对照年度任务清单细化工作节点，做到责任到岗、任务到人。", { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, align: "justify", lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("二、强化督查考核，确保取得实效", { fontFamily: heiti, fontSize: 16, bold: true }), { firstLineIndent: 2, spacingBefore: 6, lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("请各部门于本月底前将阶段推进情况书面报送办公室。特此通知。", { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, align: "justify", lineHeight: 1.75 }),
      ...buildOfficialAgencyBlocks("single", nextId),
      ...buildOfficialColophonBlocks("multi", nextId),
    );
  } else if (templateId === "request") {
    blocks.push(
      ...buildOfficialLetterheadBlocks("up-single", nextId),
      makeBlock(nextId("block"), { type: "heading", level: 1 }, styledText("关于申请增加年度数字化专项预算的请示", { fontFamily: songti, fontSize: 22, bold: true }), { align: "center", spacingBefore: 10, spacingAfter: 12, lineHeight: 1.4 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("上级主管部门：", { fontFamily: fangsong, fontSize: 16 }), { spacingAfter: 6, lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("为加快推进办公协同平台全面国产化升级，经充分调研论证，拟申请增补专项建设经费，现将有关情况请示如下：", { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, align: "justify", lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("一、项目背景与必要性：当前业务增长迅速，原有文档处理系统难以满足多端并发协作需求。", { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, align: "justify", lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("二、经费测算与进度安排：预计总投入人民币 80 万元，计划于本季度内完成系统部署与验收。", { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, align: "justify", lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("妥否，请批示。", { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, spacingBefore: 6, lineHeight: 1.75 }),
      ...buildOfficialAgencyBlocks("single", nextId),
      ...buildOfficialColophonBlocks("single", nextId),
    );
  } else if (templateId === "minutes") {
    blocks.push(
      ...buildOfficialLetterheadBlocks("minutes", nextId),
      makeBlock(nextId("block"), { type: "heading", level: 1 }, styledText("年度重点项目推进专题办公会纪要", { fontFamily: songti, fontSize: 22, bold: true }), { align: "center", spacingBefore: 10, spacingAfter: 12, lineHeight: 1.4 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText(`${todayZh()}，单位负责同志主持召开专题办公会议，听取重点项目建设进展汇报，研究部署下一阶段工作。会议纪要如下：`, { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, align: "justify", lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("一、会议充分肯定前期研发与试点成效，要求继续保持高标准交付节奏。", { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, align: "justify", lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("二、会议决定成立跨部门专项推进小组，按周汇总里程碑达成情况。", { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, align: "justify", lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("出席：张某某、李某某、王某某。", { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, spacingBefore: 8, lineHeight: 1.75 }),
      ...buildOfficialColophonBlocks("multi", nextId),
    );
  } else {
    blocks.push(
      ...buildOfficialLetterheadBlocks("letter", nextId),
      makeBlock(nextId("block"), { type: "heading", level: 1 }, styledText("关于商请协助开展系统联调测试的函", { fontFamily: songti, fontSize: 22, bold: true }), { align: "center", spacingBefore: 10, spacingAfter: 12, lineHeight: 1.4 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("××合作单位：", { fontFamily: fangsong, fontSize: 16 }), { spacingAfter: 6, lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("贵单位长期以来给予我方工作的大力支持，谨致诚挚谢意。现因平台接口升级需要，商请贵单位安排技术骨干于近期共同开展联调验证工作。", { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, align: "justify", lineHeight: 1.75 }),
      makeBlock(nextId("block"), { type: "paragraph" }, styledText("盼复为荷。", { fontFamily: fangsong, fontSize: 16 }), { firstLineIndent: 2, spacingBefore: 6, lineHeight: 1.75 }),
      ...buildOfficialAgencyBlocks("single", nextId),
      ...buildOfficialColophonBlocks("single", nextId),
    );
  }

  const commands: DocumentCommand[] = blocks.map((block, offset) => ({
    type: "insertBlock",
    block,
    parentId,
    index: startIndex + offset,
  }));
  return { commands, firstBlockId: blocks[0].id };
}

/** GB/T 9704-2012 standard page setup (A4 + 37/35/28/26mm margins) & body formatting. */
export const GB9704_PAGE_SETUP: ArtifactPageSetup = {
  width: 595.28,
  height: 841.89,
  marginTop: 104.88,    // 37mm
  marginBottom: 99.21,  // 35mm
  marginLeft: 79.37,    // 28mm
  marginRight: 73.70,   // 26mm
};

export function buildGb9704FormatCommands(model: DocumentModel): { commands: DocumentCommand[]; summary: string } {
  const commands: DocumentCommand[] = [{ type: "setPageSetup", pageSetup: { ...GB9704_PAGE_SETUP } }];
  let formatted = 0;

  for (const block of model.blocks) {
    if (!block.content) continue;
    const len = Array.from(block.content.text).length;
    if (block.kind.type === "heading") {
      commands.push({
        type: "setBlockPresentation",
        blockId: block.id,
        patch: { align: block.kind.level === 1 ? "center" : "left", firstLineIndent: block.kind.level === 1 ? 0 : 2, lineHeight: 1.5 },
      });
      if (len > 0) {
        commands.push({
          type: "patchInlineRange",
          blockId: block.id,
          range: { start: 0, end: len },
          patch: {
            fontFamily: block.kind.level === 1 ? "Songti SC, SimSun, serif" : "Heiti SC, SimHei, sans-serif",
            fontSize: block.kind.level === 1 ? 22 : 16,
            bold: true,
          },
        });
      }
      formatted += 1;
    } else if (block.kind.type === "paragraph") {
      // Preserve centered official headers/document numbers/dividers and right-aligned signatures/dates.
      const isCenteredHeaderOrRule = block.presentation.align === "center";
      const isRightMeta = block.presentation.align === "right";
      if (!isCenteredHeaderOrRule && !isRightMeta) {
        commands.push({
          type: "setBlockPresentation",
          blockId: block.id,
          patch: { firstLineIndent: 2, lineHeight: 1.75, align: "justify" },
        });
        if (len > 0) {
          commands.push({
            type: "patchInlineRange",
            blockId: block.id,
            range: { start: 0, end: len },
            patch: { fontFamily: "FangSong, STFangsong, serif", fontSize: 16 },
          });
        }
        formatted += 1;
      }
    }
  }
  return { commands, summary: `已按 GB/T 9704 公文国标排版（A4，37/35/28/26mm 页边距，仿宋三号，共格式化 ${formatted} 个段落）` };
}

const COMMON_TYPO_PAIRS: ReadonlyArray<{ wrong: string; suggestion: string; label: string }> = [
  { wrong: "登陆账号", suggestion: "登录账号", label: "常见错别字：登陆 → 登录" },
  { wrong: "登陆系统", suggestion: "登录系统", label: "常见错别字：登陆 → 登录" },
  { wrong: "帐号", suggestion: "账号", label: "规范用词：帐号 → 账号" },
  { wrong: "做为", suggestion: "作为", label: "常见错别字：做为 → 作为" },
  { wrong: "即然", suggestion: "既然", label: "常见错别字：即然 → 既然" },
  { wrong: "再接再励", suggestion: "再接再厉", label: "成语纠错：再接再励 → 再接再厉" },
  { wrong: "按排", suggestion: "安排", label: "常见错别字：按排 → 安排" },
  { wrong: "必竟", suggestion: "毕竟", label: "常见错别字：必竟 → 毕竟" },
  { wrong: "报歉", suggestion: "抱歉", label: "常见错别字：报歉 → 抱歉" },
  { wrong: "精典", suggestion: "经典", label: "常见错别字：精典 → 经典" },
  { wrong: "因该", suggestion: "应该", label: "常见错别字：因该 → 应该" },
];

export function runDocumentProofread(model: DocumentModel | null): ProofreadIssue[] {
  if (!model) return [];
  const issues: ProofreadIssue[] = [];
  let seq = 0;

  for (const block of model.blocks) {
    if (!isTextBlock(block) || !block.content?.text) continue;
    const text = block.content.text;

    const push = (
      kind: ProofreadIssue["kind"],
      label: string,
      wrong: string,
      suggestion: string,
      start: number,
      end: number,
    ) => {
      seq += 1;
      const snippetStart = Math.max(0, start - 8);
      const snippetEnd = Math.min(text.length, end + 8);
      issues.push({
        id: `issue-${seq}-${block.id}-${start}`,
        blockId: block.id,
        kind,
        label,
        wrong,
        suggestion,
        excerpt: text.slice(snippetStart, snippetEnd),
        start,
        end,
      });
    };

    // 1. Common typo dictionary
    for (const entry of COMMON_TYPO_PAIRS) {
      let idx = text.indexOf(entry.wrong);
      while (idx !== -1) {
        push("typo", entry.label, entry.wrong, entry.suggestion, idx, idx + entry.wrong.length);
        idx = text.indexOf(entry.wrong, idx + entry.wrong.length);
      }
    }

    // 2. Duplicate punctuation (e.g. "，，", "。。", "！！", "？？", ",,")
    const dupPunctRe = /([，。！？；：,;!?])\1+/g;
    let m: RegExpExecArray | null;
    while ((m = dupPunctRe.exec(text)) !== null) {
      push("punctuation", `重复标点「${m[0]}」`, m[0], m[1], m.index, m.index + m[0].length);
    }

    // 3. Duplicate Chinese function characters ("的的", "是是", "了了", "在在", "和和")
    const dupCharRe = /([的是了在和与将把])\1/g;
    while ((m = dupCharRe.exec(text)) !== null) {
      push("duplicate", `叠字疑似笔误「${m[0]}」`, m[0], m[1], m.index, m.index + m[0].length);
    }

    // 4. Unmatched Chinese brackets
    const pairs: ReadonlyArray<[string, string]> = [["（", "）"], ["【", "】"], ["《", "》"]];
    for (const [open, close] of pairs) {
      const openCount = text.split(open).length - 1;
      const closeCount = text.split(close).length - 1;
      if (openCount > closeCount) {
        const lastIdx = text.lastIndexOf(open);
        push("bracket", `括号未闭合：缺少「${close}」`, text.slice(lastIdx), `${text.slice(lastIdx)}${close}`, lastIdx, text.length);
      }
    }

    // 5. Trailing spaces
    const trailingMatch = /[ \t\u3000]+$/.exec(text);
    if (trailingMatch) {
      push("whitespace", "段落末尾存在多余空格", trailingMatch[0], "", trailingMatch.index, text.length);
    }
  }

  return issues;
}

export function buildFixProofreadCommands(
  model: DocumentModel,
  issues: readonly ProofreadIssue[],
): DocumentCommand[] {
  const byBlock = new Map<string, ProofreadIssue[]>();
  for (const issue of issues) {
    const list = byBlock.get(issue.blockId) ?? [];
    list.push(issue);
    byBlock.set(issue.blockId, list);
  }
  const commands: DocumentCommand[] = [];
  for (const [blockId, blockIssues] of byBlock.entries()) {
    const block = model.blocks.find((b) => b.id === blockId);
    if (!block?.content) continue;
    // Apply from right to left so earlier indices remain valid.
    const sorted = [...blockIssues].sort((a, b) => b.start - a.start);
    let nextText = block.content.text;
    let lastStart = Number.POSITIVE_INFINITY;
    for (const item of sorted) {
      if (item.end > lastStart) continue;
      if (nextText.slice(item.start, item.end) !== item.wrong) continue;
      nextText = `${nextText.slice(0, item.start)}${item.suggestion}${nextText.slice(item.end)}`;
      lastStart = item.start;
    }
    if (nextText !== block.content.text) {
      commands.push({
        type: "replaceBlockText",
        blockId,
        content: remapRunsAfterTransform(block.content, nextText, 0),
      });
    }
  }
  return commands;
}

export interface LongImageExportOptions {
  pageBackground?: string;
  watermarkText?: string;
  watermarkOpacity?: number;
  watermarkColor?: string;
  watermarkDensity?: "dense" | "sparse";
  assetUrl?: (assetId: string) => string;
}

function loadExportImage(src: string): Promise<HTMLImageElement | null> {
  return new Promise((resolve) => {
    const img = new Image();
    img.crossOrigin = "anonymous";
    img.onload = () => resolve(img);
    img.onerror = () => resolve(null);
    img.src = src;
  });
}

/** Renders the current DocumentModel onto a crisp 2x HiDPI PNG long image and downloads it. */
export async function exportDocumentToLongPng(
  title: string,
  model: DocumentModel,
  options: LongImageExportOptions = {},
): Promise<boolean> {
  if (typeof document === "undefined") return false;
  const pageWidth = 794;
  const padX = 64;
  const padY = 56;
  const contentWidth = pageWidth - padX * 2;
  const dpr = 2;

  const measureCanvas = document.createElement("canvas");
  const mctx = measureCanvas.getContext("2d");
  if (!mctx) return false;

  interface SignatureRenderItem {
    x: number;
    y: number;
    w: number;
    h: number;
    signer: string;
    signedAt: string;
    strokes: string[];
    inkColor: string;
    strokeWidth: number;
    viewBox: [number, number];
  }

  interface ImageRenderItem {
    img: HTMLImageElement;
    x: number;
    y: number;
    w: number;
    h: number;
  }

  interface RenderLine {
    text: string;
    font: string;
    color: string;
    x: number;
    y: number;
    align: CanvasTextAlign;
    bg?: { x: number; y: number; w: number; h: number; fill: string; border?: string };
    rule?: { y: number; color: string };
    leader?: DrawingLeader;
    signature?: SignatureRenderItem;
    image?: ImageRenderItem;
    shape?: { settings: ShapeSettings; w: number; h: number };
  }

  const wrapLines = (text: string, font: string, available: (line: number) => number, anywhere = false) => {
    mctx.font = font;
    return drawingLines(text, (ch) => mctx.measureText(ch).width, available, Infinity, anywhere);
  };

  let overlayBottom=0;
  const drawings = new Map<string,{left:number;top:number;width:number;height:number;settings:ShapeSettings;section:number}>();
  const starts = new Set(model.pageSemantics.sections.map(s=>s.startBlockId));
  const sectionById = new Map<string,number>();
  let section=0;
  for (const id of model.root) {
    if (starts.has(id)) section++;
    sectionById.set(id,section);
  }
  const renderLines: RenderLine[] = [];
  let cursorY = padY;

  // Title header
  const titleFont = '700 22px "PingFang SC", "Microsoft YaHei", sans-serif';
  for (const line of wrapLines(title || "未命名文档", titleFont, () => contentWidth)) {
    renderLines.push({ text: line, font: titleFont, color: "#111827", x: padX, y: cursorY + 22, align: "left" });
    cursorY += 32;
  }
  renderLines.push({ text: "", font: titleFont, color: "#E5E7EB", x: padX, y: cursorY + 6, align: "left", rule: { y: cursorY + 6, color: "#E5E7EB" } });
  cursorY += 24;

  const blocksMap = new Map(model.blocks.map((b) => [b.id, b]));
  const orderedBlocks: DocumentBlock[] = [];
  const walk = (ids: readonly string[]) => {
    for (const id of ids) {
      const b = blocksMap.get(id);
      if (!b) continue;
      orderedBlocks.push(b);
      if (b.children.length > 0) walk(b.children);
    }
  };
  walk(model.root);
  const ordinals = listOrdinals(model.root, blocksMap);

  // Preload image assets referenced by image blocks so they render cleanly into the PNG.
  const loadedImages = new Map<string, HTMLImageElement>();
  if (options.assetUrl) {
    const assetIds = Array.from(
      new Set(
        orderedBlocks
          .filter((b): b is DocumentBlock & { data: { type: "image"; data: { assetId: string } } } => b.data.type === "image")
          .map((b) => b.data.data.assetId),
      ),
    );
    await Promise.all(
      assetIds.map(async (assetId) => {
        const img = await loadExportImage(options.assetUrl!(assetId));
        if (img) loadedImages.set(assetId, img);
      }),
    );
  }

  let floating: { bottom: number; width: number; left: boolean } | undefined;
  for (const block of orderedBlocks) {
    if (floating && (cursorY >= floating.bottom || block.kind.type !== "paragraph" || block.presentation.list || block.presentation.pageBreakBefore)) {
      cursorY = Math.max(cursorY, floating.bottom);
      floating = undefined;
    }
    if (block.kind.type === "divider") {
      renderLines.push({ text: "", font: titleFont, color: "#D1D5DB", x: padX, y: cursorY + 10, align: "left", rule: { y: cursorY + 10, color: "#D1D5DB" } });
      cursorY += 22;
      continue;
    }
    if (block.data.type === "image") {
      const img = loadedImages.get(block.data.data.assetId);
      if (img && img.naturalWidth > 0 && img.naturalHeight > 0) {
        const { size, placement } = block.data.data;
        const w = size.width ?? (size.height ?? img.naturalHeight) * img.naturalWidth / img.naturalHeight;
        const h = size.height ?? w * img.naturalHeight / img.naturalWidth;
        const ratio = Math.min(contentWidth / w, 420 / h, 1);
        const drawW = Math.round(w * ratio);
        const drawH = Math.round(h * ratio);
        const indent = Math.max(0, Math.min(placement.offsetX, contentWidth - drawW));
        const side = placement.wrapSide;
        const drawX = Math.round(padX + (side === "right" ? contentWidth - drawW : side ? indent : (contentWidth - drawW) / 2));
        const drawY = cursorY + (side ? Math.max(0, placement.offsetY) : 0);
        renderLines.push({
          text: "",
          font: titleFont,
          color: "#111827",
          x: drawX,
          y: drawY,
          align: "left",
          image: { img, x: drawX, y: drawY, w: drawW, h: drawH },
        });
        if (side && contentWidth - drawW - indent >= 108) {
          floating = { bottom: drawY + drawH + 8, width: drawW + indent + 12, left: side === "left" };
        } else cursorY = drawY + drawH + 14;
      }
      continue;
    }
    if (block.data.type === "extension" && block.data.data.typeId === "oo.shape") {
      const settings = shapeSettings(block.data.data.raw);
      const side = settings.angle % 180 !== 0;
      const width = side ? settings.height : settings.width;
      const height = side ? settings.width : settings.height;
      const scale = Math.min(1, contentWidth / width);
      const w = width * scale, h = height * scale;
      const offset = settings.align === "left" ? 0 : settings.align === "right" ? 1 : 0.5;
      cursorY += settings.offsetY;
      let x=padX + (contentWidth - w) * offset + Math.min(settings.offsetX, contentWidth - w);
      let y=cursorY;
      if (settings.floating) {
        const area={left:padX,top:cursorY,width:contentWidth,height:h};
        const d=anchorOffset(settings.floating,w,h,area,
          {...area,top:padY,height:1000},{left:0,top:0,width:pageWidth,height:1123});
        x=padX+d.x;
        y+=d.y;
        overlayBottom=Math.max(overlayBottom,y+h);
      }
      const scope=sectionById.get(block.id);
      if (scope !== undefined) drawings.set(block.id,{left:x,top:y,width:w,height:h,settings,section:scope});
      renderLines.push({
        text: "", font: titleFont, color: settings.ink,
        x, y, align: "left",
        shape: { settings, w, h },
      });
      if (settings.floating) continue;
      if (settings.wrapSide !== "none" && contentWidth - w >= 76) {
        floating = { bottom: cursorY + h + 8, width: w + 12, left: settings.wrapSide === "left" };
      } else cursorY += h + 14;
      continue;
    }
    if (block.data.type === "extension" && block.data.data.typeId === "oo.signature") {
      const raw = block.data.data.raw && typeof block.data.data.raw === "object"
        ? (block.data.data.raw as Record<string, unknown>)
        : {};
      const signer = typeof raw.signer === "string" && raw.signer.trim() ? raw.signer.trim() : "签署人";
      const signedAt = typeof raw.signedAt === "string" ? raw.signedAt : "";
      const strokes = Array.isArray(raw.strokes)
        ? raw.strokes.filter((s): s is string => typeof s === "string" && s.trim().length > 0)
        : [];
      const inkColor = typeof raw.inkColor === "string" && /^#([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/.test(raw.inkColor)
        ? raw.inkColor
        : "#111827";
      const strokeWidth = typeof raw.strokeWidth === "number" && Number.isFinite(raw.strokeWidth)
        ? Math.max(1.2, Math.min(8, raw.strokeWidth))
        : 2.6;
      const viewBox: [number, number] =
        Array.isArray(raw.viewBox)
        && raw.viewBox.length === 2
        && typeof raw.viewBox[0] === "number"
        && typeof raw.viewBox[1] === "number"
        && raw.viewBox[0] > 10
        && raw.viewBox[1] > 10
          ? [raw.viewBox[0], raw.viewBox[1]]
          : [320, 88];
      const cardH = 166;
      renderLines.push({
        text: "",
        font: titleFont,
        color: "#111827",
        x: padX,
        y: cursorY,
        align: "left",
        signature: {
          x: padX,
          y: cursorY,
          w: contentWidth,
          h: cardH,
          signer,
          signedAt,
          strokes,
          inkColor,
          strokeWidth,
          viewBox,
        },
      });
      cursorY += cardH + 16;
      continue;
    }
    if (block.kind.type === "table" && block.data.type === "table") {
      const rows = block.data.data.rows;
      const cols = Math.max(1, block.data.data.columns.length);
      const colW = contentWidth / cols;
      const rowH = 32;
      const tableTop = cursorY;
      renderLines.push({
        text: "",
        font: '400 13px "PingFang SC", sans-serif',
        color: "#1F2937",
        x: padX,
        y: tableTop,
        align: "left",
        bg: { x: padX, y: tableTop, w: contentWidth, h: rows.length * rowH, fill: "#FFFFFF", border: "#CBD5E1" },
      });
      for (let r = 0; r < rows.length; r += 1) {
        const row = rows[r];
        for (let c = 0; c < cols; c += 1) {
          const cellText = (row.cells[c]?.content.text ?? "").slice(0, 24);
          renderLines.push({
            text: cellText,
            font: r === 0 ? '600 13px "PingFang SC", sans-serif' : '400 13px "PingFang SC", sans-serif',
            color: "#1F2937",
            x: padX + c * colW + 8,
            y: tableTop + r * rowH + 21,
            align: "left",
          });
        }
      }
      cursorY += rows.length * rowH + 16;
      continue;
    }

    let text = block.content?.text ?? "";
    if (!text && block.data.type === "extension") {
      const ext = block.data.data;
      if (ext.typeId === "oo.formula" && ext.raw && typeof ext.raw === "object" && "latex" in ext.raw) {
        text = `[公式] ${String((ext.raw as { latex?: unknown }).latex ?? "")}`;
      } else if (ext.typeId === "oo.countdown" && ext.raw && typeof ext.raw === "object") {
        const raw = ext.raw as { title?: string; targetDate?: string };
        text = `[倒计时] ${raw.title ?? "里程碑"} · 目标日期 ${raw.targetDate ?? ""}`;
      } else if (ext.typeId === "oo.control" && ext.raw && typeof ext.raw === "object") {
        const raw = ext.raw as { label?: string; value?: string };
        text = `[${raw.label ?? "控件"}] ${raw.value ?? ""}`;
      } else if (ext.typeId === "oo.toc") {
        const toc = readTocSettings(ext.raw);
        text = toc.title;
        for (const heading of orderedBlocks) {
          const level = effectiveOutlineLevel(heading);
          if (!heading.content || !level || level > toc.maxLevel) continue;
          const pad = toc.indent ? "　".repeat(level - 1) : "";
          text += "\n" + pad + (heading.content?.text.trim() || "未命名标题");
        }
      } else {
        continue;
      }
    }

    let fontSize = 14;
    let weight = "400";
    let color = "#1F2329";
    let prefix = "";
    let leftPad = 0;
    let lineH = 24;

    if (block.kind.type === "heading") {
      const level = typeof block.kind.level === "number" ? block.kind.level : 1;
      fontSize = Math.max(15, 23 - level * 2);
      weight = "700";
      lineH = fontSize + 12;
      cursorY += 8;
    } else if (block.kind.type === "todo") {
      const checked = block.data.type === "todo" && block.data.data.checked;
      prefix = checked ? "☑ " : "☐ ";
    } else if (block.kind.type === "quote") {
      color = "#4B5563";
      leftPad = 14;
    } else if (block.kind.type === "callout") {
      leftPad = 14;
    } else if (block.kind.type === "code") {
      leftPad = 12;
    } else if (block.presentation.list) {
      prefix = listLabel(block.presentation.list, ordinals.get(block.id)) + " ";
      const def = block.presentation.list.levels?.[block.presentation.list.level];
      leftPad = def ? def.indent / 15 : 12 + 20 * block.presentation.list.level;
      if (def?.suffix === "nothing") prefix = prefix.trimEnd();
    }

    const firstColor = block.content?.runs[0]?.style.color;
    if (firstColor) color = firstColor;
    const fontFamily = block.kind.type === "code" ? '"SFMono-Regular", Menlo, monospace' : '"PingFang SC", "Microsoft YaHei", sans-serif';
    const font = `${weight} ${fontSize}px ${fontFamily}`;
    const indentPx = (block.presentation.firstLineIndent ?? 0) * fontSize;
    const inset = (y: number) => floating && y < floating.bottom ? floating.width : 0;
    const available = (row: number) => contentWidth - leftPad * 2 - inset(cursorY + row * lineH);
    const anywhere = block.presentation.wordBreak === true;
    const label = prefix + text;
    mctx.font = font;
    const wrapped = label.includes("\t") && block.kind.type !== "code"
      ? drawingTabLines(label, (value) => mctx.measureText(value).width, available, {
          stops: block.presentation.tabStops,
          interval: model.pageSemantics.defaultTabStopTwips,
          fontSize,
          indent: block.presentation.align === "left" ? indentPx : 0,
          anywhere,
        })
      : wrapLines(label, font, (row) => available(row) - (row === 0 ? Math.max(0, indentPx) : 0), anywhere);

    const blockTop = cursorY;
    const blockH = wrapped.length * lineH + (block.kind.type === "callout" || block.kind.type === "code" ? 16 : 0);
    if (block.kind.type === "callout") {
      renderLines.push({
        text: "",
        font,
        color,
        x: padX,
        y: blockTop,
        align: "left",
        bg: { x: padX, y: blockTop, w: contentWidth, h: blockH, fill: "#FEFCE8", border: "#FDE047" },
      });
      cursorY += 8;
    } else if (block.kind.type === "code") {
      renderLines.push({
        text: "",
        font,
        color,
        x: padX,
        y: blockTop,
        align: "left",
        bg: { x: padX, y: blockTop, w: contentWidth, h: blockH, fill: "#F3F4F6", border: "#E5E7EB" },
      });
      cursorY += 8;
    }

    const align = block.presentation.align === "center" ? "center" : block.presentation.align === "right" ? "right" : "left";
    const baseX = align === "center" ? pageWidth / 2 : align === "right" ? pageWidth - padX : padX + leftPad;
    wrapped.forEach((line, idx) => {
      const gap = inset(cursorY);
      const shift = floating?.left ? gap : 0;
      const x = baseX + shift - (align === "center" ? gap / 2 : align === "right" ? gap : 0)
        + (align === "left" && idx === 0 ? indentPx : 0);
      const y = cursorY + fontSize + 4;
      if (typeof line === "string") {
        renderLines.push({ text: line, font, color, x, y, align });
      } else {
        const start = align === "left" ? baseX + shift : x - line.width / (align === "center" ? 2 : 1);
        for (const part of line.fragments) {
          renderLines.push({ ...part, font, color, x: start + part.x, y, align: "left" });
        }
      }
      cursorY += lineH;
    });
    cursorY += block.kind.type === "callout" || block.kind.type === "code" ? 14 : 6;
  }

  const totalHeight = Math.max(420, Math.max(cursorY, overlayBottom, floating?.bottom ?? 0) + padY);
  const canvas = document.createElement("canvas");
  canvas.width = pageWidth * dpr;
  canvas.height = totalHeight * dpr;
  const ctx = canvas.getContext("2d");
  if (!ctx) return false;

  ctx.scale(dpr, dpr);
  ctx.fillStyle = options.pageBackground || "#FFFFFF";
  ctx.fillRect(0, 0, pageWidth, totalHeight);

  const depth=(item:RenderLine)=>item.shape?.settings.floating?zIndex(item.shape.settings.floating):0;
  if (overlayBottom) renderLines.sort((a,b)=>depth(a)-depth(b));
  for (const item of renderLines) {
    if (item.bg) {
      ctx.fillStyle = item.bg.fill;
      ctx.fillRect(item.bg.x, item.bg.y, item.bg.w, item.bg.h);
      if (item.bg.border) {
        ctx.strokeStyle = item.bg.border;
        ctx.lineWidth = 1;
        ctx.strokeRect(item.bg.x, item.bg.y, item.bg.w, item.bg.h);
      }
    }
    if (item.rule) {
      ctx.strokeStyle = item.rule.color;
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.moveTo(padX, item.rule.y);
      ctx.lineTo(pageWidth - padX, item.rule.y);
      ctx.stroke();
    }
    if (item.shape) {
      const { settings, w, h } = item.shape;
      try {
        await drawShape(ctx, shapeSvg(settings), item.x, item.y, w, h);
      } catch {
        return false;
      }
    }
    if (item.image) {
      ctx.drawImage(item.image.img, item.image.x, item.image.y, item.image.w, item.image.h);
    }
    if (item.signature) {
      const sig = item.signature;
      ctx.save();
      // Card container
      ctx.fillStyle = "#F8FAFC";
      ctx.strokeStyle = "#CBD5E1";
      ctx.lineWidth = 1;
      ctx.beginPath();
      ctx.roundRect?.(sig.x, sig.y, sig.w, sig.h, 10);
      if (!ctx.roundRect) ctx.rect(sig.x, sig.y, sig.w, sig.h);
      ctx.fill();
      ctx.stroke();

      // Header row: badge + signer + date
      ctx.fillStyle = "#E0E7FF";
      ctx.beginPath();
      ctx.roundRect?.(sig.x + 14, sig.y + 12, 62, 20, 10);
      if (!ctx.roundRect) ctx.rect(sig.x + 14, sig.y + 12, 62, 20);
      ctx.fill();
      ctx.fillStyle = "#4338CA";
      ctx.font = '600 11px "PingFang SC", "Microsoft YaHei", sans-serif';
      ctx.textAlign = "center";
      ctx.fillText("电子签名", sig.x + 45, sig.y + 26);

      ctx.fillStyle = "#1E293B";
      ctx.font = '600 13px "PingFang SC", "Microsoft YaHei", sans-serif';
      ctx.textAlign = "left";
      ctx.fillText(sig.signer, sig.x + 86, sig.y + 27);

      if (sig.signedAt) {
        ctx.fillStyle = "#64748B";
        ctx.font = '400 12px "PingFang SC", "Microsoft YaHei", sans-serif';
        ctx.textAlign = "right";
        ctx.fillText(`签署日期：${sig.signedAt}`, sig.x + sig.w - 14, sig.y + 27);
      }

      // Inner white signature pad
      const padBoxX = sig.x + 14;
      const padBoxY = sig.y + 42;
      const padBoxW = sig.w - 28;
      const padBoxH = sig.h - 54;
      ctx.fillStyle = "#FFFFFF";
      ctx.strokeStyle = "#CBD5E1";
      ctx.setLineDash([4, 4]);
      ctx.fillRect(padBoxX, padBoxY, padBoxW, padBoxH);
      ctx.strokeRect(padBoxX, padBoxY, padBoxW, padBoxH);
      ctx.setLineDash([]);

      // Draw actual handwritten vector strokes scaled uniformly into the pad
      if (sig.strokes.length > 0 && typeof Path2D !== "undefined") {
        const [vw, vh] = sig.viewBox;
        const innerPadX = 12;
        const innerPadY = 8;
        const scale = Math.min((padBoxW - innerPadX * 2) / vw, (padBoxH - innerPadY * 2) / vh);
        const offsetX = padBoxX + (padBoxW - vw * scale) / 2;
        const offsetY = padBoxY + (padBoxH - vh * scale) / 2;
        ctx.save();
        ctx.beginPath();
        ctx.rect(padBoxX, padBoxY, padBoxW, padBoxH);
        ctx.clip();
        ctx.translate(offsetX, offsetY);
        ctx.scale(scale, scale);
        ctx.strokeStyle = sig.inkColor;
        ctx.lineWidth = sig.strokeWidth;
        ctx.lineCap = "round";
        ctx.lineJoin = "round";
        for (const d of sig.strokes) {
          try {
            ctx.stroke(new Path2D(d));
          } catch {
            // Skip malformed stroke strings cleanly.
          }
        }
        ctx.restore();
      } else {
        ctx.fillStyle = "#94A3B8";
        ctx.font = '400 13px "PingFang SC", "Microsoft YaHei", sans-serif';
        ctx.textAlign = "center";
        ctx.fillText(sig.signer, padBoxX + padBoxW / 2, padBoxY + padBoxH / 2 + 5);
      }
      ctx.restore();
    }
    if (item.leader) drawTabLeader(ctx, item.leader, item.x, item.y, item.color);
    if (item.text) {
      ctx.font = item.font;
      ctx.fillStyle = item.color;
      ctx.textAlign = item.align;
      ctx.fillText(item.text, item.x, item.y);
    }
  }

  for (const [id,from] of drawings) {
    for (const link of connections(id,from.settings.raw.connections)) {
      const to = drawings.get(link.target);
      if (!to || to.section!==from.section) continue;
      const points = route(from,to,link);
      const end=points.at(-1)!;
      const prior=points.slice().reverse().find(p=>p.x!==end.x||p.y!==end.y);
      if (!prior) continue;
      ctx.save();
      ctx.strokeStyle=ctx.fillStyle=from.settings.stroke;
      ctx.lineWidth=2;
      ctx.lineJoin="round";
      ctx.beginPath();
      for (const point of points) ctx.lineTo(point.x,point.y);
      ctx.stroke();
      ctx.translate(end.x,end.y);
      ctx.rotate(Math.atan2(end.y-prior.y,end.x-prior.x));
      ctx.beginPath();
      ctx.moveTo(0,0);
      ctx.lineTo(-9,4);
      ctx.lineTo(-9,-4);
      ctx.fill();
      ctx.restore();
    }
  }

  if (options.watermarkText?.trim()) {
    ctx.save();
    ctx.fillStyle = options.watermarkColor ?? "#64748B";
    ctx.globalAlpha = options.watermarkOpacity ?? 0.14;
    const dense = options.watermarkDensity === "dense";
    ctx.font = '600 24px "PingFang SC", sans-serif';
    ctx.textAlign = "center";
    for (let y = 120; y < totalHeight; y += dense ? 150 : 220) {
      for (let x = 160; x < pageWidth; x += dense ? 210 : 300) {
        ctx.save();
        ctx.translate(x, y);
        ctx.rotate(-Math.PI / 6);
        ctx.fillText(options.watermarkText, 0, 0, dense ? 200 : 290);
        ctx.restore();
      }
    }
    ctx.restore();
  }

  const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, "image/png"));
  if (!blob) return false;
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = `${title || "文档"}-长图.png`;
  startFileDownload(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return true;
}
