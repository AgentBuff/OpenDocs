import type { CodeLanguage, DocumentBlockKind, InlineStyle, RichText } from "@open-office/schema/artifact";
import { sliceRichText, concatRichText } from "../richText.js";

export type BlockMarkdownTrigger =
  | { type: "heading"; level: 1 | 2 | 3 | 4 | 5 | 6; rest: RichText }
  | { type: "list"; kind: "bullet" | "ordered"; rest: RichText }
  | { type: "todo"; checked: boolean; rest: RichText }
  | { type: "quote"; rest: RichText }
  | { type: "callout"; rest: RichText }
  | { type: "divider" }
  | { type: "code"; language: CodeLanguage };

const CODE_LANG_ALIASES: Record<string, CodeLanguage> = {
  js: "javascript",
  javascript: "javascript",
  ts: "typescript",
  typescript: "typescript",
  py: "python",
  python: "python",
  rs: "rust",
  rust: "rust",
  java: "java",
  json: "json",
  html: "html",
  css: "css",
  sql: "sql",
  sh: "bash",
  bash: "bash",
  shell: "bash",
  md: "markdown",
  markdown: "markdown",
  txt: "plainText",
  text: "plainText",
};

/**
 * Detect block-level Markdown shortcut prefixes on a plain paragraph block.
 * Mirrors Tencent Docs' live Markdown input (e.g. `# `, `- `, `1. `, `[] `, `> `, `!! `, `---`, ```` ```ts ````).
 */
export function detectBlockMarkdownTrigger(
  blockKind: DocumentBlockKind,
  hasList: boolean,
  content: RichText,
  reason: "input" | "enter",
): BlockMarkdownTrigger | null {
  if (blockKind.type !== "paragraph" || hasList) return null;
  const text = content.text;
  if (!text) return null;

  // Normalize non-breaking spaces produced by contentEditable
  const normalized = text.replace(/\u00a0/g, " ");
  const totalChars = Array.from(text).length;

  // Heading: `# ` through `###### `
  const headingMatch = /^(#{1,6}) /.exec(normalized);
  if (headingMatch) {
    const level = headingMatch[1].length as 1 | 2 | 3 | 4 | 5 | 6;
    const prefixLen = headingMatch[0].length;
    return { type: "heading", level, rest: sliceRichText(content, prefixLen, totalChars) };
  }

  // Todo: `[] `, `[ ] `, `[x] `, `[X] `
  const todoMatch = /^\[([ xX]?)\] /.exec(normalized);
  if (todoMatch) {
    const checked = todoMatch[1].toLowerCase() === "x";
    const prefixLen = todoMatch[0].length;
    return { type: "todo", checked, rest: sliceRichText(content, prefixLen, totalChars) };
  }

  // Bullet list: `- `, `* `, `+ `
  const bulletMatch = /^([-*+]) /.exec(normalized);
  if (bulletMatch) {
    return { type: "list", kind: "bullet", rest: sliceRichText(content, 2, totalChars) };
  }

  // Ordered list: `1. ` (or any digits + `. `)
  const orderedMatch = /^(\d+)\. /.exec(normalized);
  if (orderedMatch) {
    const prefixLen = orderedMatch[0].length;
    return { type: "list", kind: "ordered", rest: sliceRichText(content, prefixLen, totalChars) };
  }

  // Quote: `> `
  if (normalized.startsWith("> ")) {
    return { type: "quote", rest: sliceRichText(content, 2, totalChars) };
  }

  // Callout: `!! `
  if (normalized.startsWith("!! ")) {
    return { type: "callout", rest: sliceRichText(content, 3, totalChars) };
  }

  // Divider: `---` or `***` (trigger on `--- ` / `*** ` or on Enter when exact)
  const trimmed = normalized.trim();
  if ((trimmed === "---" || trimmed === "***") && (reason === "enter" || normalized.endsWith(" "))) {
    return { type: "divider" };
  }

  // Code block fence: ```` ``` ```` or ```` ```lang ```` (on Space or Enter)
  const fenceMatch = /^```([a-zA-Z0-9_-]*)( ?)$/.exec(normalized);
  if (fenceMatch && (reason === "enter" || fenceMatch[2] === " ")) {
    const rawLang = fenceMatch[1].toLowerCase();
    const language = CODE_LANG_ALIASES[rawLang] ?? (rawLang ? (rawLang as CodeLanguage) : "plainText");
    return { type: "code", language };
  }

  return null;
}

export interface InlineMarkdownResult {
  content: RichText;
  caretOffset: number;
  clearAttrs: Record<string, boolean>;
}

/**
 * Detect inline Markdown delimiters (`**bold**`, `~~strike~~`, `*italic*`)
 * ending right at the current caret offset, converting them into canonical RichText runs.
 */
export function detectInlineMarkdownShortcut(
  content: RichText,
  caretOffset: number,
): InlineMarkdownResult | null {
  const chars = Array.from(content.text);
  if (caretOffset < 3 || caretOffset > chars.length) return null;
  const before = chars.slice(0, caretOffset).join("");

  const rules: Array<{ regex: RegExp; delimLen: number; style: Partial<InlineStyle> }> = [
    { regex: /(?:^|[^*])\*\*([^\s*][^*]*?[^\s*]|[^\s*])\*\*$/, delimLen: 2, style: { bold: true } },
    { regex: /(?:^|[^~])~~([^\s~][^~]*?[^\s~]|[^\s~])~~$/, delimLen: 2, style: { strikethrough: true } },
    { regex: /(?:^|[^*])\*([^\s*][^*]*?[^\s*]|[^\s*])\*$/, delimLen: 1, style: { italic: true } },
  ];

  for (const rule of rules) {
    const match = rule.regex.exec(before);
    if (!match) continue;
    const innerText = match[1];
    const tokenChars = Array.from(innerText).length + rule.delimLen * 2;
    const tokenStart = caretOffset - tokenChars;
    const innerStart = tokenStart + rule.delimLen;
    const innerEnd = caretOffset - rule.delimLen;
    const prefix = sliceRichText(content, 0, tokenStart);
    const middleRaw = sliceRichText(content, innerStart, innerEnd);
    const suffix = sliceRichText(content, caretOffset, chars.length);

    const baseStyle: InlineStyle = {
      bold: false,
      italic: false,
      underline: false,
      strikethrough: false,
      fontFamily: null,
      fontSize: null,
      color: null,
      highlight: null,
      verticalAlign: null,
    };
    const middleLen = Array.from(middleRaw.text).length;
    const styledMiddle: RichText = {
      text: middleRaw.text,
      runs: middleRaw.runs.length > 0
        ? middleRaw.runs.map((run) => ({ ...run, style: { ...run.style, ...rule.style } }))
        : [{ start: 0, end: middleLen, style: { ...baseStyle, ...rule.style } }],
    };

    const clearAttrs: Record<string, boolean> = {};
    if (rule.style.bold) clearAttrs.bold = false;
    if (rule.style.italic) clearAttrs.italic = false;
    if (rule.style.strikethrough) clearAttrs.strikethrough = false;

    const nextContent = concatRichText(concatRichText(prefix, styledMiddle), suffix);
    return {
      content: nextContent,
      caretOffset: tokenStart + middleLen,
      clearAttrs,
    };
  }

  return null;
}
