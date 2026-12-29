import type { CSSProperties } from "react";
import type { DocumentBlockKind } from "@open-office/schema/artifact";
import styles from "../../../../../shared/document-styles.json" with { type: "json" };

export const HEADING_LEVELS = [1, 2, 3, 4, 5, 6, 7, 8, 9] as const;

const headingPoints = [18, 16, 14, 12, 11, 11, 11, 11, 11];

export function headingCss(level: number): CSSProperties {
  return { fontSize: (headingPoints[level - 1] ?? 11) + "pt", fontWeight: 700 };
}

const byName = new Map(styles.map(style => [style.id, style]));

export function isQuickStyle(name?: string): name is string {
  return typeof name === "string" && byName.has(name);
}

// These entries replace one another's typeface effects. Paragraph defaults,
// links and unrelated direct formatting are independent of this choice.
const characterStyles = new Set([
  "AgentBuffSubtleEmphasis", "AgentBuffEmphasis", "AgentBuffIntenseEmphasis",
  "AgentBuffStrong", "AgentBuffSubtleReference", "AgentBuffIntenseReference", "AgentBuffBookTitle",
]);

export function quickInlinePatch(name?: string) {
  if (!name || !characterStyles.has(name)) return;
  const style = byName.get(name);
  if (!style) return;
  return {
    bold: !!style.bold,
    italic: !!style.italic,
    // The inline model uses CSS pixels (15 twips per pixel at 96 dpi).
    letterSpacing: style.spacingTwips == null ? null : style.spacingTwips / 15,
    fontCaps: style.smallCaps ? "smallCaps" as const : null,
    color: style.color ?? null,
  };
}

export function paragraphStyleKey(kind: DocumentBlockKind, name?: string) {
  if (kind.type === "heading") return `heading-${kind.level}`;
  return kind.type === "paragraph" && isQuickStyle(name) ? name : kind.type;
}

/** Paragraph defaults are inherited by text runs unless they have direct formatting. */
export function namedStyleCss(name?: string): CSSProperties {
  const style = name && byName.get(name);
  if (!style) return {};
  return {
    color: style.color,
    fontSize: style.size ? style.size + "pt" : undefined,
    fontWeight: style.bold ? 700 : undefined,
    fontStyle: style.italic ? "italic" : undefined,
    letterSpacing: style.spacingTwips == null ? undefined : style.spacingTwips / 15,
    fontVariant: style.smallCaps ? "small-caps" : undefined,
    borderInlineStart: style.rule ? "3px solid currentColor" : undefined,
  };
}

export const STYLE_GALLERY_ITEMS: ReadonlyArray<{
  key: string;
  label: string;
  kind: DocumentBlockKind;
  namedStyle?: string;
  sample: string;
  fontSize: number;
  fontWeight: number;
  italic?: boolean;
  accent?: string;
  character?: boolean;
}> = [
  { key: "paragraph", label: "正文", kind: { type: "paragraph" }, sample: "正文 Aa", fontSize: 13, fontWeight: 400 },
  ...HEADING_LEVELS.map(level => ({
    key: `heading-${level}`, label: `标题 ${level}`, kind: { type: "heading" as const, level },
    sample: `标题 ${level}`, fontSize: [17, 15.5, 14, 13.5, 13, 12.5, 12, 12, 12][level - 1], fontWeight: level <= 2 ? 700 : 600,
  })),
  ...styles.map(style => ({
    character: characterStyles.has(style.id),
    key: style.id, namedStyle: style.id, label: style.label, kind: { type: "paragraph" as const },
    sample: style.smallCaps ? "参考 Abc" : style.label + " Aa", fontSize: Math.min(18, style.size ?? 13),
    fontWeight: style.bold ? 700 : 400, italic: style.italic, accent: style.color,
  })),
  { key: "quote", label: "引用块", kind: { type: "quote" }, sample: "引用文本", fontSize: 12.5, fontWeight: 400, italic: true, accent: "var(--oo-color-text-secondary)" },
  { key: "callout", label: "高亮块", kind: { type: "callout" }, sample: "重点高亮", fontSize: 12.5, fontWeight: 500, accent: "var(--oo-color-warning)" },
  { key: "code", label: "代码块", kind: { type: "code" }, sample: "</> 代码", fontSize: 12, fontWeight: 500, accent: "var(--oo-color-accent)" },
  { key: "todo", label: "待办事项", kind: { type: "todo" }, sample: "☑ 待办", fontSize: 12.5, fontWeight: 500, accent: "var(--oo-color-success)" },
];
