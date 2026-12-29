import { createContext } from "react";
import type { DocumentTocItem } from "@open-office/document-engine";
import type { DocumentBlock, DocumentModel } from "@open-office/schema/artifact";

/** Resolve the navigation depth for DOM projections. Zero is body text. */
export function effectiveOutlineLevel(block: DocumentBlock): number {
  return block.presentation.outlineLevel ??
    (block.kind.type === "heading" && typeof block.kind.level === "number" ? block.kind.level : 0);
}

export const tocFonts = ["宋体", "黑体", "微软雅黑", "楷体", "仿宋", "Arial", "Times New Roman"] as const;
export const tocLeaders = { dotted: "点线", dashed: "虚线", solid: "实线", none: "无" };
export interface TocSettings {
  font?: typeof tocFonts[number];
  leader?: keyof typeof tocLeaders;
  title: string;
  maxLevel: number;
  indent: boolean;
  showPageNumbers: boolean;
}

export function tocFields(raw: unknown): Record<string, unknown> {
  return raw && typeof raw === "object" && !Array.isArray(raw) ? raw as Record<string, unknown> : {};
}

// Match TocSettings::from_raw for open-ended oo.toc extension payloads.
export function readTocSettings(raw: unknown): TocSettings {
  const { title, maxLevel, indent, showPageNumbers, font, leader } = tocFields(raw);
  const name = typeof title === "string" ? title.trim() : "";
  return {
    ...tocFonts.some(f => f === font) ? { font: font as TocSettings["font"] } : {},
    ...leader === "solid" || leader === "dashed" || leader === "none" ? { leader } : {},
    title: name && !/[\r\n]/.test(name) && Array.from(name).length <= 48 ? name : "文档目录",
    maxLevel: typeof maxLevel === "number" && Number.isInteger(maxLevel) && maxLevel >= 1 && maxLevel <= 9 ? maxLevel : 9,
    indent: indent !== false,
    showPageNumbers: showPageNumbers !== false,
  };
}

export function tocData(block: DocumentBlock | null | undefined) {
  return block?.data.type === "extension" && block.data.data.typeId === "oo.toc" ? block.data.data : null;
}

export function currentToc(model: DocumentModel, activeId: string | null) {
  const index = new Map(model.blocks.map(block => [block.id, block]));
  const active = activeId ? index.get(activeId) : null;
  if (active && tocData(active)) return active;
  const stack = [...model.root].reverse();
  while (stack.length) {
    const block = index.get(stack.pop()!);
    if (!block) continue;
    if (tocData(block)) return block;
    for (let i = block.children.length - 1; i >= 0; i--) stack.push(block.children[i]);
  }
  return null;
}

// Memoized block rows do not re-render on other blocks' text changes.
// Share one lazy engine read across all mounted directories per revision.
export const TocItemsContext = createContext<(() => DocumentTocItem[]) | null>(null);
export function cachedTocItems(read: () => DocumentTocItem[]) {
  let items: DocumentTocItem[] | undefined;
  return () => items ??= read();
}
