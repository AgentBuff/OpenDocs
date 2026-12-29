import type { DocumentBlock, DocumentModel, RichText } from "@open-office/schema/artifact";
import { effectiveOutlineLevel } from "./tocSettings.js";
import { renderLatexToHtml } from "../blocks/extension/latexRenderer.js";

export { computeDocumentStats, type DocumentStats } from "./wordStats.js";

export type SlideItem =
  | { kind: "heading"; level: number; text: string }
  | { kind: "paragraph"; text: string; richText?: RichText; list?: "bullet" | "ordered" }
  | { kind: "quote"; text: string; richText?: RichText }
  | { kind: "callout"; text: string; richText?: RichText }
  | { kind: "todo"; text: string; richText?: RichText; checked: boolean }
  | { kind: "code"; language: string; text: string }
  | { kind: "formula"; latex: string; html: string }
  | { kind: "table"; rows: string[][] }
  | { kind: "image"; assetId: string; alt: string }
  | { kind: "divider" };

export interface PresentationSlide {
  id: string;
  title: string;
  subtitle?: string;
  isCover?: boolean;
  items: SlideItem[];
}

function blockToSlideItem(block: DocumentBlock): SlideItem | null {
  switch (block.kind.type) {
    case "heading":
      return { kind: "heading", level: typeof block.kind.level === "number" ? block.kind.level : 1, text: block.content?.text ?? "" };
    case "paragraph": {
      const text = block.content?.text ?? "";
      if (!text.trim()) return null;
      return {
        kind: "paragraph",
        text,
        richText: block.content ?? undefined,
        list: block.presentation.list?.kind,
      };
    }
    case "quote":
      return { kind: "quote", text: block.content?.text ?? "", richText: block.content ?? undefined };
    case "callout":
      return { kind: "callout", text: block.content?.text ?? "", richText: block.content ?? undefined };
    case "todo":
      return {
        kind: "todo",
        text: block.content?.text ?? "",
        richText: block.content ?? undefined,
        checked: block.data.type === "todo" ? block.data.data.checked : false,
      };
    case "code":
      return {
        kind: "code",
        language: block.data.type === "code" ? block.data.data.language : "plainText",
        text: block.content?.text ?? "",
      };
    case "divider":
      return { kind: "divider" };
    case "image":
      if (block.data.type !== "image") return null;
      return { kind: "image", assetId: block.data.data.assetId, alt: block.data.data.alt };
    case "table":
      if (block.data.type !== "table") return null;
      return {
        kind: "table",
        rows: block.data.data.rows.map((row) => row.cells.map((cell) => cell.content.text)),
      };
    case "extension":
      if (block.kind.typeId === "oo.formula" && block.data.type === "extension") {
        const raw = block.data.data.raw as { latex?: unknown } | null;
        const latex = typeof raw?.latex === "string" ? raw.latex : "";
        return { kind: "formula", latex, html: renderLatexToHtml(latex) };
      }
      return null;
    default:
      return null;
  }
}

export function buildPresentationSlides(
  documentTitle: string,
  model: DocumentModel | null,
): PresentationSlide[] {
  const safeTitle = documentTitle.trim() || "未命名文档";
  if (!model || model.root.length === 0) {
    return [{ id: "cover", title: safeTitle, subtitle: "文档演示模式", isCover: true, items: [] }];
  }

  const byId = new Map(model.blocks.map((block) => [block.id, block]));
  const outlineHeadings: string[] = [];
  for (const id of model.root) {
    const block = byId.get(id);
    const level = block && effectiveOutlineLevel(block);
    if (level && level <= 2 && block?.content?.text.trim()) {
      outlineHeadings.push(block.content.text.trim());
    }
  }

  const slides: PresentationSlide[] = [
    {
      id: "cover",
      title: safeTitle,
      subtitle: outlineHeadings.length > 0 ? `共 ${outlineHeadings.length} 个主要章节` : "文档演示模式",
      isCover: true,
      items: outlineHeadings.slice(0, 6).map((heading) => ({ kind: "paragraph", text: heading, list: "ordered" })),
    },
  ];

  let current: PresentationSlide | null = null;
  let slideIndex = 1;

  for (const id of model.root) {
    const block = byId.get(id);
    if (!block) continue;
    const level = effectiveOutlineLevel(block);
    const isMajorHeading = level > 0 && level <= 2;
    const startsNewSlide = isMajorHeading || block.presentation.pageBreakBefore;

    if (startsNewSlide || !current) {
      if (isMajorHeading) {
        current = {
          id: `slide-${slideIndex++}`,
          title: block.content?.text.trim() || `第 ${slideIndex - 1} 页`,
          items: [],
        };
        slides.push(current);
        continue;
      }
      if (startsNewSlide || !current) {
        current = {
          id: `slide-${slideIndex++}`,
          title: safeTitle,
          items: [],
        };
        slides.push(current);
      }
    }

    const item = blockToSlideItem(block);
    if (item) current.items.push(item);
  }

  return slides.filter((slide) => slide.isCover || slide.items.length > 0 || slide.title !== safeTitle);
}
