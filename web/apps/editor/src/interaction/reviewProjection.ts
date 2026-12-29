import type { DocumentModel, RichText } from "@open-office/schema/artifact";
import { reviewLayout, formatDescription, formattedSlice, matchesFormat, selectedRuns, reviewContents, selectedAlignments, paragraphStyles } from "./reviewFormat.js";
import { sameAlignment, type ReviewFormatChange, type ReviewInlineChange, type DocumentReviewRange, type DocumentReviewThread } from "@open-office/schema/api";
import { richTextSliceToDom, richTextToDom, sliceRichText } from "../blocks/richText.js";
import { canJoinParagraphs, reviewAnchorContext, reviewQuotedText } from "./documentReviewAnchor.js";
import type { ProjectedTextRenderer } from "./documentSelection.js";

export type ReviewMode = "all" | "original" | "final" | "compare";

type Target = Pick<DocumentReviewRange, "blockId" | "rowId" | "cellId">;
export const reviewAddress = (target: Target) => JSON.stringify([target.blockId, target.rowId, target.cellId]);
type Part = { joinNext?: boolean; absorbed?: boolean; index?: number; threadId: string; start: number; end: number; replacement: string; format?: ReviewFormatChange };
type Reason = "文档版本已变化" | "引用文字或格式已变化" | "引用已失效" | "引用文字已变化" | "替换行数不匹配" | "建议范围重叠";

/** A view over one committed revision. No commands are executed and the
 * original scalar offsets remain valid for all non-overlapping suggestions. */
export function reviewProjection(model: DocumentModel, threads: readonly DocumentReviewThread[]) {
  const contents = reviewContents(model);
  const paragraphs = paragraphStyles(model);
  const position = new Map([...contents.keys()].map((key, i) => [key, i]));
  const order = (thread: DocumentReviewThread) => {
    const first = thread.anchor?.ranges[0];
    return first ? (position.get(reviewAddress(first)) ?? Infinity) : Infinity;
  };
  const suggestions = threads
    .filter((t) => t.state === "open" && t.kind === "suggestion" && t.suggestion)
    .sort(
      (a, b) =>
        order(a) - order(b) ||
        (a.anchor?.ranges[0]?.start ?? 0) - (b.anchor?.ranges[0]?.start ?? 0) ||
        a.threadId.localeCompare(b.threadId),
    );
  const skipped = new Map<string, Reason>();
  const parts = new Map<string, Part[]>();
  for (const { threadId, anchor, anchorState, suggestion } of suggestions) {
    const format = suggestion?.format;
    if (anchorState === "stale") {
      skipped.set(threadId, suggestion?.structure ? "文档版本已变化" : format ? "引用文字或格式已变化" : "引用文字已变化");
      continue;
    }
    if (!anchor || anchorState === "detached" || !suggestion) {
      skipped.set(threadId, "引用已失效");
      continue;
    }
    const context = reviewAnchorContext(model, anchor);
    if (anchorState !== "current" || !context || reviewQuotedText(anchor, context) !== suggestion.originalText) {
      skipped.set(threadId, "引用文字已变化");
      continue;
    }
    const matches = () => {
      if (!format) return true;
      if (format.attribute === "paragraphLayout") {
        return anchor.ranges.length === format.original.length && anchor.ranges.every((r,i) => {
          const style = paragraphs.get(r.blockId);
          return style && (format.field !== "indentStart" || JSON.stringify(style.list ?? null) === JSON.stringify(format.original[i].list ?? null)) &&
            JSON.stringify(reviewLayout(style)) === JSON.stringify(reviewLayout(format.original[i]));
        });
      }
      if (format.attribute !== "paragraphAlignment") return matchesFormat(selectedRuns(contents, anchor), format);
      const original = selectedAlignments(paragraphs, anchor);
      return original?.length === format.original.length && original.every((old, i) => sameAlignment(old, format.original[i]));
    };
    if (!matches()) {
      skipped.set(threadId, "引用文字或格式已变化");
      continue;
    }
    const join = suggestion.structure === "joinParagraphs";
    if (join && !canJoinParagraphs(model, anchor)) {
      skipped.set(threadId, "引用已失效");
      continue;
    }
    const replacements = join ? anchor.ranges.map((_, i) => i ? "" : suggestion.replacement) : format
      ? anchor.ranges.map(() => "")
      : anchor.ranges.length === 1
        ? [suggestion.replacement]
        : suggestion.replacement.split("\n");
    if (replacements.length !== anchor.ranges.length) {
      skipped.set(threadId, "替换行数不匹配");
      continue;
    }
    anchor.ranges.forEach((range, i) => {
      if (format && format.attribute !== "paragraphAlignment" && format.attribute !== "paragraphLayout" && range.start === range.end) return;
      const key = reviewAddress(range);
      const group = parts.get(key) ?? [];
      group.push({ ...(join ? { joinNext: i < anchor.ranges.length - 1, absorbed: i > 0 } : {}), threadId, start: range.start, end: range.end, replacement: replacements[i], format, ...(format?.attribute === "paragraphLayout" ? { index:i } : {}) });
      parts.set(key, group);
    });
  }

  // Treat two inserts at the same point as a conflict. Never apply only the
  // non-conflicting half of a multi-paragraph or multi-cell suggestion.
  for (const group of parts.values()) {
    group.sort((a, b) => a.start - b.start || b.end - a.end);
    // Only the longest interval per attribute is needed to detect conflicts.
    // Alignment controls the whole block. Even disjoint selections can
    // conflict with each other, but never compete for character attributes.
    for (const field of ["lineHeight", "indentStart", "spacingBefore", "spacingAfter"]) {
      const layouts = group.filter(p => p.format?.attribute === "paragraphLayout" && p.format.field === field);
      if (layouts.length > 1) for (const p of layouts) skipped.set(p.threadId, "建议范围重叠");
    }
    const alignments = group.filter(p => p.format?.attribute === "paragraphAlignment");
    if (alignments.length > 1) for (const p of alignments) skipped.set(p.threadId, "建议范围重叠");
    // An absorbed paragraph loses its layout. Two joins must not share a paragraph.
    const joins = group.filter(p => p.joinNext || p.absorbed);
    if (joins.length > 1) for (const p of joins) skipped.set(p.threadId, "建议范围重叠");
    if (joins.some(p => p.absorbed)) {
      const layouts = group.filter(p => p.format?.attribute === "paragraphAlignment" || p.format?.attribute === "paragraphLayout");
      if (layouts.length) for (const p of [...joins, ...layouts]) skipped.set(p.threadId, "建议范围重叠");
    }
    const active = new Map<string, Part>();
    for (const part of group) {
      const attr = part.format?.attribute;
      if (attr === "paragraphAlignment" || attr === "paragraphLayout") continue;
      const kind = attr === "fontSizeStep" ? "fontSize" : attr === "underlineStyle" ? "underline" : (attr ?? "text");
      for (const [other, previous] of active) {
        // A reset touches every character attribute, including currently unset ones.
        if (kind !== other && part.format && previous.format && kind !== "clearFormat" && other !== "clearFormat") continue;
        if (part.start < previous.end || part.start === previous.start) {
          skipped.set(previous.threadId, "建议范围重叠");
          skipped.set(part.threadId, "建议范围重叠");
        }
      }
      if ((active.get(kind)?.end ?? -1) <= part.end) active.set(kind, part);
    }
  }
  for (const [key, group] of parts)
    parts.set(
      key,
      group.filter((p) => !skipped.has(p.threadId)),
    );
  return { suggestions, skipped, parts };
}

function replacementText(source: RichText, { start, replacement }: Part): RichText {
  const style =
    source.runs.find((run) => run.start <= start && run.end > start)?.style ??
    source.runs.find((run) => run.end === start)?.style;
  return { text: replacement, runs: style && replacement ? [{ start: 0, end: Array.from(replacement).length, style }] : [] };
}

export function reviewTextRenderer(
  plan: ReturnType<typeof reviewProjection>,
  mode: Exclude<ReviewMode, "compare"> | "inline",
  compare = false,
): ProjectedTextRenderer {
  return (source, target, paragraph) => {
    const group = plan.parts.get(reviewAddress(target));
    if (!group?.length) return richTextToDom(source);
    const fragment = document.createDocumentFragment();
    // Render a single padding break for the whole block, never one per slice.
    let trailingBreak = false;
    const renderSlice = (text: RichText) => {
      if (text.text) trailingBreak = text.text.endsWith("\n");
      return richTextSliceToDom(text);
    };
    let cursor = 0;
    // Split compatible format changes at every boundary. Each scalar
    // renders once, with a nested marker for each navigable suggestion.
    const alignment = group.find(p => p.format?.attribute === "paragraphAlignment");
    const formats = group.filter((p): p is Part & { format: ReviewInlineChange } =>
      !!p.format && p.format.attribute !== "paragraphAlignment" && p.format.attribute !== "paragraphLayout");
    const boundaries = [...new Set(formats.flatMap((p) => [p.start, p.end]))].sort((a, b) => a - b);
    let next = 0;
    let current: typeof formats = [];
    const changes = group.filter((p) => !p.format).map((part) => ({ part, layers: [] as typeof formats }));
    for (const [i, start] of boundaries.entries()) {
      current = current.filter((part) => part.end > start);
      while (next < formats.length && formats[next].start === start) current.push(formats[next++]);
      if (current.length) changes.push({ part: { ...current[0], start, end: boundaries[i + 1] }, layers: [...current] });
    }
    for (const { part, layers } of changes.sort((a, b) => a.part.start - b.part.start)) {
      fragment.append(renderSlice(sliceRichText(source, cursor, part.start)));
      const change = document.createElement("span");
      const original = sliceRichText(source, part.start, part.end);
      if (mode === "inline") {
        // Generated text is visible but has no DOM scalars. All anchors, keyboard
        // movement and clipboard reads continue to use the original text.
        change.dataset.inlineReview = part.threadId;
        if (part.format) {
          change.dataset.inlineFormat = layers.map((layer) => layer.format!.attribute).join(" ");
          change.title = layers.map((layer) => formatDescription(layer.format!)).join("、");
          change.append(renderSlice(original));
        } else {
          if (original.text) {
            const removed = document.createElement("span");
            removed.dataset.reviewRemoved = "";
            removed.append(renderSlice(original));
            change.append(removed);
          }
          if (part.replacement) {
            const added = document.createElement("span");
            added.dataset.reviewAdded = part.replacement;
            added.setAttribute("aria-label", "建议插入 " + part.replacement);
            change.append(added);
          }
          if (part.joinNext) change.dataset.joinNext = "";
          change.title = part.joinNext || part.absorbed ? "合并段落" : original.text ? (part.replacement ? "替换" : "删除") : "插入";
        }
        fragment.append(change);
        cursor = part.end;
        continue;
      }
      change.dataset.suggestion = part.threadId;
      const replacement = replacementText(source, part);
      const append = (tag: "ins" | "del", text: RichText) => {
        if (!text.text) return;
        const mark = document.createElement(tag);
        mark.append(renderSlice(text));
        change.append(mark);
      };
      if (part.format) {
        let parent = change;
        for (const layer of layers.slice(1)) {
          const inner = document.createElement("span");
          inner.dataset.suggestion = layer.threadId;
          parent.append(inner);
          parent = inner;
        }
        const patches = layers.map((layer) => layer.format!);
        if (mode === "all" || compare) {
          change.dataset.reviewFormat = patches.map((p) => p.attribute).join(" ");
          change.title = patches.map(formatDescription).join("、");
        }
        parent.append(renderSlice(mode === "original" ? original : formattedSlice(original, patches)));
      } else if (original.text === replacement.text) change.append(renderSlice(original));
      else if (mode === "all" || compare) {
        if (mode !== "final") append("del", original);
        if (mode !== "original") append("ins", replacement);
      } else change.append(renderSlice(mode === "original" ? original : replacement));
      if (part.joinNext && mode === "all") {
        const separator = document.createElement("del");
        separator.textContent = "¶";
        separator.title = "删除段落分隔符";
        change.append(separator);
      }
      fragment.append(change);
      cursor = part.end;
    }
    fragment.append(renderSlice(sliceRichText(source, cursor, Array.from(source.text).length)));
    if (trailingBreak) fragment.append(document.createElement("br"));
    for (const part of group) {
      const layout = part.format;
      if (layout?.attribute !== "paragraphLayout") continue;
      const n = layout.value[part.index!];
      if (paragraph && mode !== "original" && mode !== "inline") {
        if (layout.field === "lineHeight") paragraph.style.lineHeight = String(n);
        if (layout.field === "indentStart") paragraph.style.marginInlineStart = n * 24 + "px";
        if (layout.field === "spacingBefore") paragraph.style.paddingTop = n + "px";
        if (layout.field === "spacingAfter") paragraph.style.paddingBottom = n + "px";
      }
      const mark = document.createElement("span");
      if (mode === "inline") {
        mark.dataset.inlineReview = part.threadId;
        mark.dataset.inlineFormat = layout.field;
      } else {
        mark.dataset.suggestion = part.threadId;
        if (mode === "all" || compare) mark.dataset.reviewFormat = layout.field;
      }
      if (mode === "inline" || mode === "all" || compare) mark.title = formatDescription(layout);
      mark.append(fragment);
      fragment.append(mark);
    }
    if (alignment?.format?.attribute === "paragraphAlignment") {
      const { align, wordBreak } = alignment.format.value;
      if (paragraph && mode !== "original" && mode !== "inline") {
        paragraph.style.textAlign = align;
        paragraph.style.textAlignLast = wordBreak ? "justify" : "";
        paragraph.style.wordBreak = wordBreak ? "break-all" : "";
        paragraph.style.lineBreak = wordBreak ? "anywhere" : "";
      }
      const mark = document.createElement("span");
      if (mode === "inline") {
        mark.dataset.inlineReview = alignment.threadId;
        mark.dataset.inlineFormat = "paragraphAlignment";
      } else {
        mark.dataset.suggestion = alignment.threadId;
        if (mode === "all" || compare) mark.dataset.reviewFormat = "paragraphAlignment";
      }
      if (mode === "inline" || mode === "all" || compare) mark.title = formatDescription(alignment.format);
      mark.append(fragment);
      fragment.append(mark);
    }
    return fragment;
  };
}
