import { adjacentOffset } from "./adjacentOffset.js";
import type { DocumentReviewAnchor } from "@open-office/schema/api";
import { reviewQuotedText } from "./documentReviewAnchor.js";

export interface DirectReview {
  anchor: DocumentReviewAnchor;
  context: string[];
  value: string;
  changed: boolean;
  // Fixed end of an in-unit Shift+Arrow selection, in scalar offsets.
  pivot?: number;
}

export function directSuggestion(edit: DirectReview) {
  const { anchor, context, value } = edit;
  const original = reviewQuotedText(anchor, context);
  const lines = value.split("\n");
  const count = anchor.ranges.length;
  // One replacement per range. Keep the existing paragraph/cell boundaries
  // when a single phrase replaces a larger selection.
  const replacement = count > 1 && lines.length < count ? value + "\n".repeat(count - lines.length) : value;
  const error =
    count > 1 && lines.length > count
      ? "替换行数超过所选段落或单元格数量"
      : new TextEncoder().encode(replacement).length > 10000
        ? "修订文字过长，请分段提交"
        : null;
  const body = !value ? "建议删除" : anchor.ranges.every((range) => range.start === range.end) ? "建议插入" : "建议替换";
  return { anchor, context, body, replacement, error, modified: edit.changed && replacement !== original };
}

/** A deletion can extend through the current text unit, never across
 * structural boundaries. The first press consumes an existing selection. */
export function extendDeletion(edit: DirectReview, backward: boolean): DirectReview {
  if (edit.value) return edit;
  const ranges = edit.anchor.ranges.slice();
  if (!edit.changed && ranges.some((range) => range.end !== range.start)) return { ...edit, changed: true };
  const i = backward ? 0 : ranges.length - 1;
  const range = ranges[i];
  const next = adjacentOffset(edit.context[i], backward ? range.start : range.end, backward);
  if (next === (backward ? range.start : range.end)) return edit;
  ranges[i] = backward ? { ...range, start: next } : { ...range, end: next };
  return { ...edit, changed: true, anchor: { ...edit.anchor, ranges } };
}

export function moveReviewCaret(edit: DirectReview, key: string, extend = false): DirectReview {
  if (edit.changed) return edit;
  const back = key === "ArrowLeft" || key === "Home";
  const i = back ? 0 : edit.context.length - 1;
  const text = edit.context[i];
  const range = edit.anchor.ranges[i];
  const single = edit.context.length === 1;
  const pivot = extend && single ? (edit.pivot ?? (back ? range.end : range.start)) : undefined;
  const current = pivot === undefined ? (back ? range.start : range.end) : pivot === range.start ? range.end : range.start;
  const offset =
    key === "Home"
      ? 0
      : key === "End"
        ? Array.from(text).length
        : !single || (!extend && range.start !== range.end)
          ? current
          : adjacentOffset(text, current, back);
  const start = Math.min(pivot ?? offset, offset);
  const end = Math.max(pivot ?? offset, offset);
  return { ...edit, pivot, anchor: { ...edit.anchor, ranges: [{ ...range, start, end }] }, context: [text] };
}
