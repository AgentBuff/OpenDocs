import {
  parseInlineStyle,
  type CharacterEnclosure,
  type DocumentCommand,
  type RichText,
} from "@open-office/schema/artifact";
import { concatRichText, sliceRichText } from "../blocks/richText.js";
import { inlineRangeCommand } from "./mixedInlineFormatting.js";
import type { PhoneticTarget } from "./phonetic.js";

export const shapes = {
  circle: "○",
  square: "□",
  triangle: "△",
  diamond: "◇",
} as const;
export const presets = ["A", "a", "!", "1", "21", "一", "壹", "印"] as const;

export function enclosureInput(text: string) {
  const [first, second] = Array.from(text);
  return !first || /[\s\u0000-\u001f\u007f-\u009f]/u.test(first)
    ? ""
    : first + (/^[0-9]$/.test(second ?? "") ? second : "");
}

export function selectedBase({ content, range }: PhoneticTarget) {
  return Array.from(content.text).slice(range.start, range.end).join("");
}

export function enclosureCommand(
  { content, range }: PhoneticTarget,
  text: string,
  enclosure: CharacterEnclosure | null,
): DocumentCommand | null {
  const { blockId, rowId, cellId, start, end } = range;
  const before = selectedBase({ content, range });
  if (
    !text ||
    text !== enclosureInput(text) ||
    before !== enclosureInput(before)
  )
    return null;
  if (text === before) {
    const affected = content.runs.filter((r) => r.end > start && r.start < end);
    if (!enclosure && !affected.some((r) => r.style.enclosure)) return null;
    if (
      enclosure &&
      affected.length &&
      affected.every(
        (r) =>
          r.style.enclosure?.shape === enclosure.shape &&
          r.style.enclosure.size === enclosure.size &&
          !!r.style.enclosure.pair === !!enclosure.pair,
      )
    )
      return null;
    // A single outline cannot cross run boundaries. Never flatten other marks.
    if (enclosure?.pair && affected.length > 1) return null;
    return inlineRangeCommand(range, { enclosure });
  }
  const index = before ? start : Math.max(0, start - 1);
  const style = parseInlineStyle(
    content.runs.find((run) => run.start <= index && index < run.end)?.style,
  );
  if (text !== before) delete style.phonetic;
  if (enclosure) style.enclosure = enclosure;
  else delete style.enclosure;
  const inserted: RichText = {
    text,
    runs: [{ start: 0, end: Array.from(text).length, style }],
  };
  const next = concatRichText(
    sliceRichText(content, 0, start),
    inserted,
    sliceRichText(content, end, Array.from(content.text).length),
  );
  return rowId && cellId
    ? { type: "replaceTableCellText", blockId, rowId, cellId, content: next }
    : { type: "replaceBlockText", blockId, content: next };
}
