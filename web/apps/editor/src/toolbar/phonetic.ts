import type {
  DocumentCommand,
  DocumentModel,
  RichText,
} from "@open-office/schema/artifact";
import {
  normalizeTableSelection,
  selectionIncludesCell,
} from "../blocks/table/model.js";
import type { BlockTextSelection } from "../utils/blockSelection.js";
import {
  isTableInlineSelection,
  type ToolbarInlineSelection,
} from "./inlineCommands.js";
import {
  inlineRangeCommand,
  inlineRangeContent,
} from "./mixedInlineFormatting.js";

export type PhoneticAction = "edit" | "remove" | "brackets" | "enclose";
export type Tone = "symbol" | "num" | "none";
export interface PhoneticTarget {
  range: BlockTextSelection;
  content: RichText;
}
export interface Reading {
  target: PhoneticTarget;
  offset: number;
  char: string;
  previous: string;
  suggestion: string;
  options: string[];
}
export type Dictionary = typeof import("pinyin-pro");

export function phoneticTargets(
  model: DocumentModel,
  scope: ToolbarInlineSelection,
): PhoneticTarget[] {
  const blocks = new Map(model.blocks.map((block) => [block.id, block]));
  if (isTableInlineSelection(scope)) {
    const block = blocks.get(scope.blockId);
    if (block?.data.type !== "table") return [];
    const table = block.data.data;
    const selection = normalizeTableSelection(table, scope.selection);
    return table.rows.flatMap((row) =>
      row.cells.flatMap((cell, i) => {
        const column = table.columns[i];
        if (
          !column ||
          !selectionIncludesCell(table, selection, row.id, column.id, cell.id)
        )
          return [];
        return [
          {
            content: cell.content,
            range: {
              blockId: block.id,
              rowId: row.id,
              cellId: cell.id,
              start: scope.textRange?.start ?? 0,
              end: scope.textRange?.end ?? Array.from(cell.content.text).length,
            },
          },
        ];
      }),
    );
  }
  return scope.flatMap((range) => {
    const block = blocks.get(range.blockId);
    const content = inlineRangeContent(block, range);
    return content && block?.kind.type !== "code" && range.end > range.start
      ? [{ range, content }]
      : [];
  });
}

export function readings(
  targets: PhoneticTarget[],
  dictionary: Dictionary,
  toneType: Tone,
): Reading[] {
  return targets.flatMap((target) => {
    const { content, range } = target;
    const chars = Array.from(content.text);
    // Include neighbouring text so selecting only 行 in 银行 keeps the contextual reading.
    const syllables = dictionary.pinyin(content.text, {
      type: "array",
      toneType,
    });
    let run = 0;
    const result: Reading[] = [];
    for (let i = range.start; i < range.end; i++) {
      const char = chars[i];
      if (!char || !/\p{Script=Han}/u.test(char)) continue;
      while (run < content.runs.length && content.runs[run].end <= i) run++;
      const previous = content.runs[run]?.style.phonetic ?? "";
      const options =
        dictionary
          .polyphonic(char, { type: "array", toneType })[0]
          ?.filter((s) => s !== char) ?? [];
      const suggestion =
        (chars.length === syllables.length && syllables[i] !== char
          ? syllables[i]
          : options[0]) ?? "";
      result.push({ target, offset: i, char, previous, suggestion, options });
    }
    return result;
  });
}

export function readingCommands(
  entries: Reading[],
  values: string[],
): DocumentCommand[] {
  // Keep one mutation per paragraph or cell, including any untouched non-Han readings.
  const sequences = new Map<PhoneticTarget, (string | null)[]>();
  entries.forEach(({ target, offset, previous }, i) => {
    if (values[i] === previous) return;
    const { range, content } = target;
    let sequence = sequences.get(target);
    if (!sequence) {
      sequence = new Array<string | null>(range.end - range.start).fill(null);
      for (const run of content.runs) {
        if (
          !run.style.phonetic ||
          run.end <= range.start ||
          run.start >= range.end
        )
          continue;
        sequence.fill(
          run.style.phonetic,
          Math.max(0, run.start - range.start),
          Math.min(sequence.length, run.end - range.start),
        );
      }
      sequences.set(target, sequence);
    }
    sequence[offset - range.start] = values[i] || null;
  });
  return Array.from(sequences, ([target, phoneticReadings]) =>
    inlineRangeCommand(target.range, { phoneticReadings }),
  );
}

export function clearReadings(targets: PhoneticTarget[]): DocumentCommand[] {
  return targets.flatMap(({ range, content }) =>
    content.runs.some(
      (run) =>
        run.start < range.end && range.start < run.end && run.style.phonetic,
    )
      ? [inlineRangeCommand(range, { phonetic: null })]
      : [],
  );
}

/** Expand the original scalar's own run, preserving links and marks on either side. */
export function bracketCommands(
  targets: PhoneticTarget[],
  dictionary: Dictionary,
): DocumentCommand[] {
  return targets.flatMap<DocumentCommand>((target) => {
    const {
      content,
      range: { blockId, rowId, cellId },
    } = target;
    const byOffset = new Map(
      readings([target], dictionary, "symbol").map((r) => [
        r.offset,
        r.previous || r.suggestion,
      ]),
    );
    const offsets = [0];
    const text = Array.from(content.text, (char, i) => {
      const py = byOffset.get(i);
      const value = py ? char + "(" + py + ")" : char;
      offsets.push(offsets[i] + Array.from(value).length);
      return value;
    }).join("");
    if (text === content.text) return [];
    const runs: RichText["runs"] = [];
    for (const run of content.runs) {
      const cuts = [run.start, target.range.start, target.range.end, run.end]
        .filter((n) => n >= run.start && n <= run.end)
        .sort((a, b) => a - b);
      for (let i = 1; i < cuts.length; i++) {
        const start = cuts[i - 1],
          end = cuts[i];
        if (start === end) continue;
        const style = { ...run.style };
        if (start >= target.range.start && end <= target.range.end)
          delete style.phonetic;
        runs.push({ start: offsets[start], end: offsets[end], style });
      }
    }
    return [
      rowId && cellId
        ? {
            type: "replaceTableCellText",
            blockId,
            rowId,
            cellId,
            content: { text, runs },
          }
        : { type: "replaceBlockText", blockId, content: { text, runs } },
    ];
  });
}
