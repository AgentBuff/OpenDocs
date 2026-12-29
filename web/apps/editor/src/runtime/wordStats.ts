import type {
  DocumentBlock,
  DocumentModel,
} from "@open-office/schema/artifact";

import type { DocumentReviewRange } from "@open-office/schema/api";
import { listLabel, listOrdinals } from "../blocks/listMarkers.js";
import type { BlockProjectionStore } from "../store/blockProjectionStore.js";

type Ordinals = ReadonlyMap<string, number | string>;
export interface DocumentStats {
  words: number;
  wordsWithoutPunctuation: number;
  charsWithSpaces: number;
  charsWithoutSpaces: number;
  charsWithoutPunctuation: number;
  totalBlocks: number;
  paragraphs: number;
  headings: number;
  tables: number;
  images: number;
  codeBlocks: number;
  formulas: number;
  todosTotal: number;
  todosCompleted: number;
  readingMinutes: number;
}

// Count wide characters separately. A continuous non-CJK run, including
// its ASCII punctuation, counts once (e.g. Hello,world! and 3.14).
const singleWord =
  /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\u3000-\u303f\uff01-\uff60\u2014\u2018-\u201d\u2026]/u;
const punctuation = /\p{P}/u;

function accumulateText(stats: DocumentStats, text: string, delta: number) {
  let inRun = false;
  let countedNonPunctuation = false;
  // A soft break belongs to the block. Boundaries between separate blocks do not.
  let previousCR = false;
  for (const ch of text) {
    if (!previousCR || ch !== "\n") stats.charsWithSpaces += delta;
    previousCR = ch === "\r";
    if (/\s/u.test(ch)) {
      inRun = false;
      continue;
    }
    stats.charsWithoutSpaces += delta;
    if (!/[\p{P}\p{S}]/u.test(ch)) stats.charsWithoutPunctuation += delta;
    const single = singleWord.test(ch);
    if (!inRun || single) {
      stats.words += delta;
      countedNonPunctuation = false;
    }
    if (!countedNonPunctuation && !punctuation.test(ch)) {
      stats.wordsWithoutPunctuation += delta;
      countedNonPunctuation = true;
    }
    inRun = !single;
  }
}

// Count the projected marker and its separator without inserting anything
// into block text. A checkbox or default bullet is one non-punctuation word.
function accumulateMarker(
  stats: DocumentStats,
  block: DocumentBlock,
  ordinals: Ordinals,
  delta: number,
) {
  const list = block.presentation?.list;
  if (list) {
    const suffix = list.levels?.[list.level]?.suffix === "nothing" ? "" : " ";
    accumulateText(
      stats,
      listLabel(list, ordinals.get(block.id)) + suffix,
      delta,
    );
  } else if (block.kind.type === "todo") {
    accumulateText(stats, "☐ ", delta);
  }
}

export function selectionWordStats(
  ranges: readonly DocumentReviewRange[],
  projection: Pick<BlockProjectionStore, "getBlock" | "getOrdinals">,
): DocumentStats | null {
  if (
    !ranges.length ||
    (ranges.length === 1 && ranges[0].start === ranges[0].end)
  )
    return null;
  const stats = computeDocumentStats(null);
  for (const { blockId, rowId, cellId, start, end } of ranges) {
    const block = projection.getBlock(blockId);
    if (!block) return null;
    const text =
      rowId && cellId && block.data.type === "table"
        ? block.data.data.rows
            .find((row) => row.id === rowId)
            ?.cells.find((cell) => cell.id === cellId)?.content.text
        : block.content?.text;
    if (text === undefined) return null;
    if (!rowId && start === 0 && (end > 0 || text === "")) {
      accumulateMarker(stats, block, projection.getOrdinals(), 1);
    }
    // Engine offsets are Unicode scalar indices, not UTF-16 code units.
    accumulateText(stats, Array.from(text).slice(start, end).join(""), 1);
  }
  return stats;
}

export function computeDocumentStats(
  model: DocumentModel | null,
  ordinals?: Ordinals,
): DocumentStats {
  const empty: DocumentStats = {
    words: 0,
    wordsWithoutPunctuation: 0,
    charsWithSpaces: 0,
    charsWithoutSpaces: 0,
    charsWithoutPunctuation: 0,
    totalBlocks: 0,
    paragraphs: 0,
    headings: 0,
    tables: 0,
    images: 0,
    codeBlocks: 0,
    formulas: 0,
    todosTotal: 0,
    todosCompleted: 0,
    readingMinutes: 0,
  };
  if (!model) return empty;
  const after =
    ordinals ??
    listOrdinals(
      model.root,
      new Map(model.blocks.map((block) => [block.id, block])),
    );
  return updateDocumentStats(empty, [], model.blocks, {
    before: new Map(),
    after,
  });
}

/** Subtract previous blocks before adding the new projection, even for a
 * kind change or an edit that joins two words in one table cell. */
export function updateDocumentStats(
  previous: DocumentStats,
  removed: readonly DocumentBlock[],
  added: readonly DocumentBlock[],
  numbering?: {
    before: Ordinals;
    after: Ordinals;
    affected?: ReadonlySet<string>;
    projection?: Pick<BlockProjectionStore, "getBlock">;
  },
): DocumentStats {
  const stats = { ...previous };
  const accumulate = (
    block: DocumentBlock,
    delta: number,
    ordinals: Ordinals,
  ) => {
    accumulateMarker(stats, block, ordinals, delta);
    stats.totalBlocks += delta;
    const consumeText = (text: string) => accumulateText(stats, text, delta);
    if (block.content?.text) consumeText(block.content.text);
    switch (block.kind.type) {
      case "paragraph":
      case "quote":
      case "callout":
      case "link":
        stats.paragraphs += delta;
        break;
      case "heading":
        stats.headings += delta;
        break;
      case "table":
        stats.tables += delta;
        if (block.data.type === "table") {
          for (const row of block.data.data.rows) {
            for (const cell of row.cells) {
              consumeText(cell.content.text);
            }
          }
        }
        break;
      case "image":
        stats.images += delta;
        break;
      case "code":
        stats.codeBlocks += delta;
        break;
      case "todo":
        stats.todosTotal += delta;
        if (block.data.type === "todo" && block.data.data.checked)
          stats.todosCompleted += delta;
        break;
      case "extension":
        if (block.kind.typeId === "oo.formula") stats.formulas += delta;
        break;
      default:
        break;
    }
  };
  const before = numbering?.before ?? new Map();
  const after = numbering?.after ?? new Map();
  for (const block of removed) accumulate(block, -1, before);
  for (const block of added) accumulate(block, 1, after);
  // A preceding edit can shorten 10. to 9. on an otherwise unchanged line.
  // Skip its text entirely, even for large renumbered lists.
  if (before !== after && numbering?.affected && numbering.projection) {
    const written = new Set(added.map((block) => block.id));
    for (const id of numbering.affected) {
      if (written.has(id) || before.get(id) === after.get(id)) continue;
      const sibling = numbering.projection.getBlock(id);
      if (!sibling) continue;
      accumulateMarker(stats, sibling, before, -1);
      accumulateMarker(stats, sibling, after, 1);
    }
  }
  stats.readingMinutes = Math.ceil(stats.words / 350);
  return stats;
}
