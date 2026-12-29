import type {
  DocumentBlock,
  DocumentCommand,
  DocumentModel,
  InlineRun,
  InlineStyle,
  RichText,
} from "@open-office/schema/artifact";
import type { AdjustmentScope } from "./adjustScope.js";
import { targetKey } from "../interaction/mixedDocumentSelection.js";
import { hasPresentation } from "@open-office/schema/api";
import { CLEAR_INLINE_FORMAT } from "../blocks/inlineFormat.js";
import { isQuickStyle } from "./documentStyles.js";
import { noteAnchors } from "./adjustStructure.js";

type Target = {
  blockId: string;
  content: RichText;
  cell?: { rowId: string; cellId: string };
  defaultStyle?: InlineStyle | null;
};

export function* proseTargets(blocks: DocumentBlock[], textBlocks: DocumentBlock[]): Generator<Target> {
  for (const block of textBlocks) if (block.content) yield { blockId: block.id, content: block.content };
  for (const block of blocks) {
    if (block.data.type !== "table") continue;
    for (const row of block.data.data.rows)
      for (const cell of row.cells) {
        yield {
          blockId: block.id,
          content: cell.content,
          cell: { rowId: row.id, cellId: cell.id },
          defaultStyle: cell.style?.defaultTextStyle,
        };
      }
  }
}

function linkCount(runs: InlineRun[]) {
  let count = 0;
  let previous: InlineRun | undefined;
  for (const run of runs) {
    const link = run.style.link;
    const before = previous?.style.link;
    if (
      link &&
      (previous?.end !== run.start ||
        (link.type === "external"
          ? before?.type !== "external" || before.url !== link.url
          : before?.type !== "reference" || before.targetId !== link.targetId))
    )
      count++;
    previous = run;
  }
  return count;
}

export function clearParagraph(block: DocumentBlock, commands: DocumentCommand[], resetLayout = true) {
  if (block.kind.type !== "paragraph") return;
  const p = block.presentation;
  const patch: Extract<DocumentCommand, { type: "setBlockPresentation" }>["patch"] = {};
  if (isQuickStyle(p.namedStyle?.name)) patch.namedStyle = null;
  // Keep structural metadata, imported style references and pagination intact.
  if (resetLayout && !p.list && (!p.namedStyle || patch.namedStyle === null)) {
    if (p.align !== "justify") patch.align = "justify";
    if (p.indentStart) patch.indentStart = 0;
    if (p.indentEnd) patch.indentEnd = 0;
    if (p.hangingIndent) patch.hangingIndent = 0;
    if (p.firstLineIndent) patch.firstLineIndent = 0;
    if (p.lineHeight !== 1) patch.lineHeight = 1;
    if (p.spacingBefore !== 4) patch.spacingBefore = 4;
    if (p.spacingAfter !== 4) patch.spacingAfter = 4;
  }
  if (Object.keys(patch).length) commands.push({ type: "setBlockPresentation", blockId: block.id, patch });
}

export function clearProse(
  blocks: DocumentBlock[],
  textBlocks: DocumentBlock[],
  mode: "links" | "styles" | "format",
  scope?: AdjustmentScope,
) {
  const commands: DocumentCommand[] = [];
  const linksOnly = mode === "links";
  const patch = linksOnly ? { link: null } : CLEAR_INLINE_FORMAT;
  let count = 0;
  if (!linksOnly) {
    for (const block of textBlocks) {
      const range = scope?.get(targetKey({ blockId: block.id }));
      if (!scope || (range?.start === 0 && range.end === Array.from(block.content?.text ?? "").length))
        clearParagraph(block, commands, mode === "format");
    }
  }
  for (const { blockId, cell, content, defaultStyle } of proseTargets(blocks, textBlocks)) {
    const selected = scope?.get(targetKey({ blockId, ...cell }));
    if (scope && !selected) continue;
    const range = selected
      ? { start: selected.start, end: selected.end }
      : { start: 0, end: Array.from(content.text).length };
    const runs = content.runs.filter((r) => r.start < range.end && r.end > range.start);
    const fallback = !content.text && cell ? defaultStyle : undefined;
    if (linksOnly) {
      const matches = fallback?.link ? 1 : linkCount(runs);
      if (!matches) continue;
      count += matches;
    } else if (!runs.some((r) => hasPresentation(r.style)) && !(fallback && hasPresentation(fallback))) continue;
    if (cell) commands.push({ type: "patchTableCellInlineRange", blockId, ...cell, range, patch });
    else commands.push({ type: "patchInlineRange", blockId, range, patch });
  }
  const label = linksOnly ? "超链接" : "格式";
  return {
    commands,
    confirmation:
      count && !scope ? { title: "移除超链接", quantity: count + " 处超链接", action: "移除" as const } : undefined,
    summary: !commands.length
      ? "当前没有可清除的" + label
      : linksOnly
        ? "已移除 " + count + " 处超链接"
        : "已清除" + (scope ? "选区" : "全文") + "格式",
  };
}

type SpaceOp = "trimAllSpaces" | "trimLeadingSpaces" | "cjkLatinSpacing";
// Preserve tabs, non-breaking and ideographic spaces.
const isSpace = (c: string) => c === " ";
const word = (c: string) => /[\p{Script=Latin}\p{Nd}]/u.test(c);
const han = (c: string) => /\p{Script=Han}/u.test(c);
const gap = (a: string, b: string) => (word(a) && han(b)) || (han(a) && word(b));

export function spaceText(content: RichText, op: SpaceOp, range?: { start: number; end: number }) {
  const chars = Array.from(content.text);
  const runs: InlineRun[] = [],
    out: string[] = [],
    starts: number[] = [],
    ends: number[] = [0];
  let cursor = 0;
  const append = (ch: string, style?: InlineStyle) => {
    const start = out.length;
    out.push(ch);
    if (!style) return;
    const last = runs.at(-1);
    if (last?.style === style && last.end === start) last.end++;
    else runs.push({ start, end: start + 1, style });
  };
  for (let i = 0; i < chars.length; i++) {
    const ch = chars[i]!;
    while (cursor < content.runs.length && content.runs[cursor]!.end <= i) cursor++;
    const run = content.runs[cursor];
    const style = run && run.start <= i ? run.style : undefined;
    if (range && (i < range.start || i >= range.end)) {
      starts[i] = out.length;
      append(ch, style);
      ends[i + 1] = out.length;
      continue;
    }
    if (op === "cjkLatinSpacing" && i > (range?.start ?? 0) && gap(chars[i - 1]!, ch)) {
      const prev = runs.at(-1)?.style;
      // An inserted separator at the edge of a hyperlink must not enlarge its hit target.
      const before = prev?.link,
        after = style?.link;
      const sameTarget =
        before?.type === "external" && after?.type === "external"
          ? before.url === after.url
          : before?.type === "reference" && after?.type === "reference" && before.targetId === after.targetId;
      const gapStyle = !before || sameTarget ? prev : after ? { ...prev, link: null } : style;
      append(" ", gapStyle);
    }
    starts[i] = out.length;
    if (op === "trimAllSpaces" && isSpace(ch)) {
      let end = i + 1;
      while (end < (range?.end ?? chars.length) && isSpace(chars[end]!)) end++;
      if (i > 0 && end < chars.length && word(chars[i - 1]!) && word(chars[end]!)) append(" ", style);
      ends[i + 1] = out.length;
      while (i + 1 < end) {
        i++;
        starts[i] = out.length;
        ends[i + 1] = out.length;
      }
      continue;
    }
    if (op !== "trimLeadingSpaces" || out.length || !isSpace(ch)) append(ch, style);
    ends[i + 1] = out.length;
  }
  starts[chars.length] = out.length;
  return { content: { text: out.join(""), runs }, starts, ends };
}

export function transformProse(
  model: DocumentModel,
  textBlocks: DocumentBlock[],
  transform: SpaceOp | ((s: string) => string),
  label: string,
  scope?: AdjustmentScope,
) {
  const commands: DocumentCommand[] = [];
  const notes = noteAnchors(model);
  let count = 0,
    removed = 0;
  for (const { blockId, content, cell } of proseTargets(model.blocks, textBlocks)) {
    if (!content.text) continue;
    // Width and punctuation conversions are one-to-one in Unicode scalar positions.
    const range = scope?.get(targetKey({ blockId, ...cell }));
    if (scope && (!range || range.start >= range.end)) continue;
    const mapped = typeof transform === "string" ? spaceText(content, transform, range) : null;
    let next = mapped?.content ?? content;
    if (typeof transform === "function") {
      // Read context (decimals and paired quotes) across the boundary,
      // but only write the selected Unicode scalars.
      const transformed = transform(content.text);
      if (range) {
        const original = Array.from(content.text);
        next = {
          ...content,
          text:
            original.slice(0, range.start).join("") +
            Array.from(transformed).slice(range.start, range.end).join("") +
            original.slice(range.end).join(""),
        };
      } else next = { ...content, text: transformed };
    }
    if (next.text === content.text) continue;
    if (cell) commands.push({ type: "replaceTableCellText", blockId, ...cell, content: next });
    else commands.push({ type: "replaceBlockText", blockId, content: next });
    count++;
    removed += content.text.length - next.text.length;
    if (!mapped) continue;
    for (const { note, noteKind } of notes.get(blockId) ?? []) {
      const a = note.anchor;
      if ((a.rowId ?? null) !== (cell?.rowId ?? null) || (a.cellId ?? null) !== (cell?.cellId ?? null)) continue;
      const start = mapped.starts[a.start]!,
        end = Math.max(start, mapped.ends[a.end]!);
      if (start !== a.start || end !== a.end)
        commands.push({ type: "upsertNote", noteKind, note: { ...note, anchor: { ...a, start, end } } });
    }
  }
  return {
    commands,
    confirmation:
      removed > 0 && !scope
        ? {
            title: label,
            quantity: removed + (transform === "trimLeadingSpaces" ? " 个段前空格" : " 个空格"),
          }
        : undefined,
    summary: count ? "已完成「" + label + "」，共处理 " + count + " 处" : "没有需要「" + label + "」的内容",
  };
}
