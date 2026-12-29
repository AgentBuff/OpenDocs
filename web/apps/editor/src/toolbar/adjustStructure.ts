import type { AdjustmentScope } from "./adjustScope.js";
import { targetKey } from "../interaction/mixedDocumentSelection.js";
import type {
  DocumentBlock,
  DocumentCommand,
  DocumentModel,
  DocumentNote,
  RichText,
} from "@open-office/schema/artifact";

export function noteAnchors(model: DocumentModel) {
  const notes = new Map<string, { note: DocumentNote; noteKind: "footnote" | "endnote" }[]>();
  for (const noteKind of ["footnote", "endnote"] as const) {
    for (const note of model.pageSemantics[noteKind === "footnote" ? "footnotes" : "endnotes"]) {
      const list = notes.get(note.anchor.blockId) ?? [];
      list.push({ noteKind, note });
      notes.set(note.anchor.blockId, list);
    }
  }
  return notes;
}

function protectedBlocks(model: DocumentModel) {
  const ids = new Set(noteAnchors(model).keys());
  for (const section of model.pageSemantics.sections) ids.add(section.startBlockId);
  for (const { blockId } of model.references.bookmarks) ids.add(blockId);
  for (const { blockId, targetBlockId } of model.references.captions) {
    ids.add(blockId);
    ids.add(targetBlockId);
  }
  for (const { blockId } of model.references.crossReferences) ids.add(blockId);
  return ids;
}

// Sheet membership comes from the live layout. Decide what can be removed only
// from the current snapshot, never from rendered text or a virtual placeholder.
export function emptyBlockCommands(
  model: DocumentModel,
  pages?: readonly (readonly string[])[],
  scope?: AdjustmentScope,
) {
  const commands: DocumentCommand[] = [];
  const roots = new Set(model.root);
  const protectedIds = protectedBlocks(model);
  const covered = (block: DocumentBlock) => {
    if (!scope) return true;
    const range = scope.get(targetKey({ blockId: block.id }));
    return range?.start === 0 && range.end === Array.from(block.content?.text ?? "").length;
  };
  const empty = (block: DocumentBlock) =>
    block.kind.type === "paragraph" &&
    !block.children.length &&
    !block.presentation.list &&
    block.data.type === "none" &&
    !protectedIds.has(block.id) &&
    !block.content?.text.trim() &&
    covered(block);
  let remaining = model.root.length;
  if (pages) {
    const ids = pages.flat();
    if (
      ids.length !== model.root.length ||
      ids.some((id, i) => id !== model.root[i]) ||
      pages.some((page) => !page.length)
    )
      return { commands, summary: "分页正在更新，请稍后重试" };
    const blocks = new Map(model.blocks.map((b) => [b.id, b]));
    const blank = pages.filter((page) =>
      page.every((id) => {
        const block = blocks.get(id);
        return block && empty(block);
      }),
    );
    // Keep the original first sheet if the entire document is blank.
    if (blank.length === pages.length) blank.shift();
    for (const page of blank) for (const blockId of page) commands.push({ type: "deleteBlock", blockId });
    // Consecutive manual breaks at the end often reserve a final sheet for
    // signatures. Keep the first one by default and offer explicit removal.
    let start = pages.length;
    const emptyPages = new Set(blank);
    while (start > 0 && emptyPages.has(pages[start - 1]) &&
      blocks.get(pages[start - 1][0])?.presentation.pageBreakBefore) start--;
    const tail = !scope && start > 0 && start + 1 < pages.length &&
      !emptyPages.has(pages[start - 1]) && pages[start - 1].some(id => !!blocks.get(id)?.content?.text.trim())
      ? pages[start] : undefined;
    return {
      commands,
      confirmation: blank.length ? { title: "删除空白页", quantity: blank.length + " 处空白页", ...(tail ? { tail } : {}) } : undefined,
      summary: blank.length ? "已删除 " + blank.length + " 个空白页" : "当前没有可删除的空白页",
    };
  }
  for (const block of model.blocks) {
    if (!empty(block) || block.presentation.pageBreakBefore) continue;
    if (roots.has(block.id)) {
      if (remaining <= 1) continue;
      remaining--;
    }
    commands.push({ type: "deleteBlock", blockId: block.id });
  }
  return {
    commands,
    confirmation: commands.length && !scope ? { title: "删除空段", quantity: commands.length + " 处空段" } : undefined,
    summary: commands.length ? "已删除 " + commands.length + " 个空段落" : "当前文档没有可删除的空段落",
  };
}

// Slice runs in a single pass, including leading, trailing and repeated breaks.
function splitLines(content: RichText, range?: { start: number; end: number }) {
  const chars = Array.from(content.text);
  const lines: { start: number; end: number; content: RichText }[] = [];
  let start = 0,
    cursor = 0;
  for (let i = 0; i <= chars.length; i++) {
    if (i < chars.length && chars[i] !== "\n" && chars[i] !== "\r") continue;
    const crlf = chars[i] === "\r" && chars[i + 1] === "\n";
    // Never remove the unselected half of a CRLF pair.
    if (i < chars.length && range && (i < range.start || i + (crlf ? 2 : 1) > range.end)) {
      if (crlf) i++;
      continue;
    }
    const runs: RichText["runs"] = [];
    while (cursor < content.runs.length && content.runs[cursor]!.start < i) {
      const run = content.runs[cursor]!;
      if (run.end > start && start < i)
        runs.push({ start: Math.max(0, run.start - start), end: Math.min(run.end, i) - start, style: run.style });
      if (run.end > i) break;
      cursor++;
    }
    lines.push({ start, end: i, content: { text: chars.slice(start, i).join(""), runs } });
    if (crlf) i++;
    start = i + 1;
  }
  return lines;
}

export function splitParagraphCommands(
  model: DocumentModel,
  create: (content: RichText, source: DocumentBlock) => DocumentBlock,
  scope?: AdjustmentScope,
) {
  const blocks = new Map(model.blocks.map((b) => [b.id, b]));
  const notes = noteAnchors(model);
  const commands: DocumentCommand[] = [];
  let total = 0,
    skipped = 0;
  // Process each sibling list independently, from the end, so indices are stable.
  const split = (ids: string[], parentId: string | null) => {
    for (let index = ids.length - 1; index >= 0; index--) {
      const block = blocks.get(ids[index]!)!;
      if (
        !block.content ||
        !/[\r\n]/.test(block.content.text) ||
        !["paragraph", "heading", "quote", "callout", "todo"].includes(block.kind.type)
      )
        continue;
      const range = scope?.get(targetKey({ blockId: block.id }));
      if (scope && !range) continue;
      const lines = splitLines(block.content, range);
      if (lines.length < 2) continue;
      const anchors = (notes.get(block.id) ?? []).map((item) => ({
        ...item,
        line: lines.findIndex((l) => l.start <= item.note.anchor.start && item.note.anchor.end <= l.end),
      }));
      if (anchors.some((a) => a.line === -1)) {
        skipped++;
        continue;
      }
      const targets = [block.id];
      commands.push({ type: "replaceBlockText", blockId: block.id, content: lines[0]!.content });
      for (let i = 1; i < lines.length; i++) {
        const next = create(lines[i]!.content, block);
        commands.push({ type: "insertBlock", block: next, index: index + i, parentId });
        targets.push(next.id);
        total++;
      }
      for (const { note, noteKind, line } of anchors) {
        if (!line) continue;
        const offset = lines[line]!.start;
        const anchor = {
          ...note.anchor,
          blockId: targets[line]!,
          start: note.anchor.start - offset,
          end: note.anchor.end - offset,
        };
        commands.push({ type: "upsertNote", noteKind, note: { ...note, anchor } });
      }
    }
  };
  split(model.root, null);
  for (const block of model.blocks) if (block.children.length) split(block.children, block.id);
  const result = total ? "已将 " + total + " 处软换行拆分为独立段落" : "没有可拆分的段内换行";
  return { commands, summary: result + (skipped ? "，已跳过 " + skipped + " 个含跨行注释的段落" : "") };
}
