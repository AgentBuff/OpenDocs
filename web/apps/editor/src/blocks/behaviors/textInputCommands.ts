import type { DocumentBlock, DocumentCommand, DocumentModel, DocumentSection, RichText } from "@open-office/schema/artifact";
import { concatRichText, sliceRichText } from "../richText.js";

export interface BlockTextBoundary {
  blockId: string;
  offset: number;
  rowId?: string;
  cellId?: string;
}

export interface BlockTextRange {
  start: BlockTextBoundary;
  end: BlockTextBoundary;
}

export interface ParagraphBreakOptions {
  exitList?: boolean;
  continuationList?: DocumentBlock["presentation"]["list"];
  continuationKind?: "todo";
}

export interface TextCommandProjection {
  getBlock(id: string): DocumentBlock | null;
  getStructureSnapshot(): { root: readonly string[] };
  findLocation(id: string): { parentId?: string; index: number } | null;
}

/** Replace the selected body without discarding the first section's page bands. */
export function buildClearDocumentCommands(projection: TextCommandProjection, semantics: DocumentModel["pageSemantics"], replacement?: RichText): DocumentCommand[] {
  const roots = projection.getStructureSnapshot().root;
  const keep = roots[0] && projection.getBlock(roots[0]);
  if (!keep) return [];
  const commands: DocumentCommand[] = [{ type: "resetBlock", blockId: keep.id }];
  for (const blockId of roots.slice(1)) commands.push({ type: "deleteBlock", blockId });
  for (const blockId of keep.children) commands.push({ type: "deleteBlock", blockId });
  for (const section of semantics.sections.slice(1)) commands.push({ type: "deleteSection", sectionId: section.id });
  for (const note of semantics.footnotes) commands.push({ type: "deleteNote", noteKind: "footnote", noteId: note.id });
  for (const note of semantics.endnotes) commands.push({ type: "deleteNote", noteKind: "endnote", noteId: note.id });
  if (replacement && (replacement.text.length > 0 || replacement.runs.length > 0)) commands.push({ type: "replaceBlockText", blockId: keep.id, content: replacement });
  return commands;
}

/** Plan one keyboard intent; only the canonical engine applies these commands. */
export function buildParagraphBreakCommands({
  projection,
  selection,
  nextBlockId,
  liveBlock,
  exitList = false,
  continuationList,
  continuationKind,
  sections = [],
}: {
  projection: TextCommandProjection;
  selection: BlockTextRange;
  nextBlockId: string;
  liveBlock?: { blockId: string; content: RichText };
  exitList?: boolean;
  continuationList?: DocumentBlock["presentation"]["list"];
  continuationKind?: "todo";
  sections?: readonly DocumentSection[];
}): DocumentCommand[] {
  const first = projection.getBlock(selection.start.blockId);
  const last = projection.getBlock(selection.end.blockId);
  const location = first && projection.findLocation(first.id);
  if (!first?.content || !last?.content || !location) return [];
  const contentFor = (block: DocumentBlock) => liveBlock?.blockId === block.id ? liveBlock.content : block.content!;
  const firstContent = contentFor(first);
  const lastContent = contentFor(last);
  const firstLength = Array.from(firstContent.text).length;
  const lastLength = Array.from(lastContent.text).length;
  if (!Number.isInteger(selection.start.offset) || !Number.isInteger(selection.end.offset)
    || selection.start.offset < 0 || selection.start.offset > firstLength
    || selection.end.offset < 0 || selection.end.offset > lastLength
    || (first.id === last.id && selection.end.offset < selection.start.offset)) return [];

  const ordered: string[] = [];
  const parents = new Map<string, string>();
  const visit = (id: string) => {
    const block = projection.getBlock(id);
    if (!block) return;
    ordered.push(id);
    for (const child of block.children) { parents.set(child, id); visit(child); }
  };
  projection.getStructureSnapshot().root.forEach(visit);
  const from = ordered.indexOf(first.id);
  const to = ordered.indexOf(last.id);
  if (from < 0 || to < from) return [];

  const prefix = sliceRichText(firstContent, 0, selection.start.offset);
  const suffix = sliceRichText(lastContent, selection.end.offset, lastLength);
  const presentation = {
    ...first.presentation,
    list: exitList || continuationKind === "todo" ? null : continuationList ?? first.presentation.list,
    indentStart: exitList ? 0 : first.presentation.indentStart,
    pageBreakBefore: false,
  };
  // Starting a fresh paragraph after an outline entry returns to body
  // text. Splitting in the middle keeps the suffix's original depth.
  if (!suffix.text.length) delete presentation.outlineLevel;
  const next: DocumentBlock = {
    id: nextBlockId,
    kind: continuationKind === "todo" ? { type: "todo" } : first.kind.type === "heading" && suffix.text.length > 0 ? first.kind : { type: "paragraph" },
    presentation,
    content: suffix,
    children: [],
    data: continuationKind === "todo" ? { type: "todo", data: { checked: false } } : { type: "none" },
  };
  const commands: DocumentCommand[] = [
    { type: "replaceBlockText", blockId: first.id, content: prefix },
    { type: "insertBlock", block: next, parentId: location.parentId, index: location.index + 1 },
  ];
  if (exitList) commands.unshift({
    type: "setBlockPresentation", blockId: first.id, patch: { list: null, indentStart: null },
  });

  if (first.id !== last.id) {
    // Children after the final text boundary are outside the selection. Move
    // them before deleting their old parent, preserving stable ids and data.
    last.children.forEach((blockId, index) => commands.push({ type: "moveBlock", blockId, parentId: nextBlockId, index }));
    const removed = new Set(ordered.slice(from + 1, to + 1));
    for (const blockId of removed) {
      if (!removed.has(parents.get(blockId) ?? "")) commands.push({ type: "deleteBlock", blockId });
    }
    // The final selected section still owns the unselected suffix. Its start
    // follows that suffix to the new root; fully consumed sections disappear.
    const removedSections = sections.filter((section) => removed.has(section.startBlockId));
    const retained = !location.parentId ? removedSections.at(-1) : undefined;
    for (const section of removedSections) {
      if (section !== retained) commands.push({ type: "deleteSection", sectionId: section.id });
    }
    if (retained) commands.push({
      type: "upsertSection", section: { ...retained, startBlockId: nextBlockId },
      index: sections.indexOf(retained) - (removedSections.length - 1),
    });
  }
  return commands;
}

/** Merge at a collapsed paragraph edge; objects between blocks stop the merge. */
export function buildParagraphMergeCommands({
  projection, selection, direction, liveBlock, sections = [],
}: {
  projection: TextCommandProjection;
  selection: BlockTextRange;
  direction: "backward" | "forward";
  liveBlock?: { blockId: string; content: RichText };
  sections?: readonly DocumentSection[];
}): { commands: DocumentCommand[]; focus: BlockTextBoundary } | null {
  if (selection.start.blockId !== selection.end.blockId || selection.start.offset !== selection.end.offset) return null;
  const current = projection.getBlock(selection.start.blockId);
  if (!current?.content) return null;
  const contentFor = (block: DocumentBlock) => liveBlock?.blockId === block.id ? liveBlock.content : block.content!;
  const length = Array.from(contentFor(current).text).length;
  if (selection.start.offset !== (direction === "backward" ? 0 : length)) return null;
  const ordered: DocumentBlock[] = [];
  const visit = (id: string) => {
    const block = projection.getBlock(id);
    if (!block) return;
    ordered.push(block);
    block.children.forEach(visit);
  };
  projection.getStructureSnapshot().root.forEach(visit);
  const index = ordered.findIndex((block) => block.id === current.id);
  const adjacent = ordered[index + (direction === "backward" ? -1 : 1)];
  if (!adjacent?.content || adjacent.kind.type === "code") return null;
  const left = direction === "backward" ? adjacent : current;
  const right = direction === "backward" ? current : adjacent;
  const rightLocation = projection.findLocation(right.id);
  if (!rightLocation) return null;
  const leftContent = contentFor(left);
  const commands: DocumentCommand[] = [{
    type: "replaceBlockText", blockId: left.id, content: concatRichText(leftContent, contentFor(right)),
  }];
  const childIndex = rightLocation.parentId === left.id ? rightLocation.index + 1 : left.children.length;
  right.children.forEach((blockId, offset) => commands.push({ type: "moveBlock", blockId, parentId: left.id, index: childIndex + offset }));
  commands.push({ type: "deleteBlock", blockId: right.id });
  for (const section of sections) {
    if (section.startBlockId === right.id) commands.push({ type: "deleteSection", sectionId: section.id });
  }
  return { commands, focus: { blockId: left.id, offset: Array.from(leftContent.text).length } };
}
