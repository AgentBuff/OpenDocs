import { parseInlineStyle, type DocumentBlock, type DocumentCommand, type DocumentModel, type DocumentSection, type RichText } from "@open-office/schema/artifact";
import { concatRichText } from "../richText.js";
import { buildClearDocumentCommands, buildParagraphBreakCommands, type BlockTextBoundary, type BlockTextRange, type TextCommandProjection } from "./textInputCommands.js";

/** Replace the selected body, including objects, while retaining its first page bands. */
export function buildDocumentReplacementCommands(projection: TextCommandProjection, semantics: DocumentModel["pageSemantics"], content: readonly RichText[], createBlockId = () => `block-${crypto.randomUUID()}`): DocumentCommand[] {
  const first = projection.getBlock(projection.getStructureSnapshot().root[0] ?? "");
  if (!first) return [];
  const paragraph: DocumentBlock = { ...first, id: first.content ? first.id : createBlockId(), kind: { type: "paragraph" }, data: { type: "none" }, children: [],
    content: content[0] ?? { text: "", runs: [] }, presentation: {
      align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0,
      lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false,
    } };
  const commands: DocumentCommand[] = first.content
    ? buildClearDocumentCommands(projection, semantics, content[0])
    : [
        { type: "insertBlock", index: 0, block: paragraph },
        ...projection.getStructureSnapshot().root.map((blockId): DocumentCommand => ({ type: "deleteBlock", blockId })),
        ...semantics.sections.slice(1).map((section): DocumentCommand => ({ type: "deleteSection", sectionId: section.id })),
        ...semantics.footnotes.map((note): DocumentCommand => ({ type: "deleteNote", noteKind: "footnote", noteId: note.id })),
        ...semantics.endnotes.map((note): DocumentCommand => ({ type: "deleteNote", noteKind: "endnote", noteId: note.id })),
        ...(semantics.sections[0] ? [{ type: "upsertSection" as const, section: { ...semantics.sections[0], startBlockId: paragraph.id }, index: 0 }] : []),
      ];
  for (const [index, text] of content.slice(1).entries()) commands.push({
    type: "insertBlock", index: index + 1,
    block: { ...paragraph, id: createBlockId(), content: text },
  });
  return commands;
}

/** Replace a logical text range with one or more paragraphs in one engine batch. */
export function buildTextReplacementCommands({
  projection, selection, content, sections = [], pageSemantics, createBlockId = () => `block-${crypto.randomUUID()}`,
}: {
  projection: TextCommandProjection;
  selection: BlockTextRange;
  content: readonly RichText[];
  sections?: readonly DocumentSection[];
  pageSemantics?: DocumentModel["pageSemantics"];
  createBlockId?: () => string;
}): { commands: DocumentCommand[]; focus: BlockTextBoundary } | null {
  const first = projection.getBlock(selection.start.blockId);
  if (!first?.content || content.length === 0) return null;
  if (selection.start.blockId === selection.end.blockId && selection.start.offset === selection.end.offset
    && content.length === 1 && content[0].text.length === 0) return null;
  const lastId = createBlockId();
  const base = buildParagraphBreakCommands({ projection, selection, nextBlockId: lastId, sections: pageSemantics?.sections ?? sections });
  const before = base.find((command): command is Extract<DocumentCommand, { type: "replaceBlockText" }> => command.type === "replaceBlockText");
  const insertion = base.find((command): command is Extract<DocumentCommand, { type: "insertBlock" }> => command.type === "insertBlock");
  if (!before || !insertion?.block.content) return null;
  const at = Math.min(selection.start.offset, Math.max(0, Array.from(first.content.text).length - 1));
  const inherited = parseInlineStyle(first.content.runs.find((run) => run.start <= at && at < run.end)?.style);
  const paragraphs = content.map((item): RichText => item.text && item.runs.length === 0
    ? { text: item.text, runs: [{ start: 0, end: Array.from(item.text).length, style: inherited }] }
    : item);
  const single = paragraphs.length === 1;
  const focus = { blockId: single ? first.id : lastId, offset: (single ? selection.start.offset : 0) + Array.from(paragraphs.at(-1)!.text).length };
  let rightLocation = projection.findLocation(selection.end.blockId);
  while (rightLocation?.parentId && rightLocation.parentId !== first.id) rightLocation = projection.findLocation(rightLocation.parentId);
  const childIndex = rightLocation?.parentId === first.id ? rightLocation.index + 1 : first.children.length;
  const commands = base.flatMap((command): DocumentCommand[] => {
    if (command === before) return [{ ...before, content: single
      ? concatRichText(before.content, paragraphs[0], insertion.block.content!)
      : concatRichText(before.content, paragraphs[0]) }];
    if (command === insertion) return single ? [] : [{ ...insertion, block: { ...insertion.block, content: concatRichText(paragraphs.at(-1)!, insertion.block.content!) } }];
    if (single && command.type === "moveBlock" && command.parentId === lastId) return [{ ...command, parentId: first.id, index: childIndex + command.index }];
    if (single && command.type === "upsertSection" && command.section.startBlockId === lastId) return [{ type: "deleteSection", sectionId: command.section.id }];
    return [command];
  });
  for (let index = 1; index < paragraphs.length - 1; index += 1) commands.push({
    type: "insertBlock", parentId: insertion.parentId, index: insertion.index + index - 1,
    block: { ...insertion.block, id: createBlockId(), children: [], content: paragraphs[index] },
  });
  if (pageSemantics) {
    const removedIds = new Set(base.flatMap((command) => command.type === "deleteBlock" ? [command.blockId] : []));
    const retainedChildren = new Set(projection.getBlock(selection.end.blockId)?.children ?? []);
    const insideRemovedSubtree = (id: string): boolean => {
      let current: string | undefined = id;
      while (current) {
        if (retainedChildren.has(current)) return false;
        if (removedIds.has(current)) return true;
        current = projection.findLocation(current)?.parentId;
      }
      return false;
    };
    for (const [noteKind, notes] of [["footnote", pageSemantics.footnotes], ["endnote", pageSemantics.endnotes]] as const) {
      for (const note of notes) {
        const anchor = note.anchor;
        if (anchor.rowId || anchor.cellId) {
          if (insideRemovedSubtree(anchor.blockId)) commands.push({ type: "deleteNote", noteKind, noteId: note.id });
          continue;
        }
        let mapped = anchor;
        if (anchor.blockId === first.id && anchor.end <= selection.start.offset) continue;
        if (anchor.blockId === selection.end.blockId && anchor.start >= selection.end.offset) mapped = {
          ...anchor, blockId: focus.blockId,
          start: focus.offset + anchor.start - selection.end.offset,
          end: focus.offset + anchor.end - selection.end.offset,
        };
        else if (anchor.blockId === first.id && anchor.start < selection.start.offset) mapped = { ...anchor, end: selection.start.offset };
        else if (anchor.blockId === selection.end.blockId && anchor.end > selection.end.offset) mapped = { ...anchor, blockId: focus.blockId, start: focus.offset, end: focus.offset + anchor.end - selection.end.offset };
        else if (anchor.blockId === first.id || insideRemovedSubtree(anchor.blockId)) {
          commands.push({ type: "deleteNote", noteKind, noteId: note.id });
          continue;
        }
        if (mapped !== anchor) commands.push({ type: "upsertNote", noteKind, note: { ...note, anchor: mapped } });
      }
    }
  }
  return { commands, focus };
}
