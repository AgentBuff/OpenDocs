import type { DocumentBlock, DocumentModel, DocumentNote } from "@open-office/schema/artifact";
import type { BlockTextRange } from "../blocks/behaviors/textInputCommands.js";
import { richTextToClipboardDom, sliceRichText } from "../blocks/richText.js";
import { documentClipboardPayload, type DocumentClipboardPayload } from "./documentSelection.js";
import { isMixedRange, mixedClipboard, units } from "./mixedDocumentSelection.js";

/** A native HTML copy can include review data attributes even if generated text
 * is absent from the plain-text selection. Only copy the committed run slice. */
export function singleSurfaceClipboard(model: DocumentModel, {start, end}: BlockTextRange): DocumentClipboardPayload | null {
  if (start.blockId !== end.blockId || start.rowId !== end.rowId || start.cellId !== end.cellId
    || start.offset < 0 || start.offset >= end.offset) return null;
  const source = units(model).find(({ target }) => target.blockId === start.blockId
    && target.rowId === start.rowId && target.cellId === start.cellId)?.content;
  if (!source || end.offset > Array.from(source.text).length) return null;
  const content = sliceRichText(source, start.offset, end.offset);
  const container = document.createElement("div");
  container.append(richTextToClipboardDom(content));
  return { text: content.text, html: container.innerHTML };
}

export interface CapturedDocumentRange {
  selection: BlockTextRange;
  model: string;
  payload: DocumentClipboardPayload;
}

/** Clipboard projection follows canonical tree order, including unmounted objects between endpoints. */
export function captureDocumentRange(model: DocumentModel, selection: BlockTextRange, assetUrl: (id: string) => string): CapturedDocumentRange | null {
  if (isMixedRange(selection)) {
    const payload = mixedClipboard(model, selection, assetUrl);
    return payload ? { selection, model: JSON.stringify(model), payload } : null;
  }
  const byId = new Map(model.blocks.map((block) => [block.id, block]));
  const ordered: DocumentBlock[] = [];
  const visit = (id: string) => { const block = byId.get(id); if (block) { ordered.push(block); block.children.forEach(visit); } };
  model.root.forEach(visit);
  const first = ordered.findIndex((block) => block.id === selection.start.blockId);
  const last = ordered.findIndex((block) => block.id === selection.end.blockId);
  if (first < 0 || last < first) return null;
  const start = selection.start.offset; const end = selection.end.offset;
  const firstText = ordered[first].content; const lastText = ordered[last].content;
  if (!firstText || !lastText || !Number.isInteger(start) || !Number.isInteger(end)
    || start < 0 || start > Array.from(firstText.text).length || end < 0 || end > Array.from(lastText.text).length
    || (first === last && start >= end)) return null;
  const selected = ordered.slice(first, last + 1).map((block, index, blocks): DocumentBlock => ({
    ...block, children: [], content: block.content ? sliceRichText(block.content,
      index === 0 ? start : 0, index === blocks.length - 1 ? end : Array.from(block.content.text).length) : null,
  }));
  const selectedIds = new Set(selected.map((block) => block.id));
  const includedNote = (note: DocumentNote) => selectedIds.has(note.anchor.blockId)
    && (note.anchor.blockId !== selection.start.blockId || note.anchor.start >= start)
    && (note.anchor.blockId !== selection.end.blockId || note.anchor.end <= end);
  const projection: DocumentModel = { ...model, blocks: selected, root: selected.map((block) => block.id), references: {
    ...model.references,
    captions: model.references.captions.filter(item => item.blockId !== selection.start.blockId || start === 0),
    crossReferences: model.references.crossReferences.filter(item => item.blockId !== selection.end.blockId || end === Array.from(lastText.text).length),
  }, pageSemantics: {
    sections: [], footnotes: model.pageSemantics.footnotes.filter(includedNote), endnotes: model.pageSemantics.endnotes.filter(includedNote),
  } };
  return { selection: { start: { ...selection.start }, end: { ...selection.end } }, model: JSON.stringify(model), payload: documentClipboardPayload(projection, assetUrl, model) };
}

/** Await clipboard success before invoking the canonical deletion entry point. */
export async function commitCapturedDocumentCut(captured: CapturedDocumentRange, {
  write, readModel, replace, selectionUnchanged = () => true,
}: {
  write: (payload: DocumentClipboardPayload) => Promise<void>;
  readModel: () => DocumentModel | null;
  replace: (selection: BlockTextRange) => boolean;
  selectionUnchanged?: () => boolean;
}): Promise<"applied" | "stale" | "unavailable"> {
  await write(captured.payload);
  if (JSON.stringify(readModel()) !== captured.model || !selectionUnchanged()) return "stale";
  return replace(captured.selection) ? "applied" : "unavailable";
}
