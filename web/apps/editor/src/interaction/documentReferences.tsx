import { effectiveOutlineLevel } from "../runtime/tocSettings.js";
import { createContext, useContext, useMemo, type ReactNode } from "react";
import type { DocumentModel, ReferenceDisplay } from "@open-office/schema/artifact";

export function resolveDocumentReference(model: DocumentModel, id: string, display: ReferenceDisplay): { blockId: string; text: string } | null {
  const blocks = new Map(model.blocks.map(block => [block.id, block]));
  const bookmark = model.references.bookmarks.find(item => item.id === id);
  if (bookmark) {
    const block = blocks.get(bookmark.blockId); if (!block) return null;
    return { blockId: block.id, text: display === "text" ? block.content?.text || bookmark.name : bookmark.name };
  }
  const caption = model.references.captions.find(item => item.id === id);
  if (!caption || !blocks.has(caption.blockId) || !blocks.has(caption.targetBlockId)) return null;
  const pending = [...model.root].reverse();
  const chapters = Array<number>(caption.chapterLevel ?? 0).fill(0);
  const matching = new Set(model.references.captions.filter(c => c.label === caption.label &&
    c.chapterLevel === caption.chapterLevel && blocks.has(c.targetBlockId)).map(c => c.blockId));
  let number = 0;
  while (pending.length) {
    const block = blocks.get(pending.pop()!); if (!block) return null;
    const level = chapters.length ? effectiveOutlineLevel(block) : 0;
    if (level && level <= chapters.length) {
      chapters[level - 1]++;
      chapters.fill(0, level);
      number = 0;
    }
    if (matching.has(block.id)) number++;
    if (block.id === caption.blockId) break;
    pending.push(...[...block.children].reverse());
  }
  const sequence = chapters.length ? chapters.join(".") + (caption.chapterSeparator ?? "-") + number : String(number);
  const label = caption.hideLabel ? sequence : caption.label + " " + sequence;
  return { blockId: caption.blockId, text: display === "number" ? sequence : display === "text" ? blocks.get(caption.blockId)!.content?.text || label : label };
}
const ReferenceContext = createContext<Map<string, { text: string; target: string | null; kind: string }>>(new Map());
export function DocumentReferenceView({ model, children }: { model: DocumentModel | null; children: ReactNode }) {
  const rows = useMemo(() => {
    const result = new Map<string, { text: string; target: string | null; kind: string }>();
    if (!model) return result;
    for (const caption of model.references.captions) { const target = resolveDocumentReference(model, caption.id, "labelAndNumber"); result.set(caption.blockId, { text: target?.text ?? "题注目标已删除", target: target ? caption.targetBlockId : null, kind: "caption" }); }
    for (const reference of model.references.crossReferences) { const target = resolveDocumentReference(model, reference.targetId, reference.display); result.set(reference.blockId, { text: target?.text ?? "引用目标已删除", target: target?.blockId ?? null, kind: "reference" }); }
    return result;
  }, [model]);
  return <ReferenceContext.Provider value={rows}>{children}</ReferenceContext.Provider>;
}
export function ReferenceAdornment({ blockId, locate, placement }: { blockId: string; locate: (id: string) => void; placement: "before" | "after" }) {
  const item = useContext(ReferenceContext).get(blockId);
  if (!item || (item.kind === "caption" ? placement !== "before" : placement !== "after")) return null;
  return <span className="document-reference-value" data-reference-kind={item.kind} contentEditable={false}>{item.target ? <button type="button" onClick={() => locate(item.target!)}>{item.text}</button> : <span role="status">{item.text}</span>}</span>;
}
