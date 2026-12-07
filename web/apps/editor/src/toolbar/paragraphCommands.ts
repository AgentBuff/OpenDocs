import type { DocumentBlock, DocumentCommand, DocumentModel } from "@open-office/schema/artifact";
import type { BlockTextRange } from "../blocks/behaviors/textInputCommands.js";

export type ParagraphPresentationPatch = Extract<DocumentCommand, { type: "setBlockPresentation" }>["patch"];
export type ParagraphFormatIntent =
  | { type: "presentation"; patch: ParagraphPresentationPatch }
  | { type: "list"; kind: "bullet" | "ordered" }
  | { type: "todo" }
  | { type: "indent"; delta: number }
  | { type: "listIndent"; delta: number };

const paragraphKinds = new Set(["paragraph", "heading", "quote", "callout", "todo", "link", "code"]);

/** Translate the paragraph dialog's field names at its semantic-command boundary. */
export function normalizeParagraphPresentationPatch(
  input: ParagraphPresentationPatch & { indentLevel?: number | null; indentRight?: number | null },
): ParagraphPresentationPatch {
  const { indentLevel, indentRight, ...patch } = input;
  return {
    ...patch,
    ...(indentLevel === undefined ? {} : { indentStart: indentLevel }),
    ...(indentRight === undefined ? {} : { indentEnd: indentRight }),
  };
}

/** Resolve paragraph targets from the canonical tree, including empty and unmounted blocks. */
export function selectedParagraphBlockIds(
  model: DocumentModel,
  selection: BlockTextRange | null,
  activeBlockId: string | null,
  wholeDocument: boolean,
): string[] {
  const byId = new Map(model.blocks.map(block => [block.id, block]));
  const ordered: string[] = [];
  const visited = new Set<string>();
  const visit = (id: string) => {
    if (visited.has(id)) return;
    visited.add(id);
    const block = byId.get(id);
    if (!block) return;
    ordered.push(id);
    block.children.forEach(visit);
  };
  model.root.forEach(visit);
  if (wholeDocument) return ordered;
  if (!selection) return activeBlockId && byId.has(activeBlockId) ? [activeBlockId] : [];
  let start = ordered.indexOf(selection.start.blockId);
  let end = ordered.indexOf(selection.end.blockId);
  if (start < 0 || end < 0) return [];
  let endOffset = selection.end.offset;
  if (start > end) {
    [start, end] = [end, start];
    endOffset = selection.start.offset;
  }
  return ordered.slice(start, end + (start === end || endOffset > 0 ? 1 : 0));
}

/** Plan one semantic batch; the engine remains responsible for applying and undoing it. */
export function buildParagraphFormatCommands(blocks: readonly DocumentBlock[], intent: ParagraphFormatIntent): DocumentCommand[] {
  const seen = new Set<string>();
  const targets = blocks.filter(block => {
    if (!block.content || !paragraphKinds.has(block.kind.type) || seen.has(block.id)) return false;
    seen.add(block.id);
    return true;
  });
  const commands: DocumentCommand[] = [];
  const clearList = intent.type === "list" && targets.length > 0 && targets.every(block => block.presentation.list?.kind === intent.kind && block.kind.type !== "heading" && block.kind.type !== "todo");
  const clearTodo = intent.type === "todo" && targets.length > 0 && targets.every(block => block.kind.type === "todo");
  for (const block of targets) {
    let patch: ParagraphPresentationPatch;
    switch (intent.type) {
      case "presentation":
        patch = intent.patch;
        break;
      case "indent":
        if (!Number.isFinite(intent.delta)) return [];
        patch = { indentStart: Math.max(0, Math.min(20, block.presentation.indentStart + intent.delta)) };
        break;
      case "listIndent": {
        if (!Number.isFinite(intent.delta)) return [];
        if (!block.presentation.list) continue;
        const level = Math.max(0, Math.min(9, block.presentation.list.level + intent.delta));
        const delta = level - block.presentation.list.level;
        patch = { list: { ...block.presentation.list, level }, indentStart: Math.max(0, Math.min(20, block.presentation.indentStart + delta)) };
        break;
      }
      case "list":
        if (!clearList && (block.kind.type === "heading" || block.kind.type === "todo")) {
          commands.push({ type: "convertBlock", blockId: block.id, kind: { type: "paragraph" } });
        }
        patch = { list: clearList ? null : { kind: intent.kind, level: block.presentation.list?.level ?? 0 } };
        break;
      case "todo":
        if (clearTodo || block.kind.type !== "todo") {
          commands.push({ type: "convertBlock", blockId: block.id, kind: { type: clearTodo ? "paragraph" : "todo" } });
        }
        patch = { list: null };
        break;
    }
    const changed = Object.fromEntries(Object.entries(patch).filter(([key, value]) =>
      JSON.stringify(block.presentation[key as keyof typeof block.presentation]) !== JSON.stringify(value),
    )) as ParagraphPresentationPatch;
    if (Object.keys(changed).length) commands.push({ type: "setBlockPresentation", blockId: block.id, patch: changed });
  }
  return commands;
}
