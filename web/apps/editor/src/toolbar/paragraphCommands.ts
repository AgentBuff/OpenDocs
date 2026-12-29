import { shiftedListLevel } from "@open-office/schema/artifact";
import type { ParagraphTabStop, DocumentBlock, DocumentBlockKind, DocumentCommand, DocumentModel, ListLevel, ListMarker, ListPresentation } from "@open-office/schema/artifact";
import { isQuickStyle, quickInlinePatch } from "./documentStyles.js";
import { bodyFontSizePt } from "../typography/documentSizes.js";
import { nominalGapPx } from "../blocks/paragraphLayout.js";
import { numberedLists, sameLevels } from "../blocks/outlinePresets.js";
import type { BlockTextSelection } from "../utils/blockSelection.js";
import { inlineRangeCommand } from "./mixedInlineFormatting.js";
import type { BlockTextRange } from "../blocks/behaviors/textInputCommands.js";

export type ParagraphPresentationPatch = Extract<DocumentCommand, { type: "setBlockPresentation" }>["patch"];
export type RulerTabIntent =
  | { type: "tabStop"; action: "add"; stop: ParagraphTabStop }
  | { type: "tabStop"; action: "move"; from: number; to: number }
  | { type: "tabStop"; action: "remove"; from: number };
export type ParagraphFormatIntent =
  | RulerTabIntent
  | { type: "presentation"; patch: ParagraphPresentationPatch; defaultTabStopTwips?: number }
  | { type: "list"; kind: "bullet" | "ordered"; marker?: ListMarker | null; levels?: ListLevel[]; restartOnFormatChange?: boolean }
  | { type: "removeList" }
  | { type: "resumeNumbering"; list: ListPresentation | null }
  | { type: "style"; kind: DocumentBlockKind; namedStyle?: string; toggle?: boolean; inlineRanges?: readonly BlockTextSelection[] }
  | { type: "todo" }
  | { type: "addSpacing"; field: "spacingBefore" | "spacingAfter" }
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

/** Use the same character measure for the dialog and each selected paragraph. */
export function paragraphCharacterPt(block: DocumentBlock): number {
  const first = block.content?.runs[0];
  return first?.start === 0 && first.style.fontSize ? first.style.fontSize : bodyFontSizePt;
}

// Only list levels advance by one stored unit (18 pt). The paragraph buttons
// advance two characters. Outdent floors at zero, even for a negative start.
export function shiftParagraphIndent(block: DocumentBlock, steps: number): number {
  const start = block.presentation.indentStart;
  const next = start + steps * 2 * paragraphCharacterPt(block) / 18;
  if (steps < 0 && next <= 0.000001) return 0;
  return Math.min(20, next);
}

export function shiftListIndent(start: number, steps: number) {
  return Math.max(-20, Math.min(20, start + steps));
}

// Changing the numbering scheme of a selected outline starts a new list.
// Re-applying it with different indentation (indented vs flush) keeps depth.
// Do not discard levels in mixed selections, custom lists or a single item.
function restartOutline(targets: readonly DocumentBlock[], intent: ParagraphFormatIntent): boolean {
  if (intent.type !== "list" || intent.kind !== "ordered" || !intent.levels || !intent.restartOnFormatChange) return false;
  const first = targets[0]?.presentation.list;
  const previous = first?.levels;
  if (!previous || first.level !== 0 || !numberedLists.some(preset => sameLevels(previous, preset.levels))) return false;
  const next = intent.levels;
  if (!previous.some((level, i) => level.pattern !== next[i]?.pattern || level.format !== next[i]?.format)) return false;
  return targets.some(block => (block.presentation.list?.level ?? 0) > 0) && targets.every(block => {
    const list = block.presentation.list;
    return list?.kind === "ordered" && sameLevels(previous, list.levels);
  });
}

// Indents are stored in 18-point units. Paragraph gaps are CSS pixels.
export function galleryLayout(kind: DocumentBlockKind, name?: string): ParagraphPresentationPatch {
  const title = name === "AgentBuffTitle" ? 1 : name === "AgentBuffSubtitle" ? 2 : undefined;
  const inset = name === "AgentBuffIntenseQuote";
  const quote = name === "AgentBuffQuote";
  return {
    align: title || inset || quote ? "center" : "justify",
    wordBreak: false,
    indentStart: inset ? 2.4 : name === "AgentBuffListParagraph" ? 2 : 0,
    indentEnd: inset ? 2.4 : 0,
    firstLineIndent: 0, hangingIndent: 0,
    spacingBefore: inset ? 24 : quote ? 8 * 4 / 3 : 4,
    spacingAfter: inset ? 24 : 4,
    lineHeight: kind.type === "heading" && Number(kind.level) >= 5 ? 2 : 1,
    ...(title ? { outlineLevel: title } : {}),
  };
}

/** Plan one semantic batch; the engine remains responsible for applying and undoing it. */
export function buildParagraphFormatCommands(blocks: readonly DocumentBlock[], intent: ParagraphFormatIntent): DocumentCommand[] {
  const seen = new Set<string>();
  const targets = blocks.filter(block => {
    if (!block.content || !paragraphKinds.has(block.kind.type) || seen.has(block.id)) return false;
    seen.add(block.id);
    return true;
  });
  if (intent.type === "style") {
    const attrs = quickInlinePatch(intent.namedStyle);
    if (attrs) {
      // Selecting a character preset from a heading or quotation also leaves
      // that paragraph style. A normal paragraph keeps its own layout.
      const styled = targets.filter(b => b.kind.type === "heading" ||
        (b.kind.type === "paragraph" && isQuickStyle(b.presentation.namedStyle?.name)));
      const layout = buildParagraphFormatCommands(styled, { type: "style", kind: { type: "paragraph" } });
      const characters = (intent.inlineRanges ?? [])
        .filter(range => range.end > range.start || range.cellId)
        .map(range => inlineRangeCommand(range, attrs));
      return [...layout, ...characters];
    }
  }
  const commands: DocumentCommand[] = [];
  if (targets.length && intent.type === "presentation" && intent.defaultTabStopTwips !== undefined) {
    commands.push({ type: "setDefaultTabStop", twips: intent.defaultTabStopTwips });
  }
  const restart = restartOutline(targets, intent);
  const clearList = intent.type === "list" && !intent.levels && intent.marker === undefined && targets.length > 0 && targets.every(block => block.presentation.list?.kind === intent.kind && block.kind.type !== "heading" && block.kind.type !== "todo");
  const clearStyle = intent.type === "style" && intent.toggle && targets.every(b => b.kind.type === intent.kind.type);
  const clearTodo = intent.type === "todo" && targets.length > 0 && targets.every(block => block.kind.type === "todo");
  for (const block of targets) {
    let patch: ParagraphPresentationPatch;
    switch (intent.type) {
      case "tabStop": {
        // Apply a single marker edit to each paragraph's own array. Moving
        // onto another marker replaces that position, keeping the source style.
        const stops = block.presentation.tabStops ?? [];
        const source = intent.action === "add" ? undefined : stops.find(s => s.positionTwips === intent.from);
        if (intent.action !== "add" && !source) continue;
        const target = intent.action === "add" ? intent.stop
          : intent.action === "move" ? { ...source!, positionTwips: intent.to } : undefined;
        const next = stops.filter(s => s !== source && s.positionTwips !== target?.positionTwips);
        if (target) {
          if (!Number.isInteger(target.positionTwips) || target.positionTwips < 1 || target.positionTwips > 31680 || next.length >= 64) return [];
          next.push(target);
          next.sort((a, b) => a.positionTwips - b.positionTwips);
        }
        patch = { tabStops: next };
        break;
      }
      case "presentation":
        patch = intent.patch;
        break;
      case "addSpacing":
        patch = { [intent.field]: Math.min(1000, nominalGapPx(block.presentation[intent.field]) + 6) };
        break;
      case "indent":
      case "listIndent": {
        if (!Number.isInteger(intent.delta) || !intent.delta) return [];
        if (!block.presentation.list) {
          if (intent.type === "listIndent") continue;
          patch = { indentStart: shiftParagraphIndent(block, intent.delta) };
          break;
        }
        const level = shiftedListLevel(block.presentation.list, intent.delta);
        const delta = level - block.presentation.list.level;
        patch = { list: { ...block.presentation.list, level }, indentStart: shiftListIndent(block.presentation.indentStart, delta) };
        break;
      }
      case "resumeNumbering": {
        if (block !== targets[0]) continue;
        const existing = block.presentation.list;
        if (intent.list) {
          const delta = intent.list.level - (existing?.level ?? 0);
          patch = { list: intent.list, indentStart: shiftListIndent(block.presentation.indentStart, delta) };
        } else if (existing?.continuePrevious) {
          const { continuePrevious: _, ...restart } = existing;
          patch = { list: restart };
        } else continue;
        break;
      }
      case "removeList":
        if(!block.presentation.list) continue;
        patch = { list: null, indentStart: shiftListIndent(block.presentation.indentStart, -block.presentation.list.level) };
        break;
      case "list": {
        if (!clearList && (block.kind.type === "heading" || block.kind.type === "todo")) {
          commands.push({ type: "convertBlock", blockId: block.id, kind: { type: "paragraph" } });
        }
        // Menu entries always apply a style, including the default. Only the main button toggles.
        if (!clearList && !intent.levels && intent.marker === undefined && block.presentation.list?.kind === intent.kind) continue;
        const previousLevel = block.presentation.list?.level ?? 0;
        const level = clearList || restart ? 0 : Math.min(intent.levels ? 8 : 20, previousLevel);
        patch = { list: clearList ? null : {
          kind: intent.kind, level,
          ...(intent.levels ? {levels:intent.levels} : {}),
          ...(intent.marker ? { marker: intent.marker } : {}),
        } };
        if (level !== previousLevel) patch.indentStart = shiftListIndent(block.presentation.indentStart, level - previousLevel);
        break;
      }
      case "style": {
        // A link block owns a URL. Converting its label to a paragraph would discard it.
        if (block.kind.type === "link" || !paragraphKinds.has(intent.kind.type) || intent.kind.type === "link") continue;
        const kind = clearStyle ? { type: "paragraph" as const } : intent.kind;
        if (block.kind.type !== kind.type || (kind.type === "heading" && block.kind.type === "heading" && block.kind.level !== kind.level)) {
          commands.push({ type: "convertBlock", blockId: block.id, kind });
        }
        const name = !clearStyle && kind.type === "paragraph" ? intent.namedStyle : undefined;
        patch = { list: null, namedStyle: name ? { name } : null };
        // Selecting a paragraph style explicitly restores its default outline.
        if (block.presentation.outlineLevel !== undefined) patch.outlineLevel = null;
        if (!intent.toggle && (kind.type === "heading" || (kind.type === "paragraph" && (!name || isQuickStyle(name))))) {
          Object.assign(patch, galleryLayout(kind, name));
        }
        break;
      }
      case "todo":
        if (clearTodo || block.kind.type !== "todo") {
          commands.push({ type: "convertBlock", blockId: block.id, kind: { type: clearTodo ? "paragraph" : "todo" } });
        }
        patch = { list: null, namedStyle: null };
        break;
    }
    const currentList=block.presentation.list;
    if (intent.type==="list" && currentList && patch.list?.levels && currentList.kind===patch.list.kind &&
      currentList.level===patch.list.level && sameLevels(currentList.levels,patch.list.levels)) delete patch.list;
    const changed = Object.fromEntries(Object.entries(patch).filter(([key, value]) =>
      JSON.stringify(block.presentation[key as keyof typeof block.presentation]) !== JSON.stringify(value),
    )) as ParagraphPresentationPatch;
    if (Object.keys(changed).length) commands.push({ type: "setBlockPresentation", blockId: block.id, patch: changed });
  }
  return commands;
}
