import type { BlockPresentation, DocumentBlock, DocumentCommand, InlineStylePatch } from "@open-office/schema/artifact";
import { CLEAR_INLINE_FORMAT, toInlineStylePatch } from "../blocks/inlineFormat.js";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { readBlockTextSelection, type BlockTextSelection } from "../utils/blockSelection.js";
import { readTypingCaret } from "../utils/typingCaret.js";
import { clearParagraph } from "./adjustText.js";
import { isTableInlineSelection, readNativeTableInlineTarget, type ToolbarInlineSelection } from "./inlineCommands.js";
import { inlineRangeCommand, inlineRangeContent, restoreInlineRanges } from "./mixedInlineFormatting.js";
import type { ParagraphPresentationPatch } from "./paragraphCommands.js";

export type FormatPainter = {
  inline: InlineStylePatch;
  paragraph?: BlockPresentation;
  repeat: boolean;
  source: ToolbarInlineSelection;
};

// A hyperlink belongs to its text. Phonetic readings and enclosures are also
// content-specific, even when the visual formatting around them is copied.
export function painterPatch(style: Record<string, unknown>): InlineStylePatch | null {
  const visual = Object.fromEntries(
    Object.keys(CLEAR_INLINE_FORMAT)
      .filter((key) => key !== "phonetic" && key !== "enclosure")
      .map((key) => [key, style[key] ?? null]),
  );
  return toInlineStylePatch(visual);
}

function currentRange(logical?: ToolbarInlineSelection) {
  return logical ?? readNativeTableInlineTarget() ?? readBlockTextSelection();
}

export function capturePainter(
  session: BlockSessionApi,
  logical: ToolbarInlineSelection | undefined,
  repeat: boolean,
): FormatPainter | null {
  const source = currentRange(logical);
  const caret = !logical && !isTableInlineSelection(source) && !source.length ? readTypingCaret() : null;
  const attrs = session.captureInlineAttrs(caret ? undefined : source);
  const inline = attrs && painterPatch(attrs);
  if (!inline) return null;
  const first = isTableInlineSelection(source) ? undefined : (caret ?? source.find((r) => r.end > r.start));
  const block = first && !first.cellId ? session.projection.getBlock(first.blockId) : null;
  return {
    source,
    inline,
    paragraph: block?.kind.type === "paragraph" ? block.presentation : undefined,
    repeat,
  };
}

// Do not take the source's numbering, outline, named style or pagination
// constraints to the destination. Paragraph formatting is independent of text.
export function paintParagraph(source: BlockPresentation, target: BlockPresentation): ParagraphPresentationPatch {
  const patch: ParagraphPresentationPatch = {};
  for (const key of [
    "align",
    "wordBreak",
    "indentStart",
    "indentEnd",
    "firstLineIndent",
    "hangingIndent",
    "spacingBefore",
    "spacingAfter",
    "lineHeight",
    "tabStops",
    "textAlignment",
    "contextualSpacing",
    "kinsoku",
    "wrapLatin",
    "autoSpaceLatin",
    "autoSpaceDigits",
    "snapToGrid",
  ] as const) {
    if ((target.list || source.list) && (key === "indentStart" || key === "firstLineIndent" || key === "hangingIndent"))
      continue;
    const value = source[key];
    if (value !== target[key] && JSON.stringify(value) !== JSON.stringify(target[key]))
      Object.assign(patch, { [key]: value ?? null });
  }
  return patch;
}

export function formatRangeCommands(
  ranges: readonly BlockTextSelection[],
  lookup: (id: string) => DocumentBlock | null | undefined,
  painter: FormatPainter | null,
): DocumentCommand[] {
  const commands: DocumentCommand[] = [];
  const crossParagraph = !painter && ranges.filter((r) => !r.cellId && r.end > r.start).length > 1;
  for (const range of ranges) {
    const block = lookup(range.blockId);
    const content = inlineRangeContent(block, range);
    if (!block || !content || (!range.cellId && block.kind.type === "code")) continue;
    if (range.end === range.start && content.text) continue;
    if (!range.cellId && block.kind.type === "paragraph") {
      if (painter?.paragraph) {
        const patch = paintParagraph(painter.paragraph, block.presentation);
        if (Object.keys(patch).length) commands.push({ type: "setBlockPresentation", blockId: block.id, patch });
      } else if (!painter && (crossParagraph || (range.start === 0 && range.end === Array.from(content.text).length))) {
        clearParagraph(block, commands);
      }
    }
    if (range.end > range.start || range.cellId)
      commands.push(inlineRangeCommand(range, painter?.inline ?? CLEAR_INLINE_FORMAT));
  }
  return commands;
}

/** One batch for both layers of formatting and for all selected paragraphs. */
export function applyToolbarFormat(
  session: BlockSessionApi,
  logical: ToolbarInlineSelection | undefined,
  painter: FormatPainter | null,
  clicked?: EventTarget | null,
): boolean {
  if (session.state.editingLocked) return false;
  let target = currentRange(logical);
  // Clicking the toolbar again on the original (possibly mixed) selection
  // cancels the painter without flattening it or creating an undo entry.
  if (painter && !clicked && JSON.stringify(target) === JSON.stringify(painter.source)) return false;
  if (isTableInlineSelection(target)) {
    session.setInlineAttrs({ ...(painter?.inline ?? CLEAR_INLINE_FORMAT) }, target);
    return true;
  }
  if (!target.length) {
    if (logical) return false;
    const caret = readTypingCaret();
    if (!caret) return false;
    const block = session.projection.getBlock(caret.blockId);
    if (!block) return false;
    if (!painter) {
      const commands: DocumentCommand[] = [];
      if (!caret.cellId) clearParagraph(block, commands);
      if (commands.length) session.insertCommandBatch(commands);
      // Leave the existing characters and their inherited typing style intact.
      if (session.state.typingStyle || caret.cellId || !block.content?.text)
        session.setInlineAttrs(CLEAR_INLINE_FORMAT);
      return true;
    }
    // A single click with an armed painter selects the entire paragraph.
    // A second click on the toolbar without selecting a target just exits.
    if (
      !(clicked instanceof Element) ||
      clicked.closest<HTMLElement>("[data-block-id]")?.dataset.blockId !== caret.blockId
    )
      return false;
    const range = { blockId: caret.blockId, rowId: caret.rowId, cellId: caret.cellId, start: 0, end: 0 };
    const content = inlineRangeContent(block, range);
    if (!content) return false;
    range.end = Array.from(content.text).length;
    target = [range];
    if (!content.text && !caret.cellId) session.setInlineAttrs({ ...painter.inline });
  }
  const ranges = target;
  const commands = formatRangeCommands(ranges, (id) => session.projection.getBlock(id), painter);
  if (commands.length && session.insertCommandBatch(commands)) requestAnimationFrame(() => restoreInlineRanges(ranges));
  return true;
}
