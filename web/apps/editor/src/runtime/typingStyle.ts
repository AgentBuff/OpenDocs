import { bodyFontSizePt } from "../typography/documentSizes.js";
import { parseInlineStyle, type InlineStyle, type InlineStylePatch, type RichText } from "@open-office/schema/artifact";
import { concatRichText, inlineStyleKeys, sliceRichText } from "../blocks/richText.js";

export interface TypingTarget { blockId: string; rowId?: string; cellId?: string }
export interface TypingCaret extends TypingTarget { offset: number; forward?: boolean }

export function sameTypingTarget(left: TypingTarget, right: TypingTarget): boolean {
  return left.blockId === right.blockId && left.rowId === right.rowId && left.cellId === right.cellId;
}

export function inlineStyleAtCaret(content: RichText, caret: Pick<TypingCaret, "offset" | "forward">): InlineStyle {
  const length = Array.from(content.text).length;
  const index = caret.forward ? Math.min(caret.offset, length - 1) : Math.max(0, caret.offset - 1);
  return parseInlineStyle(content.runs.find((run) => run.start <= index && index < run.end)?.style);
}

/** Transient input intention: setting a preset neither writes a snapshot nor inserts a character. */
export class TypingStyle {
  private pending: { caret: TypingCaret; style: InlineStyle } | null = null;

  clear(): void { this.pending = null; }
  peek(): InlineStyle | null { return this.pending ? { ...this.pending.style } : null; }

  observe(caret: TypingCaret | null): void {
    if (this.pending && (!caret || !sameTypingTarget(caret, this.pending.caret) || caret.offset !== this.pending.caret.offset)) this.clear();
  }

  read(caret: TypingCaret | null): InlineStyle | null {
    this.observe(caret);
    return this.peek();
  }

  patch(caret: TypingCaret, content: RichText, patch: InlineStylePatch): InlineStyle {
    const current = this.read(caret) ?? inlineStyleAtCaret(content, caret);
    const next: Record<string, unknown> = { ...current };
    delete next.phonetic;
    delete next.enclosure;
    for (const [key, value] of Object.entries(patch)) {
      if (key === "fontSizeStep" && (value === 1 || value === -1)) {
        const size = current.fontSize ?? bodyFontSizePt;
        next.fontSize = Math.min(512, Math.max(Math.min(size, 1), size + value));
        continue;
      }
      if (value !== undefined) next[key] = value === null && ["bold", "italic", "underline", "strikethrough", "doubleStrike"].includes(key) ? false : value;
    }
    if (!next.underline) {
      next.underlineStyle = null;
      next.underlineColor = null;
    }
    if (!next.strikethrough) delete next.doubleStrike;
    const style = parseInlineStyle(next);
    this.pending = { caret: { ...caret }, style };
    return { ...style };
  }

  applyInput(target: TypingTarget, before: RichText, next: RichText, afterCaret?: TypingCaret | null): RichText {
    const pending = this.pending;
    if (!pending || !sameTypingTarget(target, pending.caret)) return next;
    // Some browsers emit both compositionend and a final input in the same task.
    // The first event already applied the preset to canonical text, while the DOM
    // may still contain its unstyled composition nodes until the renderer runs.
    if (before.text === next.text) return before;
    const oldChars = Array.from(before.text);
    const newChars = Array.from(next.text);
    const offset = pending.caret.offset;
    const delta = newChars.length - oldChars.length;
    if (delta > 0
      && newChars.slice(0, offset).join("") === oldChars.slice(0, offset).join("")
      && newChars.slice(offset + delta).join("") === oldChars.slice(offset).join("")) {
      // Use the known pre-input caret, not a longest-common-prefix diff: repeated letters
      // may make an insertion in the middle otherwise look as if it happened at the end.
      const content = concatRichText(
        sliceRichText(before, 0, offset),
        { text: newChars.slice(offset, offset + delta).join(""), runs: [{ start: 0, end: delta, style: { ...pending.style } }] },
        sliceRichText(before, offset, oldChars.length),
      );
      // Continuation input belongs to the same run even if the browser had not yet
      // rendered the preceding keystroke's nodes. Keep presets from creating a
      // separate persistent run for every native input event.
      const runs: RichText["runs"] = [];
      for (const run of content.runs) {
        const previous = runs.at(-1);
        if (previous?.end === run.start && inlineStyleKeys.every((key) => {
          const left = previous.style[key], right = run.style[key];
          // The engine persists letter spacing as f32. Its JSON round trip can
          // shorten a fractional CSS pixel value between two keystrokes.
          return left === right || (key === "letterSpacing" && typeof left === "number"
            && typeof right === "number" && Math.fround(left) === Math.fround(right));
        })) previous.end = run.end;
        else runs.push(run);
      }
      this.pending = { ...pending, caret: { ...pending.caret, offset: offset + delta, forward: false } };
      return { ...content, runs };
    }
    if (delta < 0 && afterCaret && sameTypingTarget(afterCaret, target)) {
      const removed = -delta;
      const start = afterCaret.offset;
      if (newChars.join("") === [...oldChars.slice(0, start), ...oldChars.slice(start + removed)].join("")
        && (offset === start || offset === start + removed)) {
        this.pending = { ...pending, caret: { ...afterCaret } };
        return next;
      }
    }
    // A replacement at another range is a new editing intention, not continuation at this caret.
    this.clear();
    return next;
  }
}

