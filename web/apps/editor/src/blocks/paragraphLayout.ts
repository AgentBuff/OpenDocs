import type {
  BlockPresentation,
  DocumentBlock,
  LineHeight,
  ParagraphSpacing,
  LineTextAlignment,
} from "@open-office/schema/artifact";
import type { CSSProperties } from "react";

export function lineAlignmentCss(mode?: LineTextAlignment) {
  if (mode === "center") return "middle";
  if (mode === "top" || mode === "bottom") return mode;
  return "baseline";
}

// Align each run's own line box. The paragraph itself is a block, so a
// vertical-align declaration on that node would have no visible effect.
export function alignTextRuns(root: ParentNode, mode?: LineTextAlignment) {
  const align = lineAlignmentCss(mode);
  if (align === "baseline") return;
  for (const span of root.querySelectorAll<HTMLElement>("[data-run-start]")) {
    // DOCX imports normal script position as an explicit baseline.
    // Preserve that value for editing, but still align the run with its line.
    if (span.style.verticalAlign === "baseline") span.dataset.scriptBaseline = "true";
    else if (span.style.verticalAlign) continue;
    span.style.verticalAlign = align;
  }
}

export function paragraphGapCss(gap: ParagraphSpacing) {
  if (typeof gap === "number") return gap + "px";
  return gap === "auto" ? "0.5em" : gap.lineHundredths / 100 + "lh";
}

// The measurement dialog uses 12 points per line when switching to physical units.
export function nominalGapPx(gap: ParagraphSpacing) {
  if (typeof gap === "number") return gap;
  return gap === "auto" ? 8 : gap.lineHundredths * 16 / 100;
}

export function lineHeightCss(height: LineHeight) {
  if (typeof height === "number") return height;
  const size = height.twips / 20 + "pt";
  return height.rule === "exact" ? size : `max(1.2em, ${size})`;
}
export function lineHeightLabel(height: LineHeight) {
  return typeof height === "number"
    ? Number(height.toFixed(3)) + "倍"
    : (height.rule === "exact" ? "固定值 " : "最小值 ") +
        height.twips / 20 +
        " 磅";
}

// Keep these styles on the paragraph itself. Using spaces in text runs would
// change selections, clipboard text, and collaboration offsets.
export function paragraphLayout(p: Partial<BlockPresentation>): CSSProperties {
  const style: CSSProperties = {};
  if (p.keepNext) style.breakAfter = "avoid";
  if (p.widowControl !== undefined)
    style.widows = style.orphans = p.widowControl ? 2 : 1;
  if (p.kinsoku !== undefined) style.lineBreak = p.kinsoku ? "strict" : "loose";
  if (p.wrapLatin !== undefined)
    style.wordBreak = p.wrapLatin ? "break-all" : "normal";
  if (p.autoSpaceLatin !== undefined || p.autoSpaceDigits !== undefined) {
    // Chromium currently accepts normal/no-autospace, but not the two
    // independent ideograph flags. Mixed settings use inline padding.
    Object.assign(style, {
      textAutospace:
        (p.autoSpaceLatin ?? true) && (p.autoSpaceDigits ?? true)
          ? "normal"
          : "no-autospace",
    });
  }
  return style;
}

export function styleKey(block?: DocumentBlock) {
  if (!block) return;
  if (block.kind.type === "heading") return "heading-" + block.kind.level;
  return block.kind.type + ":" + (block.presentation?.namedStyle?.name ?? "");
}

export const OMIT_BEFORE = 1,
  OMIT_AFTER = 2;
// Use the full sibling order even when rows are virtualized or on another page.
export function contextualGaps(
  roots: readonly string[],
  blocks: ReadonlyMap<string, DocumentBlock>,
) {
  const result = new Map<string, number>();
  function inspect(ids: readonly string[]) {
    ids.forEach((id, i) => {
      const b = blocks.get(id);
      if (!b?.presentation?.contextualSpacing) return;
      const key = styleKey(b);
      const mask =
        (i > 0 && styleKey(blocks.get(ids[i - 1])) === key ? OMIT_BEFORE : 0) |
        (i + 1 < ids.length && styleKey(blocks.get(ids[i + 1])) === key
          ? OMIT_AFTER
          : 0);
      if (mask) result.set(id, mask);
    });
  }
  inspect(roots);
  for (const b of blocks.values()) if (b.children.length) inspect(b.children);
  return result;
}

type Spacing = Pick<BlockPresentation, "autoSpaceDigits" | "autoSpaceLatin">;
export function mixedSpacing(p?: Spacing) {
  const latin = p?.autoSpaceLatin ?? true,
    digits = p?.autoSpaceDigits ?? true;
  return latin === digits ? null : latin ? "latin" : "digits";
}

// Add visual space to an existing glyph, never an extra character. Keep
// boundary detection across inline formatting runs, but reset at hard breaks.
export function spaceMixedText(
  fragment: DocumentFragment,
  mode: ReturnType<typeof mixedSpacing>,
) {
  if (!mode) return;
  const ideograph = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u;
  const other = mode === "latin" ? /\p{Script=Latin}/u : /[0-9]/;
  const walker = document.createTreeWalker(
    fragment,
    NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT,
  );
  const nodes: Node[] = [];
  for (let n = walker.nextNode(); n; n = walker.nextNode())
    if (n.nodeType === Node.TEXT_NODE || n.nodeName === "BR") nodes.push(n);
  let prev = "";
  for (const n of nodes) {
    const value = n.textContent ?? "";
    if (n.nodeName === "BR") {
      prev = "";
      continue;
    }
    let last = 0,
      i = 0;
    const parts = document.createDocumentFragment();
    for (const char of value) {
      if (
        (ideograph.test(prev) && other.test(char)) ||
        (other.test(prev) && ideograph.test(char))
      ) {
        if (last < i) parts.append(value.slice(last, i));
        const span = document.createElement("span");
        span.style.paddingInlineStart = "0.125em";
        span.dataset.autospace = mode;
        span.textContent = char;
        parts.append(span);
        last = i + char.length;
      }
      i += char.length;
      prev = char;
    }
    if (last) {
      if (last < value.length) parts.append(value.slice(last));
      n.parentNode?.replaceChild(parts, n);
    }
  }
}
