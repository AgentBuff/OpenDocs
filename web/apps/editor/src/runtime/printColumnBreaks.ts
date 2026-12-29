import { textRows, type DocumentPageSlice } from "./documentPagination.js";
import type { ColumnFragments } from "./printColumnFragments.js";

interface Prefix { node: HTMLElement; end: number }

// Measure rendered lines, not the number of runs, hard returns or glyphs.
// Outer spans may enclose several rows, so collect only leaf rectangles.
function lineCount(column: HTMLElement, node: HTMLElement) {
  const probe = !node.parentElement;
  if (probe) column.append(node);
  try {
    const doc = column.ownerDocument;
    const walker = doc.createTreeWalker(node, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
    const range = doc.createRange();
    const bands: DocumentPageSlice[] = [];
    for (let leaf = walker.nextNode(); leaf; leaf = walker.nextNode()) {
      if (leaf.nodeType === Node.TEXT_NODE) range.selectNodeContents(leaf);
      else if (leaf.nodeName === "BR") range.selectNode(leaf);
      else continue;
      for (const rect of range.getClientRects()) {
        if (rect.height > 0) bands.push({ start: rect.top, end: rect.bottom });
      }
    }
    return Math.max(1, textRows(bands).length);
  } finally {
    if (probe) node.remove();
  }
}

// A narrow column can continue into a wider one, including across pages.
// Grow the sample only until we know two lines will fit in the remaining text.
function hasPair(column: HTMLElement, parts: ColumnFragments, from: number) {
  for (let size = 64; ; size *= 2) {
    const end = Math.min(parts.length, from + size);
    if (lineCount(column, parts.copy(from, end)) >= 2) return true;
    if (end === parts.length) return false;
  }
}

// A complete candidate means keep-next needs at least its last line in
// the following column. A partial one is already split by the height limit.
// In either case widow control needs two lines on each side of the cut.
export function protectedPrefix(column: HTMLElement, following: HTMLElement,
  parts: ColumnFragments, from: number, candidate: Prefix): Prefix | null {
  const minimum = candidate.node.dataset.widowControl === "true" ? 2 : 1;
  let rows = lineCount(column, candidate.node);
  while (rows >= minimum) {
    if (candidate.end < parts.length && (minimum === 1 || hasPair(following, parts, candidate.end))) {
      return candidate;
    }
    if (rows === minimum) return null;
    // Back up by a complete visual line. Probing only grapheme boundaries
    // preserves combining marks, links, and styled runs across the cut.
    let lo = from, hi = candidate.end - 1;
    while (lo < hi) {
      const mid = Math.ceil((lo + hi) / 2);
      if (lineCount(column, parts.copy(from, mid)) < rows) lo = mid;
      else hi = mid - 1;
    }
    if (lo === from) return null;
    const end = parts.breakAt(from, lo);
    candidate = { node: parts.copy(from, end), end };
    rows = lineCount(column, candidate.node);
  }
  return null;
}
