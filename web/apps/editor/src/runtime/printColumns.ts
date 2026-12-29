import type { PageColumns } from "@open-office/schema/artifact";
import { protectedPrefix } from "./printColumnBreaks.js";
import { columnCount, customColumnStyle } from "./pageAppearance.js";
import { columnFragments, type ColumnFragments } from "./printColumnFragments.js";

type Layout = Exclude<PageColumns, "single">;
interface Block { source: HTMLElement; parts?: ColumnFragments | null }
interface Cursor { block: number; offset: number }
interface Result { body: HTMLElement; next: Cursor; used: number }

// Fit against the actual column, including native text wrapping, inline marks,
// padding, tables and margins. Only the chosen fragment stays in the column.
function fitPrefix(column: HTMLElement, parts: ColumnFragments, from: number, bottom: number) {
  let lo = from, hi = parts.length;
  let step = 64;
  const measureEnd = (end: number, omitGap = false) => {
    const node = parts.copy(from, end);
    column.append(node);
    if (omitGap) node.style.paddingBottom = "0";
    const edge = node.getBoundingClientRect().bottom;
    node.remove();
    return edge;
  };
  const tryEnd = (end: number) => measureEnd(end) <= bottom;
  // Bound the size of every probe for very long runs. Do not lay out the
  // entire remaining chapter again for each successive column.
  while (lo < hi) {
    const end = Math.min(hi, from + step);
    if (!tryEnd(end)) { hi = end - 1; break; }
    lo = end;
    step *= 2;
  }
  function refine() {
    while (lo < hi) {
      const mid = Math.ceil((lo + hi) / 2);
      if (tryEnd(mid)) lo = mid;
      else hi = mid - 1;
    }
  }
  refine();
  // A prefix drops the paragraph's bottom padding. If only that padding
  // overflowed, move the complete last line instead of a single grapheme.
  if (lo > from && lo === parts.length - 1) {
    const lastLine = measureEnd(parts.length, true);
    if (lastLine <= bottom) {
      bottom = lastLine - 0.01;
      hi = lo;
      lo = from;
      refine();
    }
  }
  if (lo === from) return null;
  const boundary = parts.breakAt(from, lo);
  if (boundary !== lo && tryEnd(boundary)) lo = boundary;
  return { node: parts.copy(from, lo), end: lo };
}

function keepLines(source: HTMLElement) {
  return source.dataset.keepLines === "true" || source.style.breakInside === "avoid";
}

// The next block could not start here. Walk backwards through the trailing
// keep-next chain, moving only its linked lines where a paragraph can split.
// A forced break already ended the block array, so it always wins.
function keepWithFollowing(column: HTMLElement, following: HTMLElement, blocks: Block[],
  start: Cursor, next: Cursor, balancing: boolean) {
  if (next.offset || next.block === blocks.length) return;
  let index = next.block;
  while (index > start.block && blocks[index - 1].source.dataset.keepNext === "true") {
    const block = blocks[--index];
    const from = index === start.block ? start.offset : 0;
    if (!keepLines(block.source)) {
      if (block.parts === undefined) block.parts = columnFragments(block.source);
      const parts = block.parts;
      if (parts && parts.length > from + 1) {
        const node = column.children[index - start.block] as HTMLElement;
        const prefix = protectedPrefix(column, following, parts, from, { node, end: parts.length });
        if (prefix) {
          while (column.lastElementChild !== node) column.lastElementChild!.remove();
          node.replaceWith(prefix.node);
          next.block = index;
          next.offset = prefix.end;
          return;
        }
      }
    }
  }
  if (index === next.block) return;
  // Reject a balancing probe that would separate the group. If even a
  // full, empty column cannot hold it, keep the original break for progress.
  if (index === start.block && !balancing) return;
  while (column.childElementCount > index - start.block) column.lastElementChild!.remove();
  next.block = index;
  next.offset = index === start.block ? start.offset : 0;
}

function placePage(flow: HTMLElement, blocks: Block[], start: Cursor, layout: PageColumns, height: number, fullHeight: number): Result {
  const body = flow.cloneNode(false) as HTMLElement;
  const grid = flow.ownerDocument.createElement("div");
  grid.className = "page-column-grid";
  grid.dataset.columnLayout = typeof layout === "string" ? layout : "custom";
  if (layout === "single") grid.style.gridTemplateColumns = "minmax(0, 1fr)";
  for (const [name,value] of Object.entries(customColumnStyle(layout))) {
    if (name.startsWith("--")) grid.style.setProperty(name, value);
    else Object.assign(grid.style,{[name]:value});
  }
  const columns = Array.from({ length: columnCount(layout) }, () => {
    const column = flow.ownerDocument.createElement("div");
    column.dataset.blockKind = "column";
    grid.append(column);
    return column;
  });
  body.append(grid);
  flow.parentElement!.append(body);
  const next = { ...start };
  let used = 0;
  try {
    const top = grid.getBoundingClientRect().top;
    const bottom = top + height;
    for (const [index, column] of columns.entries()) {
      const columnStart = { ...next };
      const following = columns[(index + 1) % columns.length];
      while (next.block < blocks.length) {
        const block = blocks[next.block];
        const source = block.source;
        if (!next.offset && column.childElementCount && source.style.breakBefore === "column") break;
        const keep = keepLines(source);
        if (!next.offset && (!block.parts || keep)) {
          const whole = source.cloneNode(true) as HTMLElement;
          column.append(whole);
          const rect = whole.getBoundingClientRect();
          if (rect.bottom <= bottom) {
            used = Math.max(used, rect.bottom - top);
            next.block++;
            continue;
          }
          whole.remove();
          // An intact paragraph that fits on a fresh column moves as a unit.
          if (keep && rect.height <= fullHeight && (column.childElementCount || height < fullHeight)) break;
          if (block.parts === undefined) block.parts = columnFragments(source);
        }
        const parts = block.parts;
        let piece = parts && fitPrefix(column, parts, next.offset, bottom);
        if (piece && parts && piece.end < parts.length && source.dataset.widowControl === "true") {
          const protectedPiece = protectedPrefix(column, following, parts, next.offset, piece);
          if (!protectedPiece && (column.childElementCount || height < fullHeight)) break;
          piece = protectedPiece ?? piece;
        }
        if (piece && parts) {
          column.append(piece.node);
          used = Math.max(used, piece.node.getBoundingClientRect().bottom - top);
          if (piece.end < parts.length) {
            next.offset = piece.end;
            break;
          }
          next.block++;
          next.offset = 0;
          continue;
        }
        if (column.childElementCount || height < fullHeight) break;

        // A single unbreakable row group, graphic or glyph can exceed even
        // a fresh paper column. Scale that unit only, never discard its tail.
        const unit = block.parts ? block.parts.copy(next.offset, next.offset + 1) : source.cloneNode(true) as HTMLElement;
        column.append(unit);
        const rect = unit.getBoundingClientRect();
        const ratio = Math.min(1, height / Math.max(1, rect.bottom - top), column.clientWidth / Math.max(1, unit.scrollWidth));
        unit.style.zoom = String(ratio);
        used = height;
        if (block.parts && next.offset + 1 < block.parts.length) next.offset++;
        else { next.block++; next.offset = 0; }
        break;
      }
      keepWithFollowing(column, following, blocks, columnStart, next, height < fullHeight);
      // During a balancing probe never advance past an empty left column.
      if (!column.childElementCount || next.block === blocks.length) break;
    }
    return { body, next, used };
  } finally {
    body.remove();
  }
}

// A print column may be narrower than the sum of the original fixed widths.
// Resolve to proportions once, so every fragment has the same column ratios.
function sizedTable(source: HTMLTableElement) {
  const table = source.cloneNode(true) as HTMLTableElement;
  const columns = Array.from(table.querySelectorAll("col"));
  const widths = columns.map(column => parseFloat(column.style.width) || 0);
  const fixed = widths.filter(width => width > 0);
  if (!fixed.length) return table;
  const fallback = fixed.reduce((sum, width) => sum + width, 0) / fixed.length;
  const total = fallback * widths.length;
  columns.forEach((column, i) => { column.style.width = `${(widths[i] || fallback) / total * 100}%`; });
  return table;
}

/** Resolve each forced page independently, flowing left to right, then down
 * to the next sheet. Only the last sheet before a page break is balanced. */
export function paginateColumns(flow: HTMLElement, layout: Layout, height: number): HTMLElement[] {
  const pages: HTMLElement[] = [];
  const blocks: Block[] = [];
  let wide = false, remaining = height;
  const finish = () => {
    const columns = wide ? "single" : layout;
    let start: Cursor = { block: 0, offset: 0 };
    while (start.block < blocks.length) {
      let result = placePage(flow, blocks, start, columns, remaining, height);
      // A partial sheet must never shrink an unsplittable object. Try it
      // again on a fresh sheet before using the oversized-unit fallback.
      if (remaining < height && result.next.block === start.block && result.next.offset === start.offset) {
        remaining = height;
        result = placePage(flow, blocks, start, columns, height, height);
      }
      if (result.next.block === blocks.length) {
        let lo = 0, hi = Math.min(remaining, Math.ceil(result.used));
        // Find the shortest height that holds the same remaining content.
        // Failed probes never alter the section or consume the cursor.
        while (hi - lo > 1) {
          const mid = Math.floor((lo + hi) / 2);
          const balanced = placePage(flow, blocks, start, columns, mid, height);
          if (balanced.next.block === blocks.length) { result = balanced; hi = mid; }
          else lo = mid;
        }
      }
      if (remaining === height) pages.push(result.body);
      else pages.at(-1)!.append(...Array.from(result.body.children));
      remaining -= Math.max(1, Math.ceil(result.used));
      if (remaining <= 0 || result.next.block < blocks.length) remaining = height;
      start = result.next;
    }
    blocks.length = 0;
  };
  const add = (source: HTMLElement) => {
    if (source.dataset.pageBreakBefore === "true" || source.style.breakBefore === "page") {
      finish();
      remaining = height;
    }
    const fullWidth = source.dataset.fullWidth === "true";
    if (fullWidth !== wide) {
      finish();
      wide = fullWidth;
    }
    if (source.dataset.blockKind === "page") Array.from(source.children).forEach(child => add(child as HTMLElement));
    else blocks.push({ source: source instanceof HTMLTableElement ? sizedTable(source) : source });
  };
  Array.from(flow.children).forEach(child => add(child as HTMLElement));
  finish();
  return pages.length ? pages : [flow.cloneNode(false) as HTMLElement];
}
