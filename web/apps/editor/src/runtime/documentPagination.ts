/** Unscaled CSS-pixel offsets in a section's continuous, read-only layout. */
export interface DocumentPageSlice {
  start: number;
  end: number;
}

function mergeOverlaps(bands: DocumentPageSlice[]): DocumentPageSlice[] {
  bands.sort((left, right) => left.start - right.start);
  const merged: DocumentPageSlice[] = [];
  for (const band of bands) {
    const last = merged.at(-1);
    // Touching lines/rows have a valid page boundary exactly at their common edge.
    if (last && band.start < last.end) last.end = Math.max(last.end, band.end);
    else merged.push({ ...band });
  }
  return merged;
}

// A browser range describes the font box, which can extend above and below
// its line at single spacing. Split small overlaps between successive rows at
// their midpoint. Preserve larger overlaps from mixed runs on the same row.
export function textRows(lines: DocumentPageSlice[]) {
  lines.sort((a, b) => a.start - b.start || b.end - a.end);
  const rows: DocumentPageSlice[] = [];
  for (const line of lines) {
    const prev = rows.at(-1);
    if (prev && line.start < prev.end) {
      const overlap = prev.end - line.start;
      if (overlap > Math.min(prev.end - prev.start, line.end - line.start) / 4) {
        prev.end = Math.max(prev.end, line.end);
        continue;
      }
      const boundary = line.start + overlap / 2;
      prev.end = boundary;
      rows.push({ start: boundary, end: line.end });
    } else {
      rows.push({ ...line });
    }
  }
  return rows;
}

function firstEndingAfter(bands: DocumentPageSlice[], offset: number) {
  let low = 0;
  let high = bands.length;
  while (low < high) {
    const middle = Math.floor((low + high) / 2);
    if (bands[middle].end <= offset) low = middle + 1;
    else high = middle;
  }
  return bands[low];
}

const paragraphSelector = "p, blockquote, pre, h1, h2, h3, h4, h5, h6, li";
const measuredElements = [
  "[data-block-id]", paragraphSelector, "table", "tr", "td[rowspan]", "th[rowspan]", "img", "[data-print-image-frame]", "hr", "br",
].join(",");

/** Measure a laid-out, auto-height flow at the actual paper content width. */
export function measureDocumentPages(flow: HTMLElement, pageHeight: number): DocumentPageSlice[] {
  if (!Number.isFinite(pageHeight) || pageHeight < 1) {
    throw new RangeError("页面正文可用高度须至少为一个像素");
  }
  const origin = flow.getBoundingClientRect().top;
  const painted: DocumentPageSlice[] = [];
  const keepTogether: DocumentPageSlice[] = [];
  const lines: DocumentPageSlice[] = [];
  const forced = new Set<number>();
  let height = 0;
  const paragraphs = new Map<Element, DocumentPageSlice>();
  const protectedRows = new Map<Element, DocumentPageSlice[]>();
  const measure = (rect: DOMRect, paragraph?: DocumentPageSlice) => {
    let start = Math.max(0, rect.top - origin);
    let end = rect.bottom - origin;
    // Range bounds can overhang the first and last line boxes. A small
    // descender overhang must not push a fitting line to a new sheet.
    if (paragraph) {
      const tolerance = rect.height / 4;
      if (paragraph.start - start <= tolerance) start = Math.max(start, paragraph.start);
      if (end - paragraph.end <= tolerance) end = Math.min(end, paragraph.end);
    }
    if (!Number.isFinite(end) || end <= start) return;
    height = Math.max(height, end);
    return { start, end };
  };

  for (const element of flow.querySelectorAll<HTMLElement>(measuredElements)) {
    // Cropped source images extend outside their visible frame.
    if (element.matches("img") && element.closest("[data-print-image-frame]")) continue;
    const band = measure(element.getBoundingClientRect());
    if (!band) continue;
    if (element.matches(paragraphSelector)) {
      paragraphs.set(element, band);
      if (element.dataset.widowControl || element.dataset.keepNext || element.previousElementSibling?.hasAttribute("data-keep-next")) {
        protectedRows.set(element, []);
      }
    }
    if (element.dataset.pageBreakBefore === "true" || element.style.breakBefore === "page") {
      forced.add(band.start);
    }
    const atomic = element.matches("tr, td[rowspan], th[rowspan], img, [data-print-image-frame], hr, br");
    if (atomic || !element.hasChildNodes()) painted.push(band);
    if (atomic || element.dataset.keepLines === "true" || element.style.breakInside === "avoid") {
      keepTogether.push(band);
    }
  }

  // One range per text node returns one box per wrapped fragment. Splitting a
  // node into characters would both distort grapheme clusters and force more layout work.
  const owner = flow.ownerDocument;
  const texts = owner.createTreeWalker(flow, NodeFilter.SHOW_TEXT);
  const range = owner.createRange();
  for (let node = texts.nextNode(); node; node = texts.nextNode()) {
    const parent = node.parentElement?.closest(paragraphSelector);
    const paragraph = parent ? paragraphs.get(parent) : undefined;
    range.selectNodeContents(node);
    for (const rect of range.getClientRects?.() ?? []) {
      const band = measure(rect, paragraph);
      if (band && rect.width > 0) {
        if (parent) protectedRows.get(parent)?.push(band);
        lines.push(band);
        painted.push(band);
      }
    }
  }

  // Boxes extending beyond the available height can still be split at their
  // inner line boundaries, including oversized table rows and keep-lines paragraphs.
  const fits = (band: DocumentPageSlice) => band.end - band.start <= pageHeight;
  // Only join the two outer pairs. Interior boundaries must remain available
  // for long paragraphs. Keep-next links the last line to the next first line.
  const rowsByElement = new Map<Element, DocumentPageSlice[]>();
  for (const [element, rects] of protectedRows) {
    const rows = rects.length ? textRows(rects.filter(fits)) : [paragraphs.get(element)!];
    rowsByElement.set(element, rows);
    if (element.getAttribute("data-widow-control") === "true" && rows.length > 1) {
      keepTogether.push({start:rows[0].start,end:rows[1].end},
        {start:rows[rows.length-2].start,end:rows[rows.length-1].end});
    }
  }
  const links: DocumentPageSlice[] = [];
  for (const [element, rows] of rowsByElement) {
    const next = element.nextElementSibling;
    if (!next || element.getAttribute("data-keep-next") !== "true") continue;
    const last = rows.at(-1);
    const firstRow = next.matches("table") ? next.querySelector("tr") : null;
    const first = firstRow ? measure(firstRow.getBoundingClientRect()) : rowsByElement.get(next)?.[0];
    if (last && first && last.start < first.end && !forced.has(paragraphs.get(next)?.start ?? first.start)) {
      // A rowspan crossing the first row already has a protected band.
      // Overlap it here so the heading travels with the entire row group.
      links.push({ start: last.start, end: first.end });
    }
  }
  const lineBands = textRows(lines.filter(fits));
  const protectedBands = mergeOverlaps([...keepTogether.filter(fits), ...lineBands]);
  // When the entire linked chain is taller than a page, relax the links
  // before letting a page boundary cut a row group or an intact paragraph.
  const breakPriorities = links.length
    ? [mergeOverlaps([...protectedBands, ...links.filter(fits)]), protectedBands, lineBands]
    : [protectedBands, lineBands];
  const visibleBands = mergeOverlaps(painted);
  const forcedOffsets = [...forced].sort((left, right) => left - right);
  const pages: DocumentPageSlice[] = [];
  let forcedIndex = 0;
  let start = 0;
  while (start < height) {
    const limit = Math.min(start + pageHeight, height);
    let end = limit;
    let explicitBreak = false;
    while (forcedIndex < forcedOffsets.length && forcedOffsets[forcedIndex] <= limit) {
      const offset = forcedOffsets[forcedIndex++];
      const firstContent = firstEndingAfter(visibleBands, start);
      // A page break before the first visible block (including after an
      // automatic break in its top margin) must not create a blank sheet.
      if (offset > start && firstContent && firstContent.start < offset) {
        end = offset;
        explicitBreak = true;
        break;
      }
    }
    if (!explicitBreak && limit < height) {
      // If overlapping floats/columns form an indivisible band taller than a
      // full page, first try cutting between text lines, then clip at the edge.
      for (const bands of breakPriorities) {
        const crossing = firstEndingAfter(bands, limit);
        if (!crossing || crossing.start >= limit) break;
        if (crossing.start > start) {
          end = crossing.start;
          break;
        }
      }
    }
    pages.push({ start, end });
    start = end;
  }
  return pages.length ? pages : [{ start: 0, end: 0 }];
}
