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

const measuredElements = [
  "[data-block-id]", "p", "blockquote", "pre", "h1", "h2", "h3", "h4", "h5", "h6",
  "li", "table", "tr", "td[rowspan]", "th[rowspan]", "img", "[data-print-image-frame]", "hr", "br",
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
  const measure = (rect: DOMRect) => {
    const start = Math.max(0, rect.top - origin);
    const end = rect.bottom - origin;
    if (!Number.isFinite(end) || end <= start) return;
    height = Math.max(height, end);
    return { start, end };
  };

  for (const element of flow.querySelectorAll<HTMLElement>(measuredElements)) {
    // Cropped source images extend outside their visible frame.
    if (element.matches("img") && element.closest("[data-print-image-frame]")) continue;
    const band = measure(element.getBoundingClientRect());
    if (!band) continue;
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
    range.selectNodeContents(node);
    for (const rect of range.getClientRects?.() ?? []) {
      const band = measure(rect);
      if (band && rect.width > 0) {
        lines.push(band);
        painted.push(band);
      }
    }
  }

  // Boxes extending beyond the available height can still be split at their
  // inner line boundaries, including oversized table rows and keep-lines paragraphs.
  const fits = (band: DocumentPageSlice) => band.end - band.start <= pageHeight;
  const protectedBands = mergeOverlaps([...keepTogether, ...lines].filter(fits));
  const lineBands = mergeOverlaps(lines.filter(fits));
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
      for (const bands of [protectedBands, lineBands]) {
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
