/** Immutable cuts into the rendered projection. Offsets never enter the document model. */
export interface ColumnFragments {
  length: number;
  copy: (from: number, to: number) => HTMLElement;
  breakAt: (from: number, fit: number) => number;
}

const clusters = new Intl.Segmenter(undefined, { granularity: "grapheme" });
const letters = /[\p{Script=Latin}\p{Number}_]/u;
const closing = /^[、。，；：！？）》」』】…,.!?:;)]/u;
const opening = /[（《「『【(]$/u;

function paragraphFragments(source: HTMLElement): ColumnFragments | null {
  const doc = source.ownerDocument;
  const walker = doc.createTreeWalker(source, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
  const runs: { node: Node; start: number; end: number }[] = [];
  let value = "";
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const text = node.nodeType === Node.TEXT_NODE ? node.nodeValue : node.nodeName === "BR" ? "\n" : "";
    if (!text) continue;
    runs.push({ node, start: value.length, end: value.length + text.length });
    value += text;
  }
  if (!value) return null;

  // Segment across run boundaries: a change of marks can occur inside a grapheme.
  const offsets = [0];
  for (const segment of clusters.segment(value)) offsets.push(segment.index + segment.segment.length);
  const length = offsets.length - 1;
  function runAt(index: number) {
    let lo = 0, hi = runs.length - 1;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (runs[mid].end <= index) lo = mid + 1;
      else hi = mid;
    }
    return runs[lo];
  }
  const glyph = (index: number) => value.slice(offsets[index], offsets[index + 1]);
  return {
    length,
    breakAt(from, fit) {
      // Avoid leaving opening punctuation at line end or splitting a word if
      // another break fits. Long unbroken tokens must still make progress.
      let end = fit;
      while (end > from && end < length && end - from >= (fit - from) / 2) {
        const left = glyph(end - 1), right = glyph(end);
        if (left === "\n" || !(opening.test(left) || closing.test(right) || (letters.test(left) && letters.test(right)))) break;
        end--;
      }
      return end > from && end < fit && end - from >= (fit - from) / 2 ? end : fit;
    },
    copy(from, to) {
      const start = runAt(offsets[from]), end = runAt(offsets[to] - 1);
      const range = doc.createRange();
      if (start.node.nodeName === "BR") range.setStartBefore(start.node);
      else range.setStart(start.node, offsets[from] - start.start);
      if (end.node.nodeName === "BR") range.setEndAfter(end.node);
      else range.setEnd(end.node, offsets[to] - end.start);

      // Range.cloneContents omits its common ancestor, including links and marks.
      let content: Node = range.cloneContents();
      let parent = range.commonAncestorContainer;
      if (parent.nodeType === Node.TEXT_NODE) parent = parent.parentNode!;
      while (parent !== source) {
        const shell = parent.cloneNode(false);
        shell.appendChild(content);
        content = shell;
        parent = parent.parentNode!;
      }
      const node = source.cloneNode(false) as HTMLElement;
      node.append(content);
      if (from > 0) {
        node.dataset.continuation = "true";
        Object.assign(node.style, { paddingTop: "0", marginTop: "0", textIndent: "0" });
      }
      if (to < length) Object.assign(node.style, { paddingBottom: "0", marginBottom: "0" });
      return node;
    },
  };
}

function tableFragments(source: HTMLTableElement): ColumnFragments | null {
  const rows = Array.from(source.rows);
  const cuts = [0];
  let protectedUntil = 0;
  for (const [i, row] of rows.entries()) {
    for (const cell of Array.from(row.cells)) {
      protectedUntil = Math.max(protectedUntil, cell.rowSpan === 0 ? rows.length : i + cell.rowSpan);
    }
    if (i + 1 >= protectedUntil || i + 1 === rows.length) cuts.push(i + 1);
  }
  if (cuts.length < 2) return null;
  return {
    length: cuts.length - 1,
    breakAt: (_, fit) => fit,
    copy(from, to) {
      const table = source.cloneNode(false) as HTMLTableElement;
      for (const node of source.children) {
        if (node.tagName === "COLGROUP" || (!from && node.tagName === "CAPTION")) table.append(node.cloneNode(true));
      }
      const body = table.createTBody();
      for (let i = cuts[from]; i < cuts[to]; i++) body.append(rows[i].cloneNode(true));
      if (from > 0) table.dataset.continuation = "true";
      return table;
    },
  };
}

export function columnFragments(source: HTMLElement): ColumnFragments | null {
  if (source instanceof HTMLTableElement) return tableFragments(source);
  if (!source.matches("p, blockquote, pre, h1, h2, h3, h4, h5, h6") ||
      source.matches(".block-attachment") || source.querySelector("img, svg, hr, table, input")) return null;
  return paragraphFragments(source);
}
