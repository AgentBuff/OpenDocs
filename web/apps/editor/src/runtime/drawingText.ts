// SVG labels and raster exports need explicit line breaks. Keep a grapheme
// intact and prefer a legal CJK break when the line would end on an opening
// bracket or the next one would begin with punctuation.
const clusters = new Intl.Segmenter(undefined, { granularity: "grapheme" });
const opening = /^[（［｛《〈【「『〔〖“‘(\[{]$/u;
const closing = /^[，。！？；：、）］｝》〉】」』〕〗”’…,.!?:;)\]}]$/u;

export function firstDrawingCluster(text: string) {
  return clusters.segment(text).containing(0)?.segment ?? "";
}

export function drawingLines(
  text: string,
  advance: (grapheme: string) => number,
  available: (line: number) => number,
  limit = Infinity,
  anywhere = false,
): string[] {
  const lines: string[] = [];
  let row: { value: string; size: number }[] = [];
  let width = 0;
  function finish(count = row.length) {
    const line = row.splice(0, count);
    lines.push(line.map((item) => item.value).join(""));
    width = row.reduce((sum, item) => sum + item.size, 0);
  }
  for (const { segment } of clusters.segment(text)) {
    if (segment === "\n" || segment === "\r" || segment === "\r\n") {
      finish();
      if (lines.length >= limit) return lines;
      continue;
    }
    const size = advance(segment);
    while (row.length && width + size > available(lines.length)) {
      let count = row.length;
      if (!anywhere) {
        while (
          count > 0 &&
          (opening.test(row[count - 1]!.value) ||
            closing.test(row[count]?.value ?? segment))
        )
          count--;
      }
      // A narrow frame can be smaller than one punctuation pair.
      finish(count || row.length);
      if (lines.length >= limit) return lines;
    }
    row.push({ value: segment, size });
    width += size;
  }
  finish();
  return lines;
}
