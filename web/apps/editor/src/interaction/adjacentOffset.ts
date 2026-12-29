export function adjacentOffset(text: string, offset: number, backward: boolean) {
  // Anchors use Unicode scalars. Segmenter indexes UTF-16, so count scalars
  // within each grapheme rather than copying its index into the anchor.
  const segments = new Intl.Segmenter(undefined, { granularity: "grapheme" }).segment(text);
  let cursor = 0;
  for (const { segment } of segments) {
    const end = cursor + Array.from(segment).length;
    if (backward && offset <= end) return cursor;
    if (!backward && offset < end) return end;
    cursor = end;
  }
  return cursor;
}
