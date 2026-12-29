/** Script boundaries are view-only. Keep in sync with western_html in oo-document. */
export function scriptParts(text: string): { western: boolean; text: string }[] {
  const parts: { western: boolean; text: string }[] = [];
  let western = false;
  let start = 0;
  let offset = 0;
  for (const char of text) {
    const next: boolean = /[\u0300-\u036f\ufe00-\ufe0f]/u.test(char)
      ? western
      : /[ -\u02ff\u0370-\u052f\u1e00-\u1fff\u2000-\u206f\u20a0-\u20cf\ufb00-\ufb06]/u.test(char);
    if (western !== next) {
      if (offset > start) parts.push({ western, text: text.slice(start, offset) });
      start = offset;
      western = next;
    }
    offset += char.length;
  }
  if (start < offset) parts.push({ western, text: text.slice(start) });
  return parts;
}
