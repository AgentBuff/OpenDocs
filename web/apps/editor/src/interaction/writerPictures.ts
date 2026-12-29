// Writer's HTML for a floating picture may contain only a file URL and
// dimensions. Recover missing fields solely from that picture's RTF group.
export function writerPictureFields(image: HTMLImageElement, prefix: string) {
  const align = image.getAttribute("align")?.toLowerCase();
  if (
    image.closest("td,th") ||
    (align !== "left" && align !== "right") ||
    !prefix.endsWith("{\\sp{\\sn pib}{\\sv {") ||
    !prefix.includes("{\\sp{\\sn shapeType}{\\sv 75}}")
  )
    return;

  // The HTML is authoritative. Never evaluate fields, links, destinations
  // or unrecognized escapes inside a shape description.
  if (!image.hasAttribute("alt") && !image.title) {
    const description = prefix.match(
      /\{\\sp\{\\sn wzDescription\}\{\\sv ([^{}]*)\}\}/,
    )?.[1];
    if (description) {
      const decoded = description.replace(
        /\\u(-?\d{1,5})(?:\\'3[fF]|\?)/g,
        (word, value) =>
          +value >= -32768 && +value <= 65535
            ? String.fromCharCode(+value)
            : word,
      );
      if (decoded.length <= 2048 && !/[\\\p{Cc}\p{Cs}]/u.test(decoded))
        image.alt = decoded;
    }
  }

  const style = image.style;
  if (
    prefix.includes("\\sn posrel") ||
    prefix.includes("\\sn posh") ||
    prefix.includes("\\sn posv") ||
    style.position ||
    style.marginLeft ||
    style.marginTop ||
    style.cssFloat ||
    image.hasAttribute("hspace") ||
    image.hasAttribute("vspace")
  )
    return;
  // A Writer shape with a column/paragraph origin and an unscaled HTML
  // preview can be represented by positive margins in normal flow.
  const bounds = prefix.match(
    /^\\shpinst(?:\\shpwr\d+)?(?:\\shpwrk\d+)?\\shpbypara(?:\\shpbyignore)?\\shptop(\d{1,6})\\shpbottom(\d{1,6})\\shpbxcolumn(?:\\shpbxignore)?\\shpleft(\d{1,6})\\shpright(\d{1,6})\{/,
  );
  if (!bounds) return;
  const [top, bottom, left, right] = bounds
    .slice(1)
    .map((value) => Number(value) / 15);
  if (
    !image.width ||
    !image.height ||
    left > 8192 ||
    top > 8192 ||
    Math.round(right - left) !== image.width ||
    Math.round(bottom - top) !== image.height
  )
    return;
  // A right float is anchored to the right edge, not the RTF left inset.
  if (align === "left") style.marginLeft = left + "px";
  style.marginTop = top + "px";
}

// Writer wraps a standalone floating picture in an empty named bookmark
// and a trailing placeholder BR. Never discard authored text or extra BRs.
export function unwrapWriterPictures(doc: Document) {
  const generator = doc
    .querySelector('meta[name="generator" i]')
    ?.getAttribute("content");
  if (!/^(?:LibreOffice|OpenOffice)\b/i.test(generator ?? "")) return;
  for (const paragraph of doc.body.querySelectorAll("p")) {
    if (paragraph.closest("table,pre,code") || paragraph.textContent !== "")
      continue;
    const [first, second, third, extra] = paragraph.children;
    if (
      !extra &&
      first?.matches("a[name]:empty:not([href])") &&
      second?.matches('img[align="left" i],img[align="right" i]') &&
      third?.matches("br")
    ) {
      first.remove();
      third.remove();
    }
  }
}
