// Word may write both a VML shape and an HTML preview of the same image.
// Keep the visible preview and use its shape only for missing attributes.
// A VML-only picture must come from clipboard bytes, never a network request.
export function containsPictureMarkup(html: string) {
  return /<(?:img|v:imagedata)\b/i.test(html);
}

export function normalizeWordPictures(doc: Document) {
  const unsupported = () =>
    new Error(
      "无法核对 Word 图片，请将图片转为 PNG 或 JPEG 后重新复制。原文已保留。",
    );
  const shapes = new WeakMap<HTMLImageElement, HTMLElement>();
  const leading = doc.createDocumentFragment();
  const previews = new Map<string, HTMLImageElement>();
  for (const image of doc.body.querySelectorAll("img")) {
    const id = image.getAttribute("v:shapes")?.trim();
    if (id && previews.has(id)) throw unsupported();
    if (id) previews.set(id, image);
  }
  const used = new Set<HTMLImageElement>();
  function convert(
    data: Element,
    comment?: Comment,
    fallback?: HTMLImageElement,
  ) {
    const shape = data.closest<HTMLElement>("v\\:shape");
    if (
      !shape ||
      shape.querySelector("v\\:textbox") ||
      shape.querySelectorAll("v\\:imagedata").length !== 1
    )
      throw unsupported();
    const preview = previews.get(shape.id) ?? fallback;
    if (preview) {
      if (used.has(preview) || shape.contains(preview)) throw unsupported();
      used.add(preview);
    }
    const image = preview ?? doc.createElement("img");
    if (!preview) {
      const source = data.getAttribute("src")?.trim();
      if (
        !source ||
        !/^(?:cid:|file:|data:image\/(?:png|jpeg|bmp|gif);base64,)/i.test(
          source,
        )
      )
        throw unsupported();
      image.setAttribute("src", source);
    }
    if (!image.alt)
      image.alt =
        shape.getAttribute("alt") || data.getAttribute("o:title") || "";
    for (const axis of ["width", "height"] as const) {
      if (!image.style[axis] && !image.hasAttribute(axis))
        image.style[axis] = shape.style[axis];
    }
    shapes.set(image, shape);
    if (shape.style.position === "absolute") image.style.position = "absolute";
    if (comment) {
      if (!preview) {
        // DOMParser leaves conditional comments at the start of an HTML
        // fragment outside body, even when the following paragraphs are in it.
        if (doc.body.contains(comment)) comment.before(image);
        else if (
          comment.compareDocumentPosition(doc.body) &
          Node.DOCUMENT_POSITION_FOLLOWING
        )
          leading.append(image);
        else doc.body.append(image);
      }
    } else if (preview) shape.remove();
    else shape.replaceWith(image);
  }
  for (const data of doc.body.querySelectorAll("v\\:imagedata")) convert(data);
  const walker = doc.createTreeWalker(doc, NodeFilter.SHOW_COMMENT);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const comment = node as Comment;
    if (!/<v:imagedata\b/i.test(comment.data)) continue;
    const match = comment.data.match(
      /^\s*\[if\s+(?:gte\s+)?vml(?:\s+1)?\s*\]>([\s\S]*)<!\[endif\]\s*$/i,
    );
    if (!match) throw unsupported();
    const inert = doc.createElement("template");
    inert.innerHTML = match[1];
    const items = inert.content.querySelectorAll("v\\:imagedata");
    if (!items.length) throw unsupported();
    // Some producers strip v:shapes from the HTML alternative. Only pair
    // these when an explicit !vml branch identifies a single preview.
    let next = comment.nextSibling;
    while (next?.nodeType === Node.TEXT_NODE && !next.textContent?.trim())
      next = next.nextSibling;
    let fallback: HTMLImageElement | undefined;
    if (next instanceof Comment && /^\s*\[if\s+!vml\s*\]/i.test(next.data)) {
      const el = doc.body.contains(next)
        ? next.nextElementSibling
        : doc.body.firstElementChild;
      const candidates =
        el instanceof HTMLImageElement ? [el] : el?.querySelectorAll("img");
      if (candidates?.length && !candidates[0].hasAttribute("v:shapes")) {
        if (candidates.length !== 1 || items.length !== 1) throw unsupported();
        fallback = candidates[0];
      }
    }
    for (const data of items) convert(data, comment, fallback);
  }
  doc.body.prepend(leading);
  if (!doc.body.querySelector("img")) throw unsupported();
  return shapes;
}
