import type { ImagePlacement } from "@open-office/schema/artifact";
import { unwrapWriterPictures } from "./writerPictures.js";

// Office HTML writers indent their markup and wrap long tag lines, including
// right after inline images. These source newlines are not paragraph breaks.
// Operate only on detached clipboard DOMs, never on live contenteditables.
export function normalizeOfficeClipboard(doc: Document) {
  const generator =
    doc.querySelector('meta[name="generator" i]')?.getAttribute("content") ??
    "";
  if (
    !/(?:LibreOffice|OpenOffice|Microsoft (?:Word|Office|Excel))/i.test(
      generator,
    ) &&
    !doc.body.querySelector('[class^="Mso"], [style*="mso-" i]')
  )
    return;

  let last = "";
  let pending = false;
  const boundary = () => {
    last = "";
    pending = false;
  };
  const eastAsian =
    /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\u3000-\u303f\uff01-\uff60]/u;
  function text(node: Text) {
    let out = "";
    for (const [part] of node.data.matchAll(/[ \t\n]+|[^ \t\n]+/g)) {
      if (part.includes("\n")) {
        pending = true;
        continue;
      }
      if (
        pending &&
        last &&
        !/\s$/u.test(last) &&
        !/^\s/u.test(part) &&
        !(
          eastAsian.test(last) &&
          eastAsian.test(String.fromCodePoint(part.codePointAt(0)!))
        )
      ) {
        out += " ";
      }
      pending = false;
      out += part;
      last = part.match(/.$/u)?.[0] ?? "";
    }
    if (!out) node.remove();
    else if (out !== node.data) node.data = out;
  }
  function visit(el: HTMLElement) {
    if (el.matches("script,style,link,meta")) return;
    if (
      el.matches(
        "pre,code,textarea,table[data-open-office-table],[data-agentbuff-paragraph]",
      ) ||
      /^(?:pre|break-spaces)/.test(el.style.whiteSpace) ||
      /mso-(?:spacerun|tab-count)\s*:/i.test(el.getAttribute("style") ?? "")
    ) {
      boundary();
      return;
    }
    const block =
      /^(?:DIV|P|H[1-6]|BLOCKQUOTE|SECTION|ARTICLE|LI|UL|OL|TABLE|TR|TD|TH|BR|HR|IMG)$/.test(
        el.tagName,
      );
    if (block) boundary();
    for (const child of Array.from(el.childNodes)) {
      if (child instanceof Text) text(child);
      else if (child instanceof HTMLElement) visit(child);
    }
    if (block) boundary();
  }
  visit(doc.body);
  // WPS/Word can end an Mso paragraph with an empty o:p or a single
  // nonbreaking space inside o:p. Preserve the paragraph itself (including
  // a real blank paragraph) and any spaces authored outside that marker.
  for (const marker of doc.body.querySelectorAll("p[class^=Mso] o\\:p")) {
    if (
      marker.childElementCount ||
      !/^\u00a0?$/.test(marker.textContent ?? "") ||
      marker.closest("pre,code,table[data-open-office-table],[data-agentbuff-paragraph]")
    )
      continue;
    let tail = marker;
    while (tail.parentElement?.tagName === "SPAN" && tail.parentElement.childNodes.length === 1)
      tail = tail.parentElement;
    if (!tail.nextSibling && tail.parentElement?.tagName === "P") tail.remove();
  }
  unwrapWriterPictures(doc);
}

const pixelsPerUnit = {
  px: 1,
  pt: 4 / 3,
  pc: 16,
  in: 96,
  cm: 96 / 2.54,
  mm: 96 / 25.4,
};

function pixelsOf(value: string) {
  const length = value.match(/^(\d*\.?\d+)(px|pt|pc|in|cm|mm)$/i);
  return length
    ? Number(length[1]) *
        pixelsPerUnit[length[2].toLowerCase() as keyof typeof pixelsPerUnit]
    : null;
}

function pictureSize(image: HTMLImageElement, axis: "width" | "height") {
  const pixels = pixelsOf(image.style[axis]) ?? image[axis];
  return pixels > 0 && pixels <= 8192 ? Math.max(1, Math.round(pixels)) : null;
}

export function pictureInfo(image: HTMLImageElement) {
  return {
    width: pictureSize(image, "width"),
    height: pictureSize(image, "height"),
    alt: image.getAttribute("alt") ?? image.title,
  };
}

// Only paragraph/column offsets map to our block-flow model. A Word
// fallback preview can have its own margins; do not add them a second time.
export function picturePlacement(image: HTMLImageElement, shape?: HTMLElement): ImagePlacement {
  const source = shape ?? image;
  const style = source.style;
  const rules = new Map<string, string>();
  for (const part of (source.getAttribute("style") ?? "").split(";")) {
    const match = part
      .trim()
      .toLowerCase()
      .match(
        /^(mso-position-(?:horizontal|vertical)(?:-relative)?)\s*:\s*(.*?)$/,
      );
    if (match) rules.set(match[1], match[2]);
  }
  const absolute = style.position === "absolute" || rules.size > 0;
  const offset = (horizontal: boolean) => {
    const key = horizontal
      ? "mso-position-horizontal"
      : "mso-position-vertical";
    if (style.position === "fixed") return 0;
    if (absolute) {
      const base = rules.get(key + "-relative");
      if (base !== "text" && base !== (horizontal ? "column" : "paragraph"))
        return 0;
      if (rules.has(key) && rules.get(key) !== "absolute") return 0;
    }
    const margin = horizontal ? style.marginLeft : style.marginTop;
    const position = horizontal ? style.left : style.top;
    const value = pixelsOf(margin || (absolute ? position : ""));
    return value && value <= 8192 ? Math.round(value) : 0;
  };
  const wrap = shape && Array.from(shape.querySelectorAll("*")).find(
    el => el.localName.endsWith(":wrap") && el.getAttribute("type") === "square",
  );
  const side = wrap?.getAttribute("side");
  const align = style.cssFloat || image.getAttribute("align")?.toLowerCase();
  // VML's side describes where text flows. Our side describes the image.
  const wrapSide = wrap && ["column", "text"].includes(rules.get("mso-position-horizontal-relative") ?? "")
    ? side === "left" ? "right" : side === "right" ? "left" : rules.get("mso-position-horizontal") === "right" ? "right" : "left"
    : !absolute && style.position !== "fixed" && (align === "left" || align === "right") ? align : undefined;
  return {
    offsetX: wrapSide === "right" ? 0 : offset(true),
    offsetY: offset(false),
    ...(wrapSide ? { wrapSide } : {}),
  };
}

export function isFloatingPicture(image: HTMLImageElement) {
  if (/^(left|right)$/i.test(image.getAttribute("align") ?? "")) return true;
  for (
    let el: HTMLElement | null = image;
    el && !el.matches("td,th,body");
    el = el.parentElement
  ) {
    if (
      /^(absolute|fixed)$/.test(el.style.position) ||
      /^(left|right|inline-start|inline-end)$/.test(el.style.cssFloat) ||
      /mso-position-(?:horizontal|vertical)\s*:/i.test(
        el.getAttribute("style") ?? "",
      )
    )
      return true;
  }
  return false;
}
