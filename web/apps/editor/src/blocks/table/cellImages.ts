import type { TableCell, TableCellImage } from "@open-office/schema/artifact";

// A cell drawing occupies one Unicode object replacement character. The
// document snapshot owns the asset and dimensions, never the rendered URL.
export function projectCellImages(
  fragment: DocumentFragment, images: readonly TableCellImage[] | undefined,
  assetUrl: (id: string) => string,
) {
  if (!images?.length) return fragment;
  const walker = document.createTreeWalker(fragment, NodeFilter.SHOW_TEXT);
  const nodes: Text[] = [];
  while (walker.nextNode()) {
    const node = walker.currentNode as Text;
    if (node.data.includes("\ufffc") && !node.parentElement?.closest("rt,rp")) nodes.push(node);
  }
  // A review preview may remove one of the anchors. Never attribute the
  // removed picture to another position in the resulting text.
  if (nodes.reduce((n, node) => n + node.data.split("\ufffc").length - 1, 0) !== images.length) return fragment;
  let index = 0;
  for (const node of nodes) {
    const [start, ...parts] = node.data.split("\ufffc");
    const result = document.createDocumentFragment();
    if (start) result.append(start);
    for (const part of parts) {
      const source = images[index];
      const el = document.createElement("img");
      el.dataset.cellPicture = String(index++);
      el.alt = source.alt;
      el.draggable = false;
      const url = assetUrl(source.assetId);
      if (url) el.src = url;
      if (source.width) el.width = Math.round(source.width);
      if (source.height) el.height = Math.round(source.height);
      el.style.maxWidth = "100%";
      el.style.objectFit = "contain";
      el.style.verticalAlign = "middle";
      result.append(el);
      if (part) result.append(part);
    }
    node.replaceWith(result);
  }
  return fragment;
}

export function retainedCellImages(element: HTMLElement, images?: TableCellImage[]) {
  if (!images?.length) return undefined;
  return Array.from(element.querySelectorAll<HTMLImageElement>("img[data-cell-picture]"))
    .map(img => images[Number(img.dataset.cellPicture)]).filter(Boolean);
}

export function cellPlainText(cell: Pick<TableCell, "content" | "images">) {
  if (!cell.images?.length) return cell.content.text;
  let index = 0;
  return cell.content.text.replace(/\ufffc/g, () => {
    const alt = cell.images?.[index++]?.alt;
    return alt ? `[图片：${alt}]` : "[图片]";
  });
}

export function rangeImages(cell: TableCell, start: number, end: number, keepInside: boolean) {
  if (!cell.images?.length) return undefined;
  const result: TableCellImage[] = [];
  let index = 0;
  for (const [offset, char] of Array.from(cell.content.text).entries()) {
    if (char !== "\ufffc") continue;
    const image = cell.images[index++];
    if ((offset >= start && offset < end) === keepInside) result.push(image);
  }
  return result;
}
