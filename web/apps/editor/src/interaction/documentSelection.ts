import type { DocumentPrintProjection } from "@open-office/schema/api";
import { CURRENT_SCHEMA_VERSION, type DocumentBlock, type DocumentModel, type ImageBlock } from "@open-office/schema/artifact";
import type { BlockTextSelection } from "../utils/blockSelection.js";
import { richTextToDom } from "../blocks/richText.js";
import { formatSize } from "../utils/formatSize.js";
import { mergedCellProjection } from "../blocks/table/model.js";
import { resolveDocumentReference } from "./documentReferences.js";

/** Explicit document selection projects the whole canonical tree, including unmounted blocks. */
export function documentTextRanges(model: DocumentModel): BlockTextSelection[] {
  const byId = new Map(model.blocks.map(block => [block.id, block]));
  const ranges: BlockTextSelection[] = [];
  for (const { block } of walkBlocks(byId, model.root)) {
    if (block.content && block.kind.type !== "code") {
      ranges.push({ blockId: block.id, start: 0, end: Array.from(block.content.text).length });
    }
  }
  return ranges;
}

function* walkBlocks(byId: Map<string, DocumentBlock>, roots: readonly string[]) {
  const pending = roots.map(id => ({ id, depth: 0 })).reverse();
  while (pending.length) {
    const { id, depth } = pending.pop()!;
    const block = byId.get(id);
    if (!block) continue;
    yield { block, depth };
    for (let i = block.children.length - 1; i >= 0; i--) pending.push({ id: block.children[i], depth: depth + 1 });
  }
}

function indexProjection(model: DocumentModel) {
  const byId = new Map(model.blocks.map(block => [block.id, block]));
  const ordinals = new Map<string, number>();
  for (const siblings of [model.root, ...model.blocks.map(block => block.children)]) {
    let number = 0;
    for (const id of siblings) {
      if (byId.get(id)?.presentation.list?.kind === "ordered") ordinals.set(id, ++number);
      else number = 0;
    }
  }
  return { byId, ordinals };
}

type GeneratedReferences = DocumentPrintProjection["generatedReferences"];
type ProjectedReference = Pick<GeneratedReferences[number], "placement" | "text">;
interface PrintIndex {
  tree: ReturnType<typeof indexProjection>;
  source: GeneratedReferences;
  references: Map<string, ProjectedReference>;
}

// The WASM adapter returns immutable values. All sections use the same resolved references,
// including caption numbering and broken targets that depend on blocks outside this section.
const printIndexes = new WeakMap<DocumentModel, PrintIndex>();

export function projectPrintSection(
  model: DocumentModel, rootBlockIds: readonly string[], assetUrl: (id: string) => string,
  includeNotes: boolean, generatedReferences: GeneratedReferences,
): HTMLElement {
  let index = printIndexes.get(model);
  if (!index || index.source !== generatedReferences) {
    index = {
      tree: index?.tree ?? indexProjection(model),
      source: generatedReferences,
      references: new Map(generatedReferences.map(item => [item.blockId, item])),
    };
    printIndexes.set(model, index);
  }
  return projectContent(model, assetUrl, {
    mode: "preview", index: index.tree, roots: rootBlockIds, references: index.references, includeNotes,
  }).container;
}

export interface DocumentClipboardPayload { text: string; html: string }

export function documentClipboardPayload(model: DocumentModel, assetUrl: (id: string) => string, referenceSource: DocumentModel = model): DocumentClipboardPayload {
  const { container, text } = projectDocumentContent(model, assetUrl, referenceSource, true);
  return { text, html: container.innerHTML };
}

export function projectDocumentContent(model: DocumentModel, assetUrl: (id: string) => string, referenceSource: DocumentModel = model, clipboard = false) {
  const references = new Map<string, ProjectedReference>();
  for (const caption of model.references.captions) {
    references.set(caption.blockId, { placement: "before", text: resolveDocumentReference(referenceSource, caption.id, "labelAndNumber")?.text ?? "题注目标已删除" });
  }
  for (const reference of model.references.crossReferences) {
    references.set(reference.blockId, { placement: "after", text: resolveDocumentReference(referenceSource, reference.targetId, reference.display)?.text ?? "引用目标已删除" });
  }
  return projectContent(model, assetUrl, {
    mode: clipboard ? "clipboard" : "reader", index: indexProjection(model), roots: model.root, references, includeNotes: true,
  });
}

interface ProjectionOptions {
  mode: "preview" | "clipboard" | "reader";
  index: ReturnType<typeof indexProjection>;
  roots: readonly string[];
  references: ReadonlyMap<string, ProjectedReference>;
  includeNotes: boolean;
}

function projectContent(model: DocumentModel, assetUrl: (id: string) => string, options: ProjectionOptions) {
  const { mode, index, roots, references, includeNotes } = options;
  const preview = mode === "preview";
  const clipboard = mode === "clipboard";
  const root = document.createElement("div");
  if (preview) root.style.whiteSpace = "pre-wrap";
  const plain: string[] = [];
  const targets = new Map<string, string[]>();
  if (!clipboard && !preview) {
    for (const entry of [...model.references.bookmarks, ...model.references.captions]) {
      const ids = targets.get(entry.blockId) ?? [];
      ids.push(entry.id);
      targets.set(entry.blockId, ids);
    }
  }
  const parents: HTMLElement[] = [root];
  for (const { block, depth } of walkBlocks(index.byId, roots)) {
    const container = parents[depth];
    parents[depth + 1] = container;
    const isGroup = ["page", "columns", "column"].includes(block.kind.type);
    const node = document.createElement(block.kind.type === "heading" ? `h${block.kind.level}`
      : block.kind.type === "quote" ? "blockquote" : block.kind.type === "code" ? "pre"
      : preview && block.data.type === "image" ? "figure" : preview && isGroup ? "div" : "p");
    if (preview) {
      setPrintBlockLayout(node, block, depth);
      if (isGroup) parents[depth + 1] = node;
    }
    if (!clipboard) {
      for (const id of targets.get(block.id) ?? []) {
        const target = document.createElement("span");
        target.id = `reference-${id}`;
        container.append(target);
      }
      const { align, list, lineHeight, firstLineIndent, hangingIndent, pageBreakBefore, keepLines } = block.presentation;
      node.style.textAlign = align;
      node.style.lineHeight = String(lineHeight);
      node.style.textIndent = `${firstLineIndent - hangingIndent}em`;
      if (pageBreakBefore) node.style.breakBefore = "page";
      if (keepLines) node.style.breakInside = "avoid";
      if (list) {
        if (!preview) node.style.marginInlineStart = `${list.level + 1}em`;
        node.append(document.createTextNode(list.kind === "bullet" ? "• " : `${index.ordinals.get(block.id)}. `));
      }
      if (block.data.type === "todo") node.append(document.createTextNode(block.data.data.checked ? "☑ " : "☐ "));
    }
    if (block.data.type === "table") {
      const table = document.createElement("table");
      if (preview) {
        setPrintBlockLayout(table, block, depth);
        const columns = document.createElement("colgroup");
        for (const column of block.data.data.columns) {
          const col = document.createElement("col");
          if (column.width !== null) col.style.width = `${column.width}px`;
          columns.append(col);
        }
        table.append(columns);
      }
      // The HTML view cannot express covered cells. Keep their validated import data alongside it.
      if (clipboard) table.dataset.openOfficeTable = JSON.stringify({ schemaVersion: CURRENT_SCHEMA_VERSION, data: block.data.data });
      for (const row of block.data.data.rows) {
        const tr = table.insertRow();
        if (preview && row.height !== null) tr.style.height = `${row.height}px`;
        for (const [index, cell] of row.cells.entries()) {
          const span = mergedCellProjection(block.data.data, row.id, block.data.data.columns[index]?.id ?? "");
          if (span === null) continue;
          const td = tr.insertCell();
          if (span) { td.rowSpan = span.rowSpan; td.colSpan = span.colSpan; }
          if (!clipboard && cell.style) {
            td.style.textAlign = cell.style.horizontalAlign ?? "";
            td.style.verticalAlign = cell.style.verticalAlign ?? "";
            td.style.backgroundColor = cell.style.fillColor ?? "";
            for (const edge of ["top", "right", "bottom", "left"] as const) {
              const border = cell.style.borders?.[edge];
              if (border) td.style.setProperty(`border-${edge}`, `${border.width}px ${border.style} ${border.color}`);
            }
          }
          td.append(richTextToDom(cell.content));
        }
      }
      if (preview) addObjectReference(table, references.get(block.id));
      container.append(table);
      plain.push(block.data.data.rows.map((row) => row.cells.map((cell) => cell.content.text).join("\t")).join("\n"));
      continue;
    }
    if (block.data.type === "attachment") {
      const { assetId, fileName, size } = block.data.data;
      if (clipboard) {
        node.append(document.createTextNode(fileName));
      } else if (preview) {
        node.classList.add("block-attachment");
        const name = document.createElement("span");
        name.className = "block-attachment__name";
        name.textContent = fileName;
        const bytes = document.createElement("span");
        bytes.className = "block-attachment__size";
        bytes.textContent = formatSize(size);
        node.append(name, bytes);
      } else {
        const link = document.createElement("a");
        link.href = assetUrl(assetId);
        link.download = fileName;
        link.textContent = fileName;
        link.setAttribute("aria-label", `下载 ${fileName}`);
        node.append(link);
      }
      plain.push(fileName);
    } else if (block.data.type === "image") {
      const image = document.createElement("img");
      image.src = assetUrl(block.data.data.assetId);
      image.alt = block.data.data.alt;
      if (preview) appendPrintImage(node, image, block.data.data);
      else node.append(image);
      plain.push(`[图片${image.alt ? `：${image.alt}` : ""}]`);
    } else if (block.content) {
      const reference = references.get(block.id);
      const before = reference?.placement === "before" ? `${reference.text} ` : "";
      const after = reference?.placement === "after" ? ` ${reference.text}` : "";
      const text = `${before}${block.content.text}${after}`;
      if (before) node.append(document.createTextNode(before));
      node.append(richTextToDom(block.content));
      if (preview && !node.hasChildNodes()) node.append(document.createElement("br"));
      if (after) node.append(document.createTextNode(after));
      if (block.data.type === "link") {
        const url = block.data.data.url;
        if (/^(https?:|mailto:|tel:)/i.test(url)) {
          const anchor = document.createElement("a");
          anchor.href = url;
          anchor.append(...node.childNodes);
          node.append(anchor);
        }
        plain.push(`${text} (${url})`);
      } else plain.push(block.data.type === "todo" ? `${block.data.data.checked ? "[x]" : "[ ]"} ${text}` : text);
    } else if (block.kind.type === "divider") {
      node.append(document.createElement("hr"));
      plain.push("---");
    } else {
      // Preserve unsupported payloads rather than silently cutting them away.
      if (clipboard) {
        const raw = JSON.stringify(block);
        node.textContent = raw;
        plain.push(raw);
      } else if (isGroup) {
        if (!preview) continue;
      } else {
        node.textContent = "此内容暂无法预览";
      }
    }
    if (preview && (!block.content || block.data.type === "attachment" || block.data.type === "image")) {
      addObjectReference(node, references.get(block.id));
    }
    container.append(node);
  }
  const notesToRender = includeNotes ? [
    ["脚注", model.pageSemantics.footnotes], ["尾注", model.pageSemantics.endnotes],
  ] as const : [];
  for (const [label, notes] of notesToRender) {
    if (!notes.length) continue;
    const list = document.createElement("ol");
    list.setAttribute("aria-label", label);
    if (!clipboard) { const heading = document.createElement("h3"); heading.textContent = label; root.append(heading); }
    for (const note of notes) {
      const item = document.createElement("li");
      for (const content of note.content) {
        if (preview && item.hasChildNodes()) item.append(document.createElement("br"));
        item.append(richTextToDom(content));
      }
      list.append(item);
      plain.push(`${label}：${note.content.map((content) => content.text).join("\n")}`);
    }
    root.append(list);
  }
  if (preview) {
    // An inline reference or download in a preview must never move focus into the editor.
    for (const link of root.querySelectorAll("a")) {
      if (link.hasAttribute("download")) link.removeAttribute("aria-label");
      link.removeAttribute("href");
      link.removeAttribute("target");
      link.removeAttribute("download");
      link.removeAttribute("data-inline-link");
      link.removeAttribute("title");
    }
  }
  return { text: plain.join("\n"), container: root };
}

function addObjectReference(node: HTMLElement, reference: ProjectedReference | undefined) {
  if (!reference) return;
  if (node instanceof HTMLTableElement) {
    const caption = node.createCaption();
    caption.style.captionSide = reference.placement === "before" ? "top" : "bottom";
    caption.textContent = reference.text;
    return;
  }
  const label = document.createElement("span");
  label.textContent = reference.text;
  label.style.gridColumn = "1 / -1";
  if (reference.placement === "before") node.prepend(label);
  else node.append(label);
}

function setPrintBlockLayout(node: HTMLElement, block: DocumentBlock, depth: number) {
  const { indentStart, indentEnd, spacingBefore, spacingAfter, pageBreakBefore, keepLines, wordBreak } = block.presentation;
  node.dataset.blockId = block.id;
  node.dataset.blockKind = block.kind.type;
  if (pageBreakBefore) node.dataset.pageBreakBefore = "true";
  if (keepLines) node.dataset.keepLines = "true";
  if (indentStart || depth) node.style.marginInlineStart = `${depth * 20 + indentStart * 24}px`;
  if (indentEnd) node.style.marginInlineEnd = `${indentEnd * 24}px`;
  if (spacingBefore) node.style.paddingTop = `${spacingBefore}px`;
  if (spacingAfter) node.style.paddingBottom = `${spacingAfter}px`;
  if (wordBreak) {
    node.style.wordBreak = "break-all";
    node.style.lineBreak = "anywhere";
  }
  if (block.kind.type === "columns" && block.children.length) {
    node.style.display = "grid";
    node.style.gridTemplateColumns = `repeat(${block.children.length}, minmax(0, 1fr))`;
    node.style.gap = "1em";
  }
  if (block.data.type === "code") {
    node.style.fontSize = `${block.data.data.fontSize}px`;
    node.style.tabSize = String(block.data.data.indentWidth);
  }
}

function appendPrintImage(node: HTMLElement, image: HTMLImageElement, data: ImageBlock) {
  const { crop, flipHorizontal, flipVertical } = data.transform;
  const { width, height } = data.size;
  image.style.transform = `scaleX(${flipHorizontal ? -1 : 1}) scaleY(${flipVertical ? -1 : 1})`;
  const frame = document.createElement("span");
  frame.dataset.printImageFrame = "";
  frame.style.display = "inline-block";
  frame.style.maxWidth = "100%";
  if (data.placement.offsetX) frame.style.marginInlineStart = `${data.placement.offsetX}px`;
  if (data.placement.offsetY) frame.style.marginTop = `${data.placement.offsetY}px`;
  if (width !== null && height !== null) {
    frame.style.position = "relative";
    frame.style.overflow = "hidden";
    // Scale an explicit crop window as one unit (its source is positioned in percentages).
    frame.style.width = `min(100%, ${width}px, calc(var(--preview-body-height, ${height}px) * ${width / height}))`;
    frame.style.aspectRatio = `${width} / ${height}`;
    const visibleWidth = 1 - crop.left - crop.right;
    const visibleHeight = 1 - crop.top - crop.bottom;
    image.style.position = "absolute";
    image.style.width = `${100 / visibleWidth}%`;
    image.style.height = `${100 / visibleHeight}%`;
    image.style.maxWidth = "none";
    image.style.maxHeight = "none";
    image.style.left = `${-100 * crop.left / visibleWidth}%`;
    image.style.top = `${-100 * crop.top / visibleHeight}%`;
  } else {
    if (width !== null) image.style.width = `${width}px`;
    if (height !== null) image.style.height = `${height}px`;
    image.style.clipPath = `inset(${crop.top * 100}% ${crop.right * 100}% ${crop.bottom * 100}% ${crop.left * 100}%)`;
  }
  frame.append(image);
  node.append(frame);
  if (data.caption) {
    node.style.breakInside = "avoid";
    const caption = document.createElement("figcaption");
    caption.textContent = data.caption;
    node.append(caption);
  }
}

export async function writeDocumentClipboard(payload: DocumentClipboardPayload): Promise<void> {
  if (!navigator.clipboard) throw new Error("无法访问剪贴板，原文已保留。");
  if (typeof ClipboardItem !== "undefined" && navigator.clipboard.write) {
    await navigator.clipboard.write([new ClipboardItem({
      "text/plain": new Blob([payload.text], { type: "text/plain" }),
      "text/html": new Blob([payload.html], { type: "text/html" }),
    })]);
  } else await navigator.clipboard.writeText(payload.text);
}
