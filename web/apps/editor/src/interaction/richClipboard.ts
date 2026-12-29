import { bindClipboardPictures } from "./rtfPictures.js";
import { containsPictureMarkup, normalizeWordPictures } from "./officePictures.js";
import { clipboardTable, prepareClipboardTable } from "./clipboardTable.js";
import { isFloatingPicture, pictureInfo, picturePlacement, normalizeOfficeClipboard } from "./officeClipboard.js";
import { mixedReplacement, targetKey } from "./mixedDocumentSelection.js";
import { isQuickStyle } from "../toolbar/documentStyles.js";
import { parseTabStops, parseLineTextAlignment, parseLineHeight, parseIndent, parseParagraphSpacing, CURRENT_SCHEMA_VERSION, parseSnapshot, defaultImageTransform, type BlockPresentation, type DocumentBlock, type DocumentCommand, type DocumentModel, type RichText, type TableBlock, type TableCellImage } from "@open-office/schema/artifact";
import type { BlockTextBoundary, BlockTextRange, TextCommandProjection } from "../blocks/behaviors/textInputCommands.js";
import { buildTextReplacementCommands } from "../blocks/behaviors/textReplacementCommands.js";
import { richTextFromHtml, richTextToDom } from "../blocks/richText.js";
import { mergedCellProjection } from "../blocks/table/model.js";

const presentation = (): BlockPresentation => ({ align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false });
export function containsRichObjects(html: string): boolean { return containsPictureMarkup(html) || /<(?:table|hr)(?:\s|\/?>)/i.test(html); }
// Text selections still splice into their surrounding paragraphs. A whole-document
// paste can instead retain the structural roles of the copied paragraphs.
export function containsParagraphStyles(html: string): boolean {
  return /<(?:h[1-6]\b|(?:p|blockquote|pre)\b[^>]*\sdata-agentbuff-(?:style|outline|line-height|paragraph|text-alignment)\s*=)/i.test(html);
}

export interface ClipboardImage { file?: Blob; inCell?: boolean; source: string; alt: string; width: number | null; height: number | null }

/** External HTML is parsed into semantic insertion values; only the Rust engine commits them. */
export async function parseRichClipboard(html: string, imageAsset: (image: ClipboardImage) => Promise<string>, newId: () => string = () => crypto.randomUUID(),
  confirmImport?: (count: number, nested: boolean, floating: number) => boolean, inlineCell = false,
  clipboard?: { files: readonly Blob[]; rtf?: string }): Promise<DocumentBlock[]> {
  if (html.length > 5_000_000) throw new Error("粘贴内容过大，原文已保留。");
  const dom = new DOMParser().parseFromString(html.replace(/\0+$/, ""), "text/html");
  if (dom.body.querySelector("svg,canvas,video,audio,iframe,object,embed")) throw new Error("粘贴包含尚不支持的嵌入对象，原文已保留。");
  const shapes = /<v:imagedata\b/i.test(html) ? normalizeWordPictures(dom) : undefined;
  normalizeOfficeClipboard(dom);
  dom.body.querySelectorAll("script,style,meta,link").forEach(node => node.remove());
  if (inlineCell) {
    if (dom.body.querySelector("table,hr") || !dom.body.querySelector("img"))
      throw new Error("请在单元格中粘贴图文，嵌套表格或分隔线请粘贴到正文。原文已保留。");
    // Reuse the table importer so inline formatting and object offsets stay identical.
    const wrapper = dom.createElement("table");
    const cell = wrapper.insertRow().insertCell();
    while (dom.body.firstChild) cell.append(dom.body.firstChild);
    dom.body.append(wrapper);
  }
  const nested = !!dom.body.querySelector("table table");
  const embedded = dom.body.querySelectorAll("table img").length;
  const allImages = Array.from(dom.body.querySelectorAll("img"));
  if (allImages.length > 2000) throw new Error("粘贴图片过多，原文已保留。");
  const floating = allImages.filter(isFloatingPicture).length;
  const tables = new Map<HTMLTableElement, ReturnType<typeof prepareClipboardTable>>();
  const outerTables = Array.from(dom.body.querySelectorAll("table")).filter(t => !t.parentElement?.closest("table"));
  if (outerTables.length > 2000) throw new Error("粘贴块数过多，原文已保留。");
  for (const element of outerTables) {
    if (!element.hasAttribute("data-open-office-table")) tables.set(element, prepareClipboardTable(element));
    else if (element.querySelector("table")) throw new Error("带有内部表格数据的嵌套内容无法核对，原文已保留。");
  }
  const count = inlineCell ? 0 : embedded;
  if ((count || nested || floating) && confirmImport && !confirmImport(count, nested, floating))
    throw new Error("已取消粘贴，原文已保留。");
  const files = clipboard && bindClipboardPictures(allImages, clipboard.files, clipboard.rtf);
  // Resolve in original source order even when flattening changes row order.
  const readCellPictures = async (images: HTMLImageElement[]) => {
    const pictures = new Map<HTMLTableCellElement, TableCellImage[]>();
    for (const img of images) {
      const cell = img.closest<HTMLTableCellElement>("td,th");
      if (!cell) throw new Error("无法定位表格中的图片，原文已保留。");
      const source = img.getAttribute("src") ?? "";
      const info = pictureInfo(img);
      const assetId = await imageAsset({ source, ...info, inCell: true, file: files?.get(img) });
      const list = pictures.get(cell) ?? [];
      list.push({ assetId, ...info });
      pictures.set(cell, list);
      img.replaceWith(dom.createTextNode("\ufffc"));
    }
    return pictures;
  };
  const blocks: DocumentBlock[] = [];
  const block = (kind: DocumentBlock["kind"], content: RichText | null, data: DocumentBlock["data"], format = presentation()): DocumentBlock => ({ id: `block-${newId()}`, kind, content, data, presentation: format, children: [] });
  const table = async (element: HTMLTableElement): Promise<DocumentBlock> => {
    const prepared = tables.get(element);
    const pictures = await readCellPictures(prepared?.images ?? Array.from(element.querySelectorAll("img")));
    if (element.dataset.openOfficeTable) {
      const raw = JSON.parse(element.dataset.openOfficeTable) as { schemaVersion: number; data: unknown };
      if (raw.schemaVersion !== CURRENT_SCHEMA_VERSION) throw new Error("剪贴板表格版本不匹配，原文已保留。请重新复制。");
      const parsed = parseSnapshot({ protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: raw.schemaVersion, artifactId: "clipboard", revision: 0, kind: "document", payload: { kind: "document", data: { blocks: [{ ...block({ type: "table" }, null, { type: "none" }), id: "clipboard-table", data: { type: "table", data: raw.data } }], root: ["clipboard-table"], pageSetup: null, pageSemantics: { sections: [], footnotes: [], endnotes: [] }, references: { bookmarks: [], captions: [], crossReferences: [] } } } } });
      if (parsed.artifact.payload.kind !== "document" || parsed.artifact.payload.data.blocks[0].data.type !== "table") throw new Error("无效剪贴板表格");
      const data = parsed.artifact.payload.data.blocks[0].data.data;
      if (data.rows.length > 100 || data.columns.length > 20) throw new Error("粘贴表格超出100行、20列上限。");
      // An external editor may retain data attributes while changing visible HTML. Never
      // let stale exchange metadata silently replace those newer visible contents.
      let matches = element.rows.length === data.rows.length && !element.querySelector("table,img");
      for (const [r, row] of data.rows.entries()) {
        const visible = row.cells.flatMap((cell, c) => {
          const span = mergedCellProjection(data, row.id, data.columns[c].id);
          if (span === null && cell.images?.length) throw new Error("合并区域内有隐藏图片，请先拆分单元格后再复制。");
          return span === null ? [] : [{ cell, span }];
        });
        const source = element.rows[r];
        if (!source || source.cells.length !== visible.length) { matches = false; break; }
        for (const [c, { cell, span }] of visible.entries()) {
          const current = pictures.get(source.cells[c]);
          if ((cell.images?.length ?? 0) !== (current?.length ?? 0)) matches = false;
          if (current) cell.images = current;
          const expected = document.createElement("td"); expected.append(richTextToDom(cell.content));
          if (source.cells[c].rowSpan !== (span?.rowSpan ?? 1) || source.cells[c].colSpan !== (span?.colSpan ?? 1)
            || JSON.stringify(richTextFromHtml(source.cells[c])) !== JSON.stringify(richTextFromHtml(expected))) matches = false;
        }
      }
      if (!matches) throw new Error("剪贴板表格内容与保留数据不一致，原文已保留。请重新复制。");
      const rowIds = new Map(data.rows.map(row => [row.id, `row-${newId()}`]));
      const columnIds = new Map(data.columns.map(column => [column.id, `column-${newId()}`]));
      const cloned: TableBlock = { columns: data.columns.map(column => ({ ...column, id: columnIds.get(column.id)! })), rows: data.rows.map(row => ({ ...row, id: rowIds.get(row.id)!, cells: row.cells.map(cell => ({ ...cell, id: `cell-${newId()}` })) })), mergedRanges: data.mergedRanges.map(range => ({ startRowId: rowIds.get(range.startRowId)!, endRowId: rowIds.get(range.endRowId)!, startColumnId: columnIds.get(range.startColumnId)!, endColumnId: columnIds.get(range.endColumnId)! })) };
      return block({ type: "table" }, null, { type: "table", data: cloned });
    }
    if (!prepared) throw new Error("无法核对剪贴板表格，原文已保留。");
    return block({ type: "table" }, null, { type: "table", data: clipboardTable(prepared.grid, pictures, newId) });
  };
  const parseContainer = async (parent: HTMLElement, kind: DocumentBlock["kind"] = { type: "paragraph" }, format = presentation()) => {
    let buffer = document.createElement("div");
    const flush = (force = false) => { if (force || buffer.childNodes.length) { blocks.push(block(kind, richTextFromHtml(buffer, parent), { type: "none" }, { ...format })); buffer = document.createElement("div"); } };
    const append = (node: Node, ancestors: HTMLElement[]) => { let cloned = node.cloneNode(true); for (const ancestor of [...ancestors].reverse()) { const wrapper = ancestor.cloneNode(false); wrapper.appendChild(cloned); cloned = wrapper; } buffer.append(cloned); };
    const walk = async (node: Node, ancestors: HTMLElement[] = []) => {
      if (!(node instanceof HTMLElement)) { if (node.nodeType === Node.TEXT_NODE && (node.textContent?.trim() || ancestors.length || !parent.matches("body,div,section,article,ul,ol"))) append(node, ancestors); return; }
      if (node.tagName === "TABLE") { flush(); blocks.push(await table(node as HTMLTableElement)); return; }
      if (node.tagName === "IMG") {
        flush(); const image = node as HTMLImageElement; const source = image.getAttribute("src") ?? "";
        const info = pictureInfo(image);
        const assetId = await imageAsset({ source, ...info, file: files?.get(image) });
        // Body pictures have a 24px minimum. Inline table pictures keep
        // their original dimensions, including icons below this minimum.
        const scale = Math.max(1, 24 / (info.width ?? 24), 24 / (info.height ?? 24));
        const dimension = (px: number | null) => px === null ? null : Math.min(8192, Math.round(px * scale));
        blocks.push(block({ type: "image" }, null, { type: "image", data: {
          assetId, originalAssetId: null, alt: info.alt, transform: defaultImageTransform(),
          size: { width: dimension(info.width), height: dimension(info.height), lockAspectRatio: true },
          placement: picturePlacement(image, shapes?.get(image)), caption: "",
        } }));
        return;
      }
      if (node.tagName === "HR") { flush(); blocks.push(block({ type: "divider" }, null, { type: "none" })); return; }
      if (/^(P|DIV|H[1-6]|BLOCKQUOTE|LI|UL|OL|SECTION|ARTICLE|FIGURE|FIGCAPTION)$/.test(node.tagName)) {
        flush(); const nextFormat = { ...format };
        if (node.dataset.agentbuffParagraph) {
          try {
            const p = JSON.parse(node.dataset.agentbuffParagraph);
            const values = {
              indentStart: parseIndent(p.indentStart, "indentStart"),
              indentEnd: parseIndent(p.indentEnd, "indentEnd"),
              spacingBefore: parseParagraphSpacing(p.spacingBefore),
              spacingAfter: parseParagraphSpacing(p.spacingAfter),
            };
            if (typeof p.wordBreak === "boolean" &&
                [p.firstLineIndent, p.hangingIndent].every(v => typeof v === "number" && v >= 0 && v <= 1000)) {
              if (p.tabStops !== undefined) nextFormat.tabStops = parseTabStops(p.tabStops);
              if (typeof p.snapToGrid === "boolean") nextFormat.snapToGrid = p.snapToGrid;
              Object.assign(nextFormat, values, {wordBreak:p.wordBreak, firstLineIndent:p.firstLineIndent, hangingIndent:p.hangingIndent});
            }
          } catch { /* Ignore untrusted paragraph attributes without dropping text. */ }
        }
        const alignment = node.dataset.agentbuffTextAlignment;
        if (alignment !== undefined) {
          try { nextFormat.textAlignment = parseLineTextAlignment(alignment); }
          catch { /* Preserve text and the other validated paragraph attributes. */ }
        }
        const depth = node.dataset.agentbuffOutline;
        if (depth !== undefined && /^[0-9]$/.test(depth)) nextFormat.outlineLevel = Number(depth);
        const height = node.dataset.agentbuffLineHeight;
        try {
          if (height) nextFormat.lineHeight=parseLineHeight(JSON.parse(height));
          else if (/^[0-9]+(?:[.][0-9]+)?$/.test(node.style.lineHeight)) nextFormat.lineHeight=parseLineHeight(Number(node.style.lineHeight));
        } catch { /* Ignore malformed external HTML formatting. */ }
        const align = node.style.textAlign; if (["left", "center", "right", "justify"].includes(align)) nextFormat.align = align as BlockPresentation["align"];
        if (node.tagName === "UL" || node.tagName === "OL") nextFormat.list = { kind: node.tagName === "OL" ? "ordered" : "bullet", level: format.list ? format.list.level + 1 : 0 };
        const ariaLevel = node.getAttribute("aria-level");
        const deep = node.tagName === "H6" && node.getAttribute("role") === "heading" && ariaLevel && /^[789]$/.test(ariaLevel);
        const nextKind: DocumentBlock["kind"] = /^H[1-6]$/.test(node.tagName) ? { type: "heading", level: Number(deep ? ariaLevel : node.tagName[1]) } : node.tagName === "BLOCKQUOTE" ? { type: "quote" } : { type: "paragraph" };
        const name = node.dataset.agentbuffStyle;
        if (node.tagName === "P" && isQuickStyle(name)) nextFormat.namedStyle = { name };
        await parseContainer(node, nextKind, nextFormat); return;
      }
      if (node.querySelector("table,img,hr,p,div,h1,h2,h3,h4,h5,h6,blockquote,li")) { for (const child of Array.from(node.childNodes)) await walk(child, [...ancestors, node]); }
      else append(node, ancestors);
    };
    for (const child of Array.from(parent.childNodes)) await walk(child);
    flush(parent.childNodes.length === 0 && !parent.matches("body,ul,ol"));
  };
  await parseContainer(dom.body);
  if (blocks.length > 2000) throw new Error("粘贴块数过多，原文已保留。");
  return blocks;
}

export function richPasteCommands(projection: TextCommandProjection, model: DocumentModel, selection: BlockTextRange | "document", blocks: DocumentBlock[]): { commands: DocumentCommand[]; focus: BlockTextBoundary } | null {
  if (!blocks.length) return null;
  const trailing = blockParagraph(`block-${crypto.randomUUID()}`);
  if (selection === "document") {
    const textOnly = blocks.every(block => block.content !== null);
    const last = textOnly ? blocks[blocks.length - 1] : trailing;
    const commands: DocumentCommand[] = (textOnly ? blocks : [...blocks, trailing]).map((block, index) => ({ type: "insertBlock", block, index }));
    commands.push(...model.root.map((blockId): DocumentCommand => ({ type: "deleteBlock", blockId })));
    commands.push(...model.pageSemantics.sections.map((section, index): DocumentCommand => index === 0 ? { type: "upsertSection", section: { ...section, startBlockId: blocks[0].id }, index: 0 } : { type: "deleteSection", sectionId: section.id }));
    for (const [noteKind, notes] of [["footnote", model.pageSemantics.footnotes], ["endnote", model.pageSemantics.endnotes]] as const) commands.push(...notes.map((note): DocumentCommand => ({ type: "deleteNote", noteKind, noteId: note.id })));
    return { commands, focus: { blockId: last.id, offset: Array.from(last.content?.text ?? "").length } };
  }
  if (selection.start.cellId && targetKey(selection.start) === targetKey(selection.end) && blocks.length === 1 && blocks[0].data.type === "table") {
    const grid = blocks[0].data.data;
    const cell = grid.rows[0]?.cells[0];
    if (grid.rows.length === 1 && grid.columns.length === 1 && cell?.images?.length)
      return mixedReplacement(model, selection, [cell.content], cell.images);
  }
  if (selection.start.cellId || selection.end.cellId) throw new Error("含对象的内容请粘贴到正文，跨表格选区可粘贴文字。原文已保留。");
  const location = projection.findLocation(selection.start.blockId); if (!location) return null;
  const plan = buildTextReplacementCommands({ projection, selection, content: [{ text: "", runs: [] }, { text: "", runs: [] }], pageSemantics: model.pageSemantics, createBlockId: () => trailing.id });
  if (!plan) return null;
  // The prefix and suffix remain at their original semantic positions; insert objects between them.
  plan.commands.push(...blocks.map((block, index): DocumentCommand => ({ type: "insertBlock", block, parentId: location.parentId, index: location.index + 1 + index })));
  return plan;
}
function blockParagraph(id: string): DocumentBlock { return { id, kind: { type: "paragraph" }, presentation: presentation(), children: [], content: { text: "", runs: [] }, data: { type: "none" } }; }
