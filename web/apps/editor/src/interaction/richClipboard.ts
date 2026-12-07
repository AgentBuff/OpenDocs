import { CURRENT_SCHEMA_VERSION, parseSnapshot, defaultImageTransform, type BlockPresentation, type DocumentBlock, type DocumentCommand, type DocumentModel, type RichText, type TableBlock, type TableCell } from "@open-office/schema/artifact";
import type { BlockTextBoundary, BlockTextRange, TextCommandProjection } from "../blocks/behaviors/textInputCommands.js";
import { buildTextReplacementCommands } from "../blocks/behaviors/textReplacementCommands.js";
import { richTextFromHtml, richTextToDom } from "../blocks/richText.js";
import { mergedCellProjection } from "../blocks/table/model.js";

const presentation = (): BlockPresentation => ({ align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false });
export function containsRichObjects(html: string): boolean { return /<(?:table|img|hr)(?:\s|\/?>)/i.test(html); }
export interface ClipboardImage { source: string; alt: string; width: number | null; height: number | null }

/** External HTML is parsed into semantic insertion values; only the Rust engine commits them. */
export async function parseRichClipboard(html: string, imageAsset: (image: ClipboardImage) => Promise<string>, newId: () => string = () => crypto.randomUUID()): Promise<DocumentBlock[]> {
  if (html.length > 5_000_000) throw new Error("粘贴内容过大，原文已保留。");
  const dom = new DOMParser().parseFromString(html, "text/html");
  if (dom.body.querySelector("svg,canvas,video,audio,iframe,object,embed")) throw new Error("粘贴包含尚不支持的嵌入对象，原文已保留。");
  dom.body.querySelectorAll("script,style,meta,link").forEach(node => node.remove());
  const blocks: DocumentBlock[] = [];
  const block = (kind: DocumentBlock["kind"], content: RichText | null, data: DocumentBlock["data"], format = presentation()): DocumentBlock => ({ id: `block-${newId()}`, kind, content, data, presentation: format, children: [] });
  const table = (element: HTMLTableElement): DocumentBlock => {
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
          return span === null ? [] : [{ cell, span }];
        });
        const source = element.rows[r];
        if (!source || source.cells.length !== visible.length) { matches = false; break; }
        for (const [c, { cell, span }] of visible.entries()) {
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
    if (element.querySelector("table,img")) throw new Error("表格单元格中的嵌套表格或图片尚不支持，原文已保留。");
    if (!element.rows.length || element.rows.length > 100) throw new Error("粘贴表格需要1至100行。");
    const cells: (TableCell | undefined)[][] = Array.from(element.rows, () => []);
    const merges: { r: number; c: number; rows: number; columns: number }[] = [];
    for (const [r, row] of Array.from(element.rows).entries()) {
      let c = 0;
      for (const source of Array.from(row.cells)) {
        while (cells[r][c]) c++;
        const rows = source.rowSpan || element.rows.length - r; const columns = source.colSpan;
        if (r + rows > cells.length || c + columns > 20) throw new Error("粘贴表格跨度越界（最多20列），原文已保留。");
        for (let rr = r; rr < r + rows; rr++) for (let cc = c; cc < c + columns; cc++) {
          if (cells[rr][cc]) throw new Error("粘贴表格包含重叠合并区域，原文已保留。");
          cells[rr][cc] = { id: `cell-${newId()}`, content: rr === r && cc === c ? richTextFromHtml(source) : { text: "", runs: [] } };
        }
        if (rows > 1 || columns > 1) merges.push({ r, c, rows, columns });
        c += columns;
      }
    }
    const width = Math.max(...cells.map(row => row.length));
    if (!width) throw new Error("粘贴表格没有单元格。");
    const grid: TableBlock = { columns: Array.from({ length: width }, () => ({ id: `column-${newId()}`, width: null })), rows: cells.map(row => ({ id: `row-${newId()}`, height: null, cells: Array.from({ length: width }, (_, c) => row[c] ?? { id: `cell-${newId()}`, content: { text: "", runs: [] } }) })), mergedRanges: [] };
    grid.mergedRanges = merges.map(merge => ({ startRowId: grid.rows[merge.r].id, endRowId: grid.rows[merge.r + merge.rows - 1].id, startColumnId: grid.columns[merge.c].id, endColumnId: grid.columns[merge.c + merge.columns - 1].id }));
    return block({ type: "table" }, null, { type: "table", data: grid });
  };
  const parseContainer = async (parent: HTMLElement, kind: DocumentBlock["kind"] = { type: "paragraph" }, format = presentation()) => {
    let buffer = document.createElement("div");
    const flush = (force = false) => { if (force || buffer.childNodes.length) { blocks.push(block(kind, richTextFromHtml(buffer), { type: "none" }, { ...format })); buffer = document.createElement("div"); } };
    const append = (node: Node, ancestors: HTMLElement[]) => { let cloned = node.cloneNode(true); for (const ancestor of [...ancestors].reverse()) { const wrapper = ancestor.cloneNode(false); wrapper.appendChild(cloned); cloned = wrapper; } buffer.append(cloned); };
    const walk = async (node: Node, ancestors: HTMLElement[] = []) => {
      if (!(node instanceof HTMLElement)) { if (node.nodeType === Node.TEXT_NODE && (node.textContent?.trim() || ancestors.length || !parent.matches("body,div,section,article,ul,ol"))) append(node, ancestors); return; }
      if (node.tagName === "TABLE") { flush(); blocks.push(table(node as HTMLTableElement)); return; }
      if (node.tagName === "IMG") {
        flush(); const image = node as HTMLImageElement; const source = image.getAttribute("src") ?? "";
        const assetId = await imageAsset({ source, alt: image.alt, width: image.width || null, height: image.height || null });
        blocks.push(block({ type: "image" }, null, { type: "image", data: { assetId, originalAssetId: null, alt: image.alt, transform: defaultImageTransform(), size: { width: image.width || null, height: image.height || null, lockAspectRatio: true }, placement: { offsetX: 0, offsetY: 0 }, caption: "" } })); return;
      }
      if (node.tagName === "HR") { flush(); blocks.push(block({ type: "divider" }, null, { type: "none" })); return; }
      if (/^(P|DIV|H[1-6]|BLOCKQUOTE|LI|UL|OL|SECTION|ARTICLE|FIGURE|FIGCAPTION)$/.test(node.tagName)) {
        flush(); const nextFormat = { ...format };
        const align = node.style.textAlign; if (["left", "center", "right", "justify"].includes(align)) nextFormat.align = align as BlockPresentation["align"];
        if (node.tagName === "UL" || node.tagName === "OL") nextFormat.list = { kind: node.tagName === "OL" ? "ordered" : "bullet", level: format.list ? format.list.level + 1 : 0 };
        const nextKind: DocumentBlock["kind"] = /^H[1-6]$/.test(node.tagName) ? { type: "heading", level: Number(node.tagName[1]) } : node.tagName === "BLOCKQUOTE" ? { type: "quote" } : { type: "paragraph" };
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
    const commands: DocumentCommand[] = [...blocks, trailing].map((block, index) => ({ type: "insertBlock", block, index }));
    commands.push(...model.root.map((blockId): DocumentCommand => ({ type: "deleteBlock", blockId })));
    commands.push(...model.pageSemantics.sections.map((section, index): DocumentCommand => index === 0 ? { type: "upsertSection", section: { ...section, startBlockId: blocks[0].id }, index: 0 } : { type: "deleteSection", sectionId: section.id }));
    for (const [noteKind, notes] of [["footnote", model.pageSemantics.footnotes], ["endnote", model.pageSemantics.endnotes]] as const) commands.push(...notes.map((note): DocumentCommand => ({ type: "deleteNote", noteKind, noteId: note.id })));
    return { commands, focus: { blockId: trailing.id, offset: 0 } };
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
