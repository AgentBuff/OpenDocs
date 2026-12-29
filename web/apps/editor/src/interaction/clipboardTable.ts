import type { TableBlock, TableCellImage } from "@open-office/schema/artifact";
import { richTextFromHtml } from "../blocks/richText.js";

// Clipboard coordinates only. The result is a regular editable table, with
// one rectangle per visible cell. No nested data is kept in HTML or metadata.
type Rect = {
  source: HTMLTableCellElement;
  top: number;
  left: number;
  bottom: number;
  right: number;
};
type Layout = { width: number; height: number; cells: Rect[] };

function limits(width: number, height: number) {
  if (width > 20 || height > 100)
    throw new Error("粘贴表格展开后超出100行、20列上限，原文已保留。");
}

// Extend the last track of a child to fill its parent's rectangle. This keeps
// the cells alongside a nested table merged instead of duplicating their text.
function place(
  target: Rect[],
  part: Layout,
  top: number,
  left: number,
  bottom: number,
  right: number,
) {
  for (const cell of part.cells) {
    target.push({
      source: cell.source,
      top: top + cell.top,
      left: left + cell.left,
      bottom: cell.bottom === part.height ? bottom : top + cell.bottom,
      right: cell.right === part.width ? right : left + cell.right,
    });
  }
}

function splitCell(source: HTMLTableCellElement, depth: number): Layout {
  const children = Array.from(source.querySelectorAll("table")).filter(
    (child) => child.closest("td,th") === source,
  );
  const parts: Layout[] = [];
  const text = (before?: HTMLTableElement) => {
    const range = source.ownerDocument.createRange();
    range.selectNodeContents(source);
    if (before) {
      // A range ending inside an otherwise empty wrapper clones an empty
      // block. richTextFromHtml would turn that wrapper into an extra LF.
      let edge: HTMLElement = before;
      while (
        edge.parentElement &&
        edge.parentElement !== source &&
        !edge.previousSibling
      )
        edge = edge.parentElement;
      range.setEndBefore(edge);
    }
    // Extract, rather than serialize, so the original image nodes still
    // identify their clipboard files even if the final row order changes.
    const fragment = range.extractContents();
    if (
      !/[^ \t\n\r]/.test(fragment.textContent ?? "") &&
      !fragment.querySelector("img,br")
    )
      return;
    const cell = source.cloneNode(false) as HTMLTableCellElement;
    cell.append(fragment);
    parts.push({
      width: 1,
      height: 1,
      cells: [{ source: cell, top: 0, left: 0, bottom: 1, right: 1 }],
    });
  };
  for (const child of children) {
    text(child);
    parts.push(layout(child, depth + 1));
    let edge: HTMLElement = child;
    while (
      edge.parentElement &&
      edge.parentElement !== source &&
      edge.parentElement.childNodes.length === 1
    )
      edge = edge.parentElement;
    edge.remove();
    limits(1, parts.length);
  }
  text();
  const width = Math.max(...parts.map((p) => p.width));
  const cells: Rect[] = [];
  let height = 0;
  for (const part of parts) {
    limits(width, height + part.height);
    place(cells, part, height, 0, height + part.height, width);
    height += part.height;
  }
  return { width, height, cells };
}

function expand(tracks: number[], start: number, end: number, needed: number) {
  const size = tracks.slice(start, end).reduce((sum, n) => sum + n, 0);
  if (size < needed) tracks[end - 1] += needed - size;
}
function edges(tracks: number[]) {
  const offsets = [0];
  for (const size of tracks) offsets.push(offsets[offsets.length - 1] + size);
  return offsets;
}

function layout(table: HTMLTableElement, depth = 0): Layout {
  if (depth > 8) throw new Error("嵌套表格层数过多，原文已保留。");
  if (table.hasAttribute("data-open-office-table"))
    throw new Error("带有内部表格数据的嵌套内容无法核对，原文已保留。");
  if (
    table.caption &&
    (table.caption.textContent?.trim() ||
      table.caption.querySelector("table,img"))
  )
    throw new Error("请将表格标题移到表格前再粘贴，原文已保留。");
  const rows = Array.from(table.rows);
  if (!rows.length || rows.length > 100)
    throw new Error("粘贴表格需要1至100行。");
  const occupied: boolean[][] = rows.map(() => []);
  const anchors: (Rect & { child?: Layout })[] = [];
  for (const [top, row] of rows.entries()) {
    let left = 0;
    for (const source of Array.from(row.cells)) {
      while (occupied[top][left]) left++;
      const right = left + source.colSpan;
      let bottom = top + source.rowSpan;
      if (!source.rowSpan)
        while (
          bottom < rows.length &&
          rows[bottom].parentElement === row.parentElement
        )
          bottom++;
      if (bottom > rows.length || right > 20 || bottom <= top)
        throw new Error("粘贴表格跨度越界（最多20列），原文已保留。");
      for (let r = top; r < bottom; r++)
        for (let c = left; c < right; c++) {
          if (occupied[r][c])
            throw new Error("粘贴表格包含重叠合并区域，原文已保留。");
          occupied[r][c] = true;
        }
      anchors.push({ source, top, left, bottom, right });
      left = right;
    }
  }
  const width = Math.max(...occupied.map((row) => row.length));
  if (!width) throw new Error("粘贴表格没有单元格。");
  if (!table.querySelector("table"))
    return { width, height: rows.length, cells: anchors };

  const widths = Array<number>(width).fill(1);
  const heights = rows.map(() => 1);
  for (const anchor of anchors) {
    if (!anchor.source.querySelector("table")) continue;
    const part = splitCell(anchor.source, depth);
    anchor.child = part;
    expand(widths, anchor.left, anchor.right, part.width);
    expand(heights, anchor.top, anchor.bottom, part.height);
    limits(edges(widths)[width], edges(heights)[rows.length]);
  }
  const x = edges(widths),
    y = edges(heights);
  const cells: Rect[] = [];
  for (const a of anchors) {
    const top = y[a.top],
      left = x[a.left],
      bottom = y[a.bottom],
      right = x[a.right];
    if (a.child) place(cells, a.child, top, left, bottom, right);
    else cells.push({ source: a.source, top, left, bottom, right });
  }
  return { width: x[width], height: y[rows.length], cells };
}

export function prepareClipboardTable(table: HTMLTableElement) {
  const images = Array.from(table.querySelectorAll("img"));
  const grid = layout(table);
  const sources = new Set(grid.cells.map((cell) => cell.source));
  if (
    images.some(
      (img) => !sources.has(img.closest("td,th") as HTMLTableCellElement),
    )
  )
    throw new Error("无法定位表格中的图片，原文已保留。");
  return { grid, images };
}

export function clipboardTable(
  grid: Layout,
  pictures: Map<HTMLTableCellElement, TableCellImage[]>,
  newId: () => string,
) {
  const data: TableBlock = {
    columns: Array.from({ length: grid.width }, () => ({
      id: "column-" + newId(),
      width: null,
    })),
    rows: Array.from({ length: grid.height }, () => ({
      id: "row-" + newId(),
      height: null,
      cells: Array.from({ length: grid.width }, () => ({
        id: "cell-" + newId(),
        content: { text: "", runs: [] },
      })),
    })),
    mergedRanges: [],
  };
  for (const { source, top, left, bottom, right } of grid.cells) {
    const cell = data.rows[top].cells[left];
    cell.content = richTextFromHtml(source, source);
    const images = pictures.get(source);
    if (images) cell.images = images;
    if (bottom - top > 1 || right - left > 1)
      data.mergedRanges.push({
        startRowId: data.rows[top].id,
        endRowId: data.rows[bottom - 1].id,
        startColumnId: data.columns[left].id,
        endColumnId: data.columns[right - 1].id,
      });
  }
  return data;
}
