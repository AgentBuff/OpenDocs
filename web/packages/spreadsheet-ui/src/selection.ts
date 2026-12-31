import type { CellModel, CellStyle, GridRange } from "@open-office/schema/artifact";

/** A 0-based cell coordinate. */
export interface CellCoordinate {
  row: number;
  column: number;
}

/** Renderer selection model. Row/column/all are distinct kinds so a header
 * click never has to fake a cell anchor to be highlighted. */
export type CellSelection =
  | { kind: "cells"; anchor: CellCoordinate; focus: CellCoordinate; active?: CellCoordinate }
  | { kind: "row"; row: number; endRow?: number }
  | { kind: "column"; column: number; endColumn?: number }
  | { kind: "all" };

export interface GridBounds {
  rows: number;
  columns: number;
}

/** The inclusive range a selection highlights, or `null` for an empty selection. */
function rawSelectionRange(
  selection: CellSelection | null,
  bounds: GridBounds,
): GridRange | null {
  if (!selection) return null;
  switch (selection.kind) {
    case "cells":
      return {
        startRow: Math.min(selection.anchor.row, selection.focus.row),
        startColumn: Math.min(selection.anchor.column, selection.focus.column),
        endRow: Math.max(selection.anchor.row, selection.focus.row),
        endColumn: Math.max(selection.anchor.column, selection.focus.column),
      };
    case "row":
      return { startRow: Math.min(selection.row, selection.endRow ?? selection.row), endRow: Math.max(selection.row, selection.endRow ?? selection.row), startColumn: 0, endColumn: bounds.columns - 1 };
    case "column":
      return { startRow: 0, endRow: bounds.rows - 1, startColumn: Math.min(selection.column, selection.endColumn ?? selection.column), endColumn: Math.max(selection.column, selection.endColumn ?? selection.column) };
    case "all":
      return { startRow: 0, endRow: bounds.rows - 1, startColumn: 0, endColumn: bounds.columns - 1 };
  }
}

/** Expands a selection to whole merged cells, including merges reached by expansion. */
export function selectionRange(selection: CellSelection | null, bounds: GridBounds, merges: readonly GridRange[] = []): GridRange | null {
  const range = rawSelectionRange(selection, bounds);
  if (!range) return null;
  let changed = true;
  while (changed) {
    changed = false;
    for (const merge of merges) {
      if (merge.startRow > range.endRow || merge.endRow < range.startRow || merge.startColumn > range.endColumn || merge.endColumn < range.startColumn) continue;
      const next = { startRow: Math.min(range.startRow, merge.startRow), endRow: Math.max(range.endRow, merge.endRow), startColumn: Math.min(range.startColumn, merge.startColumn), endColumn: Math.max(range.endColumn, merge.endColumn) };
      if (next.startRow !== range.startRow || next.endRow !== range.endRow || next.startColumn !== range.startColumn || next.endColumn !== range.endColumn) {
        Object.assign(range, next);
        changed = true;
      }
    }
  }
  return range;
}

export function mergedRangeAt(point: CellCoordinate, merges: readonly GridRange[]): GridRange | undefined {
  return merges.find((range) => point.row >= range.startRow && point.row <= range.endRow && point.column >= range.startColumn && point.column <= range.endColumn);
}

export function mergedAnchor(point: CellCoordinate, merges: readonly GridRange[]): CellCoordinate {
  const merge = mergedRangeAt(point, merges);
  return merge ? { row: merge.startRow, column: merge.startColumn } : point;
}

/** One render coordinate per visible cell/merged rectangle, even when its anchor is offscreen. */
export function visibleGridCells(window: GridRange, merges: readonly GridRange[], skip?: (row: number) => number): CellCoordinate[] {
  const intersecting = merges.filter((range) => range.startRow <= window.endRow && range.endRow >= window.startRow && range.startColumn <= window.endColumn && range.endColumn >= window.startColumn);
  const cells = new Map<string, CellCoordinate>();
  for (let row = window.startRow; row <= window.endRow; row++) {
    if (skip) row = skip(row);
    if (row > window.endRow) break;
    for (let column = window.startColumn; column <= window.endColumn; column++) {
      const anchor = mergedAnchor({ row, column }, intersecting);
      cells.set(`${anchor.row}:${anchor.column}`, anchor);
    }
  }
  return [...cells.values()];
}

/** The focused cell for the formula bar / navigation. Row/column/all selections
 * have no single focus, so the caller keeps a `lastAnchor` for keyboard travel. */
export function activeCell(selection: CellSelection | null): CellCoordinate | null {
  if (selection && selection.kind === "cells") return selection.active ?? selection.anchor;
  return null;
}

export function clampCoordinate(row: number, column: number, bounds: GridBounds): CellCoordinate {
  return {
    row: Math.max(0, Math.min(bounds.rows - 1, row)),
    column: Math.max(0, Math.min(bounds.columns - 1, column)),
  };
}

export type NavKey = "up" | "down" | "left" | "right" | "home" | "end" | "pageUp" | "pageDown" | "tab" | "shiftTab";

/** Moves the active cell from `from` in the given direction. Returns the focused
 * coordinate (single-cell selection). Always collapses to one cell. */
export function moveCell(from: CellCoordinate, key: NavKey, bounds: GridBounds, pageSize = 20, merges: readonly GridRange[] = []): CellCoordinate {
  const merge = mergedRangeAt(from, merges);
  const anchor = mergedAnchor(from, merges);
  const origin = merge && (key === "right" || key === "tab") ? { row: anchor.row, column: merge.endColumn }
    : merge && key === "down" ? { row: merge.endRow, column: anchor.column } : anchor;
  return mergedAnchor(moveUnmergedCell(origin, key, bounds, pageSize), merges);
}

function moveUnmergedCell(from: CellCoordinate, key: NavKey, bounds: GridBounds, pageSize: number): CellCoordinate {
  const pageRows = () => clampCoordinate(from.row - pageSize, from.column, bounds);
  switch (key) {
    case "up": return clampCoordinate(from.row - 1, from.column, bounds);
    case "down": return clampCoordinate(from.row + 1, from.column, bounds);
    case "left": return clampCoordinate(from.row, from.column - 1, bounds);
    case "right": return clampCoordinate(from.row, from.column + 1, bounds);
    case "home": return clampCoordinate(from.row, 0, bounds);
    case "end": return clampCoordinate(from.row, bounds.columns - 1, bounds);
    case "pageUp": return pageRows();
    case "pageDown": return clampCoordinate(from.row + pageSize, from.column, bounds);
    case "tab": return clampCoordinate(from.row, from.column + 1, bounds);
    case "shiftTab": return clampCoordinate(from.row, from.column - 1, bounds);
  }
}

/** The cells covered by a range selection (used by copy/paste/clear). */
export function rangeCoordinates(range: GridRange): CellCoordinate[] {
  const coordinates: CellCoordinate[] = [];
  for (let row = range.startRow; row <= range.endRow; row += 1) {
    for (let column = range.startColumn; column <= range.endColumn; column += 1) {
      coordinates.push({ row, column });
    }
  }
  return coordinates;
}

export interface ClipboardGrid {
  startRow: number;
  startColumn: number;
  /** row-major values; `undefined` = empty cell. */
  values: Array<Array<unknown | undefined>>;
}

/** A renderer-neutral, immutable snapshot of one populated clipboard cell.
 * Coordinates are relative to the copied range so the projection can be
 * pasted at any destination without retaining a SheetModel reference. */
export interface SpreadsheetClipboardCellProjection {
  readonly rowOffset: number;
  readonly columnOffset: number;
  readonly value?: unknown;
  readonly formula?: string | null;
  readonly attrs: Readonly<Record<string, unknown>>;
  readonly style?: CellStyle | null;
}

/** The smallest spreadsheet payload needed by paste commands. */
export interface SpreadsheetClipboardProjection {
  readonly rowCount: number;
  readonly columnCount: number;
  readonly cells: ReadonlyArray<SpreadsheetClipboardCellProjection>;
  readonly sourceOrigin?: CellCoordinate;
}

/** Builds a clipboard projection by visiting only coordinates in `range`.
 * The lookup is normally backed by the Studio's per-snapshot cell index, so a
 * small copy does not scan a large sparse worksheet. */
export function projectClipboardRange(
  range: GridRange,
  findCell: (row: number, column: number) => CellModel | null,
): SpreadsheetClipboardProjection {
  const cells: SpreadsheetClipboardCellProjection[] = [];
  for (let row = range.startRow; row <= range.endRow; row += 1) {
    for (let column = range.startColumn; column <= range.endColumn; column += 1) {
      const cell = findCell(row, column);
      if (!cell) continue;
      cells.push({
        rowOffset: row - range.startRow,
        columnOffset: column - range.startColumn,
        ...(Object.prototype.hasOwnProperty.call(cell, "value") ? { value: cloneClipboardData(cell.value) } : {}),
        ...(Object.prototype.hasOwnProperty.call(cell, "formula") ? { formula: cell.formula } : {}),
        attrs: cloneClipboardRecord(cell.attrs),
        ...(Object.prototype.hasOwnProperty.call(cell, "style") ? { style: cloneCellStyle(cell.style) } : {}),
      });
    }
  }
  return {
    rowCount: range.endRow - range.startRow + 1,
    columnCount: range.endColumn - range.startColumn + 1,
    cells,
    sourceOrigin: { row: range.startRow, column: range.startColumn },
  };
}

/** Serializes clipboard content as standards-friendly TSV. Formulas are
 * exported as formulas and values retain their textual representation. */
export function serializeSpreadsheetClipboard(projection: SpreadsheetClipboardProjection): string {
  const cells = new Map(projection.cells.map((cell) => [`${cell.rowOffset}:${cell.columnOffset}`, cell]));
  const rows: string[] = [];
  for (let row = 0; row < projection.rowCount; row += 1) {
    const columns: string[] = [];
    for (let column = 0; column < projection.columnCount; column += 1) {
      const cell = cells.get(`${row}:${column}`);
      const raw = cell?.formula ?? clipboardValueText(cell?.value);
      columns.push(quoteClipboardField(raw, "\t"));
    }
    rows.push(columns.join("\t"));
  }
  return rows.join("\n");
}

/** Parses external TSV or CSV without assigning it a source coordinate.
 * Consequently formulas from external apps are stored exactly as supplied;
 * only formulas copied inside this workbook receive relative translation. */
export function parseSpreadsheetClipboard(text: string, options?: {
  // In a multi-select field a comma joins choices. Only tabs separate columns.
  tabDelimited?: boolean;
  // Defer type inference until each destination and its validation rules are known.
  asText?: boolean;
  onRaw?: (row: number, column: number, value: string) => void;
}): SpreadsheetClipboardProjection | null {
  const normalized = text.replace(/\r\n?/g, "\n");
  if (!normalized) return null;
  const delimiter = options?.tabDelimited || normalized.includes("\t") ? "\t" : ",";
  const matrix = parseDelimitedMatrix(normalized, delimiter, false, true);
  if (matrix.length > 1 && matrix.at(-1)?.length === 1 && matrix.at(-1)?.[0] === "") matrix.pop();
  if (matrix.length === 0) return null;
  const columnCount = matrix.reduce((width, row) => Math.max(width, row.length), 0);
  if (columnCount === 0) return null;
  const cells: SpreadsheetClipboardCellProjection[] = [];
  matrix.forEach((row, rowOffset) => row.forEach((raw, columnOffset) => {
    if (raw === "") return;
    options?.onRaw?.(rowOffset, columnOffset, raw);
    cells.push({
      rowOffset,
      columnOffset,
      ...(options?.asText ? { value: raw } : raw.startsWith("=") ? { formula: raw } : { value: spreadsheetLiteral(raw) }),
      attrs: {},
      style: null,
    });
  }));
  return { rowCount: matrix.length, columnCount, cells };
}

function clipboardValueText(value: unknown): string {
  if (value == null) return "";
  if (typeof value === "string") return value;
  if (typeof value === "number" || typeof value === "boolean") return String(value);
  return JSON.stringify(value);
}

/** Plain input from the editor or system clipboard. Avoid rounding long identifiers
 * before a caller can decide whether a destination requires a number or text. */
export function spreadsheetLiteral(raw: string, numeric = false): number | boolean | string {
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(raw)) {
    const mantissa = raw.split(/[eE]/, 1)[0];
    const digits = mantissa.replace(/\D/g, "").replace(/^0+/, "");
    const n = Number(raw);
    if ((!numeric && /^[+-]?0\d/.test(raw)) || digits.length > 15 || !Number.isFinite(n) ||
        (n === 0 && digits.length)) return raw;
    return n;
  }
  if (/^(true|false)$/i.test(raw)) return raw.toLowerCase() === "true";
  return raw;
}

function quoteClipboardField(value: string, delimiter: string): string {
  return value.includes(delimiter) || /[\n\r"]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value;
}

// Typed tables must decide how to interpret each raw string from its destination field.
export function parseDelimitedMatrix(text: string, delimiter: string, strict = false, spreadsheet = false): string[][] {
  const rows: string[][] = [[""]];
  let quoted = false;
  for (let index = 0; index < text.length; index += 1) {
    const character = text[index];
    // Unquoted formulas often arrive directly from an editor. A comma in
    // SUM(1,2) or a quoted sheet name belongs to that cell, not the next one.
    // CSV-quoted fields still use the normal escaping rules below.
    if (spreadsheet && !quoted && character === "=" && (index === 0 || text[index - 1] === delimiter || text[index - 1] === "\n")) {
      const start = index;
      let depth = 0, quote = "";
      for (; index < text.length; index++) {
        const ch = text[index];
        if (ch === "\n" || ch === "\t") break;
        if (quote) {
          if (ch === quote && text[index + 1] === quote) index++;
          else if (ch === quote) quote = "";
        } else if (ch === '"' || ch === "'") quote = ch;
        else if (ch === "(") depth++;
        else if (ch === ")") depth = Math.max(0, depth - 1);
        else if (ch === delimiter && !depth) break;
      }
      rows.at(-1)![rows.at(-1)!.length - 1] = text.slice(start, index);
      index--;
    } else if (quoted) {
      if (character === '"' && text[index + 1] === '"') { rows.at(-1)![rows.at(-1)!.length - 1] += '"'; index += 1; }
      else if (character === '"') quoted = false;
      else rows.at(-1)![rows.at(-1)!.length - 1] += character;
    } else if (character === '"' && ((!strict && !spreadsheet) || rows.at(-1)!.at(-1) === "")) quoted = true;
    else if (character === delimiter) rows.at(-1)!.push("");
    else if (character === "\n") rows.push([""]);
    else rows.at(-1)![rows.at(-1)!.length - 1] += character;
  }
  if (strict && quoted) throw new Error("粘贴内容中有未闭合的引号");
  return rows;
}

function cloneClipboardRecord(value: Readonly<Record<string, unknown>>): Record<string, unknown> {
  return Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, cloneClipboardData(entry)]));
}

function cloneClipboardData(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(cloneClipboardData);
  if (value !== null && typeof value === "object") {
    return cloneClipboardRecord(value as Readonly<Record<string, unknown>>);
  }
  return value;
}

function cloneCellStyle(style: CellStyle | null | undefined): CellStyle | null | undefined {
  if (style == null) return style;
  return {
    numberFormat: style.numberFormat,
    font: style.font ? { ...style.font } : null,
    fill: style.fill ? { ...style.fill } : null,
    alignment: style.alignment ? { ...style.alignment } : null,
    borders: style.borders ? {
      top: style.borders.top ? { ...style.borders.top } : null,
      bottom: style.borders.bottom ? { ...style.borders.bottom } : null,
      left: style.borders.left ? { ...style.borders.left } : null,
      right: style.borders.right ? { ...style.borders.right } : null,
    } : null,
  };
}

/** Copies the sparse range into a row-major clipboard snapshot. */
export function copyRange(model: ReadonlyArray<{ row: number; column: number; value?: unknown }>, range: GridRange): ClipboardGrid {
  const width = range.endColumn - range.startColumn + 1;
  const height = range.endRow - range.startRow + 1;
  const values: Array<Array<unknown | undefined>> = Array.from({ length: height }, () => Array<unknown | undefined>(width).fill(undefined));
  for (const cell of model) {
    if (cell.row >= range.startRow && cell.row <= range.endRow && cell.column >= range.startColumn && cell.column <= range.endColumn) {
      values[cell.row - range.startRow][cell.column - range.startColumn] = cell.value;
    }
  }
  return { startRow: range.startRow, startColumn: range.startColumn, values };
}

/** Computes the destination coordinates when pasting `clipboard` anchored at
 * `origin`, respecting the grid bounds (no wrap-around). */
export function pasteTargets(clipboard: ClipboardGrid, origin: CellCoordinate, bounds: GridBounds): Array<{ row: number; column: number; value: unknown | undefined }> {
  const targets: Array<{ row: number; column: number; value: unknown | undefined }> = [];
  for (let r = 0; r < clipboard.values.length; r += 1) {
    const row = origin.row + r;
    if (row >= bounds.rows) break;
    for (let c = 0; c < clipboard.values[r].length; c += 1) {
      const column = origin.column + c;
      if (column >= bounds.columns) break;
      targets.push({ row, column, value: clipboard.values[r][c] });
    }
  }
  return targets;
}

/** Pack a rectangular lattice of visible bands without the hidden gaps.
 * Keep each source origin for formula translation. Unrelated selections
 * still stack vertically, in reading order, without unused padding. */
export function spreadsheetClipboardLayout(parts: readonly SpreadsheetClipboardProjection[]) {
  const first=parts[0]?.sourceOrigin;
  const nextRow=parts.findIndex(p=>p.sourceOrigin?.row!==first?.row);
  const across=nextRow===-1 ? parts.length : nextRow;
  const aligned=first && across>1 && parts.length%across===0 && parts.every((p,i)=>{
    const left=parts[i-i%across], top=parts[i%across];
    return p.sourceOrigin && p.sourceOrigin.row===left.sourceOrigin?.row && p.rowCount===left.rowCount &&
      p.sourceOrigin.column===top.sourceOrigin?.column && p.columnCount===top.columnCount;
  });
  let row=0,column=0;
  return parts.map((source,i)=>{
    const placement={row,column,source};
    if (!aligned || (i+1)%across===0) {row+=source.rowCount;column=0;}
    else column+=source.columnCount;
    return placement;
  });
}

export function serializeSpreadsheetAreas(parts: readonly SpreadsheetClipboardProjection[]):string {
  const layout=spreadsheetClipboardLayout(parts);
  if (parts.length<=1 || layout[1].row>0) return parts.map(serializeSpreadsheetClipboard).join("\n");
  // Serialize once so embedded quoted line breaks stay in the correct field.
  const last=layout[layout.length-1];
  return serializeSpreadsheetClipboard({
    rowCount:last.row+last.source.rowCount,
    columnCount:last.column+last.source.columnCount,
    cells:layout.flatMap(({row,column,source})=>source.cells.map(cell=>
      ({...cell,rowOffset:row+cell.rowOffset,columnOffset:column+cell.columnOffset}))),
  });
}

export function spreadsheetAreasOverlap(areas: readonly GridRange[]) {
  return areas.some((a, i) => areas.slice(0, i).some(b =>
    a.startRow <= b.endRow && a.endRow >= b.startRow &&
    a.startColumn <= b.endColumn && a.endColumn >= b.startColumn));
}

export function spreadsheetReadingOrder(areas: readonly GridRange[]) {
  return [...areas].sort((a, b) => a.startRow - b.startRow || a.startColumn - b.startColumn);
}

export function planSpreadsheetPaste(
  sources: readonly SpreadsheetClipboardProjection[], targets: readonly GridRange[],
  focus: CellCoordinate, bounds: { rows: number; columns: number },
  repeatSelection = false,
) {
  if (!sources.length || (targets.length > 1 && sources.length !== 1 && sources.length !== targets.length))
    throw new Error("粘贴时请选择一个目标，或与复制区域数量相同的目标。");
  const multi = targets.length > 1 || sources.length > 1;
  const selected = repeatSelection && sources.length === 1 ? spreadsheetReadingOrder(targets) : [];
  const placements = targets.length > 1 || selected.length
    ? (selected.length ? selected : spreadsheetReadingOrder(targets)).map((area, i) => ({
        row: area.startRow, column: area.startColumn, source: sources.length === 1 ? sources[0] : sources[i],
      }))
    : spreadsheetClipboardLayout(sources).map(({row,column,source}) =>
        ({row:focus.row+row, column:focus.column+column, source}));
  let total = 0;
  const plans = placements.map(({row, column, source},i) => {
    let { rowCount, columnCount } = source;
    const target = selected[i];
    if (target && (target.endRow !== row || target.endColumn !== column)) {
      const height = target.endRow-row+1, width = target.endColumn-column+1;
      if (height % rowCount !== 0 || width % columnCount !== 0)
        throw new Error("目标行列数须为复制区域的整数倍。也可以只选粘贴起点。");
      rowCount = height;
      columnCount = width;
    }
    if (row < 0 || column < 0 || rowCount <= 0 || columnCount <= 0 ||
        row + rowCount > bounds.rows || column + columnCount > bounds.columns)
      throw new Error("粘贴超出工作表范围，未修改任何内容。");
    total += rowCount * columnCount;
    if (total > 100_000) throw new Error(multi ? "多区域粘贴合计最多支持 100,000 个单元格。" : "单次粘贴最多支持 100,000 个单元格。");
    const area = { startRow:row, startColumn:column, endRow:row+rowCount-1, endColumn:column+columnCount-1 };
    return { area, source };
  });
  if (spreadsheetAreasOverlap(plans.map(plan => plan.area))) throw new Error("粘贴目标重叠，未修改任何内容。");
  return plans;
}

/** Transpose the full sparse rectangle before planning bounds and permissions.
 * Preserve the original top-left coordinate. The engine inverts the swapped
 * offsets within each tile before translating mixed and relative references. */
export function transposeSpreadsheetClipboard(source: SpreadsheetClipboardProjection): SpreadsheetClipboardProjection {
  return {
    rowCount: source.columnCount,
    columnCount: source.rowCount,
    ...(source.sourceOrigin ? {sourceOrigin:source.sourceOrigin} : {}),
    cells: source.cells.map(({ rowOffset, columnOffset, ...cell }) =>
      ({ ...cell, rowOffset: columnOffset, columnOffset: rowOffset }))
      .sort((a, b) => a.rowOffset - b.rowOffset || a.columnOffset - b.columnOffset),
  };
}
