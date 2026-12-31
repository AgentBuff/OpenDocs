import type { CellModel, GridRange, CellLinkTarget } from "@open-office/schema/artifact";
import { cellRef, rangeRef, setCellInternalLinkCommand, setCellLinkCommand, spreadsheetAreasOverlap, visibleGridCells } from "@open-office/spreadsheet-ui";

export interface LinkSource { row: number; column: number; original?: CellModel }
export interface LinkTarget {
  sheetId: string;
  sources: LinkSource[];
  location: string;
  revision: number;
  picker: boolean;
}

export const MAX_LINK_CELLS = 10_000;
export function linkAreaSize(range: GridRange) {
  return (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1);
}

/** Check all covered coordinates including the non-anchor parts of a merged cell. */
export function linkAreaEditable(range: GridRange, editable: (row: number, column: number) => boolean) {
  if (linkAreaSize(range) > MAX_LINK_CELLS) return false;
  for (let row = range.startRow; row <= range.endRow; row++) {
    for (let column = range.startColumn; column <= range.endColumn; column++) {
      if (!editable(row, column)) return false;
    }
  }
  return true;
}

export function captureLinkTarget(sheetId: string, selection: GridRange | readonly GridRange[], merges: readonly GridRange[],
  cells: readonly CellModel[], revision: number, picker: boolean): LinkTarget {
  const areas = "startRow" in selection ? [selection] : selection;
  if (!areas.length || spreadsheetAreasOverlap(areas)) throw new Error("请选择互不重叠的区域");
  if (areas.reduce((n, r) => n + linkAreaSize(r), 0) > MAX_LINK_CELLS) throw new Error("一次最多选择 10,000 个单元格");
  if (areas.some(area => merges.some(merge => spreadsheetAreasOverlap([area, merge]) &&
    (merge.startRow < area.startRow || merge.endRow > area.endRow ||
     merge.startColumn < area.startColumn || merge.endColumn > area.endColumn)))) {
    throw new Error("请选择完整的合并单元格");
  }
  const sources: LinkSource[] = areas.flatMap(area => visibleGridCells(area, merges));
  const index = new Map(sources.map(source => [`${source.row}:${source.column}`, source]));
  const firstRow = Math.min(...areas.map(area => area.startRow));
  const lastRow = Math.max(...areas.map(area => area.endRow));
  for (const cell of cells) {
    if (cell.row < firstRow || cell.row > lastRow) continue;
    const source = index.get(`${cell.row}:${cell.column}`);
    if (source) source.original = cell;
  }
  const location = areas.length > 2 ? areas.length + " 个区域"
    : sources.length > 1 ? areas.map(rangeRef).join("、") : cellRef(sources[0].row, sources[0].column);
  return { sheetId, sources, location, revision, picker };
}

export function blankLinkSource({ original }: LinkSource) {
  return !original?.formula && (original?.value == null || (typeof original.value === "string" && !original.value.trim()));
}

export function hasLink({ original }: LinkSource) {
  return !!(original?.attrs.hyperlink || original?.attrs.internalLink);
}

export function commonLink(sources: readonly LinkSource[]) {
  const first = sources[0].original?.attrs;
  return sources.every(({ original }) => original?.attrs.hyperlink === first?.hyperlink
    && JSON.stringify(original?.attrs.internalLink) === JSON.stringify(first?.internalLink)) ? first : undefined;
}

type Destination = ({ href: string } | { internal: CellLinkTarget }) & { tooltip?: string };

/** One semantic batch for the entire selection. Labels never replace existing content in bulk. */
export function linkCommands(target: LinkTarget, destination: Destination | null, label?: string, skipBlanks = false) {
  const { sheetId, sources } = target;
  type Command = ReturnType<typeof setCellLinkCommand | typeof setCellInternalLinkCommand>;
  return sources.flatMap<Command>(source => {
    const { row, column, original } = source;
    if (!destination) return hasLink(source) ? [setCellLinkCommand(sheetId, row, column, null)] : [];
    const blank = blankLinkSource(source);
    if (skipBlanks && blank) return [];
    const text = sources.length === 1 || blank ? label : undefined;
    // An untouched mixed selection keeps its distinct tips. Empty text explicitly clears a tip.
    const previousTip = original?.attrs.linkTooltip;
    const tip = (destination.tooltip ?? previousTip) || undefined;
    const unchanged = !text && tip === previousTip;
    if ("href" in destination) {
      if (original?.attrs.hyperlink === destination.href && unchanged) return [];
      return [setCellLinkCommand(sheetId, row, column, destination.href, text, tip)];
    }
    const previous = original?.attrs.internalLink;
    if (previous?.sheetId === destination.internal.sheetId && rangeRef(previous.range) === rangeRef(destination.internal.range)
      && previous.namedRange?.name === destination.internal.namedRange?.name
      && previous.namedRange?.scopeSheetId === destination.internal.namedRange?.scopeSheetId && unchanged) return [];
    return [setCellInternalLinkCommand(sheetId, row, column, destination.internal, text, tip)];
  });
}
