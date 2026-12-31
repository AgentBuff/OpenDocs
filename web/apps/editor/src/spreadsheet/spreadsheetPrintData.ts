import { hiddenColumns } from "./columnLayout.js";
import type { Paint } from "./effectiveColors.js";
import { visualCells, visualStyle, type CellVisual } from "./ConditionalIcons.js";
import { mayExpandGrid } from "./arrayFormula.js";
import type { SpreadsheetCalculatedValue, SpreadsheetGridCell } from "@open-office/schema/api";
import type { GridRange, SheetModel, SpreadsheetChart, SpreadsheetModel } from "@open-office/schema/artifact";
import { formatDisplayValue } from "@open-office/spreadsheet-ui";
import { api, type SpreadsheetPolicy, type PersonalSpec } from "../api.js";
import { authFetch } from "../auth/index.js";
import { naturalOrder, sortRestriction } from "./personalOrder.js";
import { projectedRows, splitProjection, type ProjectWindow } from "./spreadsheetFilterView.js";
import { noFilteredRows, spreadsheetRowMetrics } from "./row-metrics.js";
import { cellAccess, hasHiddenRow, rangeVisible } from "./SpreadsheetProtection.js";
import { cellContent, COL_WIDTH, gridCellStyles, inRange } from "./spreadsheetCellDisplay.js";
import { projectChartDataset, type ChartDataset } from "./chartEngine.js";
import type { PrintArea, Track } from "./spreadsheetPrintLayout.js";

export type PrintScope = "sheet" | "selection" | "book";
export type PrintSource = {
  viewer?: boolean; id: string; revision: number; active: string; model: SpreadsheetModel; policy?: SpreadsheetPolicy;
  areas: GridRange[]; project: ProjectWindow; widths: Record<string, Map<number,number>>;
  personal: ReadonlyMap<string, {spec: PersonalSpec}>; allowPersonalSort?:boolean; zero: boolean; formulas: boolean;
  images: boolean; charts: boolean;
};
type Picture = { anchor: GridRange; url: string };
export type PrintTable = PrintArea & {
  name: string; range: GridRange; merges: GridRange[]; pictures: Picture[];
  text(row: number, column: number): string;
  visual?(row: number, column: number): CellVisual | undefined;
  style(row: number, column: number): React.CSSProperties;
};
export type PrintChart = { name: string; chart: SpreadsheetChart; dataset: ChartDataset };
export type PrintSection = PrintTable | PrintChart;

export async function printAccess({ id, policy, revision, viewer }: PrintSource) {
  const [access, version, current] = await Promise.all([
    api.documentAccess(id),
    // File metadata is owner-only. Contributors can only inspect a masked,
    // revisioned snapshot under their current protection version.
    policy ? api.getArtifact(id,policy.version).then(s => s.artifact.revision) : api.getMeta(id).then(m => m.version),
    policy && api.spreadsheetProtections(id),
  ]);
  if (access.enforcedWatermark) throw new Error("组织要求保留账号水印，请下载水印 PDF 后打印。");
  if (viewer && !access.security.allowCopy) throw new Error("所有者已限制打印。");
  if (access.role !== (viewer ? "viewer" : policy ? "editor" : "owner") || current?.version !== policy?.version ||
      JSON.stringify(current?.privateColumns) !== JSON.stringify(policy?.privateColumns) ||
      JSON.stringify(current?.rules) !== JSON.stringify(policy?.rules)) {
    throw new Error("表格权限已更改，请重新打开预览。");
  }
  if (version !== revision) throw new Error("工作簿已更新，请同步后重新预览。");
  return access;
}

function covers(outer: GridRange, r: GridRange) {
  return inRange(r.startRow, r.startColumn, outer) && inRange(r.endRow, r.endColumn, outer);
}
function extent(sheet: SheetModel, images: boolean, spill?: {rows: number; columns: number}) {
  let startRow = Infinity, startColumn = Infinity, endRow = -1, endColumn = -1;
  function add(row: number, col: number) {
    startRow = Math.min(startRow, row); startColumn = Math.min(startColumn, col);
    endRow = Math.max(endRow, row); endColumn = Math.max(endColumn, col);
  }
  for (const c of sheet.cells) add(c.row, c.column);
  for (const r of sheet.metadata.mergedRanges) {
    add(r.startRow,r.startColumn); add(r.endRow,r.endColumn);
  }
  for (const { anchor, relationship } of sheet.metadata.media) {
    if (!images && relationship === "floatingImage") continue;
    add(anchor.startRow,anchor.startColumn); add(anchor.endRow,anchor.endColumn);
  }
  if (spill && startRow < Infinity) add(spill.rows - 1, spill.columns - 1);
  return endRow < 0 ? null : {startRow, startColumn, endRow, endColumn};
}

export async function printData(source: PrintSource, scope: PrintScope, signal: AbortSignal, urls: string[]) {
  const { model, active, policy, id, project } = source;
  const sections: PrintSection[] = [];
  let remaining = 100_000;
  const assets = new Map<string,string>();
  const projectChecked: ProjectWindow = async request => {
    signal.throwIfAborted();
    const result = await project(request);
    signal.throwIfAborted();
    if (result.revision !== source.revision || result.data.sheetId !== request.sheetId) {
      throw new Error("工作表已更新，请重新预览。");
    }
    return result;
  };
  for (const sheet of model.sheets) {
    if (scope === "book" ? sheet.metadata.visibility !== "visible" : sheet.id !== active) continue;
    const { metadata, id: sheetId, name } = sheet;
    const filter = source.personal.get(sheetId)?.spec ?? metadata.autoFilter;
    const {rows:excluded,order}=filter ? await projectedRows(sheet,filter,projectChecked,()=>signal.aborted,
      !!source.allowPersonalSort && !sortRestriction(sheet,filter.range)) : {rows:noFilteredRows,order:naturalOrder};
    signal.throwIfAborted();
    const linked = sheet.cells.some(c => mayExpandGrid(c.formula));
    const spill = linked && scope !== "selection" ? (await projectChecked({sheetId,startRow:0,endRow:1,startColumn:0,endColumn:1})).data.spillExtent : undefined;
    const used = extent(sheet, source.images, spill);
    const omitted = hiddenColumns(metadata);
    const ranges = scope === "selection" ? source.areas : used ? [used] : [];
    for (const range of ranges) {
      const { startRow, startColumn, endRow, endColumn } = range;
      const metrics = spreadsheetRowMetrics(order.changed ? 1048576 : endRow + 1, sheet.cells, metadata.rowLayout,undefined,order);
      const rows: Track[] = [];
      const columns: Track[] = [];
      for (let index = startColumn; index <= endColumn; index++) {
        if (!omitted.has(index)) columns.push({index,size:source.widths[sheetId]?.get(index) ?? COL_WIDTH});
      }
      if (!columns.length) continue;
      const whole = policy?.privateColumns?.find(c => c.sheetId === sheetId && c.wholeRow);
      for (let row = excluded.skip(startRow); row <= endRow; row = excluded.skip(row+1)) {
        const size = metrics.height(row);
        if (!size || (whole && hasHiddenRow(whole,row,row))) continue;
        remaining -= columns.length;
        if (remaining < 0) throw new Error("一次可预览 100,000 个可见单元格，请改用较小的选定区域。");
        rows.push({index: row, size});
      }
      if (!rows.length) continue;
      const cells = new Map<string, SpreadsheetGridCell>();
      const values = new Map<string, SpreadsheetCalculatedValue>();
      const hits = new Map<string, string[]>();
      const visuals = new Map<string, CellVisual>();
      const colorOverrides = new Map<string, Paint>();
      // Group only the rows that will actually print. A personal filter or a
      // private roster can leave very few visible rows in a very tall sheet.
      for (let i = 0; i < rows.length;) {
        const top = rows[i].index;
        while (i < rows.length && rows[i].index < top + 1000) i++;
        for (const request of splitProjection({sheetId,startRow:top,endRow:rows[i-1].index+1,
          startColumn,endColumn:endColumn+1}, excluded,order)) {
          const {data} = await projectChecked(request);
          for (const c of data.cells) cells.set(c.address.row + ":" + c.address.column, c);
          for (const [k,v] of Object.entries(data.values)) values.set(k,v);
          for (const [k,v] of visualCells(metadata.conditionalFormats, data)) visuals.set(k,v);
          for (const [k,v] of Object.entries(data.conditionalStyles)) hits.set(k,v);
          for (const [k,v] of Object.entries(data.conditionalColors ?? {})) colorOverrides.set(k,v);
        }
      }
      const visibleRows = new Set(rows.map(t => t.index));
      const merges = metadata.mergedRanges.filter(r => covers(range,r) && rangeVisible(policy,sheetId,r) && visibleRows.has(r.startRow) && !omitted.has(r.startColumn));
      const pictures: Picture[] = [];
      const files = new Map<string,string>();
      for (const item of metadata.media) {
        const { target } = item;
        const anchor=item.relationship==="floatingImage" ? item.anchor : order.displayRange(item.anchor);
        if (!covers(range,anchor) || omitted.has(anchor.startColumn) || !visibleRows.has(anchor.startRow) || !rangeVisible(policy,sheetId,item.anchor)) continue;
        if (item.relationship === "attachment") {
          files.set(anchor.startRow+":"+anchor.startColumn, "附件");
          continue;
        }
        if (!source.images && item.relationship === "floatingImage") continue;
        let url = assets.get(target);
        if (!url) {
          const response = await authFetch(api.assetUrl(id,target), {signal});
          if (!response.ok) throw new Error("无法载入图片，请检查文件访问权限。");
          const blob = await response.blob();
          signal.throwIfAborted();
          url = URL.createObjectURL(blob);
          urls.push(url);
          assets.set(target,url);
          const img = new Image();
          img.src = url;
          await img.decode();
        }
        pictures.push({anchor,url});
      }
      const styles = gridCellStyles(metadata.conditionalFormats,cells,values,hits,1,colorOverrides,source.formulas);
      const hidden = (row: number, column: number) => cellAccess(policy,sheetId,row,column) === "hidden";
      const visual = (slot: number, column: number) => {
        const row = order.source(slot), key = row+":"+column;
        if (hidden(row,column) || (source.formulas && cells.get(key)?.formula)) return;
        return visuals.get(key);
      };
      sections.push({ name, rows, columns, freeze:metadata.freeze, merges, pictures, range, visual,
        joined:[...merges, ...pictures.map(p => p.anchor)],
        style: (slot, column) => hidden(order.source(slot),column) ? {} : {...styles(order.source(slot),column), ...visualStyle(visual(slot,column))},
        text: (slot,column) => {
          const row=order.source(slot);
          if (hidden(row,column) || visual(slot,column)?.hideValue) return "";
          const key = row+":"+column, cell = cells.get(key);
          const value = cellContent(cell, values.get(key));
          if (files.has(slot+":"+column)) return files.get(slot+":"+column)!;
          if (cell?.attrs.widget === "checkbox") return value === true ? "☑" : "☐";
          if (source.formulas && cell?.formula) return cell.formula;
          return !source.zero && value === 0 ? "" : formatDisplayValue(value,cell?.style?.numberFormat,model.metadata.dateSystem);
        },
      });
    }
    if (source.charts && scope !== "selection") {
      for (const chart of metadata.charts ?? []) {
        if (!rangeVisible(policy, sheetId, chart.range)) continue;
        const dataset = await projectChartDataset(sheetId,chart.range,chart.seriesInRows,projectChecked,signal);
        sections.push({name,chart,dataset});
      }
    }
  }
  if (!sections.length) throw new Error("该范围没有可打印的内容，请选择有数据的区域。");
  return sections;
}
