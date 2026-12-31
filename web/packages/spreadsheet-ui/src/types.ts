import type { SheetColumnLayout, SpreadsheetNamedRange, GridRange, OutlineAxis, OutlineAxisTarget, CellLinkTarget, SheetLink, SheetMedia, SortDirection, PivotFields, SpreadsheetChart } from "@open-office/schema/artifact";

/**
 * Typed Spreadsheet semantic command surface.
 *
 * Every variant mirrors one Rust `SpreadsheetCommand` serde-tagged variant
 * (`type` tag, camelCase fields) plus the protocol `typeId` envelope. The
 * union is the single contract between the grid renderer, toolbars and the
 * transaction API: a command that is not expressible here cannot be sent,
 * and a Rust command without a mirror here is a schema drift that the
 * contract tests catch.
 */

export interface SpreadsheetSetCellPayload {
  type: "setCell";
  sheetId: string;
  row: number;
  column: number;
  value: unknown;
  formula: string | null;
  attrs: Record<string, unknown>;
}

export interface SpreadsheetClearCellPayload {
  type: "clearCell";
  sheetId: string;
  row: number;
  column: number;
}

export interface SpreadsheetSetCellStylePayload {
  type: "setCellStyle";
  sheetId: string;
  row: number;
  column: number;
  style: import("@open-office/schema/artifact").CellStyle;
}

export interface SpreadsheetSetSheetMetadataPayload {
  type: "setSheetMetadata";
  sheetId: string;
  metadata: import("@open-office/schema/artifact").SheetMetadata;
}

export interface SpreadsheetCreateSheetPayload {
  type: "createSheet";
  id: string;
  name: string;
}

export interface SpreadsheetRenameSheetPayload {
  type: "renameSheet";
  sheetId: string;
  name: string;
}

export interface SpreadsheetDeleteSheetPayload {
  type: "deleteSheet";
  sheetId: string;
}

export type CellShift = "right" | "down" | "left" | "up";

export interface SpreadsheetInsertRowsPayload {
  type: "insertRows";
  sheetId: string;
  at: number;
  count: number;
}

export interface SpreadsheetDeleteRowsPayload {
  type: "deleteRows";
  sheetId: string;
  at: number;
  count: number;
}

export interface SpreadsheetInsertColumnsPayload {
  type: "insertColumns";
  sheetId: string;
  at: number;
  count: number;
}

export interface SpreadsheetDeleteColumnsPayload {
  type: "deleteColumns";
  sheetId: string;
  at: number;
  count: number;
}

export interface SpreadsheetMergeCellsPayload {
  type: "mergeCells";
  sheetId: string;
  range: GridRange;
}

export interface SpreadsheetUnmergeCellsPayload {
  type: "unmergeCells";
  sheetId: string;
  range: GridRange;
}

export type SortCriterion =
  | { type: "values" | "pinyin" }
  | { type: "custom"; values: string[] }
  | { type: "fillColor" | "fontColor"; color: string }
  | { type: "icon"; icon: import("@open-office/schema/artifact").ConditionalIcon | null };

export interface SpreadsheetSortRangePayload {
  criteria?: SortCriterion[];
  type: "sortRange";
  sheetId: string;
  range: GridRange;
  keys: Array<{ column: number; direction: SortDirection }>;
}

export type CellStyleField =
  | "numberFormat" | "fontFamily" | "fontSize" | "fontBold" | "fontItalic"
  | "fontUnderline" | "fontStrikethrough" | "fontColor" | "fillBackground"
  | "horizontalAlignment" | "verticalAlignment" | "wrap" | "borders"
  | "borderTop" | "borderBottom" | "borderLeft" | "borderRight" | "outerBorders";

export interface SpreadsheetFormatRangePayload {
  fields?: CellStyleField[];
  rowPattern?: "firstRow" | "alternatingRows";
  type: "formatRange";
  sheetId: string;
  range: GridRange;
  style: import("@open-office/schema/artifact").CellStyle;
}

export interface SpreadsheetClearRangePayload {
  type: "clearRange";
  cutId?: string;
  sheetId: string;
  range: GridRange;
  mode: "contents" | "formats" | "all";
}

export interface SpreadsheetReplaceRangePayload {
  type: "replaceRange";
  sheetId: string;
  range: GridRange | null;
  search: string;
  replace: string;
  matchCase: boolean;
}

export type SpreadsheetPasteMode = "all" | "values" | "formats";

export type SpreadsheetPasteOperation = "add" | "subtract" | "multiply" | "divide";
export interface SpreadsheetPasteOptions {
  sourceTransposed?: boolean;
  skipBlanks?: boolean;
  operation?: SpreadsheetPasteOperation;
  sourcePeriod?: {rows:number;columns:number};
}

export interface SpreadsheetPasteRangePayload {
  options?: SpreadsheetPasteOptions;
  type: "pasteRange";
  cutId?: string;
  sheetId: string;
  startRow: number;
  startColumn: number;
  rowCount: number;
  columnCount: number;
  cells: Array<{
    rowOffset: number;
    columnOffset: number;
    value?: unknown;
    formula?: string | null;
    attrs: Record<string, unknown>;
    style?: import("@open-office/schema/artifact").CellStyle | null;
  }>;
  mode: SpreadsheetPasteMode;
  sourceOrigin?: { row: number; column: number };
}

export interface SpreadsheetFillRangePayload {
  type: "fillRange";
  pattern?: "repeat" | "copy" | "auto" | "entry";
  sourceSheetId: string;
  sourceRange: GridRange;
  destinationSheetId: string;
  destinationRange: GridRange;
  mode: SpreadsheetPasteMode;
}

export interface SpreadsheetSetFreezePanePayload {
  type: "setFreezePane";
  sheetId: string;
  rows: number;
  columns: number;
}

export interface SpreadsheetSetAutoFilterPayload {
  type: "setAutoFilter";
  sheetId: string;
  range: GridRange | null;
}

export interface SpreadsheetUpsertFilterColumnPayload {
  type: "upsertFilterColumn";
  sheetId: string;
  column: number;
  predicate: import("@open-office/schema/artifact").FilterPredicate;
}

export interface SpreadsheetClearFilterColumnPayload {
  type: "clearFilterColumn";
  sheetId: string;
  column: number | null;
}

export interface SpreadsheetEditNamedRangePayload {
  type: "editNamedRange";
  before: SpreadsheetNamedRange | null;
  after: SpreadsheetNamedRange | null;
}

export interface SpreadsheetSetCalculationModePayload {
  type: "setCalculationMode";
  calculationMode: "automatic" | "manual";
}

export interface SpreadsheetSetRowDimensionsPayload {
  type: "setRowDimensions";
  sheetId: string;
  rows: number | null;
}

export interface SpreadsheetSetColumnDimensionsPayload {
  type: "setColumnDimensions";
  sheetId: string;
  columns: number | null;
}

export interface SpreadsheetUpsertConditionalFormatPayload {
  type: "upsertConditionalFormat";
  position?: number;
  sheetId: string;
  rule: import("@open-office/schema/artifact").ConditionalFormatRule;
}

export interface SpreadsheetDeleteConditionalFormatPayload {
  type: "deleteConditionalFormat";
  sheetId: string;
  ruleId: string;
}

export interface SpreadsheetUpsertDataValidationPayload {
  type: "upsertDataValidation";
  sheetId: string;
  rule: import("@open-office/schema/artifact").DataValidationRule;
}

export interface SpreadsheetDeleteDataValidationPayload {
  type: "deleteDataValidation";
  sheetId: string;
  ruleId: string;
}

export type SpreadsheetGroupAxisPayload = {
  type: "groupAxis";
  sheetId: string;
  axis: OutlineAxis;
  start: number;
  end: number;
};

export interface SpreadsheetUngroupAxisPayload {
  type: "ungroupAxis";
  sheetId: string;
  axis: OutlineAxis;
  start: number;
  end: number;
}

export type SpreadsheetSetAxisGroupCollapsedPayload = {
  type: "setAxisGroupCollapsed";
  sheetId: string;
  axis: OutlineAxis;
  start: number;
  end: number;
  collapsed: boolean;
};

export interface SpreadsheetSetOutlineLevelPayload {
  type: "setOutlineLevel";
  sheetId: string;
  axis: OutlineAxisTarget;
  maxExpandedLevel: number;
}

/** Discriminated union of every Spreadsheet command the server accepts. */
export type SpreadsheetSemanticCommand =
  | { typeId: "spreadsheet.upsertMedia"; payload: { type: "upsertMedia"; sheetId: string; media: SheetMedia } }
  | { typeId: "spreadsheet.deleteMedia"; payload: { type: "deleteMedia"; sheetId: string; mediaId: string } }
  | { typeId: "spreadsheet.upsertPivot"; payload: { type: "upsertPivot"; sheetId: string; pivotId: string; source: SheetLink; fields: PivotFields; row: number; column: number } }
  | { typeId: "spreadsheet.detachPivot"; payload: { type: "detachPivot"; sheetId: string; pivotId: string } }
  | { typeId: "spreadsheet.upsertChart"; payload: { type: "upsertChart"; sheetId: string; chart: SpreadsheetChart } }
  | { typeId: "spreadsheet.deleteChart"; payload: { type: "deleteChart"; sheetId: string; chartId: string } }
  | { typeId: "spreadsheet.setCell"; payload: SpreadsheetSetCellPayload }
  | { typeId: "spreadsheet.clearCell"; payload: SpreadsheetClearCellPayload }
  | { typeId: "spreadsheet.setCellLink"; payload: { type: "setCellLink"; sheetId: string; row: number; column: number; href: string | null; text?: string; tooltip?: string } }
  | { typeId: "spreadsheet.setCellInternalLink"; payload: { type: "setCellInternalLink"; sheetId: string; row: number; column: number; target: CellLinkTarget; text?: string; tooltip?: string } }
  | { typeId: "spreadsheet.setCellStyle"; payload: SpreadsheetSetCellStylePayload }
  | { typeId: "spreadsheet.setSheetMetadata"; payload: SpreadsheetSetSheetMetadataPayload }
  | { typeId: "spreadsheet.createSheet"; payload: SpreadsheetCreateSheetPayload }
  | { typeId: "spreadsheet.renameSheet"; payload: SpreadsheetRenameSheetPayload }
  | { typeId: "spreadsheet.deleteSheet"; payload: SpreadsheetDeleteSheetPayload }
  | { typeId: "spreadsheet.shiftCells"; payload: { type: "shiftCells"; sheetId: string; range: GridRange; direction: CellShift } }
  | { typeId: "spreadsheet.insertRows"; payload: SpreadsheetInsertRowsPayload }
  | { typeId: "spreadsheet.deleteRows"; payload: SpreadsheetDeleteRowsPayload }
  | { typeId: "spreadsheet.insertColumns"; payload: SpreadsheetInsertColumnsPayload }
  | { typeId: "spreadsheet.deleteColumns"; payload: SpreadsheetDeleteColumnsPayload }
  | { typeId: "spreadsheet.mergeCells"; payload: SpreadsheetMergeCellsPayload }
  | { typeId: "spreadsheet.unmergeCells"; payload: SpreadsheetUnmergeCellsPayload }
  | { typeId: "spreadsheet.sortRange"; payload: SpreadsheetSortRangePayload }
  | { typeId: "spreadsheet.formatRange"; payload: SpreadsheetFormatRangePayload }
  | { typeId: "spreadsheet.clearRange"; payload: SpreadsheetClearRangePayload }
  | { typeId: "spreadsheet.replaceRange"; payload: SpreadsheetReplaceRangePayload }
  | { typeId: "spreadsheet.pasteRange"; payload: SpreadsheetPasteRangePayload }
  | { typeId: "spreadsheet.fillRange"; payload: SpreadsheetFillRangePayload }
  | { typeId: "spreadsheet.setFreezePane"; payload: SpreadsheetSetFreezePanePayload }
  | { typeId: "spreadsheet.setAutoFilter"; payload: SpreadsheetSetAutoFilterPayload }
  | { typeId: "spreadsheet.upsertFilterColumn"; payload: SpreadsheetUpsertFilterColumnPayload }
  | { typeId: "spreadsheet.clearFilter"; payload: SpreadsheetClearFilterColumnPayload }
  | { typeId: "spreadsheet.editNamedRange"; payload: SpreadsheetEditNamedRangePayload }
  | { typeId: "spreadsheet.setCalculationMode"; payload: SpreadsheetSetCalculationModePayload }
  | { typeId: "spreadsheet.setColumnLayout"; payload: { type: "setColumnLayout"; sheetId: string; columns: SheetColumnLayout[] } }
  | { typeId: "spreadsheet.setRowLayout"; payload: { type: "setRowLayout"; sheetId: string; startRow: number; endRow: number; height?: number; resetHeight?: boolean; hidden?: boolean } }
  | { typeId: "spreadsheet.setRowDimensions"; payload: SpreadsheetSetRowDimensionsPayload }
  | { typeId: "spreadsheet.setColumnDimensions"; payload: SpreadsheetSetColumnDimensionsPayload }
  | { typeId: "spreadsheet.upsertConditionalFormat"; payload: SpreadsheetUpsertConditionalFormatPayload }
  | { typeId: "spreadsheet.deleteConditionalFormat"; payload: SpreadsheetDeleteConditionalFormatPayload }
  | { typeId: "spreadsheet.upsertDataValidation"; payload: SpreadsheetUpsertDataValidationPayload }
  | { typeId: "spreadsheet.deleteDataValidation"; payload: SpreadsheetDeleteDataValidationPayload }
  | { typeId: "spreadsheet.groupAxis"; payload: SpreadsheetGroupAxisPayload }
  | { typeId: "spreadsheet.ungroupAxis"; payload: SpreadsheetUngroupAxisPayload }
  | { typeId: "spreadsheet.setAxisGroupCollapsed"; payload: SpreadsheetSetAxisGroupCollapsedPayload }
  | { typeId: "spreadsheet.setOutlineLevel"; payload: SpreadsheetSetOutlineLevelPayload };

/** The server-owned undo/redo intent; never mixed with grid commands. */
export type SpreadsheetHistoryAction = "undo" | "redo";
