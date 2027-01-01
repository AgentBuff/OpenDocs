import { FormulaTraceLines } from "./FormulaTraceLines.js";
import type { TraceArrow } from "./formulaTrace.js";
import { hiddenRuns } from "./columnLayout.js";
import type { Paint } from "./effectiveColors.js";
import { visualCells, visualStyle, CellIcon, type CellVisual } from "./ConditionalIcons.js";
import { usePrivacyHints } from "./usePrivacyHints.js";
import { ValidationPicker, pickerFor, type ValidationTarget, type PickValue } from "./SpreadsheetValidationPicker.js";
import { dateFormat, linkedRule, resolveCellDropdownPills, rulesAt, validationHint } from "./spreadsheetValidation.js";
import { computeOutlineLayout, outlineLevelForButton } from "./spreadsheetOutline.js";
import "./spreadsheet-validation.css";
import type { SearchHighlight } from "./spreadsheetSearch.js";
import { cellContent, gridCellStyles, inRange, COL_WIDTH } from "./spreadsheetCellDisplay.js";
import type { SpreadsheetParticipant } from "@open-office/schema/api";
import { memberColor } from "./SpreadsheetPresence.js";
import { DEFAULT_ROWS, DEFAULT_COLUMNS, MAX_ROWS, MAX_COLUMNS } from "./sheetDimensions.js";
import { referenceAxis, type Grip } from "./formulaRangeEdit.js";
import type { useFormulaPointing } from "./useFormulaPointing.js";
import { authFetch } from "../auth/index.js";
import { SpreadsheetReviewPreview, type CellReview, type ReviewTarget } from "./SpreadsheetReviewPreview.js";
import { useGridMedia } from "./SpreadsheetMedia.js";
import { webLink } from "@open-office/schema/artifact";
import { SpreadsheetChartLayer, type ChartGridTools } from "./SpreadsheetChartLayer.js";
import { chartFrame } from "./chartLayout.js";
import { ColumnFilterMenu, type ColumnFilterTab } from "./ColumnFilterMenu.js";
import { splitProjection } from "./spreadsheetFilterView.js";
import { naturalOrder, type PersonalOrder } from "./personalOrder.js";
import { combineFilteredRows, spreadsheetRowMetrics, type FilteredRows, noFilteredRows } from "./row-metrics.js";
import {
  type PointerEvent as ReactPointerEvent,
  type RefObject,
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
} from "react";

import type {
  CellModel,
  FilterPredicate, FilterSpec,
  GridRange,
  OutlineAxis,
  SheetModel,
  SheetLink,
} from "@open-office/schema/artifact";
import type {
  SpreadsheetCalculatedValue,
  SpreadsheetGridCell,
  SpreadsheetGridProjection,
  SpreadsheetProjectionRequest,
} from "@open-office/schema/api";
import { OpenOfficeSdk } from "@open-office/sdk";

import {
  activeCell,
  mergedAnchor,
  visibleGridCells,
  cellRef,
  formatDisplayValue, dateOffset,
  rangeRef,
  selectionRange,
  type CellCoordinate,
  type GridBounds,
  type CellSelection,
} from "@open-office/spreadsheet-ui";

export { cellContent } from "./spreadsheetCellDisplay.js";
const ROW_HEADER_WIDTH = 48;
const COL_HEADER_HEIGHT = 28;
const OUTLINE_LANE_SIZE = 16;
const BUFFER = 6;


const sdk = new OpenOfficeSdk({ fetcher: authFetch });

export interface SpreadsheetGridProps {
  id: string;
  sheetId: string;
  sheet: SheetModel;
  dateSystem?: import("@open-office/schema/artifact").DateSystem;
  canDownloadMedia?: boolean;
  submitMedia?: Parameters<typeof useGridMedia>[5];
  /** Full canonical sheet cells (optional) used for column filter unique values & color scales. */
  fullSheetCells?: readonly CellModel[];
  renderBounds?: GridBounds;
  appendRows?: (count: number) => void;
  appendColumn?: () => void;
  appending?: boolean;
  revision: number;
  selection: CellSelection | null;
  extraRanges?: readonly GridRange[];
  peers?: readonly SpreadsheetParticipant[];
  linkSheets?: readonly SheetModel[];
  onPivotFilter?: (row: number, column: number) => void;
  onFollowLink?: (target: SheetLink) => void;
  revealCell?: CellCoordinate | null;
  search?: SearchHighlight;
  traceArrows?: readonly TraceArrow[];
  onTraceArrow?:(arrow:TraceArrow)=>void;
  reviewMarkers?: ReadonlyMap<string, readonly CellReview[]>;
  onReview?: (threadId: string, row: number, column: number) => void;
  editing: CellCoordinate | null;
  accessAt?: (row: number, column: number) => "hidden" | "view" | "edit";
  canEdit: boolean;
  canType?: boolean;
  maskVersion?: number;
  privateColumns?: number[];
  wholeRowPrivacy?: boolean;
  onSelect: (row: number, column: number, extend: boolean, append?: boolean) => void;
  onSelectRow: (row: number, extend?: boolean) => void;
  onRowContextMenu?: (row: number, position: { x: number; y: number }) => void;
  onColumnContextMenu?: (column: number, position: { x: number; y: number }) => void;
  onUnhideRows?: (startRow: number, endRow: number) => void;
  onSelectColumn: (column: number, extend?: boolean, append?: boolean) => void;
  onSelectAll: () => void;
  onActivate: (row: number, column: number) => void;
  onEditCommit: (text: string, blur?: boolean) => void;
  onEditCancel: () => void;
  pointing?: ReturnType<typeof useFormulaPointing>;
  gridEditor?: RefObject<HTMLInputElement>;
  activeSuggestion?: number;
  onEditChange?: (text: string) => void;
  onProjectionCells?: (cells: readonly SpreadsheetGridCell[], replace: boolean) => void;
  onValuesUpdate?: (values: ReadonlyMap<string, SpreadsheetCalculatedValue>) => void;
  chartTools?: ChartGridTools;
  projectWindow?: (request: SpreadsheetProjectionRequest) => Promise<{ revision: number; data: SpreadsheetGridProjection }>;
  /** 编辑框起始文本覆盖（直接打字进入编辑时 = 首个字符）。 */
  editingInitial?: string | null;
  typedToEdit?: boolean;
  /** 单元格右键菜单。 */
  onCellContextMenu?: (row: number, column: number, position: { x: number; y: number }) => void;
  /** 填充柄拖动提交。 */
  onSelectionEnd?: (range: GridRange) => void;
  onFillRange?: (source: GridRange, preview: GridRange, copy: boolean) => void;
  onQuickFill?: (source: GridRange, copy: boolean) => void;
  /** 复选框单元格切换。 */
  onToggleCheckbox?: (row: number, column: number, checked: boolean, existingAttrs: Record<string, unknown>) => void;
  /** 列表型数据验证单元格内下拉选择。 */
  resolveOptions?: (row:number,column:number)=>Promise<Map<string,string[]>>;
  onPickValidationOption?: (row: number, column: number, value: PickValue) => void;
  /** 筛选漏斗弹窗按列应用/清除筛选。 */
  filterView?: { order?:PersonalOrder; sortIssue?:string; spec: FilterSpec | null; rows: FilteredRows; personal: boolean; canShare: boolean };
  onApplyColumnFilter?: (column: number, predicate: FilterPredicate | null, personal: boolean) => void;
  /** 筛选漏斗弹窗内快捷排序。 */
  onPersonalSort?: (column:number, sort:import("../api.js").PersonalSort, predicate?:FilterPredicate|null)=>void;
  onSortColumn?: (column: number, direction: "ascending" | "descending") => void;
  /** 拖动行头边线调整行高（单位：磅 pt）。 */
  onResizeRowHeight?: (row: number, heightPt: number) => void;
  /** 列宽映射（px，缺省为 100px）。 */
  columnWidths?: ReadonlyMap<number, number>;
  onUnhideColumns?: (first:number,last:number) => void;
  onResizeColumnWidth?: (column: number, widthPx: number) => void;
  onAutoFitColumnWidth?: (column: number) => void;
  /** 视图开关。 */
  spotlight?: boolean;
  onRevealFloating?: () => void;
  showFloatingImages?: boolean;
  showGridlines?: boolean;
  showZeroValues?: boolean;
  showFormulas?: boolean;
  zoom?: number;
  /** 圈释无效数据视图开关。 */
  circleInvalidData?: boolean;
  /** 全部工作表，供下拉选项引用区域回退解析。 */
  workbookSheets?: readonly SheetModel[];
  /** 大纲分组折叠/展开回调。 */
  onToggleOutlineGroup?: (axis: OutlineAxis, start: number, end: number, collapsed: boolean) => void;
  onSetOutlineLevel?: (axis: OutlineAxis, maxExpandedLevel: number) => void;
  /** 来自功能区（如“按条件筛选当前列…”）的筛选弹窗打开请求。 */
  openFilterRequest?: { column: number; initialTab?: ColumnFilterTab; nonce: number } | null;
  onOpenFilterRequestHandled?: () => void;
}

interface ColMetrics {
  left: (col: number) => number;
  width: (col: number) => number;
  colAt: (x: number) => number;
  totalWidth: number;
}

function buildColMetrics(
  total: number,
  widths: ReadonlyMap<number, number> | undefined,
  draggingCol: { column: number; width: number } | null,
  scale: number,
  hiddenColumns?: ReadonlySet<number>,
): ColMetrics {
  const defaultW = Math.round(COL_WIDTH * scale);
  const custom = new Map<number, number>();
  if (widths) {
    for (const [col, w] of widths.entries()) {
      if (col >= 0 && col < total && Number.isFinite(w) && w >= 1) {
        custom.set(col, Math.max(1, Math.round(w * scale)));
      }
    }
  }
  if (draggingCol && draggingCol.column >= 0 && draggingCol.column < total) {
    custom.set(draggingCol.column, Math.round(draggingCol.width * scale));
  }
  if (hiddenColumns) {
    for (const col of hiddenColumns) {
      if (col >= 0 && col < total) custom.set(col, 0);
    }
  }
  const cols = [...custom.keys()].sort((a, b) => a - b);
  const extra = [0];
  for (const col of cols) {
    extra.push(extra.at(-1)! + custom.get(col)! - defaultW);
  }
  const left = (col: number) => {
    let low = 0;
    let high = cols.length;
    while (low < high) {
      const mid = (low + high) >>> 1;
      if (cols[mid]! < col) low = mid + 1;
      else high = mid;
    }
    return col * defaultW + extra[low]!;
  };
  const width = (col: number) => custom.get(col) ?? defaultW;
  const colAt = (x: number) => {
    let low = 0;
    let high = total;
    while (low < high) {
      const mid = Math.ceil((low + high) / 2);
      if (left(mid) <= x) low = mid;
      else high = mid - 1;
    }
    return Math.min(total - 1, Math.max(0, low));
  };
  return { left, width, colAt, totalWidth: left(total) };
}

function computeFillDestination(source: GridRange, target: CellCoordinate): GridRange {
  const rowDeltaDown = target.row - source.endRow;
  const rowDeltaUp = source.startRow - target.row;
  const colDeltaRight = target.column - source.endColumn;
  const colDeltaLeft = source.startColumn - target.column;
  const vDelta = Math.max(rowDeltaDown, rowDeltaUp, 0);
  const hDelta = Math.max(colDeltaRight, colDeltaLeft, 0);
  if (vDelta === 0 && hDelta === 0) return source;
  if (vDelta >= hDelta) {
    return {
      startRow: Math.min(source.startRow, target.row),
      endRow: Math.max(source.endRow, target.row),
      startColumn: source.startColumn,
      endColumn: source.endColumn,
    };
  }
  return {
    startRow: source.startRow,
    endRow: source.endRow,
    startColumn: Math.min(source.startColumn, target.column),
    endColumn: Math.max(source.endColumn, target.column),
  };
}

export function SpreadsheetGrid({
  id,
  sheetId,
  sheet,
  canDownloadMedia,
  submitMedia,
  fullSheetCells,
  renderBounds, appendRows, appendColumn, appending,
  revision,
  selection,
  extraRanges = [], peers = [], search, traceArrows, onTraceArrow, dateSystem,
  editing,
  canEdit, canType = canEdit, accessAt, privateColumns, wholeRowPrivacy, maskVersion,
  onSelect,
  onSelectRow,
  onSelectColumn,
  onSelectAll,
  onActivate,
  onEditCommit,
  onEditCancel,
  onEditChange,
  pointing, gridEditor, activeSuggestion,
  onProjectionCells,
  onValuesUpdate,
  projectWindow,
  chartTools,
  editingInitial, typedToEdit,
  onCellContextMenu,
  onRowContextMenu,
  onColumnContextMenu,
  onUnhideRows,
  revealCell: requestedCell,
  linkSheets,
  onPivotFilter,
  onFollowLink,
  reviewMarkers,
  onReview,
  onSelectionEnd,
  onFillRange,
  onQuickFill,
  onToggleCheckbox,
  resolveOptions,
  onPickValidationOption,
  filterView, onApplyColumnFilter,
  onSortColumn, onPersonalSort,
  onResizeRowHeight,
  columnWidths,
  onUnhideColumns, onResizeColumnWidth,
  onAutoFitColumnWidth,
  spotlight = false,
  onRevealFloating,
  showFloatingImages = true,
  showGridlines = true,
  showZeroValues = true,
  showFormulas = false,
  zoom = 100,
  circleInvalidData = false,
  workbookSheets,
  onToggleOutlineGroup,
  onSetOutlineLevel,
  openFilterRequest,
  onOpenFilterRequestHandled,
}: SpreadsheetGridProps) {
  const viewportRef = useRef<HTMLDivElement>(null);
  const [scroll, setScroll] = useState({ top: 0, left: 0 });
  const [viewportSize, setViewportSize] = useState({ width: 800, height: 600 });
  const [cells, setCells] = useState<ReadonlyMap<string, SpreadsheetGridCell>>(new Map());
  const [values, setValues] = useState<ReadonlyMap<string, SpreadsheetCalculatedValue>>(new Map());
  const [validationWarnings, setValidationWarnings] = useState<ReadonlyMap<string,string>>(new Map());
  const [visuals, setVisuals] = useState<ReadonlyMap<string, CellVisual>>(new Map());
  const [colorOverrides, setColorOverrides] = useState<ReadonlyMap<string, Paint>>(new Map());
  const [conditionalHits, setConditionalHits] = useState<ReadonlyMap<string, string[]>>(new Map());
  const [filteredRows, setFilteredRows] = useState<ReadonlySet<number>>(new Set());
  const [dragging, setDragging] = useState(false);

  // Fill handle drag state
  const [fillPreview, setFillPreview] = useState<GridRange | null>(null);
  const fillDragging = !!fillPreview;
  const fillDrag = useRef<{ source: GridRange; preview: GridRange; pointer: number; copy: boolean;
    revision: number; sheetId: string; frame?: number } | null>(null);

  // Live column/row resize preview state
  const [draggingCol, setDraggingCol] = useState<{ column: number; width: number } | null>(null);
  const colDragStartRef = useRef<{ column: number; startX: number; startWidth: number } | null>(null);
  const [draggingRow, setDraggingRow] = useState<{ row: number; heightPx: number } | null>(null);
  const rowDragStartRef = useRef<{ row: number; startY: number; startHeight: number } | null>(null);

  // In-cell data validation dropdown popover
  const [openValidation, setOpenValidation] = useState<(ValidationTarget & {
    revision:number; sheetId:string; bookId:string; privateList?:string;
  }) | null>(null);
  // Unrelated submissions advance the book revision during private collection.
  // Only static choices on an unchanged, editable literal may span revisions.
  const privateListState = useCallback((row:number,column:number) => {
    if (!wholeRowPrivacy || !fullSheetCells) return;
    const rules=rulesAt(sheet.metadata.dataValidations,row,column);
    if (!rules.length || rules.some(rule=>rule.kind.type!=="list")) return;
    const cell=fullSheetCells.find(c=>c.row===row && c.column===column);
    if (!cell?.formula) return JSON.stringify([rules,cell]);
  },[wholeRowPrivacy,fullSheetCells,sheet.metadata.dataValidations]);
  const sameList=useMemo(()=>openValidation?.privateList!==undefined &&
    openValidation.privateList===privateListState(openValidation.row,openValidation.column),
    [openValidation,privateListState]);
  const pickerCurrent=openValidation && openValidation.bookId===id && openValidation.sheetId===sheetId &&
    (openValidation.privateList!==undefined ? sameList : openValidation.revision===revision) &&
    canEdit && !!onPickValidationOption && (!accessAt || accessAt(openValidation.row,openValidation.column)==="edit");
  useEffect(()=>{
    if (openValidation && !pickerCurrent) setOpenValidation(null);
  },[openValidation,pickerCurrent]);

  // Per-column AutoFilter popover
  const [openFilter, setOpenFilter] = useState<{ column: number; x: number; y: number; initialTab?: ColumnFilterTab } | null>(null);
  const lastFilterRequestNonce = useRef(0);



  // An optimistic edit and a different committed snapshot can share a revision.
  // The session binds each projection provider to one immutable snapshot.
  const scope = useMemo(() => ({ id, sheetId, revision, projectWindow }), [id, sheetId, revision, projectWindow]);
  const pendingWindow = useRef<{ scope: typeof scope; windowKey: string; order:PersonalOrder; excluded:FilteredRows } | null>(null);
  const projectionScope = useRef(scope);
  const displayedScope = useRef<typeof scope | null>(null);
  projectionScope.current = scope;

  useEffect(() => {
    setCells(new Map());
    setValues(new Map());
    setValidationWarnings(new Map());
    setConditionalHits(new Map());
    setVisuals(new Map());
    setColorOverrides(new Map());
    setFilteredRows(new Set());
    setOpenFilter(null);
  }, [id, sheetId, revision]);

  useEffect(() => {
    setScroll({ top: 0, left: 0 });
    const viewport = viewportRef.current;
    if (viewport) {
      viewport.scrollTop = 0;
      viewport.scrollLeft = 0;
    }
  }, [id, sheetId]);

  useEffect(() => {
    onValuesUpdate?.(values);
  }, [onValuesUpdate, values]);

  const scale = Math.max(0.5, Math.min(2, zoom / 100));
  const revealCell = pointing?.reveal ?? requestedCell;
  const totalRows = Math.max(renderBounds?.rows ?? DEFAULT_ROWS, (revealCell?.row ?? 0) + 1, sheet.metadata.rowCount ?? DEFAULT_ROWS);
  const totalColumns = Math.max(renderBounds?.columns ?? DEFAULT_COLUMNS, (revealCell?.column ?? 0) + 1, sheet.metadata.columnCount ?? DEFAULT_COLUMNS);
  const [addCount, setAddCount] = useState("10");
  const canGrowDown = appendRows && totalRows < MAX_ROWS;
  const canGrowRight = appendColumn && totalColumns < MAX_COLUMNS;
  const merged = sheet.metadata.mergedRanges;

  const order=filterView?.order ?? naturalOrder;
  const baseExcluded = filterView?.rows ?? noFilteredRows;
  const rowOutline = useMemo(
    () => computeOutlineLayout(sheet.metadata.rowGroups, totalRows),
    [sheet.metadata.rowGroups, totalRows],
  );
  const colOutline = useMemo(
    () => computeOutlineLayout(sheet.metadata.columnGroups, totalColumns),
    [sheet.metadata.columnGroups, totalColumns],
  );
  const hasRowOutline = rowOutline.items.length > 0;
  const hasColOutline = colOutline.items.length > 0;
  const hasAnyOutline = hasRowOutline || hasColOutline;
  const rowGutterWidth = hasRowOutline
    ? Math.max(rowOutline.maxDepth * OUTLINE_LANE_SIZE + 10, rowOutline.levelButtons.length * 17 + 6)
    : 0;
  const colGutterHeight = hasColOutline
    ? Math.max(colOutline.maxDepth * OUTLINE_LANE_SIZE + 10, colOutline.levelButtons.length * 17 + 6)
    : 0;
  const headerLeft = rowGutterWidth + ROW_HEADER_WIDTH;
  const headerTop = colGutterHeight + COL_HEADER_HEIGHT;
  const collapsedRowRuns = rowOutline.hiddenRuns;
  const collapsedRowSet = rowOutline.hiddenIndices;
  // Another editor can hide this column during IME composition. Keep only
  // the current input visible until it commits or is cancelled.
  const manualBands = useMemo(() => hiddenRuns(sheet.metadata.columnLayout?.filter(c =>
    c.column !== editing?.column && !colOutline.hiddenIndices.has(c.column))),
    [sheet.metadata.columnLayout,editing?.column,colOutline.hiddenIndices]);
  const collapsedColSet = useMemo(() => {
    const all = new Set(colOutline.hiddenIndices);
    for (const band of manualBands) for (let c=band.start;c<=band.end;c++) all.add(c);
    if (editing) all.delete(editing.column);
    return all;
  },[colOutline.hiddenIndices,manualBands,editing]);
  const excluded = useMemo(
    () => (!order.changed && collapsedRowRuns.length ? combineFilteredRows(baseExcluded, collapsedRowRuns) : baseExcluded),
    [baseExcluded, collapsedRowRuns, order.changed],
  );
  const baseRowMetrics = useMemo(
    () => spreadsheetRowMetrics(totalRows, sheet.cells, sheet.metadata.rowLayout, baseExcluded, order, collapsedRowRuns),
    [totalRows, sheet.cells, sheet.metadata.rowLayout, baseExcluded, order, collapsedRowRuns],
  );

  const rowMetrics = useMemo(() => {
    if (scale === 1 && !draggingRow) return baseRowMetrics;
    const height = (row: number) => {
      if (draggingRow && draggingRow.row === row) return Math.round(draggingRow.heightPx * scale);
      return Math.round(baseRowMetrics.height(row) * scale);
    };
    const top = (row: number) => {
      let y = Math.round(baseRowMetrics.top(row) * scale);
      if (draggingRow && row > draggingRow.row) {
        y += Math.round((draggingRow.heightPx - baseRowMetrics.height(draggingRow.row)) * scale);
      }
      return y;
    };
    const rowAt = (pos: number) => baseRowMetrics.rowAt(Math.max(0, pos / scale));
    return { top, rowAt, height };
  }, [baseRowMetrics, draggingRow, scale]);

  const colMetrics = useMemo(
    () => buildColMetrics(totalColumns, columnWidths, draggingCol, scale, collapsedColSet.size ? collapsedColSet : undefined),
    [totalColumns, columnWidths, draggingCol, scale, collapsedColSet],
  );

  const media = useGridMedia(id, sheetId, sheet.metadata.media ?? [], sheet.metadata.mergedRanges ?? [],
    { rows: rowMetrics, cols: colMetrics }, submitMedia, onRevealFloating, onCellContextMenu, canDownloadMedia);
  const chartExtent = useMemo(() => {
    let width = 0, height = 0;
    sheet.metadata.charts?.forEach((chart, i) => {
      const frame = chartFrame(chart.frame, i);
      width = Math.max(width, (frame.x + frame.width) * scale + 12);
      height = Math.max(height, (frame.y + frame.height) * scale + 12);
    });
    return { width, height };
  }, [sheet.metadata.charts, scale]);

  const bounds = useMemo(() => ({ rows: totalRows, columns: totalColumns }), [totalColumns, totalRows]);
  const range = useMemo(() => selectionRange(selection, bounds, merged), [bounds, selection, merged]);
  const active = useMemo(() => {
    const point = activeCell(selection);
    return point ? mergedAnchor(point, merged) : null;
  }, [selection, merged]);

  // Freeze pane dimensions
  const freezeRows = Math.max(0, Math.min(sheet.metadata.freeze?.rows ?? 0, 30, totalRows));
  const freezeCols = Math.max(0, Math.min(sheet.metadata.freeze?.columns ?? 0, 20, totalColumns));
  const frozenHeight = freezeRows > 0 ? rowMetrics.top(freezeRows) : 0;
  const frozenWidth = freezeCols > 0 ? colMetrics.left(freezeCols) : 0;

  useEffect(() => {
    const viewport = viewportRef.current;
    if (!viewport || !revealCell) return;
    const slot=order.slot(revealCell.row);
    const top = rowMetrics.top(slot);
    const left = colMetrics.left(revealCell.column);
    const height = viewport.clientHeight - headerTop;
    const width = viewport.clientWidth - headerLeft;
    if (revealCell.row >= freezeRows) {
      if (top < viewport.scrollTop + frozenHeight) viewport.scrollTop = top - frozenHeight;
      else if (top + rowMetrics.height(slot) > viewport.scrollTop + height) {
        viewport.scrollTop = top + rowMetrics.height(slot) - height;
      }
    }
    if (revealCell.column >= freezeCols) {
      if (left < viewport.scrollLeft + frozenWidth) viewport.scrollLeft = left - frozenWidth;
      else if (left + colMetrics.width(revealCell.column) > viewport.scrollLeft + width) {
        viewport.scrollLeft = left + colMetrics.width(revealCell.column) - width;
      }
    }
  }, [revealCell, order, rowMetrics, colMetrics, freezeRows, frozenHeight, freezeCols, frozenWidth, headerTop, headerLeft]);

  const visibleStartRow = rowMetrics.rowAt(scroll.top);
  const visibleEndRow = Math.min(totalRows, rowMetrics.rowAt(scroll.top + viewportSize.height) + 1 + BUFFER);
  const visibleStartColumn = colMetrics.colAt(scroll.left);
  const visibleEndColumn = Math.min(totalColumns, colMetrics.colAt(scroll.left + viewportSize.width) + 1 + BUFFER);

  useEffect(() => {
    const el = viewportRef.current;
    if (!el) return;
    const resize = () => {
      setViewportSize({ width: Math.max(80, el.clientWidth), height: Math.max(80, el.clientHeight) });
    };
    resize();
    const observer = new ResizeObserver(resize);
    observer.observe(el);
    return () => observer.disconnect();
  }, []);

  const applyProjectionEnvelope = useCallback(
    (envelope: { revision: number; data: SpreadsheetGridProjection }) => {
      if (projectionScope.current !== scope || envelope.revision !== scope.revision) return;
      const next = envelope.data;
      // Swap same-revision snapshots on their first result. Clearing before
      // it arrives would flash empty cells on every save acknowledgement.
      const replace = displayedScope.current !== scope;
      displayedScope.current = scope;
      onProjectionCells?.(next.cells, replace);
      setCells((curr) => {
        const nextMap = new Map(replace ? undefined : curr);
        for (const cell of next.cells) {
          nextMap.set(`${cell.address.row}:${cell.address.column}`, cell);
        }
        return nextMap;
      });
      setValues((curr) => {
        const nextMap = new Map(replace ? undefined : curr);
        for (const [key, value] of Object.entries(next.values)) {
          nextMap.set(key, value);
        }
        return nextMap;
      });
      setValidationWarnings(curr => {
        if (!replace && !Object.keys(next.validationWarnings ?? {}).length) return curr;
        const merged = new Map(replace ? undefined : curr);
        for (const [key,message] of Object.entries(next.validationWarnings ?? {})) merged.set(key,message);
        return merged;
      });
      const changes = visualCells(sheet.metadata.conditionalFormats, next);
      setVisuals(curr => {
        if (replace || !curr.size) return changes;
        if (!changes.size) return curr;
        const merged = new Map(curr);
        for (const [key, value] of changes) merged.set(key, value);
        return merged;
      });
      setColorOverrides(curr => {
        const paints = Object.entries(next.conditionalColors ?? {});
        if (!paints.length && (!replace || !curr.size)) return curr;
        const merged = new Map(replace ? undefined : curr);
        for (const [key, paint] of paints) merged.set(key, paint);
        return merged;
      });
      setConditionalHits((curr) => {
        const nextMap = new Map(replace ? undefined : curr);
        for (const [key, ruleIds] of Object.entries(next.conditionalStyles)) {
          nextMap.set(key, ruleIds);
        }
        return nextMap;
      });
      setFilteredRows(new Set(next.filteredOutRows));
    },
    [scope, onProjectionCells, sheet.metadata.conditionalFormats],
  );

  const loadWindow = useCallback((startRow: number, endRow: number, startColumn: number, endColumn: number) => {
    if (endRow <= startRow || endColumn <= startColumn) return;
    const windowKey = `${startRow}:${endRow}:${startColumn}:${endColumn}`;
    if (pendingWindow.current?.scope === scope && pendingWindow.current.windowKey === windowKey &&
      pendingWindow.current.order===order && pendingWindow.current.excluded===excluded) return;
    const request = { scope, windowKey, order, excluded };
    pendingWindow.current = request;
    const parts = splitProjection({ sheetId, startRow, endRow, startColumn, endColumn }, excluded,order);
    void Promise.all(parts.map(req => projectWindow ? projectWindow(req) : sdk.spreadsheet(id, req)))
      .then(envelopes => envelopes.forEach(applyProjectionEnvelope))
      .catch(() => undefined)
      .finally(() => {
        if (pendingWindow.current === request) pendingWindow.current = null;
      });
  }, [excluded, order, applyProjectionEnvelope, id, projectWindow, scope, sheetId]);

  const currentWindowStartRow = Math.max(0, visibleStartRow - BUFFER);
  const currentWindowStartColumn = Math.max(0, visibleStartColumn - BUFFER);
  const currentWindowEndRow = Math.min(totalRows, visibleEndRow + BUFFER);
  const currentWindowEndColumn = Math.min(totalColumns, visibleEndColumn + BUFFER);

  useEffect(() => {
    const timer = window.setTimeout(() => {
      loadWindow(currentWindowStartRow, currentWindowEndRow, currentWindowStartColumn, currentWindowEndColumn);
    }, 40);
    return () => window.clearTimeout(timer);
  }, [currentWindowEndColumn, currentWindowEndRow, currentWindowStartColumn, currentWindowStartRow, loadWindow, sheetId]);

  // Also ensure frozen panes stay loaded when scrolled far away from row 0 / col 0.
  useEffect(() => {
    if (freezeRows === 0 && freezeCols === 0) return;
    let cancelled = false;
    const requests: SpreadsheetProjectionRequest[] = [];
    if (freezeRows > 0 && currentWindowStartRow > 0) {
      requests.push({ sheetId, startRow: 0, endRow: freezeRows, startColumn: currentWindowStartColumn, endColumn: currentWindowEndColumn });
    }
    if (freezeCols > 0 && currentWindowStartColumn > 0) {
      requests.push({ sheetId, startRow: currentWindowStartRow, endRow: currentWindowEndRow, startColumn: 0, endColumn: freezeCols });
    }
    if (freezeRows > 0 && freezeCols > 0 && (currentWindowStartRow > 0 || currentWindowStartColumn > 0)) {
      requests.push({ sheetId, startRow: 0, endRow: freezeRows, startColumn: 0, endColumn: freezeCols });
    }
    if (requests.length === 0) return;
    void Promise.all(
      requests.flatMap(req => splitProjection(req, excluded,order)).map((req) => (projectWindow ? projectWindow(req) : sdk.spreadsheet(id, req))),
    )
      .then((envelopes) => {
        if (cancelled) return;
        for (const env of envelopes) applyProjectionEnvelope(env);
      })
      .catch(() => undefined);
    return () => { cancelled = true; };
  }, [
    applyProjectionEnvelope, excluded,order,
    currentWindowEndColumn,
    currentWindowEndRow,
    currentWindowStartColumn,
    currentWindowStartRow,
    freezeCols,
    freezeRows,
    id,
    projectWindow,
    sheetId,
  ]);

  const [reviewTarget, setReviewTarget] = useState<ReviewTarget>();
  const closePreview = useCallback(() => setReviewTarget(undefined), []);
  const previews = reviewTarget && reviewTarget.sheetId === sheetId && !editing &&
    accessAt?.(reviewTarget.row, reviewTarget.column) !== "hidden"
    ? reviewMarkers?.get(reviewTarget.row + ":" + reviewTarget.column) : undefined;
  useEffect(() => {
    if (reviewTarget && !previews?.length) closePreview();
  }, [reviewTarget, previews, closePreview]);

  const handleScroll = useCallback(() => {
    setReviewTarget(undefined);
    const el = viewportRef.current;
    if (!el) return;
    setScroll({ top: el.scrollTop, left: el.scrollLeft });
    setOpenValidation(null);
    setOpenFilter(null);
  }, []);

  const renderRows = useMemo(() => {
    const rows: number[] = [];
    for (let row = excluded.skip(Math.max(freezeRows, visibleStartRow)); row < visibleEndRow; row = excluded.skip(row + 1)) {
      if (rowMetrics.height(row) > 0) rows.push(row);
    }
    return rows;
  }, [excluded, freezeRows, visibleEndRow, visibleStartRow, rowMetrics]);

  const frozenRowList = useMemo(() => {
    const rows: number[] = [];
    for (let row = excluded.skip(0); row < freezeRows; row = excluded.skip(row + 1)) {
      if (rowMetrics.height(row) > 0) rows.push(row);
    }
    return rows;
  }, [excluded, freezeRows, rowMetrics]);

  const hints = usePrivacyHints(id, sheetId, revision, maskVersion, renderRows, frozenRowList);

  const renderColumns = useMemo(() => {
    const columns: number[] = [];
    for (let column = Math.max(freezeCols, visibleStartColumn); column < visibleEndColumn; column += 1) {
      if (colMetrics.width(column) > 0) columns.push(column);
    }
    return columns;
  }, [freezeCols, visibleEndColumn, visibleStartColumn, colMetrics]);

  const frozenColList = useMemo(() => {
    const cols: number[] = [];
    for (let col = 0; col < freezeCols; col += 1) {
      if (colMetrics.width(col) > 0) cols.push(col);
    }
    return cols;
  }, [freezeCols, colMetrics]);

  // Partition cells into 4 strictly disjoint panes so every `[data-cell='r:c']` is unique.
  const mainCells = useMemo(() => {
    const sr = Math.max(freezeRows, visibleStartRow);
    const sc = Math.max(freezeCols, visibleStartColumn);
    if (visibleEndRow <= sr || visibleEndColumn <= sc) return [];
    return visibleGridCells(
      { startRow: sr, endRow: visibleEndRow - 1, startColumn: sc, endColumn: visibleEndColumn - 1 },
      merged, row => excluded.skip(row),
    ).filter(({ row, column }) => row >= freezeRows && column >= freezeCols);
  }, [excluded, freezeCols, freezeRows, merged, visibleEndColumn, visibleEndRow, visibleStartColumn, visibleStartRow]);

  const topFrozenCells = useMemo(() => {
    if (freezeRows === 0) return [];
    const sc = Math.max(freezeCols, visibleStartColumn);
    if (visibleEndColumn <= sc) return [];
    return visibleGridCells(
      { startRow: 0, endRow: freezeRows - 1, startColumn: sc, endColumn: visibleEndColumn - 1 },
      merged, row => excluded.skip(row),
    ).filter(({ row, column }) => row < freezeRows && column >= freezeCols);
  }, [excluded, freezeCols, freezeRows, merged, visibleEndColumn, visibleStartColumn]);

  const leftFrozenCells = useMemo(() => {
    if (freezeCols === 0) return [];
    const sr = Math.max(freezeRows, visibleStartRow);
    if (visibleEndRow <= sr) return [];
    return visibleGridCells(
      { startRow: sr, endRow: visibleEndRow - 1, startColumn: 0, endColumn: freezeCols - 1 },
      merged, row => excluded.skip(row),
    ).filter(({ row, column }) => row >= freezeRows && column < freezeCols);
  }, [excluded, freezeCols, freezeRows, merged, visibleEndRow, visibleStartRow]);

  const cornerFrozenCells = useMemo(() => {
    if (freezeRows === 0 || freezeCols === 0) return [];
    return visibleGridCells(
      { startRow: 0, endRow: freezeRows - 1, startColumn: 0, endColumn: freezeCols - 1 },
      merged, row => excluded.skip(row),
    ).filter(({ row, column }) => row < freezeRows && column < freezeCols);
  }, [excluded, freezeCols, freezeRows, merged]);

  // Keep the focused input mounted while the user scrolls to a distant reference.
  function withEditor(cells: readonly CellCoordinate[], top: boolean, left: boolean) {
    if (!editing || (editing.row < freezeRows) !== top || (editing.column < freezeCols) !== left ||
        cells.some(c => c.row === order.slot(editing.row) && c.column === editing.column)) return cells;
    return [...cells, {...editing,row:order.slot(editing.row)}];
  }

  const mergeAnchors = useMemo(() => new Map(merged.map((entry) => [`${entry.startRow}:${entry.startColumn}`, entry])), [merged]);

  const offscreenAnchors = mainCells
    .filter(({ row, column }) => row < currentWindowStartRow || column < currentWindowStartColumn)
    .map(({ row, column }) => `${row}:${column}`)
    .join(",");

  useEffect(() => {
    if (!offscreenAnchors) return;
    let cancelled = false;
    void Promise.all(
      offscreenAnchors.split(",").map(async (key) => {
        const [row, column] = key.split(":").map(Number);
        const request = { sheetId, startRow: row, endRow: row + 1, startColumn: column, endColumn: column + 1 };
        const envelope = await (projectWindow ? projectWindow(request) : sdk.spreadsheet(id, request));
        if (!cancelled) applyProjectionEnvelope(envelope);
      }),
    ).catch(() => undefined);
    return () => { cancelled = true; };
  }, [applyProjectionEnvelope, id, offscreenAnchors, projectWindow, sheetId]);

  const closeValidation = useCallback(() => {
    setOpenValidation(null);
    requestAnimationFrame(()=>viewportRef.current?.focus({preventScroll:true}));
  }, []);

  const pivotFilters = useMemo(() => {
    const triggers = new Map<string, boolean>();
    for (const { fields, output } of sheet.metadata.pivots ?? []) {
      if (fields.filterField != null) triggers.set(output.startRow + ":" + output.startColumn, fields.filterValue != null);
    }
    return triggers;
  }, [sheet.metadata.pivots]);
  const autoFilter = filterView?.spec ?? sheet.metadata.autoFilter ?? null;
  const filteredColumnSet = useMemo(
    () => new Set((autoFilter?.columns ?? []).map((c) => c.column)),
    [autoFilter],
  );

  const cellStyle = useMemo(() => gridCellStyles(sheet.metadata.conditionalFormats, cells, values, conditionalHits, scale, colorOverrides, showFormulas),
    [sheet.metadata.conditionalFormats, cells, values, conditionalHits, scale, colorOverrides, showFormulas]);

  const pointerDown = useCallback((event: ReactPointerEvent, row: number, column: number) => {
    // Moving the selection is local. A pending save must not leave the
    // following toolbar command targeting the previous range.
    if (event.button !== 0) return;
    event.preventDefault();
    setOpenValidation(null);
    setOpenFilter(null);
    const extend = event.shiftKey;
    onSelect(row, column, extend, !extend && (event.ctrlKey || event.metaKey));
    setDragging(true);
    event.currentTarget.setPointerCapture?.(event.pointerId);
    viewportRef.current?.focus();
  }, [onSelect]);

  const pointerMove = useCallback((event: ReactPointerEvent) => {
    const drag = fillDrag.current;
    const viewport = viewportRef.current;
    if (drag && viewport && drag.pointer === event.pointerId) {
      const { clientX, clientY, currentTarget } = event;
      if (drag.frame != null) cancelAnimationFrame(drag.frame);
      const tick = () => {
        if (fillDrag.current !== drag || !viewport.isConnected) return;
        const rect = viewport.getBoundingClientRect();
        const right = rect.left + viewport.clientWidth, bottom = rect.top + viewport.clientHeight;
        const x = Math.max(rect.left + 1, Math.min(clientX, right - 2));
        const y = Math.max(rect.top + 1, Math.min(clientY, bottom - 2));
        const node = document.elementFromPoint(x, y);
        const anchor = node?.closest<HTMLElement>("[data-cell]")?.dataset.cell;
        if (anchor && currentTarget.contains(node)) {
          drag.preview = computeFillDestination(drag.source, parseCellAnchor(anchor));
          setFillPreview(drag.preview);
        } else if (node?.closest(".ss-grid__fill-handle")) {
          drag.preview = drag.source;
          setFillPreview(drag.source);
        }
        const dx = clientX < rect.left + 8 ? -1 : clientX > right - 8 ? 1 : 0;
        const dy = clientY < rect.top + 8 ? -1 : clientY > bottom - 8 ? 1 : 0;
        if (!dx && !dy) return;
        const { scrollLeft, scrollTop } = viewport;
        viewport.scrollBy(16 * dx, 10 * dy);
        if (scrollTop !== viewport.scrollTop || scrollLeft !== viewport.scrollLeft)
          drag.frame = requestAnimationFrame(tick);
      };
      tick();
      return;
    }
    if (!dragging) return;
    const target = document.elementFromPoint(event.clientX, event.clientY) as HTMLElement | null;
    const anchor = target?.closest<HTMLElement>("[data-cell]")?.dataset.cell;
    if (anchor) {
      const { row, column } = parseCellAnchor(anchor);
      if (selection) onSelect(row, column, true);
    }
  }, [dragging, onSelect, selection]);

  const cancelFill = useCallback(() => {
    const drag = fillDrag.current;
    if (!drag) return;
    if (drag.frame != null) cancelAnimationFrame(drag.frame);
    fillDrag.current = null;
    setFillPreview(null);
  }, []);
  useEffect(() => {
    if (!fillDragging) return;
    const cancel = (e: KeyboardEvent) => { if (e.key === "Escape") cancelFill(); };
    window.addEventListener("keydown", cancel);
    window.addEventListener("blur", cancelFill);
    return () => {
      window.removeEventListener("keydown", cancel);
      window.removeEventListener("blur", cancelFill);
      cancelFill();
    };
  }, [fillDragging, cancelFill, sheetId, revision]);

  const pointerUp = useCallback((event: ReactPointerEvent) => {
    const drag = fillDrag.current;
    if (drag && drag.pointer === event.pointerId) {
      cancelFill();
      if (drag.sheetId === sheetId && drag.revision === revision && drag.source !== drag.preview)
        onFillRange?.(drag.source, drag.preview, drag.copy || event.ctrlKey || event.metaKey);
      return;
    }
    if (dragging && range) onSelectionEnd?.(range);
    setDragging(false);
  }, [dragging, range, onSelectionEnd, cancelFill, sheetId, revision, onFillRange]);

  const startFillDrag = useCallback((event: ReactPointerEvent) => {
    if (!canEdit || !range || !onFillRange || event.button !== 0) return;
    event.preventDefault();
    event.stopPropagation();
    fillDrag.current = { source: range, preview: range, pointer: event.pointerId,
      copy: event.ctrlKey || event.metaKey, sheetId, revision };
    setFillPreview(range);
    event.currentTarget.setPointerCapture?.(event.pointerId);
  }, [canEdit, onFillRange, range, sheetId, revision]);

  // Column resize pointer handlers
  const startColResize = useCallback((event: ReactPointerEvent, column: number) => {
    event.preventDefault();
    event.stopPropagation();
    const baseW = columnWidths?.get(column) ?? COL_WIDTH;
    colDragStartRef.current = { column, startX: event.clientX, startWidth: baseW };
    setDraggingCol({ column, width: baseW });
    event.currentTarget.setPointerCapture?.(event.pointerId);
  }, [columnWidths]);

  const moveColResize = useCallback((event: ReactPointerEvent) => {
    const start = colDragStartRef.current;
    if (!start) return;
    const delta = (event.clientX - start.startX) / scale;
    const nextWidth = Math.max(24, Math.min(1785, Math.round(start.startWidth + delta)));
    setDraggingCol({ column: start.column, width: nextWidth });
  }, [scale]);

  const endColResize = useCallback(() => {
    const start = colDragStartRef.current;
    if (!start) return;
    const finalWidth = draggingCol?.width ?? start.startWidth;
    colDragStartRef.current = null;
    setDraggingCol(null);
    if (finalWidth !== start.startWidth) {
      onResizeColumnWidth?.(start.column, finalWidth);
    }
  }, [draggingCol, onResizeColumnWidth]);

  // Row resize pointer handlers
  const startRowResize = useCallback((event: ReactPointerEvent, row: number) => {
    event.preventDefault();
    event.stopPropagation();
    const baseH = baseRowMetrics.height(order.slot(row));
    rowDragStartRef.current = { row, startY: event.clientY, startHeight: baseH };
    setDraggingRow({ row, heightPx: baseH });
    event.currentTarget.setPointerCapture?.(event.pointerId);
  }, [baseRowMetrics]);

  const moveRowResize = useCallback((event: ReactPointerEvent) => {
    const start = rowDragStartRef.current;
    if (!start) return;
    const delta = (event.clientY - start.startY) / scale;
    const nextH = Math.max(18, Math.min(360, Math.round(start.startHeight + delta)));
    setDraggingRow({ row: start.row, heightPx: nextH });
  }, [scale]);

  const endRowResize = useCallback(() => {
    const start = rowDragStartRef.current;
    if (!start) return;
    const finalPx = draggingRow?.heightPx ?? start.startHeight;
    rowDragStartRef.current = null;
    setDraggingRow(null);
    if (finalPx !== start.startHeight) {
      const heightPt = Math.max(12, Math.round(finalPx * 0.75));
      onResizeRowHeight?.(start.row, heightPt);
    }
  }, [draggingRow, onResizeRowHeight]);

  const openColumnFilterPopover = useCallback((column: number, rect: DOMRect, initialTab?: ColumnFilterTab) => {
    setOpenValidation(null);
    setOpenFilter({
      column,
      x: Math.max(8, Math.min(rect.left, window.innerWidth - 280)),
      y: Math.max(8, Math.min(rect.bottom + 2, window.innerHeight - 410)),
      initialTab,
    });
  }, []);

  useEffect(() => {
    if (!openFilterRequest || openFilterRequest.nonce === lastFilterRequestNonce.current || !autoFilter) return;
    if (openFilterRequest.column < autoFilter.range.startColumn || openFilterRequest.column > autoFilter.range.endColumn) return;
    lastFilterRequestNonce.current = openFilterRequest.nonce;
    const gridRoot = viewportRef.current?.closest(".ss-grid");
    const anchorEl = gridRoot?.querySelector<HTMLElement>(`[data-cell="${autoFilter.range.startRow}:${openFilterRequest.column}"]`)
      ?? gridRoot?.querySelector<HTMLElement>(`[data-col="${openFilterRequest.column}"]`)
      ?? viewportRef.current;
    if (anchorEl) {
      openColumnFilterPopover(openFilterRequest.column, anchorEl.getBoundingClientRect(), openFilterRequest.initialTab);
    }
    onOpenFilterRequestHandled?.();
  }, [openFilterRequest, autoFilter, openColumnFilterPopover, onOpenFilterRequestHandled]);

  // Paint authorized literals immediately, even while the WASM worker is
  // starting. Never use a persisted formula cache or a previous sheet here.
  const literalAt = useMemo(() => {
    const source = fullSheetCells ?? [];
    const ordered = source.every((c,i) => !i || source[i-1].row < c.row ||
      (source[i-1].row === c.row && source[i-1].column < c.column));
    const index = ordered ? undefined : new Map(source.map(c=>[c.row * MAX_COLUMNS + c.column, c]));
    return (row: number, column: number): SpreadsheetGridCell | undefined => {
      let low = 0, high = source.length;
      while (ordered && low < high) {
        const mid = Math.floor((low + high) / 2), c = source[mid];
        if (c.row < row || (c.row === row && c.column < column)) low = mid + 1;
        else high = mid;
      }
      const c = ordered ? source[low] : index?.get(row * MAX_COLUMNS + column);
      if (!c || c.row !== row || c.column !== column || c.formula != null) return;
      return { address: { sheetId, row, column }, value:c.value, style:c.style, attrs:c.attrs };
    };
  }, [fullSheetCells, sheetId]);

  // Only grow over empty cells in the same pane. Stop before occupied or
  // protected cells and keep the editor inside the visible grid.
  const editWidth = (row:number, column:number, endColumn:number, width:number) => {
    const left = colMetrics.left(column);
    const right = column < freezeCols ? frozenWidth : scroll.left + viewportSize.width;
    const limit = Math.min(right,left+640,colMetrics.left(totalColumns));
    for (let c=endColumn+1;c<totalColumns && colMetrics.left(c)<limit;c++) {
      const key = row+":"+c;
      if (!colMetrics.width(c) || (accessAt && accessAt(row,c) !== "edit"))
        return Math.max(width-1,colMetrics.left(c)-left-1);
      const cell = cells.get(key) ?? literalAt(row,c);
      const computed = values.get(key);
      if (cell?.formula || cell?.value != null || cell?.spillAnchor || (cell && Object.keys(cell.attrs).length) ||
          (computed && computed.type !== "blank") ||
          merged.some(m=>row>=m.startRow && row<=m.endRow && c>=m.startColumn && c<=m.endColumn) ||
          (autoFilter && row===autoFilter.range.startRow && c>=autoFilter.range.startColumn && c<=autoFilter.range.endColumn))
        return Math.max(width-1,colMetrics.left(c)-left-1);
    }
    return Math.max(width-1,limit-left-1);
  };

  const displayRange = range && (selection?.kind==="column" || selection?.kind==="all" ? range : order.displayRange(range));
  const renderCellNode = (slot: number, column: number) => {
    const row=order.source(slot);
    if ((!filterView && filteredRows.has(row)) || (rowMetrics.height(slot) === 0 && !mergeAnchors.has(`${row}:${column}`))) return null;
    const key = `${row}:${column}`;
    const access = accessAt?.(row, column);
    const suffix = access === "hidden" ? hints?.get(key) : undefined;
    const cell = access === "hidden" ? undefined : cells.get(key) ?? literalAt(row,column);
    const computed = access === "hidden" ? undefined : values.get(key);
    const rawContent = cellContent(cell, computed);
    const isCheckbox = cell?.attrs?.widget === "checkbox";

    let content: string;
    if (showFormulas && cell?.formula) {
      content = cell.formula;
    } else if (!showZeroValues && rawContent === 0) {
      content = "";
    } else {
      content = formatDisplayValue(rawContent, cell?.style?.numberFormat,dateSystem);
    }

    const inSelection = (displayRange && inRange(slot, column, displayRange)) || extraRanges.some(area => inRange(slot,column,order.displayRange(area)));
    const referenced = pointing?.highlight && inRange(row, column, pointing.highlight);
    const isActive = active?.row === row && active?.column === column;
    const isSpotlight = spotlight && Boolean(active) && !isActive && (row === active!.row || column === active!.column);
    const merge = mergeAnchors.get(key);
    if (!merge && colMetrics.width(column) === 0) return null;
    const isEditing = access !== "hidden" && editing?.row === row && editing?.column === column;
    const editable = canEdit && (!access || access === "edit");
    const tip = access !== "hidden" && !isEditing ? cell?.attrs.linkTooltip : undefined;
    const link = access !== "hidden" && !isEditing && typeof cell?.attrs.hyperlink === "string" && webLink(cell.attrs.hyperlink);
    const internal = access !== "hidden" && !editing && onFollowLink ? cell?.attrs.internalLink : undefined;
    const inlineMedia = access !== "hidden" && !isEditing && media.button(key, Boolean(content) || isCheckbox);
    const marker = access !== "hidden" && !isEditing && reviewMarkers?.get(key);

    const width = merge
      ? colMetrics.left(merge.endColumn + 1) - colMetrics.left(merge.startColumn)
      : colMetrics.width(column);
    const height = rowMetrics.top(merge ? merge.endRow + 1 : slot + 1) - rowMetrics.top(slot);
    if (width <= 0 || height <= 0) return null;

    const rules = access !== "hidden" && !isEditing && !isCheckbox ? rulesAt(sheet.metadata.dataValidations,row,column) : [];
    const rawWarning = access !== "hidden" && !isEditing && displayedScope.current === scope
      ? validationWarnings.get(key) : undefined;
    // When a parent changes, preserve the existing child and flag it for review.
    const warning = rawWarning && rules.some(r => r.warningOnly || linkedRule(r)) ? rawWarning : undefined;
    const invalidCircle = Boolean(circleInvalidData && rawWarning);
    const picker = editable && !editing && !pointing?.highlight && !isCheckbox && onPickValidationOption
      ? pickerFor(rules,dateFormat(cell?.style?.numberFormat),dateSystem) : undefined;
    const dropdownPills = !isEditing && !isCheckbox && !suffix && !showFormulas && !link && !internal && content && rules.length
      ? resolveCellDropdownPills(rules, content)
      : null;
    const showFilterTrigger =
      access !== "hidden" && !isEditing &&
      Boolean(autoFilter && onApplyColumnFilter && fullSheetCells && projectWindow) &&
      row === autoFilter!.range.startRow &&
      column >= autoFilter!.range.startColumn &&
      column <= autoFilter!.range.endColumn;

    const pivotFilter = onPivotFilter && access !== "hidden" && !editing ? pivotFilters.get(key) : undefined;
    const controlsWidth = (picker ? picker.type==="date" ? 16 : 20 : 0) + (showFilterTrigger ? 20 : 0);
    const visual = access === "hidden" || suffix || isEditing || (showFormulas && cell?.formula) ? undefined : visuals.get(key);
    const linkRight = 3 + controlsWidth + (marker ? 12 : 0);
    return (
      <div
        key={key}
        data-cell={key}
        data-invalid-circle={invalidCircle ? "true" : undefined}
        aria-invalid={warning || invalidCircle ? true : undefined}
        aria-description={warning ?? (invalidCircle ? rawWarning : undefined)}
        data-search={access !== "hidden" && search?.sheetId===sheetId &&
          (search.keys.has(key) || search.areas?.some(a=>inRange(row,column,a)))
          ? (search.current===key ? "current" : "match") : undefined}
        data-access={access}
        data-masked={suffix ? "tail" : undefined}
        className={`ss-grid__cell${isEditing ? " is-editing" : ""}${referenced ? " is-referenced" : ""}${inSelection ? " is-selected" : ""}${isActive ? " is-active" : ""}${isSpotlight ? " is-spotlight" : ""}${isCheckbox ? " is-checkbox-cell" : ""}${invalidCircle ? " ss-grid__cell--invalid-circle" : ""}`}
        style={{
          left: colMetrics.left(column),
          top: rowMetrics.top(slot),
          width,
          height,
          ...(access === "hidden" ? {} : cellStyle(row, column, cell)),
          ...visualStyle(visual, scale),
        }}
        title={suffix ? "已脱敏 · 仅显示末四位，原值不可查看或修改" : access === "hidden" ? "无权查看此单元格" :
          (content ? `${cellRef(row, column)}  ${content}` : cellRef(row, column)) + (warning ? "\n数据验证提醒　"+warning : invalidCircle && rawWarning ? "\n无效数据　"+rawWarning : "") + (rules.length ? "\n"+rules.map(r=>validationHint(r,dateSystem)).join("，") : "")}
        onPointerDown={(event) => pointerDown(event, row, column)}
        onClick={marker && marker.length ? event => {
          if (event.detail > 1 || event.shiftKey || event.metaKey || event.ctrlKey ||
              (event.target as Element).closest("a,button,input,label,select,textarea")) return;
          if (!selection || selection.kind !== "cells" || selection.focus.row !== row || selection.focus.column !== column) return;
          setReviewTarget({ sheetId, row, column, cell: event.currentTarget, keyboard: false });
        } : undefined}
        onDoubleClick={event => {
          // SVG is transparent to pointer events so pointing, selection and
          // dragging stay native. Test only the stroke on a real double click.
          // A line may cross a value or an editable formula. Keep the
          // whole populated cell available for normal double-click editing.
          if (traceArrows?.length && onTraceArrow && !isCheckbox && !cell?.formula &&
              cell?.value==null && !cell?.spillAnchor && access!=="hidden") {
            const svg=event.currentTarget.closest(".ss-grid")?.querySelector<SVGSVGElement>(".ss-trace-lines");
            const matrix=svg?.getScreenCTM();
            if (svg && matrix) {
              const point=new DOMPoint(event.clientX,event.clientY).matrixTransform(matrix.inverse());
              for (const path of svg.querySelectorAll<SVGPathElement>("[data-trace-index]")) {
                if (path.isPointInStroke(point)) {
                  onTraceArrow(traceArrows[Number(path.dataset.traceIndex)]);
                  return;
                }
              }
            }
          }
          if (!isCheckbox) onActivate(row, column);
        }}
        onContextMenu={
          onCellContextMenu
            ? (event) => {
                event.preventDefault();
                onCellContextMenu(row, column, { x: event.clientX, y: event.clientY });
              }
            : undefined
        }
      >
        {warning && <span className="ss-grid__validation-warning" aria-label={"数据验证提醒　"+warning} role="img"/>}
        {invalidCircle && <span className="ss-grid__invalid-ring" aria-hidden="true" />}
        {inlineMedia}
        {visual?.icon && <CellIcon visual={visual} scale={scale}/>}
        {marker && marker.length > 0 && <button type="button" className="ss-grid__review" aria-label={`查看批注 ${cellRef(row, column)}`}
          style={{ right: controlsWidth }} title={marker.length > 1 ? marker.length + " 条批注" : marker[0].text}
          onPointerDown={e => e.stopPropagation()} onDoubleClick={e => e.stopPropagation()}
          onKeyDown={event => event.stopPropagation()}
          onClick={event => {
            event.stopPropagation();
            if (marker.length === 1) onReview?.(marker[0].id, row, column);
            else setReviewTarget({ sheetId, row, column, cell: event.currentTarget.parentElement!, keyboard: true });
          }} />}
        {suffix ? <span className="ss-grid__mask" aria-label={`已脱敏，末四位 ${suffix}`}>•••• {suffix}</span> : isEditing ? (
          <EditOverlay gridEditor={gridEditor} activeSuggestion={activeSuggestion}
            maxWidth={editWidth(row,column,merge?.endColumn ?? column,width)}
            cellRef={cellRef(row, column)}
            onCommit={onEditCommit}
            onCancel={onEditCancel}
            onChange={onEditChange}
            typedToEdit={typedToEdit}
            initial={editingInitial ?? (cell?.formula ?? content)}
            saving={!canType || (access != null && access !== "edit")}
          />
        ) : isCheckbox ? (
          <label
            className="ss-grid__checkbox-wrap"
            onPointerDown={event => {
              event.stopPropagation();
              if (event.button === 0) onSelect(row, column, false);
            }}
            onClick={(event) => event.stopPropagation()}
          >
            <input
              type="checkbox"
              className="ss-grid__checkbox"
              aria-label={`复选框 ${cellRef(row, column)}`}
              checked={cell?.value === true}
              disabled={!editable}
              onChange={(event) =>
                onToggleCheckbox?.(row, column, event.target.checked, cell?.attrs ?? { widget: "checkbox" })
              }
            />
          </label>
        ) : visual?.hideValue ? null : dropdownPills && dropdownPills.length > 0 ? (
          <span
            className="ss-grid__pills"
            style={{
              paddingRight: controlsWidth || undefined,
              paddingLeft: inlineMedia || pivotFilter !== undefined ? 23 : undefined,
            }}
          >
            {dropdownPills.map((pill, idx) => (
              <span
                key={`${pill.label}-${idx}`}
                className="ss-grid__pill"
                style={{ backgroundColor: pill.bg, color: pill.fg, borderColor: pill.border }}
              >
                {pill.label}
              </span>
            ))}
          </span>
        ) : (
          <>
            <span className={`ss-grid__value${link || internal ? " has-link" : ""}${computed?.type === "error" ? " ss-grid__error" : ""}`}
              style={{ fontSize:picker?.type==="date" && !cell?.style?.font?.size && width<=108 ? "12px" : undefined,
                fontVariantNumeric:picker?.type==="date" ? "tabular-nums" : undefined,
                paddingRight: link || internal ? linkRight + 18 : controlsWidth || undefined, paddingLeft: inlineMedia || pivotFilter !== undefined ? 23 : undefined, boxSizing: "border-box" }}>
              {content}
            </span>
            {internal && <button type="button" className="ss-grid__link" style={{ right: linkRight }}
              aria-label={`跳转表内链接 ${cellRef(row, column)}`} aria-description={tip} title={(tip ? tip + "\n" : "") + "跳转到 " + (internal.namedRange ? internal.namedRange.name + " · " : "") + (linkSheets?.find(s => s.id === internal.sheetId)?.name ?? "") + "!" + rangeRef(internal.range)}
              onPointerDown={e => e.stopPropagation()} onDoubleClick={e => e.stopPropagation()}
              onClick={e => { e.stopPropagation(); onFollowLink?.(internal); }}>
              <svg width="15" height="15" aria-hidden="true" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round">
                <path d="M2 3v4a2 2 0 0 0 2 2h9M9 5l4 4-4 4"/>
              </svg>
            </button>}
            {link && <a className="ss-grid__link" style={{ right: linkRight }} href={link.href}
              target="_blank" rel="noopener noreferrer" aria-description={tip} title={tip ? tip + "\n" + link.href : link.href} aria-label={`打开链接 ${cellRef(row, column)}`}
              onPointerDown={e => e.stopPropagation()} onDoubleClick={e => e.stopPropagation()}>
              <svg width="14" height="14" aria-hidden="true" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round">
                <path d="M9 2h5v5M14 2 7 9M6 3H3a1 1 0 0 0-1 1v9a1 1 0 0 0 1 1h9a1 1 0 0 0 1-1v-3"/>
              </svg>
            </a>}
          </>
        )}
        {picker && (
          <button type="button" className="ss-grid__dv-trigger" style={{right:showFilterTrigger?22:2,width:picker.type==="date"?16:18}}
            title={picker.hint || "选择日期"} aria-haspopup="dialog"
            aria-label={picker.type==="date" ? "选择日期 "+cellRef(row,column) : "展开 "+cellRef(row,column)+" 下拉选项"}
            onPointerDown={e=>e.stopPropagation()} onDoubleClick={e=>e.stopPropagation()}
            onClick={event=>{
              event.stopPropagation();
              const rect=event.currentTarget.closest<HTMLElement>("[data-cell]")?.getBoundingClientRect();
              if (!rect) return;
              setOpenFilter(null);
              setReviewTarget(undefined);
              onSelect(row,column,false);
              setOpenValidation({row,column,picker,rect,resolveOptions,sheets:workbookSheets,activeSheetId:sheetId,computedValues:values,bookId:id,
                privateList:privateListState(row,column),value:picker.type==="date" && typeof rawContent==="number" ? rawContent+dateOffset(dateSystem) : rawContent,revision,sheetId});
            }}>
            {picker.type==="date" ? <svg width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.4" aria-hidden="true">
              <rect x="1.8" y="3" width="12.4" height="11.5" rx="2"/><path d="M5 1v4m6-4v4M2 7h12m-9 3h2m2 0h2"/>
            </svg> : <svg viewBox="0 0 12 12" width="10" height="10" aria-hidden="true">
              <path d="M2.5 4.2 6 7.8 9.5 4.2" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
            </svg>}
          </button>
        )}
        {pivotFilter !== undefined && (
          <button type="button" aria-label="筛选透视表" aria-haspopup="dialog" aria-description={cellRef(row, column)}
            title={pivotFilter ? "更改透视表筛选" : "筛选透视表"}
            className={`ss-grid__filter-btn ss-grid__pivot-filter${pivotFilter ? " is-filtered" : ""}`}
            disabled={!canEdit}
            onPointerDown={event => event.stopPropagation()} onDoubleClick={event => event.stopPropagation()}
            onClick={event => { event.stopPropagation(); onPivotFilter?.(row, column); }}>
            <svg viewBox="0 0 12 12" width="12" height="12" aria-hidden="true">
              <path d="M1.8 2.5h8.4L6.9 6.3v3.2L5.1 10V6.3z" fill={pivotFilter ? "currentColor" : "none"} stroke="currentColor" strokeWidth="1.2" strokeLinejoin="round" />
            </svg>
          </button>
        )}
        {showFilterTrigger && (
          <button
            type="button"
            className={`ss-grid__filter-btn${filteredColumnSet.has(column) ? " is-filtered" : ""}`}
            title={`筛选 ${columnToLabel(column)} 列`}
            aria-label={`筛选 ${columnToLabel(column)} 列`}
            onPointerDown={(event) => event.stopPropagation()}
            onClick={(event) => {
              event.stopPropagation();
              const rect = event.currentTarget.closest<HTMLElement>("[data-cell]")?.getBoundingClientRect();
              if (rect) openColumnFilterPopover(column, rect);
            }}
          >
            <svg viewBox="0 0 12 12" width="11" height="11" aria-hidden="true">
              <path d="M1.8 2.5h8.4L6.9 6.3v3.2L5.1 10V6.3z" fill={filteredColumnSet.has(column) ? "currentColor" : "none"} stroke="currentColor" strokeWidth="1.2" strokeLinejoin="round" />
            </svg>
          </button>
        )}
      </div>
    );
  };

  const columnDrag = useRef<{anchor:number;started:boolean} | null>(null);
  useEffect(() => {
    const finish = () => { columnDrag.current = null; };
    window.addEventListener("pointerup",finish);
    window.addEventListener("pointercancel",finish);
    return () => {
      window.removeEventListener("pointerup",finish);
      window.removeEventListener("pointercancel",finish);
    };
  },[]);
  const selectedHeader = (column:number) =>
    !!range && range.startColumn <= column && range.endColumn >= column && (selection?.kind === "column" || range.startRow === 0) ||
    selection?.kind === "column" && extraRanges.some(area => area.startColumn <= column && area.endColumn >= column);
  const preserveColumns = (column:number) => {
    if (selection?.kind !== "column" || !selectedHeader(column)) onSelectColumn(column);
  };
  const renderColHeaderCell = (column: number) => (
    <div
      key={column}
      className={`ss-grid__colhead-cell${selectedHeader(column) ? " is-highlighted" : ""}`}
      role="columnheader"
      style={{ left: colMetrics.left(column), width: colMetrics.width(column), height: COL_HEADER_HEIGHT,
        overflow:colMetrics.width(column)<32 ? "hidden" : undefined }}
      title={`第 ${columnToLabel(column)} 列` + ((wholeRowPrivacy || privateColumns?.includes(column)) ? " · 隐私填写，完整内容仅填写者和文件所有者可见" : "")}
      data-col={column} data-private={(wholeRowPrivacy || privateColumns?.includes(column)) || undefined}
      onPointerDown={event => {
        columnDrag.current = event.button === 0 && !event.shiftKey && !editing &&
          !(event.target as Element).closest("button,.ss-grid__col-resize") ? {anchor:column,started:false} : null;
      }}
      onPointerEnter={event => {
        const drag = columnDrag.current;
        if (!drag || event.buttons !== 1) { columnDrag.current = null; return; }
        if (!drag.started) onSelectColumn(drag.anchor,false,event.ctrlKey || event.metaKey);
        drag.started = true;
        onSelectColumn(column,true);
        viewportRef.current?.focus({preventScroll:true});
      }}
      onPointerCancel={() => { columnDrag.current = null; }}
      onClick={(event) => {
        event.stopPropagation();
        if (!columnDrag.current?.started) onSelectColumn(column, event.shiftKey, !event.shiftKey && (event.ctrlKey || event.metaKey));
        columnDrag.current = null;
        viewportRef.current?.focus();
      }}
      onContextMenu={(event) => {
        event.preventDefault();
        preserveColumns(column);
        onColumnContextMenu?.(column, { x: event.clientX, y: event.clientY });
      }}
    >
      {(wholeRowPrivacy || privateColumns?.includes(column)) && <svg aria-label="隐私填写已开启" width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5"><rect x="3" y="7" width="10" height="7" rx="2"/><path d="M5 7V5a3 3 0 0 1 6 0v2M8 10v2"/></svg>}
      {columnToLabel(column)}
      {onColumnContextMenu && colMetrics.width(column)>=32 && <button className="ss-grid__col-menu" type="button" aria-label={columnToLabel(column) + " 列操作"} aria-haspopup="menu"
        onKeyDown={e => e.stopPropagation()} onClick={event => {
          event.stopPropagation();
          const rect = event.currentTarget.getBoundingClientRect();
          preserveColumns(column);
          onColumnContextMenu(column, { x: rect.left, y: rect.bottom });
        }}><svg width="12" height="12" viewBox="0 0 12 12" aria-hidden="true"><path d="m3 4.5 3 3 3-3" stroke="currentColor" strokeWidth="1.5" fill="none"/></svg></button>}
      {canEdit && onResizeColumnWidth && (
        <span
          className="ss-grid__col-resize"
          title="拖动调整列宽，双击自适应"
          onPointerDown={(event) => startColResize(event, column)}
          onPointerMove={moveColResize}
          onPointerUp={endColResize}
          onPointerCancel={() => { colDragStartRef.current = null; setDraggingCol(null); }}
          onClick={(event) => event.stopPropagation()}
          onDoubleClick={(event) => {
            event.stopPropagation();
            onAutoFitColumnWidth?.(column);
          }}
        />
      )}
    </div>
  );

  const renderRowHeaderCell = (slot: number) => {
    const row=order.source(slot);
    return (
    <div
      key={row}
      className={`ss-grid__rowhead-cell${displayRange && selection?.kind === "row" && displayRange.startRow <= slot && displayRange.endRow >= slot ? " is-highlighted" : ""}`}
      role="button"
      style={{ top: rowMetrics.top(slot), height: rowMetrics.height(slot), width: ROW_HEADER_WIDTH }}
      data-row={row}
      aria-label={`第 ${row + 1} 行`}
      tabIndex={0}
      onClick={(event) => {
        event.stopPropagation();
        onSelectRow(row, event.shiftKey);
        viewportRef.current?.focus();
      }}
      onContextMenu={(event) => {
        event.preventDefault();
        onRowContextMenu?.(row, { x: event.clientX, y: event.clientY });
      }}
      onKeyDown={(event) => {
        if (event.key === "Enter" || event.key === " ") {
          event.preventDefault();
          onSelectRow(row, event.shiftKey);
        }
        if (event.key === "ContextMenu" || (event.shiftKey && event.key === "F10")) {
          event.preventDefault();
          const rect = event.currentTarget.getBoundingClientRect();
          onRowContextMenu?.(row, { x: rect.right, y: rect.top });
        }
      }}
    >
      {row + 1}
      {!order.changed && row > 0 && !baseExcluded.has(row - 1) && !collapsedRowSet.has(row - 1) && rowMetrics.height(row - 1) === 0 && (
        <button
          type="button"
          className="ss-grid__unhide"
          title="显示上方隐藏行"
          aria-label="显示上方隐藏行"
          disabled={!canEdit}
          onClick={(event) => {
            event.stopPropagation();
            let first = row - 1;
            while (first > 0 && !baseExcluded.has(first - 1) && !collapsedRowSet.has(first - 1) && rowMetrics.height(first - 1) === 0) first--;
            onUnhideRows?.(first, row - 1);
          }}
        >
          ↕
        </button>
      )}
      {!order.changed && canEdit && onResizeRowHeight && (
        <span
          className="ss-grid__row-resize"
          title="拖动调整行高"
          onPointerDown={(event) => startRowResize(event, row)}
          onPointerMove={moveRowResize}
          onPointerUp={endRowResize}
          onClick={(event) => event.stopPropagation()}
        />
      )}
    </div>
  );};

  // Map an inclusive range into each frozen/scrolled pane without materializing
  // a list of cells. An out-of-viewport cursor must never extend the sheet.
  const rangeBox = (g: GridRange, top: boolean, left: boolean) => {
    const visible = {
      startRow: Math.max(g.startRow, top ? 0 : Math.max(freezeRows, currentWindowStartRow)),
      endRow: Math.min(g.endRow, (top ? freezeRows : currentWindowEndRow) - 1),
      startColumn: Math.max(g.startColumn, left ? 0 : Math.max(freezeCols, currentWindowStartColumn)),
      endColumn: Math.min(g.endColumn, (left ? freezeCols : currentWindowEndColumn) - 1),
    };
    if (visible.startRow > visible.endRow || visible.startColumn > visible.endColumn) return null;
    const box = selectionStyle(visible, rowMetrics, colMetrics);
    if (!box.width || !box.height) return null;
    return { ...box,
      borderTopWidth: visible.startRow === g.startRow ? 2 : 0,
      borderLeftWidth: visible.startColumn === g.startColumn ? 2 : 0,
      borderBottomWidth: visible.endRow === Math.min(g.endRow, totalRows - 1) ? 2 : 0,
      borderRightWidth: visible.endColumn === Math.min(g.endColumn, totalColumns - 1) ? 2 : 0 };
  };
  const rangeOverlays = (top: boolean, left: boolean) => <>
    {pointing?.highlights.map(({range, color, tokens, index}) => order.spans(range, top ? frozenRowList : renderRows).map(span => {
      const box = rangeBox(span, top, left);
      if (!box) return null;
      const grips: Grip[] = [];
      // A sorted view can split one contiguous source range into disjoint
      // strips. Only expose handles where an actual range boundary is drawn.
      if (!order.changed) {
        const axis = referenceAxis(tokens[0].text);
        const n = box.borderTopWidth, s = box.borderBottomWidth;
        const w = box.borderLeftWidth, e = box.borderRightWidth;
        if (axis !== "column") { if (n) grips.push("top"); if (s) grips.push("bottom"); }
        if (axis !== "row") { if (w) grips.push("left"); if (e) grips.push("right"); }
        if (n && w) grips.push("nw");
        if (n && e && axis !== "row") grips.push("ne");
        if (s && w && axis !== "column") grips.push("sw");
        if (s && e && axis === "cell") grips.push("se");
      }
      return <div key={index+":"+span.startRow} aria-hidden="true" className="ss-grid__reference" style={{ ...box, color }}>
        {grips.map(grip => <span key={grip} data-ref-index={index} data-ref-grip={grip}
          title={grip.length === 2 ? "拖动调整公式引用范围" : "拖动移动公式引用范围"} />)}
      </div>;
    }))}
    {peers.map(peer => {
    const g = peer.grid;
    if (!g || g.sheetId !== sheetId) return null;
    return order.spans(g,top?frozenRowList:renderRows).map((span,index)=>{
    const box = rangeBox(span, top, left);
    if (!box) return null;
    const color = memberColor(peer.actorId);
    const labelWidth = Math.min(145, colMetrics.totalWidth - box.left);
    const label = !index && labelWidth > 16 && box.borderTopWidth > 0 && box.borderLeftWidth > 0;
    return <div key={peer.sessionId+":"+span.startRow} aria-hidden="true" data-peer-range={rangeRef(g)}
      className={`ss-peer-range${g.editing ? " is-editing" : ""}${g.startRow === 0 ? " is-first" : ""}`}
      style={{ ...box, color }}>
      {label && <span key={rangeRef(g)} style={{ background: color, maxWidth: labelWidth }}>{peer.displayName || peer.actorId}{g.editing && " · 编辑中"}</span>}
    </div>;
    });
  })}
  </>;
  const selectionBox = displayRange ? selectionStyle(displayRange, rowMetrics, colMetrics) : null;
  const fillPreviewBox = fillDragging && fillPreview ? selectionStyle(fillPreview, rowMetrics, colMetrics) : null;

  const renderRowOutlineItems = (inFrozen: boolean) =>
    rowOutline.items.map((item) => {
      if (item.hiddenByAncestor) return null;
      const toggleSlot = order.slot(item.toggleIndex);
      if ((toggleSlot < freezeRows) !== inFrozen) return null;
      const startSlot = order.slot(item.group.start);
      const endSlot = order.slot(item.group.end);
      const laneX = 4 + item.lane * OUTLINE_LANE_SIZE;
      const toggleRowH = rowMetrics.height(toggleSlot);
      const toggleCenterY = item.collapsed
        ? (item.toggleIndex > item.group.end && toggleRowH > 0
            ? rowMetrics.top(toggleSlot) + Math.min(toggleRowH, 28) / 2
            : Math.max(9, rowMetrics.top(endSlot) - 9))
        : (toggleRowH > 0
            ? rowMetrics.top(toggleSlot) + Math.min(toggleRowH, 28) / 2
            : rowMetrics.top(endSlot + 1) - 8);
      const toggleTop = Math.max(2, Math.round(toggleCenterY - 7));
      const bracketTop = rowMetrics.top(startSlot) + 6;
      const bracketHeight = Math.max(4, toggleTop - bracketTop);
      const key = `rg-${item.group.start}-${item.group.end}`;
      return (
        <div key={key}>
          {!item.collapsed && (
            <span
              className="ss-grid__outline-bracket-row"
              style={{ left: laneX + 6, top: bracketTop, height: bracketHeight }}
              aria-hidden="true"
            />
          )}
          <button
            type="button"
            className={`ss-grid__outline-toggle${item.collapsed ? " is-collapsed" : ""}`}
            style={{ left: laneX, top: toggleTop }}
            aria-label={item.collapsed
              ? `展开第 ${item.group.start + 1}–${item.group.end + 1} 行分组`
              : `折叠第 ${item.group.start + 1}–${item.group.end + 1} 行分组`}
            aria-expanded={!item.collapsed}
            title={item.collapsed
              ? `展开第 ${item.group.start + 1}–${item.group.end + 1} 行分组`
              : `折叠第 ${item.group.start + 1}–${item.group.end + 1} 行分组`}
            disabled={!canEdit || !onToggleOutlineGroup}
            onPointerDown={(e) => e.stopPropagation()}
            onClick={(e) => {
              e.stopPropagation();
              onToggleOutlineGroup?.("row", item.group.start, item.group.end, !item.collapsed);
            }}
          >
            {item.collapsed ? "+" : "−"}
          </button>
        </div>
      );
    });

  const renderColOutlineItems = (inFrozen: boolean) =>
    colOutline.items.map((item) => {
      if (item.hiddenByAncestor) return null;
      if ((item.toggleIndex < freezeCols) !== inFrozen) return null;
      const laneY = 4 + item.lane * OUTLINE_LANE_SIZE;
      const toggleColW = colMetrics.width(item.toggleIndex);
      const toggleCenterX = item.collapsed
        ? (item.toggleIndex > item.group.end && toggleColW > 0
            ? colMetrics.left(item.toggleIndex) + Math.min(toggleColW, 60) / 2
            : Math.max(9, colMetrics.left(item.group.end) - 9))
        : (toggleColW > 0
            ? colMetrics.left(item.toggleIndex) + Math.min(toggleColW, 60) / 2
            : colMetrics.left(item.group.end + 1) - 8);
      const toggleLeft = Math.max(2, Math.round(toggleCenterX - 7));
      const bracketLeft = colMetrics.left(item.group.start) + 6;
      const bracketWidth = Math.max(4, toggleLeft - bracketLeft);
      const key = `cg-${item.group.start}-${item.group.end}`;
      return (
        <div key={key}>
          {!item.collapsed && (
            <span
              className="ss-grid__outline-bracket-col"
              style={{ top: laneY + 6, left: bracketLeft, width: bracketWidth }}
              aria-hidden="true"
            />
          )}
          <button
            type="button"
            className={`ss-grid__outline-toggle${item.collapsed ? " is-collapsed" : ""}`}
            style={{ top: laneY, left: toggleLeft }}
            aria-label={item.collapsed
              ? `展开第 ${columnToLabel(item.group.start)}–${columnToLabel(item.group.end)} 列分组`
              : `折叠第 ${columnToLabel(item.group.start)}–${columnToLabel(item.group.end)} 列分组`}
            aria-expanded={!item.collapsed}
            title={item.collapsed
              ? `展开第 ${columnToLabel(item.group.start)}–${columnToLabel(item.group.end)} 列分组`
              : `折叠第 ${columnToLabel(item.group.start)}–${columnToLabel(item.group.end)} 列分组`}
            disabled={!canEdit || !onToggleOutlineGroup}
            onPointerDown={(e) => e.stopPropagation()}
            onClick={(e) => {
              e.stopPropagation();
              onToggleOutlineGroup?.("column", item.group.start, item.group.end, !item.collapsed);
            }}
          >
            {item.collapsed ? "+" : "−"}
          </button>
        </div>
      );
    });

  return (
    <div
      className={`ss-grid${showGridlines ? "" : " ss-grid--no-gridlines"}`}
      onPointerDownCapture={event => {
        pointing?.start(event, { rows: totalRows, columns: totalColumns });
        if (!(event.target as Element).closest(".ss-grid-chart")) chartTools?.actions.current?.clear();
      }}
      onPointerMoveCapture={event => pointing?.move(event, viewportRef.current)}
      onPointerUpCapture={pointing?.end}
      onPointerCancelCapture={pointing?.end}
      onLostPointerCapture={event => {
        pointing?.end(event);
        if (event.pointerId === fillDrag.current?.pointer) cancelFill();
      }}
      onPointerMove={pointerMove}
      onPointerUp={pointerUp}
      onPointerCancel={() => {
        setDragging(false);
        cancelFill();
      }}
      data-paint-format={onSelectionEnd ? "true" : undefined}
    >
      {hasRowOutline && hasColOutline && (
        <div
          className="ss-grid__outline-corner-fill"
          style={{ top: 0, left: 0, width: rowGutterWidth, height: colGutterHeight }}
          aria-hidden="true"
        />
      )}
      {hasRowOutline && (
        <div
          className="ss-grid__outline-corner-rows"
          role="group"
          aria-label="行分组级别"
          style={{ top: colGutterHeight, left: 0, width: rowGutterWidth, height: COL_HEADER_HEIGHT }}
        >
          {rowOutline.levelButtons.map((lvl) => (
            <button
              key={lvl}
              type="button"
              className="ss-grid__outline-level-btn"
              aria-label={`行大纲级别 ${lvl}`}
              title={`展开至第 ${lvl} 级行分组`}
              disabled={!canEdit || !onSetOutlineLevel}
              onPointerDown={(e) => e.stopPropagation()}
              onClick={(e) => {
                e.stopPropagation();
                onSetOutlineLevel?.("row", outlineLevelForButton(lvl));
              }}
            >
              {lvl}
            </button>
          ))}
        </div>
      )}
      {hasColOutline && (
        <div
          className="ss-grid__outline-corner-cols"
          role="group"
          aria-label="列分组级别"
          style={{ top: 0, left: rowGutterWidth, width: ROW_HEADER_WIDTH, height: colGutterHeight }}
        >
          {colOutline.levelButtons.map((lvl) => (
            <button
              key={lvl}
              type="button"
              className="ss-grid__outline-level-btn"
              aria-label={`列大纲级别 ${lvl}`}
              title={`展开至第 ${lvl} 级列分组`}
              disabled={!canEdit || !onSetOutlineLevel}
              onPointerDown={(e) => e.stopPropagation()}
              onClick={(e) => {
                e.stopPropagation();
                onSetOutlineLevel?.("column", outlineLevelForButton(lvl));
              }}
            >
              {lvl}
            </button>
          ))}
        </div>
      )}
      {hasColOutline && (
        <div
          className="ss-grid__outline-cols"
          aria-label="列分组控制区"
          style={{ left: headerLeft, height: colGutterHeight }}
        >
          {freezeCols > 0 ? (
            <>
              <div className="ss-grid__headclip" style={{ width: frozenWidth, height: colGutterHeight }}>
                {renderColOutlineItems(true)}
              </div>
              <div className="ss-grid__headclip" style={{ left: frozenWidth, right: 0, height: colGutterHeight }}>
                <div className="ss-grid__outline-inner" style={{ transform: `translateX(${-scroll.left - frozenWidth}px)` }}>
                  {renderColOutlineItems(false)}
                </div>
              </div>
            </>
          ) : (
            <div className="ss-grid__outline-inner" style={{ transform: `translateX(${-scroll.left}px)` }}>
              {renderColOutlineItems(false)}
            </div>
          )}
        </div>
      )}
      {hasRowOutline && (
        <div
          className="ss-grid__outline-rows"
          aria-label="行分组控制区"
          style={{ top: headerTop, width: rowGutterWidth }}
        >
          {freezeRows > 0 ? (
            <>
              <div className="ss-grid__headclip" style={{ height: frozenHeight, width: rowGutterWidth }}>
                {renderRowOutlineItems(true)}
              </div>
              <div className="ss-grid__headclip" style={{ top: frozenHeight, bottom: 0, width: rowGutterWidth }}>
                <div className="ss-grid__outline-inner" style={{ transform: `translateY(${-scroll.top - frozenHeight}px)` }}>
                  {renderRowOutlineItems(false)}
                </div>
              </div>
            </>
          ) : (
            <div className="ss-grid__outline-inner" style={{ transform: `translateY(${-scroll.top}px)` }}>
              {renderRowOutlineItems(false)}
            </div>
          )}
        </div>
      )}

      <div
        className="ss-grid__corner"
        role="button"
        aria-label="全选"
        style={hasAnyOutline ? { top: colGutterHeight, left: rowGutterWidth } : undefined}
        onClick={onSelectAll}
        onPointerDown={(event) => event.stopPropagation()}
      />

      {/* Column headers: frozen left + scrollable right */}
      <div
        className="ss-grid__colhead"
        role="row"
        style={hasAnyOutline ? { top: colGutterHeight, left: headerLeft } : undefined}
      >
        {manualBands.map(({start,end}) => {
          const boundary = colMetrics.left(start);
          const fixed = start <= freezeCols && freezeCols > 0;
          const x = fixed ? boundary : boundary-scroll.left;
          if ((!fixed && x < frozenWidth) || x > viewportSize.width) return null;
          const label = columnToLabel(start)+(start === end ? "" : " 至 "+columnToLabel(end));
          return <button key={start} type="button" className="ss-grid__unhide-columns"
            style={{left:Math.max(0,x-9)}} disabled={!canEdit || !onUnhideColumns}
            aria-label={"显示隐藏列 "+label} title={"显示隐藏列 "+label}
            onClick={e => { e.stopPropagation(); onUnhideColumns?.(start,end); viewportRef.current?.focus({preventScroll:true}); }}
            onKeyDown={e => e.stopPropagation()}>
            <svg width="16" height="14" viewBox="0 0 16 14" fill="currentColor" aria-hidden="true">
              <path d="M0 7 5 3v8zM16 7 11 3v8zM7 0h2v14H7z"/>
            </svg>
          </button>;
        })}
        {freezeCols > 0 ? (
          <>
            <div className="ss-grid__headclip ss-grid__headlayer--frozen" style={{ width: frozenWidth, height: COL_HEADER_HEIGHT }}>
              {frozenColList.map(renderColHeaderCell)}
            </div>
            <div className="ss-grid__headclip" style={{ left: frozenWidth, right: 0, height: COL_HEADER_HEIGHT }}>
              <div className="ss-grid__headlayer" style={{ transform: `translateX(${-scroll.left - frozenWidth}px)` }}>
                {renderColumns.map(renderColHeaderCell)}
              </div>
            </div>
          </>
        ) : (
          <div className="ss-grid__headlayer" style={{ transform: `translateX(${-scroll.left}px)` }}>
            {renderColumns.map(renderColHeaderCell)}
          </div>
        )}
      </div>

      {/* Row headers: frozen top + scrollable bottom */}
      <div
        className="ss-grid__rowhead"
        style={hasAnyOutline ? { top: headerTop, left: rowGutterWidth } : undefined}
      >
        {freezeRows > 0 ? (
          <>
            <div className="ss-grid__headclip ss-grid__headlayer--frozen" style={{ height: frozenHeight, width: ROW_HEADER_WIDTH }}>
              {frozenRowList.map(renderRowHeaderCell)}
            </div>
            <div className="ss-grid__headclip" style={{ top: frozenHeight, bottom: 0, width: ROW_HEADER_WIDTH }}>
              <div className="ss-grid__headlayer" style={{ transform: `translateY(${-scroll.top - frozenHeight}px)` }}>
                {renderRows.map(renderRowHeaderCell)}
              </div>
            </div>
          </>
        ) : (
          <div className="ss-grid__headlayer" style={{ transform: `translateY(${-scroll.top}px)` }}>
            {renderRows.map(renderRowHeaderCell)}
          </div>
        )}
      </div>

      {/* Scrollable body viewport */}
      <div
        className="ss-grid__viewport"
        ref={viewportRef}
        tabIndex={0}
        style={hasAnyOutline ? { top: headerTop, left: headerLeft } : undefined}
        onScroll={handleScroll}
        onKeyDown={event => {
          if (!active || event.target !== event.currentTarget) return;
          if (event.altKey && event.key==="ArrowDown") {
            const trigger=event.currentTarget.closest(".ss-grid")?.querySelector<HTMLButtonElement>(
              '[data-cell="'+active.row+':'+active.column+'"] .ss-grid__dv-trigger');
            if (trigger) { event.preventDefault();event.stopPropagation();trigger.click(); }
            return;
          }
          if (!onCellContextMenu) return;
          if (event.key === "ContextMenu" || (event.shiftKey && event.key === "F10")) {
            event.preventDefault();
            event.stopPropagation();
            const rect = event.currentTarget.closest(".ss-grid")?.querySelector(`[data-cell="${active.row}:${active.column}"]`)?.getBoundingClientRect()
              ?? event.currentTarget.getBoundingClientRect();
            onCellContextMenu(active.row, active.column, { x: rect.left, y: rect.bottom });
          }
        }}>
        <div
          className="ss-grid__canvas"
          style={{ width: Math.max(colMetrics.totalWidth, chartExtent.width) + (canGrowRight ? 44 : 0),
            height: Math.max(rowMetrics.top(totalRows), chartExtent.height) + (canGrowDown ? 52 : 0) }}
        >
          {canGrowDown && visibleEndRow === totalRows && (
            <form className="ss-grid__append" style={{ top: rowMetrics.top(totalRows), left: scroll.left + frozenWidth }}
              onSubmit={event => {
                event.preventDefault();
                if (!appending && /^\d+$/.test(addCount) && Number(addCount) > 0 && totalRows + Number(addCount) <= MAX_ROWS)
                  appendRows(Number(addCount));
              }}>
              <button type="button" aria-label="在底部添加一行" title="在底部添加一行"
                disabled={appending} onClick={() => appendRows(1)}>＋</button>
              <span>在底部添加</span>
              <input aria-label="添加行数" type="number" required min={1} max={MAX_ROWS - totalRows}
                value={addCount} onChange={event => setAddCount(event.currentTarget.value)} />
              <span>行</span>
              <button type="submit" aria-label="在底部添加行" disabled={appending || !/^\d+$/.test(addCount) ||
                Number(addCount) < 1 || totalRows + Number(addCount) > MAX_ROWS}>添加</button>
            </form>
          )}
          {canGrowRight && visibleEndColumn === totalColumns && (
            <button type="button" className="ss-grid__append-column" style={{ left: colMetrics.totalWidth + 6, top: scroll.top + frozenHeight + 6 }}
              aria-label="在右侧添加一列" title="在右侧添加一列" disabled={appending} onClick={appendColumn}>＋</button>
          )}
          {withEditor(mainCells, false, false).map(({ row, column }) => renderCellNode(row, column))}
          {rangeOverlays(false, false)}
          {selectionBox && (
            <div className="ss-grid__selection" style={selectionBox}>
              {canEdit && onFillRange && (!accessAt || (range && accessAt(range.startRow, range.startColumn) !== "hidden")) && (
                <div
                  className="ss-grid__fill-handle"
                  title="拖动填充序列或公式，按住 Ctrl / ⌘ 复制，双击沿相邻列向下填充"
                  onDoubleClick={event => {
                    event.stopPropagation();
                    if (range) onQuickFill?.(range, event.ctrlKey || event.metaKey);
                  }}
                  aria-label="填充柄"
                  onPointerDown={startFillDrag}
                />
              )}
            </div>
          )}
          {fillPreviewBox && <div className="ss-grid__fill-preview" style={fillPreviewBox} />}
          {showFloatingImages && media.floating}
          {projectWindow && chartTools && <SpreadsheetChartLayer key={sheetId} sheetId={sheetId}
            tools={chartTools} charts={sheet.metadata.charts ?? []} project={projectWindow}
            viewport={viewportRef} scale={scale} {...scroll} {...viewportSize}
            frozenWidth={frozenWidth} frozenHeight={frozenHeight} />}
        </div>
      </div>

      {reviewTarget && previews?.length && <SpreadsheetReviewPreview target={reviewTarget} items={previews}
        close={closePreview} open={threadId => {
          closePreview();
          onReview?.(threadId, reviewTarget.row, reviewTarget.column);
        }} />}
      {media.menu}
      {media.dialog}
      {/* Pinned frozen panes (rendered above scrolling viewport, never duplicating data-cell) */}
      {freezeRows > 0 && (
        <div
          className="ss-grid__frozen-top"
          style={{
            top: headerTop,
            left: headerLeft + frozenWidth,
            height: frozenHeight,
          }}
        >
          <div
            className="ss-grid__frozen-inner"
            style={{
              width: colMetrics.totalWidth,
              height: frozenHeight,
              transform: `translateX(${-scroll.left - frozenWidth}px)`,
            }}
          >
            {withEditor(topFrozenCells, true, false).map(({ row, column }) => renderCellNode(row, column))}
          {rangeOverlays(true, false)}
          </div>
        </div>
      )}

      {freezeCols > 0 && (
        <div
          className="ss-grid__frozen-left"
          style={{
            top: headerTop + frozenHeight,
            left: headerLeft,
            width: frozenWidth,
          }}
        >
          <div
            className="ss-grid__frozen-inner"
            style={{
              width: frozenWidth,
              height: rowMetrics.top(totalRows),
              transform: `translateY(${-scroll.top - frozenHeight}px)`,
            }}
          >
            {withEditor(leftFrozenCells, false, true).map(({ row, column }) => renderCellNode(row, column))}
          {rangeOverlays(false, true)}
          </div>
        </div>
      )}

      {freezeRows > 0 && freezeCols > 0 && (
        <div
          className="ss-grid__frozen-corner"
          style={{
            top: headerTop,
            left: headerLeft,
            width: frozenWidth,
            height: frozenHeight,
          }}
        >
          {cornerFrozenCells.map(({ row, column }) => renderCellNode(row, column))}
          {rangeOverlays(true, true)}
        </div>
      )}

      {freezeRows > 0 && (
        <div className="ss-grid__freeze-row-line" style={{ top: headerTop + frozenHeight, left: hasAnyOutline ? rowGutterWidth : undefined }} />
      )}
      {freezeCols > 0 && (
        <div className="ss-grid__freeze-col-line" style={{ left: headerLeft + frozenWidth, top: hasAnyOutline ? colGutterHeight : undefined }} />
      )}

      {!!traceArrows?.length && !order.changed && !editing && !pointing?.highlight &&
        <FormulaTraceLines arrows={traceArrows} sheetId={sheetId} top={headerTop} left={headerLeft}
          width={viewportSize.width} height={viewportSize.height} scroll={scroll} merges={mergeAnchors}
          x={colMetrics.left} y={rowMetrics.top} columns={totalColumns} rows={totalRows}
          fixedRows={freezeRows} fixedCols={freezeCols} hasError={key=>values.get(key)?.type==="error"}/>}
      {openValidation && pickerCurrent &&
        <ValidationPicker target={openValidation} close={closeValidation} pick={value=>{
          onPickValidationOption?.(openValidation.row,openValidation.column,typeof value==="number" ? value-dateOffset(dateSystem) : value);
          closeValidation();
        }}/>}
      {openFilter && autoFilter && fullSheetCells && projectWindow && onApplyColumnFilter &&
        <ColumnFilterMenu {...openFilter} formats={sheet.metadata.conditionalFormats} cells={fullSheetCells} project={projectWindow} sheetId={sheetId}
          spec={autoFilter} personal={!!filterView?.personal} canShare={!!filterView?.canShare}
          apply={onApplyColumnFilter} sort={onSortColumn} personalSort={onPersonalSort} sortIssue={filterView?.sortIssue} close={() => setOpenFilter(null)} />}
    </div>
  );
}

function parseCellAnchor(anchor: string): CellCoordinate {
  const [row, column] = anchor.split(":").map(Number);
  return { row, column };
}

function columnToLabel(column: number): string {
  let value = column;
  let letters = "";
  while (value >= 0) {
    letters = String.fromCharCode((value % 26) + 65) + letters;
    value = Math.floor(value / 26) - 1;
  }
  return letters;
}

function selectionStyle(
  range: { startRow: number; startColumn: number; endRow: number; endColumn: number },
  rows: { top: (row: number) => number },
  cols: ColMetrics,
) {
  const left = cols.left(range.startColumn);
  const top = rows.top(range.startRow);
  const width = cols.left(range.endColumn + 1) - left;
  const height = rows.top(range.endRow + 1) - top;
  return { left, top, width, height };
}

function EditOverlay({
  gridEditor, activeSuggestion, cellRef, maxWidth,
  onCommit,
  onCancel,
  onChange,
  initial,
  typedToEdit,
  saving,
}: {
  gridEditor?: RefObject<HTMLInputElement>;
  activeSuggestion?: number;
  cellRef: string;
  maxWidth: number;
  onCommit: (text: string, blur?: boolean) => void;
  onCancel: () => void;
  onChange?: (text: string) => void;
  initial: string;
  typedToEdit?: boolean;
  saving: boolean;
}) {
  const localRef = useRef<HTMLInputElement>(null);
  const inputRef = gridEditor ?? localRef;
  const composingRef = useRef(false);
  useEffect(() => {
    inputRef.current?.focus();
    const input = inputRef.current;
    if (typedToEdit) input?.setSelectionRange(initial.length, initial.length);
    else input?.select();
  }, []);
  return (
    <input
      ref={inputRef}
      className="ss-grid__editor"
      style={{maxWidth,textAlign:initial.startsWith("=") ? "left" : undefined}}
      aria-autocomplete="list"
      aria-controls={activeSuggestion !== undefined ? "ss-formula-options" : undefined}
      aria-activedescendant={activeSuggestion !== undefined ? "ss-formula-option-" + activeSuggestion : undefined}
      defaultValue={initial}
      onChange={(event) => onChange?.(event.currentTarget.value)}
      readOnly={saving}
      data-cell-ref={cellRef}
      onBlur={() => onCommit(inputRef.current?.value ?? "", true)}
      onCompositionStart={() => { composingRef.current = true; }}
      onCompositionEnd={() => { composingRef.current = false; }}
      onKeyDown={(event) => {
        if (composingRef.current || event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
        if (event.key === "Enter") {
          event.preventDefault();
          onCommit(inputRef.current?.value ?? "");
        } else if (event.key === "Escape") {
          event.preventDefault();
          onCancel();
        }
      }}
      onPointerDown={(event) => event.stopPropagation()}
    />
  );
}

export function formatGridRange(range: { startRow: number; startColumn: number; endRow: number; endColumn: number }): string {
  return rangeRef(range);
}
