import { authFetch } from "../auth/index.js";
import { SpreadsheetReviewPreview, type CellReview, type ReviewTarget } from "./SpreadsheetReviewPreview.js";
import { useGridMedia } from "./SpreadsheetMedia.js";
import { webLink } from "@open-office/schema/artifact";
import { SpreadsheetChartLayer, type ChartGridTools } from "./SpreadsheetChartLayer.js";
import { chartFrame } from "./chartLayout.js";
import { spreadsheetRowMetrics } from "./row-metrics.js";
import {
  type PointerEvent as ReactPointerEvent,
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
} from "react";

import type {
  CellModel,
  ConditionalFormatRule,
  DataValidationRule,
  FilterPredicate,
  GridRange,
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
  formatDisplayValue,
  rangeRef,
  selectionRange,
  type CellCoordinate,
  type GridBounds,
  type CellSelection,
} from "@open-office/spreadsheet-ui";

const COL_WIDTH = 100;
const ROW_HEADER_WIDTH = 48;
const COL_HEADER_HEIGHT = 28;
const BUFFER = 6;
const DEFAULT_ROW_COUNT = 1200;
const DEFAULT_COLUMN_COUNT = 104;

const sdk = new OpenOfficeSdk({ fetcher: authFetch });

export interface SpreadsheetGridProps {
  id: string;
  sheetId: string;
  sheet: SheetModel;
  canDownloadMedia?: boolean;
  submitMedia?: Parameters<typeof useGridMedia>[5];
  /** Full canonical sheet cells (optional) used for column filter unique values & color scales. */
  fullSheetCells?: readonly CellModel[];
  renderBounds?: GridBounds;
  revision: number;
  selection: CellSelection | null;
  extraRanges?: readonly GridRange[];
  linkSheets?: readonly SheetModel[];
  onPivotFilter?: (row: number, column: number) => void;
  onFollowLink?: (target: SheetLink) => void;
  revealCell?: CellCoordinate | null;
  reviewMarkers?: ReadonlyMap<string, readonly CellReview[]>;
  onReview?: (threadId: string, row: number, column: number) => void;
  editing: CellCoordinate | null;
  accessAt?: (row: number, column: number) => "hidden" | "view" | "edit";
  canEdit: boolean;
  privateColumns?: number[];
  onSelect: (row: number, column: number, extend: boolean, append?: boolean) => void;
  onSelectRow: (row: number, extend?: boolean) => void;
  onRowContextMenu?: (row: number, position: { x: number; y: number }) => void;
  onColumnContextMenu?: (column: number, position: { x: number; y: number }) => void;
  onUnhideRows?: (startRow: number, endRow: number) => void;
  onSelectColumn: (column: number) => void;
  onSelectAll: () => void;
  onActivate: (row: number, column: number) => void;
  onEditCommit: (text: string) => void;
  onEditCancel: () => void;
  onEditChange?: (text: string) => void;
  onProjectionCells?: (cells: readonly SpreadsheetGridCell[], replace: boolean) => void;
  onValuesUpdate?: (values: ReadonlyMap<string, SpreadsheetCalculatedValue>) => void;
  chartTools?: ChartGridTools;
  projectWindow?: (request: SpreadsheetProjectionRequest) => Promise<{ revision: number; data: SpreadsheetGridProjection }>;
  /** 编辑框起始文本覆盖（直接打字进入编辑时 = 首个字符）。 */
  editingInitial?: string | null;
  /** 单元格右键菜单。 */
  onCellContextMenu?: (row: number, column: number, position: { x: number; y: number }) => void;
  /** 填充柄拖动提交。 */
  onSelectionEnd?: (range: GridRange) => void;
  onFillRange?: (source: GridRange, destination: GridRange) => void;
  /** 复选框单元格切换。 */
  onToggleCheckbox?: (row: number, column: number, checked: boolean, existingAttrs: Record<string, unknown>) => void;
  /** 列表型数据验证单元格内下拉选择。 */
  onPickValidationOption?: (row: number, column: number, value: string) => void;
  /** 筛选漏斗弹窗按列应用/清除筛选。 */
  onApplyColumnFilter?: (column: number, predicate: FilterPredicate | null) => void;
  /** 筛选漏斗弹窗内快捷排序。 */
  onSortColumn?: (column: number, direction: "ascending" | "descending") => void;
  /** 拖动行头边线调整行高（单位：磅 pt）。 */
  onResizeRowHeight?: (row: number, heightPt: number) => void;
  /** 列宽映射（px，缺省为 100px）。 */
  columnWidths?: ReadonlyMap<number, number>;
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
): ColMetrics {
  const defaultW = Math.round(COL_WIDTH * scale);
  const custom = new Map<number, number>();
  if (widths) {
    for (const [col, w] of widths.entries()) {
      if (col >= 0 && col < total && Number.isFinite(w) && w >= 40) {
        custom.set(col, Math.round(w * scale));
      }
    }
  }
  if (draggingCol && draggingCol.column >= 0 && draggingCol.column < total) {
    custom.set(draggingCol.column, Math.round(draggingCol.width * scale));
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

export function cellContent(cell: SpreadsheetGridCell | undefined, computed: SpreadsheetCalculatedValue | undefined): unknown {
  if (!cell?.formula && (cell?.value != null || !computed)) return cell?.value ?? null;
  if (!computed || computed.type === "blank") return null;
  if (computed.type === "error") return computed.value.code === "invalidReference" ? "#REF!" : `#${computed.value.code}`;
  return computed.value;
}

function parseHexRgb(hex: string): [number, number, number] | null {
  const clean = hex.trim().replace(/^#/, "");
  if (clean.length === 3) {
    const r = parseInt(clean[0] + clean[0], 16);
    const g = parseInt(clean[1] + clean[1], 16);
    const b = parseInt(clean[2] + clean[2], 16);
    if (Number.isFinite(r) && Number.isFinite(g) && Number.isFinite(b)) return [r, g, b];
  } else if (clean.length === 6) {
    const r = parseInt(clean.slice(0, 2), 16);
    const g = parseInt(clean.slice(2, 4), 16);
    const b = parseInt(clean.slice(4, 6), 16);
    if (Number.isFinite(r) && Number.isFinite(g) && Number.isFinite(b)) return [r, g, b];
  }
  return null;
}

function autoContrastTextColor(bg: string): string | null {
  const rgbMatch = /^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/i.exec(bg.trim());
  const rgb = rgbMatch
    ? [Number(rgbMatch[1]), Number(rgbMatch[2]), Number(rgbMatch[3])]
    : parseHexRgb(bg);
  if (!rgb) return null;
  const luminance = 0.299 * rgb[0]! + 0.587 * rgb[1]! + 0.114 * rgb[2]!;
  return luminance > 155 ? "#1d2129" : "#ffffff";
}

function interpolateHexColor(minHex: string, maxHex: string, ratio: number): string {
  const a = parseHexRgb(minHex) ?? [245, 63, 63];
  const b = parseHexRgb(maxHex) ?? [0, 180, 42];
  const t = Math.max(0, Math.min(1, ratio));
  const r = Math.round(a[0] + (b[0] - a[0]) * t);
  const g = Math.round(a[1] + (b[1] - a[1]) * t);
  const bl = Math.round(a[2] + (b[2] - a[2]) * t);
  return `rgb(${r}, ${g}, ${bl})`;
}

function inRange(row: number, column: number, r: GridRange): boolean {
  return row >= r.startRow && row <= r.endRow && column >= r.startColumn && column <= r.endColumn;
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
  renderBounds,
  revision,
  selection,
  extraRanges = [],
  editing,
  canEdit, accessAt, privateColumns,
  onSelect,
  onSelectRow,
  onSelectColumn,
  onSelectAll,
  onActivate,
  onEditCommit,
  onEditCancel,
  onEditChange,
  onProjectionCells,
  onValuesUpdate,
  projectWindow,
  chartTools,
  editingInitial,
  onCellContextMenu,
  onRowContextMenu,
  onColumnContextMenu,
  onUnhideRows,
  revealCell,
  linkSheets,
  onPivotFilter,
  onFollowLink,
  reviewMarkers,
  onReview,
  onSelectionEnd,
  onFillRange,
  onToggleCheckbox,
  onPickValidationOption,
  onApplyColumnFilter,
  onSortColumn,
  onResizeRowHeight,
  columnWidths,
  onResizeColumnWidth,
  onAutoFitColumnWidth,
  spotlight = false,
  onRevealFloating,
  showFloatingImages = true,
  showGridlines = true,
  showZeroValues = true,
  showFormulas = false,
  zoom = 100,
}: SpreadsheetGridProps) {
  const viewportRef = useRef<HTMLDivElement>(null);
  const [scroll, setScroll] = useState({ top: 0, left: 0 });
  const [viewportSize, setViewportSize] = useState({ width: 800, height: 600 });
  const [cells, setCells] = useState<ReadonlyMap<string, SpreadsheetGridCell>>(new Map());
  const [values, setValues] = useState<ReadonlyMap<string, SpreadsheetCalculatedValue>>(new Map());
  const [conditionalHits, setConditionalHits] = useState<ReadonlyMap<string, string[]>>(new Map());
  const [filteredRows, setFilteredRows] = useState<ReadonlySet<number>>(new Set());
  const [dragging, setDragging] = useState(false);

  // Fill handle drag state
  const [fillDragging, setFillDragging] = useState(false);
  const [fillPreview, setFillPreview] = useState<GridRange | null>(null);
  const fillStartRangeRef = useRef<GridRange | null>(null);

  // Live column/row resize preview state
  const [draggingCol, setDraggingCol] = useState<{ column: number; width: number } | null>(null);
  const colDragStartRef = useRef<{ column: number; startX: number; startWidth: number } | null>(null);
  const [draggingRow, setDraggingRow] = useState<{ row: number; heightPx: number } | null>(null);
  const rowDragStartRef = useRef<{ row: number; startY: number; startHeight: number } | null>(null);

  // In-cell data validation dropdown popover
  const [openValidation, setOpenValidation] = useState<{ row: number; column: number; x: number; y: number; options: string[] } | null>(null);

  // Per-column AutoFilter popover
  const [openFilter, setOpenFilter] = useState<{ column: number; x: number; y: number } | null>(null);
  const [filterSearch, setFilterSearch] = useState("");
  const [filterChecked, setFilterChecked] = useState<Set<string>>(new Set());

  // An optimistic edit and a different committed snapshot can share a revision.
  // The session binds each projection provider to one immutable snapshot.
  const scope = useMemo(() => ({ id, sheetId, revision, projectWindow }), [id, sheetId, revision, projectWindow]);
  const pendingWindow = useRef<{ scope: typeof scope; windowKey: string } | null>(null);
  const projectionScope = useRef(scope);
  const displayedScope = useRef<typeof scope | null>(null);
  projectionScope.current = scope;

  useEffect(() => {
    setCells(new Map());
    setValues(new Map());
    setConditionalHits(new Map());
    setFilteredRows(new Set());
    setOpenValidation(null);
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
  const totalRows = Math.max(renderBounds?.rows ?? DEFAULT_ROW_COUNT, (revealCell?.row ?? 0) + 1, sheet.metadata.rowCount ?? DEFAULT_ROW_COUNT);
  const totalColumns = Math.max(renderBounds?.columns ?? DEFAULT_COLUMN_COUNT, (revealCell?.column ?? 0) + 1, sheet.metadata.columnCount ?? DEFAULT_COLUMN_COUNT);
  const merged = sheet.metadata.mergedRanges;

  const baseRowMetrics = useMemo(
    () => spreadsheetRowMetrics(totalRows, sheet.cells, sheet.metadata.rowLayout),
    [totalRows, sheet.cells, sheet.metadata.rowLayout],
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
    () => buildColMetrics(totalColumns, columnWidths, draggingCol, scale),
    [totalColumns, columnWidths, draggingCol, scale],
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
    const top = rowMetrics.top(revealCell.row);
    const left = colMetrics.left(revealCell.column);
    const height = viewport.clientHeight - COL_HEADER_HEIGHT;
    const width = viewport.clientWidth - ROW_HEADER_WIDTH;
    if (top < viewport.scrollTop) viewport.scrollTop = top;
    else if (top + rowMetrics.height(revealCell.row) > viewport.scrollTop + height) {
      viewport.scrollTop = top + rowMetrics.height(revealCell.row) - height;
    }
    if (left < viewport.scrollLeft) viewport.scrollLeft = left;
    else if (left + colMetrics.width(revealCell.column) > viewport.scrollLeft + width) {
      viewport.scrollLeft = left + colMetrics.width(revealCell.column) - width;
    }
  }, [revealCell, rowMetrics, colMetrics]);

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
      setConditionalHits((curr) => {
        const nextMap = new Map(replace ? undefined : curr);
        for (const [key, ruleIds] of Object.entries(next.conditionalStyles)) {
          nextMap.set(key, ruleIds);
        }
        return nextMap;
      });
      setFilteredRows(new Set(next.filteredOutRows));
    },
    [scope, onProjectionCells],
  );

  const loadWindow = useCallback((startRow: number, endRow: number, startColumn: number, endColumn: number) => {
    if (endRow <= startRow || endColumn <= startColumn) return;
    const windowKey = `${startRow}:${endRow}:${startColumn}:${endColumn}`;
    if (pendingWindow.current?.scope === scope && pendingWindow.current.windowKey === windowKey) return;
    const request = { scope, windowKey };
    pendingWindow.current = request;
    void (projectWindow ? projectWindow({ sheetId, startRow, endRow, startColumn, endColumn }) : sdk.spreadsheet(id, { sheetId, startRow, endRow, startColumn, endColumn }))
      .then(applyProjectionEnvelope)
      .catch(() => undefined)
      .finally(() => {
        if (pendingWindow.current === request) pendingWindow.current = null;
      });
  }, [applyProjectionEnvelope, id, projectWindow, scope, sheetId]);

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
      requests.map((req) => (projectWindow ? projectWindow(req) : sdk.spreadsheet(id, req))),
    )
      .then((envelopes) => {
        if (cancelled) return;
        for (const env of envelopes) applyProjectionEnvelope(env);
      })
      .catch(() => undefined);
    return () => { cancelled = true; };
  }, [
    applyProjectionEnvelope,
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
    for (let row = Math.max(freezeRows, visibleStartRow); row < visibleEndRow; row += 1) {
      if (rowMetrics.height(row) > 0) rows.push(row);
    }
    return rows;
  }, [freezeRows, visibleEndRow, visibleStartRow, rowMetrics]);

  const frozenRowList = useMemo(() => {
    const rows: number[] = [];
    for (let row = 0; row < freezeRows; row += 1) {
      if (rowMetrics.height(row) > 0) rows.push(row);
    }
    return rows;
  }, [freezeRows, rowMetrics]);

  const renderColumns = useMemo(() => {
    const columns: number[] = [];
    for (let column = Math.max(freezeCols, visibleStartColumn); column < visibleEndColumn; column += 1) {
      columns.push(column);
    }
    return columns;
  }, [freezeCols, visibleEndColumn, visibleStartColumn]);

  const frozenColList = useMemo(() => {
    const cols: number[] = [];
    for (let col = 0; col < freezeCols; col += 1) cols.push(col);
    return cols;
  }, [freezeCols]);

  // Partition cells into 4 strictly disjoint panes so every `[data-cell='r:c']` is unique.
  const mainCells = useMemo(() => {
    const sr = Math.max(freezeRows, visibleStartRow);
    const sc = Math.max(freezeCols, visibleStartColumn);
    if (visibleEndRow <= sr || visibleEndColumn <= sc) return [];
    return visibleGridCells(
      { startRow: sr, endRow: visibleEndRow - 1, startColumn: sc, endColumn: visibleEndColumn - 1 },
      merged,
    ).filter(({ row, column }) => row >= freezeRows && column >= freezeCols);
  }, [freezeCols, freezeRows, merged, visibleEndColumn, visibleEndRow, visibleStartColumn, visibleStartRow]);

  const topFrozenCells = useMemo(() => {
    if (freezeRows === 0) return [];
    const sc = Math.max(freezeCols, visibleStartColumn);
    if (visibleEndColumn <= sc) return [];
    return visibleGridCells(
      { startRow: 0, endRow: freezeRows - 1, startColumn: sc, endColumn: visibleEndColumn - 1 },
      merged,
    ).filter(({ row, column }) => row < freezeRows && column >= freezeCols);
  }, [freezeCols, freezeRows, merged, visibleEndColumn, visibleStartColumn]);

  const leftFrozenCells = useMemo(() => {
    if (freezeCols === 0) return [];
    const sr = Math.max(freezeRows, visibleStartRow);
    if (visibleEndRow <= sr) return [];
    return visibleGridCells(
      { startRow: sr, endRow: visibleEndRow - 1, startColumn: 0, endColumn: freezeCols - 1 },
      merged,
    ).filter(({ row, column }) => row >= freezeRows && column < freezeCols);
  }, [freezeCols, freezeRows, merged, visibleEndRow, visibleStartRow]);

  const cornerFrozenCells = useMemo(() => {
    if (freezeRows === 0 || freezeCols === 0) return [];
    return visibleGridCells(
      { startRow: 0, endRow: freezeRows - 1, startColumn: 0, endColumn: freezeCols - 1 },
      merged,
    ).filter(({ row, column }) => row < freezeRows && column < freezeCols);
  }, [freezeCols, freezeRows, merged]);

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

  // Conditional format rule index + ColorScale min/max bounds
  const cfRuleById = useMemo(() => {
    const map = new Map<string, ConditionalFormatRule>();
    for (const rule of sheet.metadata.conditionalFormats) map.set(rule.id, rule);
    return map;
  }, [sheet.metadata.conditionalFormats]);

  const colorScaleRules = useMemo(() => {
    const rules = sheet.metadata.conditionalFormats.filter((rule) => rule.predicate.type === "colorScale");
    return rules.map((rule) => {
      let min = Infinity;
      let max = -Infinity;
      const source = fullSheetCells && fullSheetCells.length > 0 ? fullSheetCells : [...cells.values()].map((c) => ({
        row: c.address.row,
        column: c.address.column,
        value: c.value,
        formula: c.formula,
        attrs: c.attrs,
        style: c.style,
      }));
      for (const cell of source) {
        if (!inRange(cell.row, cell.column, rule.range)) continue;
        const comp = values.get(`${cell.row}:${cell.column}`);
        const raw = cell.formula ? (comp?.type === "number" ? comp.value : null) : cell.value;
        if (typeof raw === "number" && Number.isFinite(raw)) {
          if (raw < min) min = raw;
          if (raw > max) max = raw;
        }
      }
      return {
        rule,
        minHex: rule.predicate.type === "colorScale" ? rule.predicate.value.min : "#f53f3f",
        maxHex: rule.predicate.type === "colorScale" ? rule.predicate.value.max : "#00b42a",
        min: Number.isFinite(min) ? min : 0,
        max: Number.isFinite(max) ? max : 100,
      };
    });
  }, [cells, fullSheetCells, sheet.metadata.conditionalFormats, values]);

  // List-type data validation rules
  const listValidations = useMemo(
    () => sheet.metadata.dataValidations.filter((rule): rule is DataValidationRule & { kind: { type: "list"; value: string[] } } => rule.kind.type === "list"),
    [sheet.metadata.dataValidations],
  );

  const findListValidation = useCallback(
    (row: number, column: number): string[] | null => {
      for (const rule of listValidations) {
        if (inRange(row, column, rule.range)) return rule.kind.value;
      }
      return null;
    },
    [listValidations],
  );

  const pivotFilters = useMemo(() => {
    const triggers = new Map<string, boolean>();
    for (const { fields, output } of sheet.metadata.pivots ?? []) {
      if (fields.filterField != null) triggers.set(output.startRow + ":" + output.startColumn, fields.filterValue != null);
    }
    return triggers;
  }, [sheet.metadata.pivots]);
  const autoFilter = sheet.metadata.autoFilter ?? null;
  const filteredColumnSet = useMemo(
    () => new Set((autoFilter?.columns ?? []).map((c) => c.column)),
    [autoFilter],
  );

  const cellStyle = useCallback((row: number, column: number) => {
    const key = `${row}:${column}`;
    const cell = cells.get(key);
    const hits = conditionalHits.get(key);
    const base: React.CSSProperties = {};

    if (scale !== 1) {
      base.fontSize = `${Math.round(13 * scale * 10) / 10}px`;
    }

    if (cell?.style) {
      if (cell.style.font?.family) base.fontFamily = cell.style.font.family;
      if (cell.style.font?.size != null) base.fontSize = `${Math.round(cell.style.font.size * scale * 10) / 10}pt`;
      if (cell.style.font?.bold) base.fontWeight = "bold";
      if (cell.style.font?.italic) base.fontStyle = "italic";
      if (cell.style.font?.color) base.color = cell.style.font.color;
      if (cell.style.font?.underline || cell.style.font?.strikethrough) {
        const lines = [
          cell.style.font?.underline ? "underline" : null,
          cell.style.font?.strikethrough ? "line-through" : null,
        ].filter(Boolean);
        base.textDecorationLine = lines.join(" ");
      }
      if (cell.style.fill?.background) base.backgroundColor = cell.style.fill.background;
      if (cell.style.alignment?.horizontal === "left") base.textAlign = "left";
      if (cell.style.alignment?.horizontal === "center") base.textAlign = "center";
      if (cell.style.alignment?.horizontal === "right") base.textAlign = "right";
      if (cell.style.alignment?.vertical === "middle") base.justifyContent = "center";
      if (cell.style.alignment?.vertical === "top") base.justifyContent = "flex-start";
      if (cell.style.alignment?.vertical === "bottom") base.justifyContent = "flex-end";
      if (cell.style.alignment?.wrap) {
        base.whiteSpace = "pre-wrap";
        base.wordBreak = "break-word";
      }
      const borders = cell.style.borders;
      if (borders) {
        const widthOf = (style: string | null) =>
          style === "thick" || style === "double" ? 3 : style === "medium" ? 2 : 1;
        const lineOf = (style: string | null) =>
          style === "dashed" ? "dashed" : style === "dotted" ? "dotted" : style === "double" ? "double" : "solid";
        const edge = (side: "top" | "bottom" | "left" | "right") => {
          const value = borders[side];
          if (!value?.style && !value?.color) return undefined;
          return `${value.style ? widthOf(value.style) : 1}px ${lineOf(value.style)} ${value.color ?? "#1f2329"}`;
        };
        if (borders.top) base.borderTop = edge("top");
        if (borders.bottom) base.borderBottom = edge("bottom");
        if (borders.left) base.borderLeft = edge("left");
        if (borders.right) base.borderRight = edge("right");
      }
    }

    // Color scale conditional formatting
    if (colorScaleRules.length > 0) {
      const comp = values.get(key);
      const raw = cell?.formula ? (comp?.type === "number" ? comp.value : null) : cell?.value;
      if (typeof raw === "number" && Number.isFinite(raw)) {
        for (const cs of colorScaleRules) {
          if (inRange(row, column, cs.rule.range)) {
            const span = cs.max - cs.min;
            const ratio = span === 0 ? 0.5 : (raw - cs.min) / span;
            base.backgroundColor = interpolateHexColor(cs.minHex, cs.maxHex, ratio);
            break;
          }
        }
      }
    }

    // Rule-matched conditional formatting (preserves #fff1f0 / #f53f3f default)
    if (hits && hits.length > 0) {
      const matchedRule = cfRuleById.get(hits[0]!);
      base.backgroundColor = matchedRule?.style.fill?.background ?? "#fff1f0";
      base.color = matchedRule?.style.font?.color ?? "#f53f3f";
      if (matchedRule?.style.font?.bold ?? true) base.fontWeight = "bold";
      if (matchedRule?.style.font?.italic) base.fontStyle = "italic";
    }

    // Ensure high text legibility in both Light and Dark themes whenever a cell
    // carries an explicit fill or color-scale background without an explicit text color.
    if (base.backgroundColor && !base.color) {
      const contrast = autoContrastTextColor(String(base.backgroundColor));
      if (contrast) base.color = contrast;
    }
    return base;
  }, [cells, cfRuleById, colorScaleRules, conditionalHits, scale, values]);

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
    if (fillDragging && fillStartRangeRef.current) {
      const target = document.elementFromPoint(event.clientX, event.clientY) as HTMLElement | null;
      const anchor = target?.closest<HTMLElement>("[data-cell]")?.dataset.cell;
      if (anchor) {
        const coord = parseCellAnchor(anchor);
        setFillPreview(computeFillDestination(fillStartRangeRef.current, coord));
      }
      return;
    }
    if (!dragging) return;
    const target = document.elementFromPoint(event.clientX, event.clientY) as HTMLElement | null;
    const anchor = target?.closest<HTMLElement>("[data-cell]")?.dataset.cell;
    if (anchor) {
      const { row, column } = parseCellAnchor(anchor);
      if (selection) onSelect(row, column, true);
    }
  }, [dragging, fillDragging, onSelect, selection]);

  const pointerUp = useCallback(() => {
    if (fillDragging && fillStartRangeRef.current) {
      const src = fillStartRangeRef.current;
      const dest = fillPreview;
      fillStartRangeRef.current = null;
      setFillDragging(false);
      setFillPreview(null);
      if (
        dest &&
        (dest.startRow !== src.startRow ||
          dest.endRow !== src.endRow ||
          dest.startColumn !== src.startColumn ||
          dest.endColumn !== src.endColumn)
      ) {
        onFillRange?.(src, dest);
      }
      return;
    }
    if (dragging && range) onSelectionEnd?.(range);
    setDragging(false);
  }, [dragging, range, onSelectionEnd, fillDragging, fillPreview, onFillRange]);

  const startFillDrag = useCallback((event: ReactPointerEvent) => {
    if (!canEdit || !range || !onFillRange || event.button !== 0) return;
    event.preventDefault();
    event.stopPropagation();
    fillStartRangeRef.current = range;
    setFillDragging(true);
    setFillPreview(range);
    event.currentTarget.setPointerCapture?.(event.pointerId);
  }, [canEdit, onFillRange, range]);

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
    const nextWidth = Math.max(44, Math.min(520, Math.round(start.startWidth + delta)));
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
    const baseH = baseRowMetrics.height(row);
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

  // Unique values for the currently open AutoFilter column popover
  const openFilterUniqueValues = useMemo(() => {
    if (!openFilter || !autoFilter) return [] as Array<{ label: string; raw: unknown }>;
    const seen = new Map<string, unknown>();
    const source = fullSheetCells && fullSheetCells.length > 0 ? fullSheetCells : [...cells.values()].map((c) => ({
      row: c.address.row,
      column: c.address.column,
      value: c.value,
      formula: c.formula,
      attrs: c.attrs,
      style: c.style,
    }));
    const endRow = Math.min(autoFilter.range.endRow, autoFilter.range.startRow + 5000);
    for (const cell of source) {
      if (cell.column !== openFilter.column) continue;
      if (cell.row <= autoFilter.range.startRow || cell.row > endRow) continue;
      const comp = values.get(`${cell.row}:${cell.column}`);
      const raw = cell.formula
        ? (comp && comp.type !== "blank" && comp.type !== "error" ? comp.value : null)
        : (cell.value ?? null);
      if (raw === null || raw === undefined || raw === "") continue;
      const label = String(raw);
      if (!seen.has(label)) seen.set(label, raw);
    }
    return [...seen.entries()]
      .sort((a, b) => a[0].localeCompare(b[0], "zh-CN", { numeric: true }))
      .map(([label, raw]) => ({ label, raw }));
  }, [autoFilter, cells, fullSheetCells, openFilter, values]);

  const openColumnFilterPopover = useCallback(
    (column: number, rect: DOMRect) => {
      const currentColRule = autoFilter?.columns.find((c) => c.column === column);
      const source = fullSheetCells && fullSheetCells.length > 0 ? fullSheetCells : [...cells.values()].map((c) => ({
        row: c.address.row,
        column: c.address.column,
        value: c.value,
        formula: c.formula,
        attrs: c.attrs,
        style: c.style,
      }));
      const allLabels = new Set<string>();
      if (autoFilter) {
        for (const cell of source) {
          if (cell.column !== column || cell.row <= autoFilter.range.startRow || cell.row > autoFilter.range.endRow) continue;
          const comp = values.get(`${cell.row}:${cell.column}`);
          const raw = cell.formula
            ? (comp && comp.type !== "blank" && comp.type !== "error" ? comp.value : null)
            : (cell.value ?? null);
          if (raw !== null && raw !== undefined && raw !== "") allLabels.add(String(raw));
        }
      }
      if (currentColRule?.predicate.type === "values") {
        setFilterChecked(new Set(currentColRule.predicate.value.map((v) => String(v))));
      } else {
        setFilterChecked(allLabels);
      }
      setFilterSearch("");
      setOpenValidation(null);
      setOpenFilter({
        column,
        x: Math.max(8, Math.min(rect.left, window.innerWidth - 260)),
        y: Math.min(rect.bottom + 2, window.innerHeight - 320),
      });
    },
    [autoFilter, cells, fullSheetCells, values],
  );

  const renderCellNode = (row: number, column: number) => {
    if (filteredRows.has(row) || (rowMetrics.height(row) === 0 && !mergeAnchors.has(`${row}:${column}`))) return null;
    const key = `${row}:${column}`;
    const cell = cells.get(key);
    const computed = values.get(key);
    const rawContent = cellContent(cell, computed);
    const isCheckbox = cell?.attrs?.widget === "checkbox";

    let content: string;
    if (showFormulas && cell?.formula) {
      content = cell.formula;
    } else if (!showZeroValues && rawContent === 0) {
      content = "";
    } else {
      content = formatDisplayValue(rawContent, cell?.style?.numberFormat);
    }

    const inSelection = (range && inRange(row, column, range)) || extraRanges.some(area => inRange(row,column,area));
    const isActive = active?.row === row && active?.column === column;
    const isSpotlight = spotlight && Boolean(active) && !isActive && (row === active!.row || column === active!.column);
    const merge = mergeAnchors.get(key);
    const isEditing = editing?.row === row && editing?.column === column;
    const access = accessAt?.(row, column);
    const editable = canEdit && (!access || access === "edit");
    const tip = access !== "hidden" && !isEditing ? cell?.attrs.linkTooltip : undefined;
    const link = access !== "hidden" && !isEditing && typeof cell?.attrs.hyperlink === "string" && webLink(cell.attrs.hyperlink);
    const internal = access !== "hidden" && !editing && onFollowLink ? cell?.attrs.internalLink : undefined;
    const inlineMedia = access !== "hidden" && !isEditing && media.button(key, Boolean(content) || isCheckbox);
    const marker = access !== "hidden" && !isEditing && reviewMarkers?.get(key);

    const width = merge
      ? colMetrics.left(merge.endColumn + 1) - colMetrics.left(merge.startColumn)
      : colMetrics.width(column);
    const height = rowMetrics.top(merge ? merge.endRow + 1 : row + 1) - rowMetrics.top(row);

    const listOptions = !isEditing && !isCheckbox ? findListValidation(row, column) : null;
    const showFilterTrigger =
      !isEditing &&
      Boolean(autoFilter) &&
      row === autoFilter!.range.startRow &&
      column >= autoFilter!.range.startColumn &&
      column <= autoFilter!.range.endColumn;

    const pivotFilter = onPivotFilter && access !== "hidden" && !editing ? pivotFilters.get(key) : undefined;
    const linkRight = 3 + (listOptions || showFilterTrigger ? 20 : 0) + (marker ? 12 : 0);
    return (
      <div
        key={key}
        data-cell={key}
        data-access={access}
        className={`ss-grid__cell${inSelection ? " is-selected" : ""}${isActive ? " is-active" : ""}${isSpotlight ? " is-spotlight" : ""}${isCheckbox ? " is-checkbox-cell" : ""}`}
        style={{
          left: colMetrics.left(column),
          top: rowMetrics.top(row),
          width,
          height,
          ...cellStyle(row, column),
        }}
        title={access === "hidden" ? "无权查看此单元格" : content ? `${cellRef(row, column)}  ${content}` : cellRef(row, column)}
        onPointerDown={(event) => pointerDown(event, row, column)}
        onClick={marker && marker.length ? event => {
          if (event.detail > 1 || event.shiftKey || event.metaKey || event.ctrlKey ||
              (event.target as Element).closest("a,button,input,label,select,textarea")) return;
          if (!selection || selection.kind !== "cells" || selection.focus.row !== row || selection.focus.column !== column) return;
          setReviewTarget({ sheetId, row, column, cell: event.currentTarget, keyboard: false });
        } : undefined}
        onDoubleClick={() => {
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
        {inlineMedia}
        {marker && marker.length > 0 && <button type="button" className="ss-grid__review" aria-label={`查看批注 ${cellRef(row, column)}`}
          style={{ right: showFilterTrigger || listOptions ? 20 : 0 }} title={marker.length > 1 ? marker.length + " 条批注" : marker[0].text}
          onPointerDown={e => e.stopPropagation()} onDoubleClick={e => e.stopPropagation()}
          onKeyDown={event => event.stopPropagation()}
          onClick={event => {
            event.stopPropagation();
            if (marker.length === 1) onReview?.(marker[0].id, row, column);
            else setReviewTarget({ sheetId, row, column, cell: event.currentTarget.parentElement!, keyboard: true });
          }} />}
        {isEditing ? (
          <EditOverlay
            cellRef={cellRef(row, column)}
            onCommit={onEditCommit}
            onCancel={onEditCancel}
            onChange={onEditChange}
            initial={editingInitial ?? (cell?.formula ?? content)}
            saving={!canEdit}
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
        ) : (
          <>
            <span className={`ss-grid__value${link || internal ? " has-link" : ""}${computed?.type === "error" ? " ss-grid__error" : ""}`}
              style={{ paddingRight: link || internal ? linkRight + 18 : undefined, paddingLeft: inlineMedia || pivotFilter !== undefined ? 23 : undefined, boxSizing: "border-box" }}>
              {content}
            </span>
            {internal && <button type="button" className="ss-grid__link" style={{ right: linkRight }}
              aria-label={`跳转表内链接 ${cellRef(row, column)}`} aria-description={tip} title={(tip ? tip + "\n" : "") + "跳转到 " + (linkSheets?.find(s => s.id === internal.sheetId)?.name ?? "") + "!" + rangeRef(internal.range)}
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
        {listOptions && (
          <button
            type="button"
            className="ss-grid__dv-trigger"
            title="展开下拉选项"
            aria-label={`展开 ${cellRef(row, column)} 下拉选项`}
            disabled={!editable}
            onPointerDown={(event) => event.stopPropagation()}
            onClick={(event) => {
              event.stopPropagation();
              const rect = event.currentTarget.closest<HTMLElement>("[data-cell]")?.getBoundingClientRect();
              if (!rect) return;
              setOpenFilter(null);
              setOpenValidation((cur) =>
                cur && cur.row === row && cur.column === column
                  ? null
                  : {
                      row,
                      column,
                      x: Math.max(8, Math.min(rect.left, window.innerWidth - 180)),
                      y: Math.min(rect.bottom + 2, window.innerHeight - 220),
                      options: listOptions,
                    },
              );
            }}
          >
            <svg viewBox="0 0 12 12" width="10" height="10" aria-hidden="true">
              <path d="M2.5 4.2 6 7.8 9.5 4.2" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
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

  const renderColHeaderCell = (column: number) => (
    <div
      key={column}
      className={`ss-grid__colhead-cell${range && range.startColumn <= column && range.endColumn >= column && (selection?.kind === "column" || range.startRow === 0) ? " is-highlighted" : ""}`}
      role="columnheader"
      style={{ left: colMetrics.left(column), width: colMetrics.width(column), height: COL_HEADER_HEIGHT }}
      title={`第 ${columnToLabel(column)} 列` + (privateColumns?.includes(column) ? " · 隐私填写，内容仅填写者和文件所有者可见" : "")}
      data-col={column} data-private={privateColumns?.includes(column) || undefined}
      onClick={(event) => {
        event.stopPropagation();
        onSelectColumn(column);
        viewportRef.current?.focus();
      }}
      onContextMenu={(event) => {
        event.preventDefault();
        onSelectColumn(column);
        onColumnContextMenu?.(column, { x: event.clientX, y: event.clientY });
      }}
    >
      {privateColumns?.includes(column) && <svg aria-label="隐私填写已开启" width="13" height="13" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.5"><rect x="3" y="7" width="10" height="7" rx="2"/><path d="M5 7V5a3 3 0 0 1 6 0v2M8 10v2"/></svg>}
      {columnToLabel(column)}
      {onColumnContextMenu && <button className="ss-grid__col-menu" type="button" aria-label={columnToLabel(column) + " 列操作"} aria-haspopup="menu"
        onKeyDown={e => e.stopPropagation()} onClick={event => {
          event.stopPropagation();
          const rect = event.currentTarget.getBoundingClientRect();
          onSelectColumn(column);
          onColumnContextMenu(column, { x: rect.left, y: rect.bottom });
        }}><svg width="12" height="12" viewBox="0 0 12 12" aria-hidden="true"><path d="m3 4.5 3 3 3-3" stroke="currentColor" strokeWidth="1.5" fill="none"/></svg></button>}
      {canEdit && onResizeColumnWidth && (
        <span
          className="ss-grid__col-resize"
          title="拖动调整列宽，双击自适应"
          onPointerDown={(event) => startColResize(event, column)}
          onPointerMove={moveColResize}
          onPointerUp={endColResize}
          onClick={(event) => event.stopPropagation()}
          onDoubleClick={(event) => {
            event.stopPropagation();
            onAutoFitColumnWidth?.(column);
          }}
        />
      )}
    </div>
  );

  const renderRowHeaderCell = (row: number) => (
    <div
      key={row}
      className={`ss-grid__rowhead-cell${range && selection?.kind === "row" && range.startRow <= row && range.endRow >= row ? " is-highlighted" : ""}`}
      role="button"
      style={{ top: rowMetrics.top(row), height: rowMetrics.height(row), width: ROW_HEADER_WIDTH }}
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
      {row > 0 && rowMetrics.height(row - 1) === 0 && (
        <button
          type="button"
          className="ss-grid__unhide"
          title="显示上方隐藏行"
          aria-label="显示上方隐藏行"
          disabled={!canEdit}
          onClick={(event) => {
            event.stopPropagation();
            let first = row - 1;
            while (first > 0 && rowMetrics.height(first - 1) === 0) first--;
            onUnhideRows?.(first, row - 1);
          }}
        >
          ↕
        </button>
      )}
      {canEdit && onResizeRowHeight && (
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
  );

  const selectionBox = range ? selectionStyle(range, rowMetrics, colMetrics) : null;
  const fillPreviewBox = fillDragging && fillPreview ? selectionStyle(fillPreview, rowMetrics, colMetrics) : null;

  const filteredUniqueItems = useMemo(() => {
    const q = filterSearch.trim().toLowerCase();
    if (!q) return openFilterUniqueValues;
    return openFilterUniqueValues.filter((item) => item.label.toLowerCase().includes(q));
  }, [filterSearch, openFilterUniqueValues]);

  return (
    <div
      className={`ss-grid${showGridlines ? "" : " ss-grid--no-gridlines"}`}
      onPointerDownCapture={event => {
        if (!(event.target as Element).closest(".ss-grid-chart")) chartTools?.actions.current?.clear();
      }}
      onPointerMove={pointerMove}
      onPointerUp={pointerUp}
      onPointerCancel={() => {
        setDragging(false);
        fillStartRangeRef.current = null;
        setFillDragging(false);
        setFillPreview(null);
      }}
      data-paint-format={onSelectionEnd ? "true" : undefined}
    >
      <div
        className="ss-grid__corner"
        role="button"
        aria-label="全选"
        onClick={onSelectAll}
        onPointerDown={(event) => event.stopPropagation()}
      />

      {/* Column headers: frozen left + scrollable right */}
      <div className="ss-grid__colhead" role="row">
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
      <div className="ss-grid__rowhead">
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
      <div className="ss-grid__viewport" ref={viewportRef} tabIndex={0} onScroll={handleScroll}
        onKeyDown={event => {
          if (!active || !onCellContextMenu || event.target !== event.currentTarget) return;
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
          style={{ width: Math.max(colMetrics.totalWidth, chartExtent.width), height: Math.max(rowMetrics.top(totalRows), chartExtent.height) }}
        >
          {mainCells.map(({ row, column }) => renderCellNode(row, column))}
          {selectionBox && (
            <div className="ss-grid__selection" style={selectionBox}>
              {canEdit && onFillRange && (!accessAt || (range && accessAt(range.startRow, range.startColumn) !== "hidden")) && (
                <div
                  className="ss-grid__fill-handle"
                  title="拖动填充序列或公式"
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
            top: COL_HEADER_HEIGHT,
            left: ROW_HEADER_WIDTH + frozenWidth,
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
            {topFrozenCells.map(({ row, column }) => renderCellNode(row, column))}
          </div>
        </div>
      )}

      {freezeCols > 0 && (
        <div
          className="ss-grid__frozen-left"
          style={{
            top: COL_HEADER_HEIGHT + frozenHeight,
            left: ROW_HEADER_WIDTH,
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
            {leftFrozenCells.map(({ row, column }) => renderCellNode(row, column))}
          </div>
        </div>
      )}

      {freezeRows > 0 && freezeCols > 0 && (
        <div
          className="ss-grid__frozen-corner"
          style={{
            top: COL_HEADER_HEIGHT,
            left: ROW_HEADER_WIDTH,
            width: frozenWidth,
            height: frozenHeight,
          }}
        >
          {cornerFrozenCells.map(({ row, column }) => renderCellNode(row, column))}
        </div>
      )}

      {freezeRows > 0 && (
        <div className="ss-grid__freeze-row-line" style={{ top: COL_HEADER_HEIGHT + frozenHeight }} />
      )}
      {freezeCols > 0 && (
        <div className="ss-grid__freeze-col-line" style={{ left: ROW_HEADER_WIDTH + frozenWidth }} />
      )}

      {/* In-cell data validation dropdown */}
      {openValidation && (
        <>
          <div className="ss__ctxmenu-overlay" onPointerDown={() => setOpenValidation(null)} />
          <div
            className="ss-grid__dv-popover"
            role="listbox"
            aria-label="下拉选项"
            style={{ left: openValidation.x, top: openValidation.y }}
            onPointerDown={(event) => event.stopPropagation()}
          >
            {openValidation.options.map((opt) => (
              <button
                key={opt}
                type="button"
                role="option"
                className="ss-grid__dv-option"
                onClick={() => {
                  onPickValidationOption?.(openValidation.row, openValidation.column, opt);
                  setOpenValidation(null);
                }}
              >
                {opt}
              </button>
            ))}
          </div>
        </>
      )}

      {/* Per-column AutoFilter funnel popover */}
      {openFilter && (
        <>
          <div className="ss__ctxmenu-overlay" onPointerDown={() => setOpenFilter(null)} />
          <div
            className="ss-grid__filter-popover"
            role="dialog"
            aria-label={`筛选 ${columnToLabel(openFilter.column)} 列`}
            style={{ left: openFilter.x, top: openFilter.y }}
            onPointerDown={(event) => event.stopPropagation()}
          >
            <div className="ss-grid__filter-actions">
              <button
                type="button"
                onClick={() => {
                  onSortColumn?.(openFilter.column, "ascending");
                  setOpenFilter(null);
                }}
              >
                ↑ 升序排列
              </button>
              <button
                type="button"
                onClick={() => {
                  onSortColumn?.(openFilter.column, "descending");
                  setOpenFilter(null);
                }}
              >
                ↓ 降序排列
              </button>
            </div>
            <input
              type="search"
              className="ss-grid__filter-search"
              placeholder="搜索筛选值…"
              value={filterSearch}
              onChange={(event) => setFilterSearch(event.target.value)}
            />
            <div className="ss-grid__filter-list">
              <label className="ss-grid__filter-item ss-grid__filter-all">
                <input
                  type="checkbox"
                  checked={openFilterUniqueValues.length > 0 && openFilterUniqueValues.every((i) => filterChecked.has(i.label))}
                  onChange={(event) => {
                    if (event.target.checked) {
                      setFilterChecked(new Set(openFilterUniqueValues.map((i) => i.label)));
                    } else {
                      setFilterChecked(new Set());
                    }
                  }}
                />
                <span>全选（{openFilterUniqueValues.length}）</span>
              </label>
              {filteredUniqueItems.map((item) => (
                <label key={item.label} className="ss-grid__filter-item">
                  <input
                    type="checkbox"
                    checked={filterChecked.has(item.label)}
                    onChange={(event) => {
                      setFilterChecked((prev) => {
                        const next = new Set(prev);
                        if (event.target.checked) next.add(item.label);
                        else next.delete(item.label);
                        return next;
                      });
                    }}
                  />
                  <span>{item.label}</span>
                </label>
              ))}
              {filteredUniqueItems.length === 0 && <div className="ss-grid__filter-empty">无匹配值</div>}
            </div>
            <div className="ss-grid__filter-footer">
              <button
                type="button"
                onClick={() => {
                  onApplyColumnFilter?.(openFilter.column, null);
                  setOpenFilter(null);
                }}
              >
                清除筛选
              </button>
              <button
                type="button"
                className="is-primary"
                onClick={() => {
                  const picked = openFilterUniqueValues
                    .filter((item) => filterChecked.has(item.label))
                    .map((item) => item.raw);
                  if (picked.length === openFilterUniqueValues.length) {
                    onApplyColumnFilter?.(openFilter.column, null);
                  } else {
                    onApplyColumnFilter?.(openFilter.column, { type: "values", value: picked });
                  }
                  setOpenFilter(null);
                }}
              >
                确定
              </button>
            </div>
          </div>
        </>
      )}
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
  cellRef,
  onCommit,
  onCancel,
  onChange,
  initial,
  saving,
}: {
  cellRef: string;
  onCommit: (text: string) => void;
  onCancel: () => void;
  onChange?: (text: string) => void;
  initial: string;
  saving: boolean;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const composingRef = useRef(false);
  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);
  return (
    <input
      ref={inputRef}
      className="ss-grid__editor"
      defaultValue={initial}
      onChange={(event) => onChange?.(event.currentTarget.value)}
      readOnly={saving}
      data-cell-ref={cellRef}
      onBlur={() => onCommit(inputRef.current?.value ?? "")}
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
