import { startFileDownload } from "../interaction/fileDownload.js";
import { authFetch, EditorAccountBadge } from "../auth/index.js";
import { SpreadsheetImportReport } from "./SpreadsheetImportReport.js";
import { ImportRangeDialog } from "./ImportRangeDialog.js";
import { useArtifactVisit } from "../hooks/useArtifactVisit.js";
import { Select } from "@open-office/ui";
import { useSpreadsheetInputDraft } from "./useSpreadsheetInputDraft.js";
import { OfflineSyncPanel } from "../chrome/OfflineSyncPanel.js";
import { FloatingNoticeCard, FloatingNoticeStack, FloatingToast } from "../chrome/FloatingNotice.js";
import { SpreadsheetRowMenu, type RowMenuAction } from "./SpreadsheetRowMenu.js";
import { commitArtifactTitle } from "../interaction/artifactTitleCommits.js";
import { SmartTableDesk } from "./SmartTableDesk.js";
import { smartCommands } from "./smartTable.js";
import { CollectionDialog } from "../collection/CollectionDialog.js";
import { SpreadsheetPrivacy, useOwnerProtection, type PrivacyTarget } from "./SpreadsheetPrivacy.js";
import { SpreadsheetColumnMenu, type ColumnMenuAction } from "./SpreadsheetColumnMenu.js";
import { navigateMenu } from "./menuNavigation.js";
import { captureLinkTarget, linkAreaEditable, linkAreaSize, MAX_LINK_CELLS, type LinkTarget } from "./spreadsheetLinks.js";
import { SpreadsheetLinkDialog } from "./SpreadsheetLinkDialog.js";
import { SpreadsheetFunctionDialog } from "./SpreadsheetFunctionDialog.js";
import type { ChartGridActions } from "./SpreadsheetChartLayer.js";
import { SpreadsheetChartPanel } from "./SpreadsheetChartPanel.js";
import { pivotAt, splitsPivot } from "./pivotEngine.js";
import { SpreadsheetPivotDialog } from "./SpreadsheetPivotDialog.js";
import {
  RemoveDuplicatesDialog,
  SplitColumnDialog,
  SpreadsheetHistoryDrawer,
  SpreadsheetInfoDialog,
  SpreadsheetShortcutsDialog,
  SpreadsheetTemplatesDialog,
} from "./SpreadsheetDataDialogs.js";
import {
  type KeyboardEvent as ReactKeyboardEvent,
  type ReactNode,
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from "react";

import type {
  CellModel,
  CellStyle,
  ComparisonOperator,
  ConditionalFormatRule,
  DataValidationKind,
  FilterPredicate,
  GridRange,
  SheetModel,
} from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue, SpreadsheetGridCell } from "@open-office/schema/api";
import type { SemanticCommandInput } from "@open-office/sdk";
import { Popover, ThemeSwitcher, useThemeRuntime } from "@open-office/ui";
import { ChartBarIcon, CheckCircleIcon, ClockIcon, HamburgerIcon, HomeIcon, PlusIcon, RedoIcon, RefreshIcon, UndoIcon } from "../icons/index.js";

import { syncedRevision, useRevisionCopy } from "../hooks/useRevisionCopy.js";
import { SpreadsheetProtection, cellAccess, privateColumn, rangeEditable } from "./SpreadsheetProtection.js";
import { DocumentSharePanel, documentShareUrl } from "../chrome/DocumentSharePanel.js";
import { useArtifactTitleInput } from "../interaction/useArtifactTitleInput.js";
import { api, type ArtifactKind, type SpreadsheetPolicy } from "../api.js";
import { SpreadsheetFindPanel } from "./SpreadsheetFindPanel.js";
import { SpreadsheetReviews, useSpreadsheetReviews, type ReviewCell } from "./SpreadsheetReviews.js";
import { SpreadsheetGrid } from "./SpreadsheetGrid.js";
import { ToolbarModeMenu, useToolbarMode } from "../chrome/ToolbarModeMenu.js";
import { cellShiftGroups, SpreadsheetToolbar, valuesExportLabel, type SpreadsheetExport, type RibbonTab } from "./SpreadsheetToolbar.js";
import {
  matchFormulaAutocomplete,
  type FormulaEntry,
} from "./formulaCatalog.js";
import {
  buildCleanRangeCommands,
  buildMergeIdenticalCommands,
  buildRemoveDuplicatesCommands,
  buildSplitColumnCommands,
  buildSpreadsheetTemplateCommands,
  buildToggleCheckboxCommands,
  buildTransposeCommands,
  computeSelectionStats,
  SPREADSHEET_TEMPLATES,
  type SpreadsheetTemplateDescriptor,
} from "./spreadsheetDataTools.js";
import { spreadsheetConflictLabel, spreadsheetConflictPreview } from "./spreadsheetConflictPreview.js";
import { type ChartType, type SpreadsheetChartSpec } from "./chartEngine.js";
import { buildCloneSheetCommands } from "./spreadsheetDuplicate.js";
import {
  upsertChartCommand,
  deleteChartCommand,
  setRowLayoutCommand,
  autoSumTarget,
  sumFormula,
  upsertConditionalFormatCommand,
  deleteConditionalFormatCommand,
  cellRef,
  columnToLetters,
  clearRangeCommand,
  fillRangeCommand,
  pasteRangeCommand,
  formatRangeCommand,
  tableStyleCommands,
  createSheetCommand,
  deleteSheetCommand,
  deleteColumnsCommand,
  deleteRowsCommand,
  insertColumnsCommand,
  insertRowsCommand,
  shiftCellsCommand,
  type CellShift,
  mergeAlignment,
  borderPresetCommand,
  EMPTY_CELL_STYLE,
  mergeCellsCommand,
  mergeFill,
  mergeFontColor,
  mergeFontDecoration,
  mergeFontSize,
  mergeFontStyle,
  mergeNumberFormat,
  mergeVerticalAlignment,
  mergeWrap,
  renameSheetCommand,
  setCalculationModeCommand,
  setCellCommand,
  setAutoFilterCommand,
  upsertFilterColumnCommand,
  clearFilterColumnCommand,
  upsertDataValidationCommand,
  deleteDataValidationCommand,
  setCellFormulaCommand,
  setFreezePaneCommand,
  sortRangeCommand,
  toolbarStyleState,
  unmergeCellsCommand,
  type BorderPreset,
  type TableStylePreset,
  type TableStyleOptions,
  type CellStyleField,
} from "@open-office/spreadsheet-ui";
import {
  moveCell,
  mergedAnchor,
  projectClipboardRange,
  parseSpreadsheetClipboard,
  planSpreadsheetPaste, serializeSpreadsheetAreas, spreadsheetAreasOverlap, spreadsheetReadingOrder,
  selectionRange,
  type CellCoordinate,
  type CellSelection,
  type NavKey,
  type SpreadsheetClipboardProjection,
} from "@open-office/spreadsheet-ui";
import { useMediaPicker, type MediaKind } from "./SpreadsheetMedia.js";
import { useSpreadsheetSession } from "./useSpreadsheetSession.js";
import "./spreadsheet.css";

const DEFAULT_ROWS = 1200;

interface Props {
  policy?: SpreadsheetPolicy;
  id: string;
  title: string;
  importWarnings?: string[];
  onBack: () => void;
  onOpenArtifact?: (id: string, title: string, kind: ArtifactKind) => void;
}

function formatStatNumber(n: number): string {
  if (!Number.isFinite(n)) return "0";
  if (Number.isInteger(n)) return n.toLocaleString("zh-CN");
  return (Math.round(n * 100) / 100).toLocaleString("zh-CN", { maximumFractionDigits: 2 });
}

function inferUsedRange(cells: readonly CellModel[], media: SheetModel["metadata"]["media"] = []): GridRange | null {
  let minR = Infinity;
  let maxR = -1;
  let minC = Infinity;
  let maxC = -1;
  for (const c of cells) {
    if (c.value === undefined && !c.formula) continue;
    if (c.row < minR) minR = c.row;
    if (c.row > maxR) maxR = c.row;
    if (c.column < minC) minC = c.column;
    if (c.column > maxC) maxC = c.column;
  }
  for (const item of media) {
    if (item.relationship === "floatingImage") continue;
    minR = Math.min(minR, item.anchor.startRow);
    maxR = Math.max(maxR, item.anchor.endRow);
    minC = Math.min(minC, item.anchor.startColumn);
    maxC = Math.max(maxC, item.anchor.endColumn);
  }
  if (maxR < minR || maxC < minC) return null;
  return { startRow: minR, endRow: maxR, startColumn: minC, endColumn: maxC };
}

export function SpreadsheetStudio({ id, title, importWarnings, onBack, onOpenArtifact, policy }: Props) {
  const [showImportReport, setShowImportReport] = useState(true);
  const warnings = policy ? undefined : importWarnings;
  const { theme, themeLabel, toggleTheme } = useThemeRuntime();
  const darkTheme = theme.includes("dark");
  const session = useSpreadsheetSession(id, Boolean(policy), JSON.stringify(policy ?? {}));
  useArtifactVisit(id, !!session.model);
  const [linkTarget, setLinkTarget] = useState<LinkTarget | null>(null);
  const [panel, setPanel] = useState<"share" | "protect" | null>(null);
  const {
    model,
    revision,
    loading,
    saving,
    error,
    activeSheetId,
    setActiveSheetId,
    submit,
    submitHistory,
    projectRange,
    projectWindow,
    canUndo,
    canRedo,
    availableCapabilities: capabilities,
    capabilitiesLoaded,
  } = session;

  const [ownerProtection, setOwnerProtection] = useOwnerProtection(id, !policy);
  const [collectionOpen, openCollection] = useState(() => !policy && new URLSearchParams(location.search).get("collect") === id);
  useEffect(() => {
    const url = new URL(location.href);
    if (url.searchParams.get("collect") === id) {
      url.searchParams.delete("collect");
      history.replaceState(history.state, "", url);
    }
  }, [id]);
  const [privacyTarget, setPrivacyTarget] = useState<PrivacyTarget | null>(null);
  const protection = policy ?? ownerProtection;
  const resultSheet = Boolean(activeSheetId && protection?.collectionSheetId === activeSheetId);
  const hasPrivacy = Boolean(protection?.privateColumns?.length);
  const privateColumns = useMemo(() => protection?.privateColumns?.filter(c => c.sheetId === activeSheetId).map(c => c.column), [protection, activeSheetId]);
  const protectedWorkbook = hasPrivacy || Boolean(policy?.rules.length);
  const partialView = Boolean(policy && hasPrivacy) || Boolean(policy?.rules.some(r => r.defaultAccess === "hidden"));
  const restrictedSheet = Boolean(policy && privateColumns?.length) || Boolean(policy?.rules.some(r => r.sheetId === activeSheetId && r.defaultAccess !== "edit"));
  const availableCapabilities = useMemo(() => {
    if (!protectedWorkbook) return capabilities;
    const allowed = new Set(capabilities);
    if (hasPrivacy) {
      allowed.delete("spreadsheet.sortRange");
      allowed.delete("spreadsheet.history");
    }
    for (const command of ["upsertPivot", "detachPivot", "upsertMedia", "deleteMedia", "setSheetMetadata", "shiftCells", "insertRows", "deleteRows", "insertColumns", "deleteColumns", "renameSheet", "deleteSheet", "setCalculationMode"]) {
      allowed.delete("spreadsheet." + command);
    }
    if (restrictedSheet) for (const command of ["setRowLayout", "upsertChart", "deleteChart", "setFreezePane",
      "setAutoFilter", "upsertFilterColumn", "clearFilterColumn", "setRowDimensions", "setColumnDimensions",
      "upsertConditionalFormat", "deleteConditionalFormat", "upsertDataValidation", "deleteDataValidation"]) {
      allowed.delete("spreadsheet." + command);
    }
    return allowed;
  }, [capabilities, protectedWorkbook, restrictedSheet, hasPrivacy]);

  // Title editing & File menu
  const { value: docTitle, input: titleInput, acceptInitialTitle } = useArtifactTitleInput(
    id, title, "未命名表格", Boolean(policy), () => setMenuNotice("工作簿标题已更新"),
    message => session.reportError(message),
  );
  const [fileMenuOpen, setFileMenuOpen] = useState(false);

  const [extraRanges, setExtraRanges] = useState<GridRange[]>([]);
  useEffect(() => setExtraRanges([]), [id, activeSheetId]);
  const setSelection = useCallback((value: React.SetStateAction<CellSelection | null>) => {
    setExtraRanges([]);
    setPrimarySelection(value);
  }, []);
  const [selection, setPrimarySelection] = useState<CellSelection | null>({ kind: "cells", anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
  const [activeCell, setActiveCell] = useState<CellCoordinate>({ row: 0, column: 0 });
  const [editing, setEditing] = useState<CellCoordinate | null>(null);
  const [editingValue, setEditingValue] = useState("");
  const [formulaDraft, setFormulaDraft] = useState<{ sheetId: string; cell: CellCoordinate; value: string } | null>(null);
  const formulaDraftRef = useRef<typeof formulaDraft>(null);
  const formulaInputRef = useRef<HTMLInputElement>(null);
  const [importPicker,setImportPicker] = useState(false);
  const [acIndex, setAcIndex] = useState(0);
  const [acDismissed, setAcDismissed] = useState(false);

  const cellCommitInFlight = useRef(false);
  const inputDraft = useSpreadsheetInputDraft(id, session.offlineState.ownerId, session.fullModel, !policy && !loading && Boolean(session.fullModel));
  useEffect(() => {
    const draft = inputDraft.restored;
    if (!draft) return;
    setActiveSheetId(draft.sheetId);
    setActiveCell(draft.cell);
    setSelection({ kind: "cells", anchor: draft.cell, focus: draft.cell });
    setSearchDestination(draft.cell);
    if (draft.kind === "formula") {
      formulaDraftRef.current = draft;
      setFormulaDraft(draft);
    } else {
      setEditing(draft.cell);
      setEditingValue(draft.value);
      setEditingInitial(draft.value);
    }
  }, [inputDraft.restored, setActiveSheetId]);

  const [renameSheetId, setRenameSheetId] = useState<string | null>(null);
  const [sheetMenu, setSheetMenu] = useState<{ sheetId: string; x: number; y: number } | null>(null);
  const [tableStyleContext, setTableStyleContext] = useState<{ sheetId: string; range: GridRange; preset: TableStylePreset; options: TableStyleOptions } | null>(null);
  const [toolbarMode, changeToolbarMode] = useToolbarMode("agentbuff.sheet.toolbarMode");
  const [ribbonTab, setRibbonTab] = useState<RibbonTab>("home");
  const [searchDestination, setSearchDestination] = useState<CellCoordinate | null>(null);
  const [findReplaceOpen, setFindReplaceOpen] = useState(false);
  const [clipboardHasContent, setClipboardHasContent] = useState(false);
  const [editingInitial, setEditingInitial] = useState<string | null>(null);
  const [rowMenu, setRowMenu] = useState<{ x: number; y: number; startRow: number; endRow: number } | null>(null);
  const [colMenu, setColMenu] = useState<{ x: number; y: number; column: number } | null>(null);
  const [rowDialog, setRowDialog] = useState<{ type: "height" | "format" | "colWidth"; startRow: number; endRow: number; column?: number } | null>(null);
  const [rowInput, setRowInput] = useState("21");
  const [menuNotice, setMenuNotice] = useState("");
  const copiedCellsRef = useRef<SpreadsheetClipboardProjection[] | null>(null);
  const copiedTextRef = useRef<string | null>(null);
  const copiedValuesRef = useRef<SpreadsheetClipboardProjection[] | null>(null);
  const [contextMenu, setContextMenu] = useState<{ x: number; y: number; submenu?: string; cell: CellCoordinate } | null>(null);
  // Keep the actual menu bottom inside the window, even when a submenu
  // expands or the browser resizes while the context menu is open.
  const menuTop = `clamp(6px, ${contextMenu?.y ?? 0}px, 100dvh - 750px)`;
  const reviews = useSpreadsheetReviews(id, activeSheetId, true);
  const [paintStyle, setPaintStyle] = useState<CellStyle | null>(null);
  const [projectedCells, setProjectedCells] = useState<ReadonlyMap<string, CellModel>>(new Map());
  const [evaluatedValues, setEvaluatedValues] = useState<ReadonlyMap<string, SpreadsheetCalculatedValue>>(new Map());

  // Column widths per sheet (view geometry state)
  const [sheetColWidths, setSheetColWidths] = useState<Record<string, Map<number, number>>>({});

  // View preferences
  const [spotlight, setSpotlight] = useState(false);
  const [showFloatingImages, setShowFloatingImages] = useState(true);
  const [showCharts, setShowCharts] = useState(true);
  const [showGridlines, setShowGridlines] = useState(true);
  const [showFormulas, setShowFormulas] = useState(false);
  const [showZeroValues, setShowZeroValues] = useState(true);
  const [zoom, setZoom] = useState(100);

  // Dialogs & Side Panels
  const [functionDialogOpen, setFunctionDialogOpen] = useState(false);
  const chartGrid = useRef<ChartGridActions>(null);
  const [activeChartId, setActiveChartId] = useState<string | null>(null);
  const [chartPanelOpen, setChartPanelOpen] = useState(false);
  const [pivotDialogOpen, setPivotDialogOpen] = useState<false | "settings" | "filter">(false);
  const [splitDialogOpen, setSplitDialogOpen] = useState(false);
  const [dedupeDialogOpen, setDedupeDialogOpen] = useState(false);
  const [templatesOpen, setTemplatesOpen] = useState(false);
  const [infoOpen, setInfoOpen] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);
  const [nameRequest, setNameRequest] = useState(0);
  const [historyOpen, setHistoryOpen] = useState(false);
  const [historyBusy, setHistoryBusy] = useState(false);

  // Close topmost Spreadsheet modal on Escape regardless of focus location
  useEffect(() => {
    if (!panel && !functionDialogOpen && !pivotDialogOpen && !splitDialogOpen && !dedupeDialogOpen && !templatesOpen && !infoOpen && !shortcutsOpen) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape" || event.defaultPrevented) return;
      event.preventDefault();
      if (panel) setPanel(null);
      else if (shortcutsOpen) setShortcutsOpen(false);
      else if (infoOpen) setInfoOpen(false);
      else if (templatesOpen) setTemplatesOpen(false);
      else if (dedupeDialogOpen) setDedupeDialogOpen(false);
      else if (splitDialogOpen) setSplitDialogOpen(false);
      else if (pivotDialogOpen) setPivotDialogOpen(false);
      else if (functionDialogOpen) setFunctionDialogOpen(false);
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [panel, dedupeDialogOpen, functionDialogOpen, infoOpen, pivotDialogOpen, shortcutsOpen, splitDialogOpen, templatesOpen]);

  // Auto-clear transient notices
  useEffect(() => {
    if (!menuNotice) return;
    const timer = window.setTimeout(() => setMenuNotice(""), 4500);
    return () => window.clearTimeout(timer);
  }, [menuNotice]);

  useEffect(() => {
    setProjectedCells(new Map());
    setEvaluatedValues(new Map());
  }, [activeSheetId, revision]);

  const receiveProjectionCells = useCallback((cells: readonly SpreadsheetGridCell[], replace: boolean) => {
    setProjectedCells((current) => {
      const next = new Map(replace ? undefined : current);
      for (const cell of cells) {
        next.set(`${cell.address.row}:${cell.address.column}`, {
          row: cell.address.row,
          column: cell.address.column,
          ...(cell.value === undefined ? {} : { value: cell.value }),
          ...(cell.formula === undefined ? {} : { formula: cell.formula }),
          attrs: cell.attrs,
          ...(cell.style === undefined ? {} : { style: cell.style }),
        });
      }
      return next;
    });
  }, []);

  const sheet: SheetModel | null = useMemo(() => {
    if (!model || !activeSheetId) return null;
    const structure = model.sheets.find((candidate) => candidate.id === activeSheetId);
    return structure ? { ...structure, cells: [...projectedCells.values()] } : null;
  }, [activeSheetId, model, projectedCells]);

  const fullActiveSheetCells = useMemo(
    () => session.fullModel?.sheets.find((s) => s.id === activeSheetId)?.cells ?? [],
    [activeSheetId, session.fullModel],
  );

  const { bounds } = session;

  const cellsByCoordinate = useMemo(() => {
    const index = new Map<string, CellModel>();
    for (const cell of fullActiveSheetCells) index.set(`${cell.row}:${cell.column}`, cell);
    for (const cell of sheet?.cells ?? []) index.set(`${cell.row}:${cell.column}`, cell);
    return index;
  }, [fullActiveSheetCells, sheet]);

  const findCell = useCallback((row: number, column: number): CellModel | null => {
    return cellsByCoordinate.get(`${row}:${column}`) ?? null;
  }, [cellsByCoordinate]);

  const focusedCell = useMemo(
    () => mergedAnchor(selection?.kind === "cells" ? selection.anchor : activeCell, sheet?.metadata.mergedRanges ?? []),
    [activeCell, selection, sheet],
  );
  const focusedCellModel = findCell(focusedCell.row, focusedCell.column);
  const pivots = sheet?.metadata.pivots;
  const accessAt = useCallback((row: number, column: number) => {
    const access = cellAccess(policy, activeSheetId ?? "", row, column);
    return access === "edit" && (resultSheet || pivotAt(pivots, row, column)) ? "view" : access;
  }, [policy, activeSheetId, pivots, resultSheet]);
  const permission = accessAt(focusedCell.row, focusedCell.column);
  const reviewCell = contextMenu?.cell ?? focusedCell;
  const mediaPicker = useMediaPicker(id, session, setMenuNotice, () => setShowFloatingImages(true));
  const canManageMedia = !editing && availableCapabilities.has("spreadsheet.upsertMedia")
    && availableCapabilities.has("spreadsheet.deleteMedia");
  const insertMedia = canManageMedia && !mediaPicker.busy && accessAt(reviewCell.row, reviewCell.column) === "edit"
    ? (kind: MediaKind) => {
      setContextMenu(null);
      mediaPicker.open(kind, reviewCell);
    } : undefined;
  const range = useMemo(() => selectionRange(selection, bounds, sheet?.metadata.mergedRanges), [bounds, selection, sheet]);
  const mayWriteRange = useCallback((area: GridRange) => !!activeSheetId && !resultSheet &&
    rangeEditable(policy, activeSheetId, area, pivots), [activeSheetId, resultSheet, policy, pivots]);
  const areas = useMemo(() => range ? [...extraRanges, range] : [], [range, extraRanges]);
  const selectionWritable = !!range && areas.every(mayWriteRange);
  const checkWrite = useCallback((area: GridRange) => {
    if (mayWriteRange(area)) return true;
    setMenuNotice("目标区域包含只读或不可见的单元格，未修改任何内容。");
    return false;
  }, [mayWriteRange]);
  const checkAreas = useCallback(() => {
    if (!areas.length || !areas.every(checkWrite)) return false;
    if (spreadsheetAreasOverlap(areas)) {
      setMenuNotice("所选区域重叠，请重新选择互不重叠的区域。");
      return false;
    }
    return true;
  }, [areas,checkWrite]);
  const linkCell = findCell(reviewCell.row, reviewCell.column);
  const canLink = useMemo(() => {
    if (!activeSheetId || editing || selection?.kind !== "cells" || !range || !availableCapabilities.has("spreadsheet.setCellLink")) return false;
    // Oversized selections receive an explicit explanation on invocation, without enumerating them.
    return linkAreaSize(range) > MAX_LINK_CELLS || linkAreaEditable(range, (row, column) =>
      !privateColumns?.includes(column) && accessAt(row, column) === "edit" && findCell(row, column)?.attrs.widget !== "checkbox");
  }, [activeSheetId, editing, selection, range, availableCapabilities, privateColumns, accessAt, findCell]);
  const openLink = useCallback((picker: boolean) => {
    if (!canLink || !activeSheetId || !range) return;
    setContextMenu(null);
    if (linkAreaSize(range) > MAX_LINK_CELLS) {
      setMenuNotice("一次最多为 10,000 个单元格设置链接，请缩小选区。");
      return;
    }
    setLinkTarget(captureLinkTarget(activeSheetId, range, sheet?.metadata.mergedRanges ?? [], fullActiveSheetCells, revision, picker));
  }, [activeSheetId, canLink, fullActiveSheetCells, range, revision, sheet]);
  const addReview = !privateColumn(protection, activeSheetId ?? "", reviewCell.column) && cellAccess(policy, activeSheetId ?? "", reviewCell.row, reviewCell.column) === "edit" && activeSheetId && !editing ? () => {
    setContextMenu(null);
    reviews.show({ kind: "new", point: { sheetId: activeSheetId, row: reviewCell.row, column: reviewCell.column } });
  } : undefined;
  const locateReview = ({ sheetId, row, column }: ReviewCell) => {
    if (!model?.sheets.some(s => s.id === sheetId)) return;
    setActiveSheetId(sheetId);
    setActiveCell({ row, column });
    setSelection({ kind: "cells", anchor: { row, column }, focus: { row, column } });
    setSearchDestination({ row, column });
  };
  const activeLabel = cellRef(focusedCell.row, focusedCell.column);
  const activeFormula = focusedCellModel?.formula ?? "";
  const activeValue = focusedCellModel?.value;

  const formulaBarValue = formulaDraft?.value ?? (editing ? editingValue : (activeFormula || cellDisplayValue(activeValue)));
  const protectionRange = useMemo(() => ({
    startRow: range?.startRow ?? focusedCell.row, endRow: range?.endRow ?? focusedCell.row,
    startColumn: range?.startColumn ?? focusedCell.column, endColumn: range?.endColumn ?? focusedCell.column,
  }), [range?.startRow, range?.endRow, range?.startColumn, range?.endColumn, focusedCell.row, focusedCell.column]);

  // Formula autocomplete matches when user is editing in formula bar
  const formulaAutocomplete = useMemo(() => {
    if (!formulaDraft || acDismissed) return null;
    return matchFormulaAutocomplete(formulaDraft.value);
  }, [acDismissed, formulaDraft]);

  useEffect(() => {
    setAcIndex(0);
  }, [formulaAutocomplete?.prefix]);

  const applyAutocompleteEntry = useCallback((entry: FormulaEntry) => {
    const draft = formulaDraftRef.current;
    if (!draft) return;
    const match = matchFormulaAutocomplete(draft.value);
    const suffix = entry.snippet.endsWith("()") ? `${entry.name}()` : `${entry.name}(`;
    const nextValue = match
      ? `${draft.value.slice(0, match.tokenStart)}${suffix}`
      : entry.snippet;
    const nextDraft = { ...draft, value: nextValue };
    formulaDraftRef.current = nextDraft;
    setFormulaDraft(nextDraft);
    setAcDismissed(true);
    inputDraft.update("formula", nextDraft.sheetId, nextDraft.cell, nextValue);
    formulaInputRef.current?.focus();
  }, [inputDraft]);

  // Position the caret once, when React has committed the inserted snippet.
  // A later animation frame could overwrite a user's new selection or focus.
  const insertedFormula = useRef<typeof formulaDraft>(null);
  useLayoutEffect(() => {
    const inserted = insertedFormula.current;
    if (!inserted) return;
    insertedFormula.current = null;
    const field = formulaInputRef.current;
    if (!field || inserted !== formulaDraft) return;
    field.focus();
    field.setSelectionRange(inserted.value.length, inserted.value.length);
  }, [formulaDraft]);

  const insertFunctionFromCatalog = useCallback((entry: FormulaEntry) => {
    if (!activeSheetId || permission !== "edit") return;
    const nextValue = entry.snippet;
    const draft = { sheetId: activeSheetId, cell: { ...focusedCell }, value: nextValue };
    insertedFormula.current = draft;
    formulaDraftRef.current = draft;
    setFormulaDraft(draft);
    setAcDismissed(true);
    inputDraft.update("formula", draft.sheetId, draft.cell, draft.value);
  }, [activeSheetId, focusedCell, inputDraft, permission]);

  const currentStyle = useCallback((row: number, column: number): CellStyle => {
    return findCell(row, column)?.style ?? EMPTY_CELL_STYLE;
  }, [findCell]);

  const submitRangeFormat = useCallback((apply: (base: CellStyle) => CellStyle, fields: CellStyleField[]) => {
    if (!range || !activeSheetId || !checkAreas()) return;
    const target = apply(currentStyle(range.startRow, range.startColumn));
    void submit(areas.map(area => formatRangeCommand(activeSheetId, area, target, fields)));
  }, [activeSheetId, checkAreas, areas, currentStyle, range, submit]);

  const toggleBold = useCallback(() => {
    const base = currentStyle(focusedCell.row, focusedCell.column);
    const bold = !(base.font?.bold ?? false);
    submitRangeFormat((cell) => ({ ...cell, font: mergeFontStyle(cell.font, { bold }) }), ["fontBold"]);
  }, [currentStyle, focusedCell, submitRangeFormat]);

  const toggleItalic = useCallback(() => {
    const base = currentStyle(focusedCell.row, focusedCell.column);
    const italic = !(base.font?.italic ?? false);
    submitRangeFormat((cell) => ({ ...cell, font: mergeFontStyle(cell.font, { italic }) }), ["fontItalic"]);
  }, [currentStyle, focusedCell, submitRangeFormat]);

  const applyFill = useCallback((color: string | null) => {
    submitRangeFormat((cell) => ({ ...cell, fill: mergeFill(cell.fill, { background: color }) }), ["fillBackground"]);
  }, [submitRangeFormat]);

  const applyAlign = useCallback((horizontal: "left" | "center" | "right") => {
    submitRangeFormat((cell) => ({ ...cell, alignment: mergeAlignment(cell.alignment, { horizontal }) }), ["horizontalAlignment"]);
  }, [submitRangeFormat]);

  const selectCell = useCallback((row: number, column: number, extend: boolean, append = false) => {
    if (append && !editing && selection?.kind === "cells" && range) {
      if (areas.length >= 32) { setMenuNotice("一次最多选择 32 个区域。"); return; }
      setExtraRanges(areas);
      setPrimarySelection({ kind:"cells", anchor:{row,column}, focus:{row,column} });
      setActiveCell({row,column});
      return;
    }
    setEditing(null);
    if (extend && selection?.kind === "cells") {
      setPrimarySelection({ kind: "cells", anchor: selection.anchor, focus: { row, column } });
    } else if (extend && selection) {
      setSelection({ kind: "cells", anchor: focusedCell, focus: { row, column } });
    } else {
      setSelection({ kind: "cells", anchor: { row, column }, focus: { row, column } });
      setActiveCell({ row, column });
    }
  }, [focusedCell, selection, areas, editing, range, setSelection]);

  const selectRow = useCallback((row: number, extend = false) => {
    setEditing(null);
    setSelection((current) => ({ kind: "row", row: extend && current?.kind === "row" ? current.row : row, endRow: row }));
    setActiveCell({ row, column: 0 });
  }, []);

  const selectColumn = useCallback((column: number) => {
    setEditing(null);
    setSelection({ kind: "column", column });
    setActiveCell((current) => ({ row: current.row, column }));
  }, []);

  const selectAll = useCallback(() => {
    setEditing(null);
    setSelection({ kind: "all" });
  }, []);

  const activateCell = useCallback((row: number, column: number) => {
    if (accessAt(row, column) !== "edit") return;
    const cell = findCell(row, column);
    const text = cell?.formula ?? cellDisplayValue(cell?.value);
    setSelection({ kind: "cells", anchor: { row, column }, focus: { row, column } });
    setActiveCell({ row, column });
    setEditing({ row, column });
    setEditingValue(text);
    setEditingInitial(text);
  }, [findCell, accessAt]);

  const typeToEdit = useCallback((row: number, column: number, character: string) => {
    if (saving || accessAt(row, column) !== "edit") return;
    setSelection({ kind: "cells", anchor: { row, column }, focus: { row, column } });
    setActiveCell({ row, column });
    setEditing({ row, column });
    setEditingValue(character);
    setEditingInitial(character);
    if (activeSheetId) inputDraft.update("grid", activeSheetId, { row, column }, character);
  }, [saving, activeSheetId, inputDraft.update, accessAt]);

  const submitCellText = useCallback(async (sheetId: string, cell: CellCoordinate, text: string) => {
    const { row, column } = cell;
    const trimmed = text.trim();
    const existing = session.fullModel?.sheets.find((s) => s.id === sheetId)?.cells.find((c) => c.row === row && c.column === column);
    if (inputDraft.conflicted) {
      setMenuNotice("单元格已有远端修改，请先处理输入草稿冲突。");
      return false;
    }
    if (!trimmed) {
      return !existing || submit([clearRangeCommand(sheetId, { startRow: row, endRow: row, startColumn: column, endColumn: column }, "contents")]);
    }
    const tip = existing?.attrs.linkTooltip ? { linkTooltip: existing.attrs.linkTooltip } : {};
    const attrs = existing?.attrs.hyperlink ? { hyperlink: existing.attrs.hyperlink, ...tip }
      : existing?.attrs.internalLink ? { internalLink: existing.attrs.internalLink, ...tip } : {};
    if (privateColumn(protection, sheetId, column)) {
      if (trimmed.startsWith("=")) { setMenuNotice("隐私列仅支持直接填写内容，请勿使用公式。"); return false; }
      return submit([setCellCommand(sheetId, row, column, trimmed, attrs)]);
    }
    if (trimmed.startsWith("=")) {
      return existing?.formula === trimmed || submit([setCellFormulaCommand(sheetId, row, column, trimmed, attrs)]);
    }
    return submit([setCellCommand(sheetId, row, column, parseCellValue(trimmed), attrs)]);
  }, [session.fullModel, inputDraft.conflicted, submit, protection]);

  const commitEdit = useCallback(async (text: string) => {
    if (!editing || !activeSheetId || cellCommitInFlight.current) return;
    const target = editing;
    cellCommitInFlight.current = true;
    try {
      if (await submitCellText(activeSheetId, target, text)) {
        inputDraft.clearIf(activeSheetId, target, text);
        setEditing((current) => (current === target ? null : current));
      }
    } finally {
      cellCommitInFlight.current = false;
    }
  }, [activeSheetId, editing, submitCellText, inputDraft.clearIf]);

  const commitFormulaBar = useCallback(async () => {
    const draft = formulaDraftRef.current;
    if (!draft || cellCommitInFlight.current) return;
    cellCommitInFlight.current = true;
    try {
      if (await submitCellText(draft.sheetId, draft.cell, draft.value) && formulaDraftRef.current === draft) {
        inputDraft.clearIf(draft.sheetId, draft.cell, draft.value);
        formulaDraftRef.current = null;
        setFormulaDraft(null);
      }
    } finally {
      cellCommitInFlight.current = false;
    }
  }, [submitCellText, inputDraft.clearIf]);

  const handleFormulaBarKey = useCallback((event: ReactKeyboardEvent<HTMLInputElement>) => {
    if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
    if (formulaAutocomplete && formulaAutocomplete.entries.length > 0) {
      if (event.key === "ArrowDown") {
        event.preventDefault();
        setAcIndex((idx) => (idx + 1) % formulaAutocomplete.entries.length);
        return;
      }
      if (event.key === "ArrowUp") {
        event.preventDefault();
        setAcIndex((idx) => (idx - 1 + formulaAutocomplete.entries.length) % formulaAutocomplete.entries.length);
        return;
      }
      if (event.key === "Tab") {
        event.preventDefault();
        const picked = formulaAutocomplete.entries[acIndex] ?? formulaAutocomplete.entries[0];
        if (picked) applyAutocompleteEntry(picked);
        return;
      }
    }
    if (event.key === "Enter") {
      event.preventDefault();
      void commitFormulaBar();
    } else if (event.key === "Escape") {
      event.preventDefault();
      inputDraft.clear();
      formulaDraftRef.current = null;
      setFormulaDraft(null);
    }
  }, [acIndex, applyAutocompleteEntry, commitFormulaBar, formulaAutocomplete, inputDraft.clear]);

  // Clipboard access and confirmation of the previous local edit can finish
  // in either order. Keep the original target only while it remains current.
  const copySequence = useRef(0);
  // Never put collaboration identifiers on the system clipboard. A token
  // only correlates the immediate in-app paste with the acknowledged cut.
  const pendingCut = useRef<{id:string;revision:number;book:string}>();
  const clipboardGeneration = useRef(0);
  const internalClipboardOnly = useRef(false);
  useLayoutEffect(() => () => {
    clipboardGeneration.current++;
  }, [id, activeSheetId, selection, extraRanges, revision, editing, formulaDraft]);

  const clipboardTargetIsCurrent = useCallback(async (generation: number) => {
    const offline = session.offlineSession;
    // retry() shares the active flush. Its acknowledgement alone does not
    // advance the optimistic revision already shown in the grid.
    if (offline.readState().saving) await offline.retry();
    const latest = offline.readState();
    return generation === clipboardGeneration.current && latest.snapshot?.artifact.revision === revision
      && !latest.saving && !latest.conflicts;
  }, [revision, session.offlineSession]);

  const copySelection = useCallback(async (cut = false) => {
    if (spreadsheetAreasOverlap(areas)) { setMenuNotice("所选区域重叠，请重新选择互不重叠的区域。"); return false; }
    const ordered = spreadsheetReadingOrder(areas);
    const sequence = ++copySequence.current;
    pendingCut.current = undefined;
    const generation = clipboardGeneration.current;
    if (!range || !activeSheetId || (cut && !checkAreas())) return false;
    const cellCount = ordered.reduce((sum,a) => sum + (a.endRow-a.startRow+1)*(a.endColumn-a.startColumn+1), 0);
    if (cellCount > 100_000) {
      setMenuNotice("单次复制最多支持 100,000 个单元格");
      return false;
    }
    let windows: Awaited<ReturnType<typeof projectRange>>;
    try {
      windows = (await Promise.all(ordered.map(area => projectRange(activeSheetId, area)))).flat();
    } catch (reason) {
      setMenuNotice(reason instanceof Error ? reason.message : "复制失败，请重试");
      return false;
    }
    if (sequence !== copySequence.current) return false;
    const cells = windows.flatMap(window => window.cells);
    const calculated = new Map(windows.flatMap(window => Object.entries(window.values)));
    const lookup = new Map(cells.map((cell) => [`${cell.address.row}:${cell.address.column}`, {
      row: cell.address.row,
      column: cell.address.column,
      ...(cell.value === undefined ? {} : { value: cell.value }),
      ...(cell.formula === undefined ? {} : { formula: cell.formula }),
      attrs: cell.attrs,
      ...(cell.style === undefined ? {} : { style: cell.style }),
    }]));
    const projections = ordered.map(area => projectClipboardRange(area, (row, column) => lookup.get(`${row}:${column}`) ?? null));
    const text = serializeSpreadsheetAreas(projections);
    copiedCellsRef.current = projections;
    copiedTextRef.current = text;
    // Keep formula results from the same projection as the clipboard. A
    // later edit, cut or sheet switch must not change the pasted values.
    copiedValuesRef.current = projections.map((projection, index) => ({
      sourceOrigin: projection.sourceOrigin,
      rowCount: projection.rowCount, columnCount: projection.columnCount,
      cells: projection.cells.map(({ rowOffset, columnOffset, value, formula }) => {
        const result = calculated.get(`${ordered[index].startRow + rowOffset}:${ordered[index].startColumn + columnOffset}`);
        if (formula && result) value = result.type === "blank" ? null : result.type === "error" ? (result.value.code === "invalidReference" ? "#REF!" : result.value.code) : result.value;
        return { rowOffset, columnOffset, value, attrs: {} };
      }),
    }));
    internalClipboardOnly.current = true;
    setClipboardHasContent(true);
    try {
      if (!navigator.clipboard?.writeText) throw new Error("clipboard unavailable");
      await navigator.clipboard.writeText(text);
    } catch {
      if (sequence === copySequence.current) setMenuNotice("无法写入系统剪贴板，仍可在当前表格内粘贴");
      return false;
    }
    if (sequence !== copySequence.current) return false;
    internalClipboardOnly.current = false;
    if (cut) {
      const current = await clipboardTargetIsCurrent(generation);
      if (sequence !== copySequence.current) return false;
      if (!current) {
        setMenuNotice("选区或内容已变化，已复制原选区，未清除源单元格");
        return false;
      }
      const hasNotes = reviews.page?.threads.some(({anchor}) => anchor.sheetId === activeSheetId
        && ordered.some(area => anchor.row >= area.startRow && anchor.row <= area.endRow
          && anchor.column >= area.startColumn && anchor.column <= area.endColumn));
      const cutId = hasNotes && !hasPrivacy && !protection?.rules.length && ordered.length <= 256
        ? crypto.randomUUID() : undefined;
      const token = cutId ? {id:cutId,revision:revision+1,book:id} : undefined;
      pendingCut.current = token;
      const ok = await submit(ordered.map(area => clearRangeCommand(activeSheetId, area, "contents",cutId)));
      if (!ok && pendingCut.current === token) pendingCut.current = undefined;
      if (ok && hasNotes && !cutId) setMenuNotice("已剪切内容，受限区域或内嵌工作簿的批注保留在原位置。");
      return ok;
    }
    return true;
  }, [activeSheetId, checkAreas, clipboardTargetIsCurrent, projectRange, range, submit, areas, reviews.page, protection, hasPrivacy, revision, id]);

  const pasteClipboard = useCallback(async (mode: "all" | "values" | "formats" = "all") => {
    if (!activeSheetId) return;
    if (areas.length > 1 && !checkAreas()) return;
    const generation = clipboardGeneration.current;
    const sequence = copySequence.current;
    let source = mode === "values" ? copiedValuesRef.current : copiedCellsRef.current;
    try {
      const systemText = internalClipboardOnly.current ? undefined : await navigator.clipboard?.readText();
      if (sequence !== copySequence.current) return;
      if (systemText && systemText !== copiedTextRef.current) {
        pendingCut.current = undefined;
        const external = parseSpreadsheetClipboard(systemText);
        source = external ? [external] : null;
      }
    } catch {
      // Fallback to in-app projection.
    }
    if (!source || sequence !== copySequence.current) return;
    if (!await clipboardTargetIsCurrent(generation) || sequence !== copySequence.current) {
      setMenuNotice("选区或内容已变化，请重新选择粘贴位置");
      return;
    }
    let plans: ReturnType<typeof planSpreadsheetPaste>;
    try {
      plans = planSpreadsheetPaste(source, areas, focusedCell, bounds);
    } catch (error) {
      setMenuNotice(error instanceof Error ? error.message : "请重新选择粘贴目标");
      return;
    }
    if (!plans.every(plan => checkWrite(plan.area))) return;
    const cut = pendingCut.current;
    const transfer = cut && mode === "all" && source === copiedCellsRef.current;
    if (transfer && (cut.book !== id || cut.revision !== revision || plans.length !== source.length
      || plans.some((p,i) => p.source !== source![i]) || hasPrivacy || protection?.rules.length)) {
      setMenuNotice("工作簿或剪切区域已变化，未移动批注。可仅粘贴值或重新剪切。");
      return;
    }
    const ok = await submit(plans.map(({area,source}) =>
      pasteRangeCommand(activeSheetId, area.startRow, area.startColumn, source, mode,transfer ? cut.id : undefined)),
      "local", {retryOnConflict: !cut && plans.length === 1});
    if (ok && pendingCut.current === cut) pendingCut.current = undefined;
  }, [activeSheetId, bounds, checkAreas, checkWrite, clipboardTargetIsCurrent, focusedCell, submit, areas, hasPrivacy, protection, revision, id]);

  const clearAreas = useCallback((mode: "contents" | "formats" | "all") => {
    if (!activeSheetId || !checkAreas()) return;
    void submit(areas.map(area => clearRangeCommand(activeSheetId, area, mode)));
  }, [activeSheetId, areas, checkAreas, submit]);
  const clearSelection = useCallback(() => clearAreas("contents"), [clearAreas]);

  const cutSelection = useCallback(() => {
    void copySelection(true);
  }, [copySelection]);

  const toggleDecoration = useCallback((decoration: "strikethrough" | "underline") => {
    const base = currentStyle(focusedCell.row, focusedCell.column);
    const next = !(base.font?.[decoration] ?? false);
    submitRangeFormat(
      (cell) => mergeFontDecoration(cell, decoration, next),
      [decoration === "underline" ? "fontUnderline" : "fontStrikethrough"],
    );
  }, [currentStyle, focusedCell, submitRangeFormat]);

  const recalculate = useCallback(() => {
    session.recalculate();
    setMenuNotice("已请求重新计算当前工作簿");
  }, [session.recalculate]);

  const handleKeyDown = useCallback((event: ReactKeyboardEvent<HTMLElement>) => {
    // Portaled menus bubble through the sheet, but own their keyboard navigation.
    if (event.defaultPrevented || !event.currentTarget.contains(event.target as Node)) return;
    if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
    if (editing || rowMenu || colMenu || rowDialog || importPicker || functionDialogOpen || pivotDialogOpen || splitDialogOpen || dedupeDialogOpen || templatesOpen || infoOpen || shortcutsOpen) return;
    const target = event.target as HTMLElement;
    if (target.tagName === "INPUT" || target.tagName === "TEXTAREA" || target.tagName === "SELECT") return;
    if (target.closest("a")) return;
    if (target.closest("button") && ["Enter", " ", "Delete", "Backspace"].includes(event.key)) return;
    const mod = event.metaKey || event.ctrlKey;
    const lower = event.key.toLowerCase();
    if (event.key === "Escape" && extraRanges.length) { setExtraRanges([]); return; }
    if (event.key === "F9" && !mod && !event.shiftKey && !event.altKey) {
      event.preventDefault();
      recalculate();
      return;
    }
    // Some keyboard layouts produce a symbol for Option+M.
    if (mod && event.altKey && !event.shiftKey && (lower === "m" || event.code === "KeyM")) {
      if (addReview) {
        event.preventDefault();
        addReview();
      }
      return;
    }
    if (mod && lower === "k") {
      event.preventDefault();
      openLink(false);
      return;
    }
    if (mod && lower === "s") {
      event.preventDefault();
      const state = session.offlineSession.readState();
      setMenuNotice(state.conflicts ? "请先处理保存冲突" : state.saving ? "正在保存…"
        : state.pendingCount ? `${state.pendingCount} 项待同步` : state.offline ? "正在查看离线副本" : "所有更改已自动实时同步");
      return;
    }
    if (mod && event.key === "/") {
      event.preventDefault();
      setShortcutsOpen((open) => !open);
      return;
    }
    if (mod && (lower === "z" || lower === "y")) {
      event.preventDefault();
      const redo = lower === "y" || event.shiftKey;
      const pendingEdit = saving && !redo && session.offlineState.pendingCount > 0
        && session.offlineState.snapshot?.artifact.revision !== session.offlineState.committedSnapshot?.artifact.revision;
      const historyReady = !saving || session.offlineState.pendingCount === 0;
      if (!hasPrivacy && (pendingEdit || (historyReady && (redo ? canRedo : canUndo)))) void submitHistory(redo ? "redo" : "undo");
      return;
    }
    if (mod && lower === "c") {
      event.preventDefault();
      void copySelection();
      return;
    }
    if (mod && lower === "x") {
      event.preventDefault();
      cutSelection();
      return;
    }
    if (mod && lower === "v") {
      event.preventDefault();
      void pasteClipboard();
      return;
    }
    if (mod && lower === "f") {
      event.preventDefault();
      setFindReplaceOpen(true);
      return;
    }
    if (pivotAt(sheet?.metadata.pivots, focusedCell.row, focusedCell.column)
      && ((mod && ["b","i","u"].includes(lower)) || ["Delete", "Backspace"].includes(event.key))) {
      event.preventDefault();
      setMenuNotice("请通过透视表设置修改结果，或先转为普通区域");
      return;
    }
    if (mod && lower === "b") {
      event.preventDefault();
      toggleBold();
      return;
    }
    if (mod && lower === "i") {
      event.preventDefault();
      toggleItalic();
      return;
    }
    if (mod && lower === "u") {
      event.preventDefault();
      toggleDecoration("underline");
      return;
    }
    if (event.key === "Delete" || event.key === "Backspace") {
      if (range) {
        event.preventDefault();
        clearSelection();
      }
      return;
    }
    if (!mod && !event.altKey && event.key.length === 1 && event.key !== " ") {
      typeToEdit(focusedCell.row, focusedCell.column, event.key);
      return;
    }
    if (!mod && !event.altKey && event.key === " ") {
      event.preventDefault();
      typeToEdit(focusedCell.row, focusedCell.column, " ");
      return;
    }
    const navKey = navKeyFromEvent(event);
    if (navKey) {
      event.preventDefault();
      setEditing(null);
      let next = moveCell(focusedCell, navKey, bounds, 20, sheet?.metadata.mergedRanges);
      const hidden = new Set(sheet?.metadata.rowLayout?.filter((entry) => entry.hidden).map((entry) => entry.row));
      const step = navKey === "up" || navKey === "pageUp" ? -1 : 1;
      while (hidden.has(next.row) && next.row + step >= 0 && next.row + step < bounds.rows) next = { ...next, row: next.row + step };
      if (hidden.has(next.row)) return;
      setSearchDestination(next);
      setActiveCell(next);
      setSelection({ kind: "cells", anchor: next, focus: next });
    }
  }, [
    extraRanges, recalculate, bounds, canRedo, canUndo, hasPrivacy, openLink, addReview, clearSelection, colMenu, copySelection, cutSelection,
    dedupeDialogOpen, editing, focusedCell, importPicker, functionDialogOpen, infoOpen, pasteClipboard,
    pivotDialogOpen, range, rowDialog, rowMenu, saving, sheet, shortcutsOpen, splitDialogOpen,
    session.offlineState, submitHistory, templatesOpen, toggleBold, toggleDecoration, toggleItalic, typeToEdit,
  ]);

  const freezeActive = sheet?.metadata.freeze;
  const isFrozen = (freezeActive?.rows ?? 0) > 0 || (freezeActive?.columns ?? 0) > 0;

  const toggleFreeze = useCallback(() => {
    if (!activeSheetId) return;
    const rows = focusedCell.row > 0 ? focusedCell.row : (focusedCell.column > 0 ? 0 : 1);
    const columns = focusedCell.column > 0 ? focusedCell.column : 0;
    const next = isFrozen ? { rows: 0, columns: 0 } : { rows, columns };
    void submit([setFreezePaneCommand(activeSheetId, next.rows, next.columns)]);
  }, [activeSheetId, focusedCell, isFrozen, submit]);

  const applyFreezePreset = useCallback((mode: "topRow" | "firstCol" | "atSelection" | "unfreeze") => {
    if (!activeSheetId) return;
    const next =
      mode === "topRow"
        ? { rows: 1, columns: 0 }
        : mode === "firstCol"
          ? { rows: 0, columns: 1 }
          : mode === "atSelection"
            ? { rows: focusedCell.row > 0 ? focusedCell.row : 1, columns: focusedCell.column }
            : { rows: 0, columns: 0 };
    void submit([setFreezePaneCommand(activeSheetId, next.rows, next.columns)]);
  }, [activeSheetId, focusedCell, submit]);

  const canMerge = useMemo(() => {
    if (!range || !sheet) return false;
    if (range.startRow === range.endRow && range.startColumn === range.endColumn) return false;
    const overlaps = (a: GridRange, b: GridRange) =>
      a.startRow <= b.endRow && a.endRow >= b.startRow && a.startColumn <= b.endColumn && a.endColumn >= b.startColumn;
    return !sheet.metadata.mergedRanges.some(
      (mergedRange) =>
        overlaps(mergedRange, range) &&
        !(
          mergedRange.startRow === range.startRow &&
          mergedRange.startColumn === range.startColumn &&
          mergedRange.endRow === range.endRow &&
          mergedRange.endColumn === range.endColumn
        ),
    );
  }, [range, sheet]);

  const activeCellInsideMerge = useMemo(() => {
    if (!sheet || !range) return null;
    return (
      sheet.metadata.mergedRanges.find(
        (mergedRange) =>
          range.startRow >= mergedRange.startRow &&
          range.startColumn >= mergedRange.startColumn &&
          range.endRow <= mergedRange.endRow &&
          range.endColumn <= mergedRange.endColumn,
      ) ?? null
    );
  }, [range, sheet]);

  const toggleMerge = useCallback(() => {
    if (!sheet || !activeSheetId || !range) return;
    const targetMerge = activeCellInsideMerge;
    if (targetMerge) {
      void submit([unmergeCellsCommand(activeSheetId, targetMerge)]);
      return;
    }
    if (canMerge) void submit([mergeCellsCommand(activeSheetId, range)]);
  }, [activeCellInsideMerge, activeSheetId, canMerge, range, sheet, submit]);

  const shiftCells = activeSheetId && range && selection?.kind === "cells" && !editing && !saving && permission === "edit" &&
    !formulaDraft && availableCapabilities.has("spreadsheet.shiftCells")
    ? (direction: CellShift) => {
      setContextMenu(null);
      if (!checkAreas()) return;
      // Shift from the bottom/right so original coordinates stay valid within the batch.
      const vertical = direction === "down" || direction === "up";
      const ordered = [...areas].sort((a,b) => vertical ? b.startRow-a.startRow : b.startColumn-a.startColumn);
      void submit(ordered.map(area => shiftCellsCommand(activeSheetId, area, direction)));
    } : undefined;
  const rowForDelete = selection?.kind === "row" ? selection.row : focusedCell.row;
  const columnForDelete = selection?.kind === "column" ? selection.column : focusedCell.column;
  const insertRow = useCallback((at: number, count = 1) => {
    if (activeSheetId) void submit([insertRowsCommand(activeSheetId, at, count)]);
  }, [activeSheetId, submit]);
  const deleteRow = useCallback((at: number, count = 1) => {
    if (activeSheetId) void submit([deleteRowsCommand(activeSheetId, at, count)]);
  }, [activeSheetId, submit]);
  const insertColumn = useCallback((at: number, count = 1) => {
    if (activeSheetId) void submit([insertColumnsCommand(activeSheetId, at, count)]);
  }, [activeSheetId, submit]);
  const deleteColumn = useCallback((at: number, count = 1) => {
    if (activeSheetId) void submit([deleteColumnsCommand(activeSheetId, at, count)]);
  }, [activeSheetId, submit]);

  const applyFontSize = useCallback((size: number) => {
    submitRangeFormat((cell) => mergeFontSize(cell, size), ["fontSize"]);
  }, [submitRangeFormat]);

  const applyFontColor = useCallback((color: string | null) => {
    submitRangeFormat((cell) => mergeFontColor(cell, color), ["fontColor"]);
  }, [submitRangeFormat]);

  const applyVerticalAlign = useCallback((vertical: "top" | "middle" | "bottom") => {
    submitRangeFormat((cell) => mergeVerticalAlignment(cell, vertical), ["verticalAlignment"]);
  }, [submitRangeFormat]);

  const toggleWrap = useCallback(() => {
    const wrap = !(currentStyle(focusedCell.row, focusedCell.column).alignment?.wrap ?? false);
    submitRangeFormat((cell) => mergeWrap(cell, wrap), ["wrap"]);
  }, [currentStyle, focusedCell, submitRangeFormat]);

  const applyNumberFormat = useCallback((format: string) => {
    submitRangeFormat((cell) => mergeNumberFormat(cell, format), ["numberFormat"]);
  }, [submitRangeFormat]);

  const clearSelectionContents = useCallback(() => {
    if (extraRanges.length) return clearAreas("contents");
    if (!activeSheetId || !range || !checkWrite(range)) return;
    const hasContent = [...cellsByCoordinate.values()].some(
      (cell) =>
        cell.row >= range.startRow && cell.row <= range.endRow &&
        cell.column >= range.startColumn && cell.column <= range.endColumn &&
        ((cell.value !== undefined && cell.value !== null) || cell.formula !== undefined),
    );
    if (!hasContent) return;
    void submit([clearRangeCommand(activeSheetId, range, "contents")]);
  }, [activeSheetId, cellsByCoordinate, checkWrite, range, submit, clearAreas, extraRanges]);

  const clearSelectionFormatting = useCallback(() => {
    if (extraRanges.length) return clearAreas("formats");
    if (!activeSheetId || !range || !checkWrite(range)) return;
    const hasStyled = [...cellsByCoordinate.values()].some(
      (cell) =>
        cell.row >= range.startRow && cell.row <= range.endRow &&
        cell.column >= range.startColumn && cell.column <= range.endColumn &&
        cell.style !== undefined && cell.style !== null,
    );
    if (!hasStyled) return;
    void submit([clearRangeCommand(activeSheetId, range, "formats")]);
  }, [activeSheetId, cellsByCoordinate, checkWrite, range, submit, clearAreas, extraRanges]);

  const sortSelection = useCallback((direction: "ascending" | "descending", overrideColumn?: number, overrideRange?: GridRange) => {
    if (!activeSheetId) return;
    if (hasPrivacy) { setMenuNotice("开启隐私填写期间无法排序。"); return; }
    let targetRange = overrideRange ?? range;
    if (!targetRange) return;
    const col = overrideColumn ?? focusedCell.column;
    if (!overrideRange && targetRange.startRow === targetRange.endRow && targetRange.startColumn === targetRange.endColumn) {
      const used = inferUsedRange(fullActiveSheetCells, sheet?.metadata.media);
      if (used && used.endRow > used.startRow && col >= used.startColumn && col <= used.endColumn) {
        const topVal = findCell(used.startRow, col)?.value;
        const nextVal = findCell(used.startRow + 1, col)?.value;
        const skipHeader = typeof topVal === "string" && typeof nextVal === "number";
        targetRange = skipHeader ? { ...used, startRow: used.startRow + 1 } : used;
      }
    }
    void submit([sortRangeCommand(activeSheetId, targetRange, [{ column: col, direction }])]);
  }, [activeSheetId, findCell, focusedCell.column, fullActiveSheetCells, range, sheet?.metadata.media, submit, hasPrivacy]);

  const autoSumSelection = useCallback(() => {
    if (!activeSheetId || !sheet || !range) return;
    const numericAt = (row: number, column: number) => typeof findCell(row, column)?.value === "number";
    const target = autoSumTarget(range, numericAt);
    if (!target) return;
    void submit([setCellFormulaCommand(activeSheetId, target.row, target.column, sumFormula(target.range))]);
  }, [activeSheetId, findCell, range, sheet, submit]);

  const togglePaintFormat = useCallback(() => {
    setPaintStyle((current) => (current ? null : currentStyle(focusedCell.row, focusedCell.column)));
  }, [currentStyle, focusedCell]);

  useEffect(() => { setPaintStyle(null); }, [activeSheetId]);
  useEffect(() => {
    if (!paintStyle) return;
    const cancel = (event: KeyboardEvent) => {
      if (event.key === "Escape") setPaintStyle(null);
    };
    window.addEventListener("keydown", cancel);
    return () => window.removeEventListener("keydown", cancel);
  }, [paintStyle]);

  // Conditional Formatting
  const applyConditionalFormat = useCallback(
    ({
      id: ruleId,
      threshold,
      operator = "greaterThan",
      background = "#fff1f0",
      color = "#f53f3f",
    }: {
      id: string;
      threshold: number;
      operator?: ComparisonOperator;
      background?: string;
      color?: string;
    }) => {
      if (!activeSheetId || !range) return;
      void submit([
        upsertConditionalFormatCommand(activeSheetId, {
          id: ruleId,
          range,
          predicate: { type: "cellIs", value: { operator, value: threshold } },
          style: {
            numberFormat: null,
            font: { family: null, size: null, bold: true, italic: false, strikethrough: false, underline: false, color },
            fill: { foreground: null, background },
            alignment: null,
            borders: null,
          },
        }),
      ]);
    },
    [activeSheetId, range, submit],
  );

  const upsertConditionalRule = useCallback((rule: Omit<ConditionalFormatRule, "range">) => {
    if (!activeSheetId || !range) return;
    void submit([upsertConditionalFormatCommand(activeSheetId, { ...rule, range })]);
  }, [activeSheetId, range, submit]);

  const highlightDuplicates = useCallback(() => {
    if (!activeSheetId || !range) return;
    const topLeft = cellRef(range.startRow, range.startColumn);
    const absRange = `$${columnToLetters(range.startColumn)}$${range.startRow + 1}:$${columnToLetters(range.endColumn)}$${range.endRow + 1}`;
    upsertConditionalRule({
      id: `cf-dup-${Date.now()}`,
      predicate: { type: "formula", value: `=COUNTIF(${absRange},${topLeft})>1` },
      style: {
        numberFormat: null,
        font: { family: null, size: null, bold: true, italic: false, strikethrough: false, underline: false, color: "#d25f00" },
        fill: { foreground: null, background: "#fff7e8" },
        alignment: null,
        borders: null,
      },
    });
    setMenuNotice("已应用高亮重复值条件格式");
  }, [activeSheetId, range, upsertConditionalRule]);

  const highlightBlanks = useCallback(() => {
    if (!activeSheetId || !range) return;
    const topLeft = cellRef(range.startRow, range.startColumn);
    upsertConditionalRule({
      id: `cf-blank-${Date.now()}`,
      predicate: { type: "formula", value: `=ISBLANK(${topLeft})` },
      style: {
        numberFormat: null,
        font: { family: null, size: null, bold: false, italic: false, strikethrough: false, underline: false, color: "#165dff" },
        fill: { foreground: null, background: "#e8f3ff" },
        alignment: null,
        borders: null,
      },
    });
    setMenuNotice("已应用高亮空值条件格式");
  }, [activeSheetId, range, upsertConditionalRule]);

  const removeConditionalFormat = useCallback((ruleId: string) => {
    if (!activeSheetId) return;
    void submit([deleteConditionalFormatCommand(activeSheetId, ruleId)]);
  }, [activeSheetId, submit]);

  const conditionalFormatRules = useMemo(() => {
    if (!sheet) return [];
    const opLabels: Record<string, string> = {
      greaterThan: "大于",
      lessThan: "小于",
      equal: "等于",
      notEqual: "不等于",
      greaterThanOrEqual: "大于或等于",
      lessThanOrEqual: "小于或等于",
    };
    return sheet.metadata.conditionalFormats.map((rule) => {
      if (rule.predicate.type === "cellIs") {
        const value = rule.predicate.value?.value != null ? Number(rule.predicate.value.value) : Number.NaN;
        const operator = String(rule.predicate.value?.operator ?? "?");
        return {
          id: rule.id,
          operator,
          value,
          summary: `${opLabels[operator] ?? operator} ${rule.predicate.value?.value ?? ""}`,
        };
      }
      if (rule.predicate.type === "formula") {
        return { id: rule.id, operator: "formula", value: Number.NaN, summary: `公式 ${rule.predicate.value}` };
      }
      return { id: rule.id, operator: "colorScale", value: Number.NaN, summary: `色阶 (${rule.predicate.value.min} → ${rule.predicate.value.max})` };
    });
  }, [sheet]);

  // Filtering & Data Validation
  const filterActive = sheet?.metadata.autoFilter !== null && sheet?.metadata.autoFilter !== undefined;
  const filterRule = useMemo(() => {
    const rule = sheet?.metadata.autoFilter?.columns.find((entry) => entry.column === focusedCell.column);
    return rule ? { column: rule.column, label: `${columnToLetters(rule.column)} 列` } : null;
  }, [focusedCell.column, sheet]);

  const applyFilterRule = useCallback((type: "contains" | "equals" | "greaterThan" | "lessThan", rawValue: string) => {
    if (!activeSheetId || !range || !sheet) return;
    const value = rawValue.trim();
    if (!value) return;
    let predicate: FilterPredicate;
    if (type === "contains") predicate = { type, value };
    else if (type === "equals") {
      const number = Number(value);
      const normalized = value === "true" ? true : value === "false" ? false : Number.isFinite(number) ? number : value;
      predicate = { type, value: normalized };
    } else {
      const number = Number(value);
      if (!Number.isFinite(number)) {
        session.reportError("大于/小于筛选需要有效数字。");
        return;
      }
      predicate = { type, value: number };
    }
    const existing = sheet.metadata.autoFilter;
    const isSingleCell = range.startRow === range.endRow && range.startColumn === range.endColumn;
    const inferredRange = isSingleCell ? (inferUsedRange(fullActiveSheetCells) ?? range) : range;
    const commands = existing ? [] : [setAutoFilterCommand(activeSheetId, inferredRange)];
    const effectiveFilterRange = existing ? existing.range : inferredRange;
    if (focusedCell.column < effectiveFilterRange.startColumn || focusedCell.column > effectiveFilterRange.endColumn) {
      session.reportError("当前列不在已启用的筛选范围内，请先关闭筛选并重新选择范围。");
      return;
    }
    commands.push(upsertFilterColumnCommand(activeSheetId, focusedCell.column, predicate));
    void submit(commands);
  }, [activeSheetId, focusedCell.column, fullActiveSheetCells, range, session, sheet, submit]);

  const applyColumnFilterPopover = useCallback((column: number, predicate: FilterPredicate | null) => {
    if (!activeSheetId) return;
    if (!predicate) {
      void submit([clearFilterColumnCommand(activeSheetId, column)]);
    } else {
      void submit([upsertFilterColumnCommand(activeSheetId, column, predicate)]);
    }
  }, [activeSheetId, submit]);

  const clearFilterRule = useCallback(() => {
    if (!activeSheetId || !filterRule) return;
    void submit([clearFilterColumnCommand(activeSheetId, filterRule.column)]);
  }, [activeSheetId, filterRule, submit]);

  const dataValidationRules = useMemo(() => {
    const names: Record<DataValidationKind["type"], string> = {
      list: "列表", wholeNumber: "整数范围", decimal: "小数范围", date: "日期序列范围", customFormula: "自定义公式",
    };
    return (sheet?.metadata.dataValidations ?? []).map((rule) => ({
        id: rule.id,
        label: `${cellRef(rule.range.startRow, rule.range.startColumn)}:${cellRef(rule.range.endRow, rule.range.endColumn)} · ${names[rule.kind.type]}`,
    }));
  }, [sheet]);

  const applyDataValidation = useCallback((input: { type: DataValidationKind["type"]; first: string; second: string; allowBlank: boolean; errorMessage: string }) => {
    if (!activeSheetId || !range) return;
    let kind: DataValidationKind;
    if (input.type === "customFormula") {
      const formula = input.first.trim();
      if (!formula.startsWith("=") || !formula.slice(1).trim()) {
        session.reportError("请输入以等号开头的验证公式，例如 =A1>0。");
        return;
      }
      kind = { type: "customFormula", value: formula };
    } else if (input.type === "list") {
      const values = input.first.split(/[,，]/).map((value) => value.trim()).filter(Boolean);
      if (!values.length) {
        session.reportError("列表验证至少需要一个允许值。");
        return;
      }
      kind = { type: "list", value: values };
    } else {
      const min = Number(input.first);
      const max = Number(input.second);
      if (!Number.isFinite(min) || !Number.isFinite(max) || min > max) {
        session.reportError("验证范围需要有效数字，且最小值不能大于最大值。");
        return;
      }
      if (input.type === "wholeNumber" && (!Number.isInteger(min) || !Number.isInteger(max))) {
        session.reportError("整数验证的上下限必须是整数。");
        return;
      }
      kind = input.type === "date"
        ? { type: "date", value: { min_serial: min, max_serial: max } }
        : { type: input.type, value: { min, max } };
    }
    const ruleId = `validation-${crypto.randomUUID()}`;
    void submit([
      upsertDataValidationCommand(activeSheetId, {
        id: ruleId,
        range,
        kind,
        allowBlank: input.allowBlank,
        errorMessage: input.errorMessage.trim() || null,
      }),
    ]);
  }, [activeSheetId, range, session, submit]);

  const quickDropdownValidation = useCallback(() => {
    if (!activeSheetId || !range) return;
    void submit([
      upsertDataValidationCommand(activeSheetId, {
        id: `dropdown-${Date.now()}`,
        range,
        kind: { type: "list", value: ["未开始", "进行中", "已完成", "已延期"] },
        allowBlank: true,
        errorMessage: "请从下拉列表中选择有效选项",
      }),
    ]);
    setMenuNotice("已为选区添加下拉选项（可在“数据 → 数据验证”中自定义）");
  }, [activeSheetId, range, submit]);

  const removeDataValidation = useCallback((ruleId: string) => {
    if (!activeSheetId) return;
    void submit([deleteDataValidationCommand(activeSheetId, ruleId)]);
  }, [activeSheetId, submit]);

  const toggleFilter = useCallback(() => {
    if (!activeSheetId) return;
    const inferred = inferUsedRange(fullActiveSheetCells);
    const isSingleCell = range && range.startRow === range.endRow && range.startColumn === range.endColumn;
    const filterRange = !isSingleCell && range
      ? range
      : inferred ?? (sheet ? { startRow: 0, startColumn: 0, endRow: Math.max(0, sheet.metadata.rowCount ?? 1) - 1, endColumn: Math.max(0, sheet.metadata.columnCount ?? 1) - 1 } : null);
    void submit([setAutoFilterCommand(activeSheetId, filterActive ? null : filterRange)]);
  }, [activeSheetId, filterActive, fullActiveSheetCells, range, sheet, submit]);

  // Formatting helpers
  const applyFontFamily = useCallback((family: string) => {
    submitRangeFormat((cell) => ({ ...cell, font: mergeFontStyle(cell.font, { family }) }), ["fontFamily"]);
  }, [submitRangeFormat]);

  const applyBorderPreset = useCallback((preset: BorderPreset) => {
    if (range && activeSheetId) void submit([borderPresetCommand(activeSheetId, range, preset)]);
  }, [activeSheetId, range, submit]);

  const replaceMatches = useCallback(async (cells: CellModel[], search: string, replacement: string, matchCase: boolean, exact: boolean) => {
    if (!activeSheetId || !search) return false;
    const escaped = search.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const pattern = new RegExp(escaped, matchCase ? "g" : "gi");
    return submit(
      cells.map((cell) => {
        const command = setCellCommand(
          activeSheetId,
          cell.row,
          cell.column,
          exact ? replacement : String(cell.value).replace(pattern, () => replacement),
        );
        return { ...command, payload: { ...command.payload, attrs: cell.attrs } };
      }),
    );
  }, [activeSheetId, submit]);

  // Grid interactive callbacks (Auto-Fill, Checkboxes, Validation Dropdown, Column Widths)
  const handleFillRange = useCallback((source: GridRange, destination: GridRange) => {
    if (!activeSheetId) return;
    void submit([fillRangeCommand(activeSheetId, source, activeSheetId, destination)]);
  }, [activeSheetId, submit]);

  const handleToggleCheckbox = useCallback(
    (row: number, column: number, checked: boolean, existingAttrs: Record<string, unknown>) => {
      if (!activeSheetId) return;
      void submit([
        {
          typeId: "spreadsheet.setCell",
          payload: {
            type: "setCell",
            sheetId: activeSheetId,
            row,
            column,
            value: checked,
            formula: null,
            attrs: { ...existingAttrs, widget: "checkbox" },
          },
        },
      ]);
    },
    [activeSheetId, submit],
  );

  const handlePickValidationOption = useCallback((row: number, column: number, value: string) => {
    if (!activeSheetId) return;
    const attrs = findCell(row, column)?.attrs;
    void submit([setCellCommand(activeSheetId, row, column, value, attrs)]);
  }, [activeSheetId, findCell, submit]);

  const handleResizeColumnWidth = useCallback((column: number, widthPx: number) => {
    if (!activeSheetId) return;
    setSheetColWidths((prev) => {
      const next = new Map(prev[activeSheetId] ?? []);
      next.set(column, Math.max(44, Math.min(520, Math.round(widthPx))));
      return { ...prev, [activeSheetId]: next };
    });
  }, [activeSheetId]);

  const handleAutoFitColumnWidth = useCallback((column: number) => {
    if (!activeSheetId) return;
    let maxChars = 6;
    for (const cell of cellsByCoordinate.values()) {
      if (cell.column !== column) continue;
      const comp = evaluatedValues.get(`${cell.row}:${cell.column}`);
      const raw = cell.formula
        ? (comp && comp.type !== "blank" && comp.type !== "error" ? comp.value : "")
        : cell.value;
      const text = raw == null ? "" : String(raw);
      let weighted = 0;
      for (const ch of text) weighted += ch.charCodeAt(0) > 127 ? 1.85 : 1;
      if (weighted > maxChars) maxChars = weighted;
    }
    const targetPx = Math.max(84, Math.min(360, Math.ceil(maxChars * 8.5 + 24)));
    handleResizeColumnWidth(column, targetPx);
  }, [activeSheetId, cellsByCoordinate, evaluatedValues, handleResizeColumnWidth]);

  // Tencent Docs Data & Efficiency tools
  const handleMergeIdentical = useCallback(() => {
    if (!activeSheetId || !range || !sheet) return;
    const cmds = buildMergeIdenticalCommands(activeSheetId, cellsByCoordinate, evaluatedValues, range, sheet.metadata.mergedRanges);
    if (cmds.length === 0) {
      setMenuNotice("选区内没有连续相同的非空单元格可合并");
      return;
    }
    void submit(cmds).then((ok) => {
      if (ok) setMenuNotice(`已合并 ${cmds.length} 组相同单元格`);
    });
  }, [activeSheetId, cellsByCoordinate, evaluatedValues, range, sheet, submit]);

  const handleSplitColumn = useCallback((delimiter: string) => {
    if (!activeSheetId || !range) return;
    const { commands, maxParts } = buildSplitColumnCommands(activeSheetId, cellsByCoordinate, range, delimiter);
    if (commands.length === 0) {
      setMenuNotice("当前列未发现匹配的分隔符");
      return;
    }
    void submit(commands).then((ok) => {
      if (ok) setMenuNotice(`分列完成：最多拆分为 ${maxParts} 列`);
    });
  }, [activeSheetId, cellsByCoordinate, range, submit]);

  const handleRemoveDuplicates = useCallback((keyColumns: number[], hasHeader: boolean) => {
    if (!activeSheetId || !range) return;
    const { commands, removedCount } = buildRemoveDuplicatesCommands(activeSheetId, cellsByCoordinate, evaluatedValues, range, keyColumns, hasHeader);
    if (removedCount === 0) {
      setMenuNotice("未检测到重复数据行");
      return;
    }
    void submit(commands).then((ok) => {
      if (ok) setMenuNotice(`已删除 ${removedCount} 条重复行`);
    });
  }, [activeSheetId, cellsByCoordinate, evaluatedValues, range, submit]);

  const handleToggleCheckboxCells = useCallback(() => {
    if (!activeSheetId || !range) return;
    if ((range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1) > 10000) {
      setMenuNotice("一次最多插入 10000 个复选框，请分批选择");
      return;
    }
    const cmds = buildToggleCheckboxCommands(activeSheetId, cellsByCoordinate, range);
    if (cmds.length > 0) void submit(cmds);
  }, [activeSheetId, cellsByCoordinate, range, submit]);

  const handleTransposePaste = useCallback(() => {
    if (!activeSheetId) return;
    if (areas.length > 1 || (copiedValuesRef.current?.length ?? 0) > 1) {
      setMenuNotice("转置粘贴需要单个连续区域。");
      return;
    }
    const copied = copiedValuesRef.current?.[0];
    if (copied) {
      const rowCount = Math.min(copied.columnCount, bounds.rows - focusedCell.row);
      const columnCount = Math.min(copied.rowCount, bounds.columns - focusedCell.column);
      if (rowCount <= 0 || columnCount <= 0) return;
      if (!checkWrite({ startRow: focusedCell.row, startColumn: focusedCell.column,
        endRow: focusedCell.row + rowCount - 1, endColumn: focusedCell.column + columnCount - 1 })) return;
      const cells = copied.cells.filter(c => c.columnOffset < rowCount && c.rowOffset < columnCount)
        .map(c => ({ ...c, rowOffset: c.columnOffset, columnOffset: c.rowOffset }));
      void submit([pasteRangeCommand(activeSheetId, focusedCell.row, focusedCell.column, { rowCount, columnCount, cells }, "values")]);
      return;
    }
    if (!range) return;
    const destRow = range.endRow + 2;
    const destCol = range.startColumn;
    if (!checkWrite({ startRow: destRow, startColumn: destCol,
      endRow: destRow + range.endColumn - range.startColumn, endColumn: destCol + range.endRow - range.startRow })) return;
    const cmds = buildTransposeCommands(activeSheetId, cellsByCoordinate, evaluatedValues, range, destRow, destCol);
    if (cmds.length === 0) return;
    void submit(cmds).then((ok) => {
      if (ok) setMenuNotice(`已转置写入至 ${cellRef(destRow, destCol)}`);
    });
  }, [activeSheetId, areas, bounds, cellsByCoordinate, checkWrite, evaluatedValues, focusedCell, range, submit]);

  const handleCleanRange = useCallback((mode: "trim" | "upper" | "lower" | "fillZero") => {
    if (!activeSheetId || !range) return;
    const cmds = buildCleanRangeCommands(activeSheetId, cellsByCoordinate, range, mode);
    if (cmds.length === 0) {
      setMenuNotice("选区内没有需要清洗的单元格");
      return;
    }
    void submit(cmds).then((ok) => {
      if (ok) setMenuNotice(`已批量清洗 ${cmds.length} 个单元格`);
    });
  }, [activeSheetId, cellsByCoordinate, range, submit]);

  const templateInNewSheet = Boolean(fullActiveSheetCells.length || sheet?.metadata.charts?.length ||
    sheet?.metadata.media.length || sheet?.metadata.mergedRanges.length || sheet?.metadata.pivots?.length ||
    sheet?.metadata.dataValidations.length || sheet?.metadata.conditionalFormats.length || sheet?.metadata.autoFilter);
  const handleApplyTemplate = (templateId: SpreadsheetTemplateDescriptor["id"]) => {
    if (!activeSheetId || !model) return;
    const target = templateInNewSheet ? "template-" + crypto.randomUUID() : activeSheetId;
    const label = SPREADSHEET_TEMPLATES.find(item => item.id === templateId)!.title;
    let name = label, suffix = 1;
    while (model.sheets.some(s => s.name === name)) name = label + " " + (++suffix);
    const cmds = buildSpreadsheetTemplateCommands(target, templateId);
    if (templateInNewSheet) cmds.unshift(createSheetCommand(target, name));
    void submit(cmds).then(ok => {
      if (!ok) return;
      const anchor = { row: 0, column: 0 };
      setActiveSheetId(target);
      setSelection({ kind: "cells", anchor, focus: anchor });
      setActiveCell(anchor);
      setSearchDestination(anchor);
      setMenuNotice("已应用" + label);
    });
  };

  // Charts & Pivot Table
  const effectiveDataRange = useMemo<GridRange>(() => {
    const isMulti = range && (range.endRow > range.startRow || range.endColumn > range.startColumn);
    if (isMulti) return range;
    return inferUsedRange(fullActiveSheetCells) ?? range ?? { startRow: 0, endRow: 5, startColumn: 0, endColumn: 3 };
  }, [fullActiveSheetCells, range]);

  const activeSheetCharts = sheet?.metadata.charts ?? [];
  const canWriteChart = availableCapabilities.has("spreadsheet.upsertChart");
  const canDeleteChart = availableCapabilities.has("spreadsheet.deleteChart");
  const openOrCreateChart = async (type: ChartType = "column") => {
    if (!activeSheetId || !canWriteChart) return;
    const chart: SpreadsheetChartSpec = {
      id: crypto.randomUUID(),
      title: `${sheet?.name ?? "工作表"}数据图表${activeSheetCharts.length ? ` ${activeSheetCharts.length + 1}` : ""}`,
      type,
      range: effectiveDataRange,
      frame: chartGrid.current?.placement(),
      seriesInRows: false,
      showLegend: true,
      showDataLabels: true,
    };
    if (!await submit([upsertChartCommand(activeSheetId, chart)])) return;
    setShowCharts(true);
    setActiveChartId(chart.id);
    setHistoryOpen(false);
    setChartPanelOpen(true);
  };

  // A title blur can be followed immediately by a type click. Resolve each
  // patch against the last accepted snapshot, never a stale rendered chart.
  const chartEdits = useRef(Promise.resolve());
  const editChart = (chartId: string, patch: Partial<Omit<SpreadsheetChartSpec, "id">> | null) => {
    if (!activeSheetId || !(patch ? canWriteChart : canDeleteChart)) return;
    chartEdits.current = chartEdits.current.then(async () => {
      const payload = session.offlineSession.readState().snapshot?.artifact.payload;
      if (payload?.kind !== "spreadsheet") return;
      const chart = payload.data.sheets.find(item => item.id === activeSheetId)?.metadata.charts?.find(item => item.id === chartId);
      if (!chart) return;
      await submit([patch ? upsertChartCommand(activeSheetId, { ...chart, ...patch }) : deleteChartCommand(activeSheetId, chartId)]);
    }).catch(reason => session.reportError(reason instanceof Error ? reason.message : "图表修改失败"));
  };

  const selectedPivot = pivotAt(sheet?.metadata.pivots, focusedCell.row, focusedCell.column);
  const openPivot = availableCapabilities.has("spreadsheet.upsertPivot") && !editing
    ? () => setPivotDialogOpen("settings") : undefined;

  // Sheet CRUD & Duplicate
  const addSheet = useCallback(() => {
    if (!model || !activeSheetId) return;
    const nextIndex = model.sheets.length + 1;
    const newId = `sheet-${crypto.randomUUID?.() ?? `${Date.now()}-${nextIndex}`}`;
    void submit([createSheetCommand(newId, `Sheet ${nextIndex}`)]).then((ok) => {
      if (ok) setActiveSheetId(newId);
    });
  }, [activeSheetId, model, setActiveSheetId, submit]);

  const duplicateSheet = useCallback((sourceSheetId: string) => {
    const source = session.fullModel?.sheets.find((s) => s.id === sourceSheetId);
    if (!source) return;
    const newId = `sheet-${crypto.randomUUID?.() ?? Date.now()}`;
    const cmds: SemanticCommandInput[] = [
      createSheetCommand(newId, `${source.name} 副本`),
      ...buildCloneSheetCommands(source, newId, { renameTarget: false }),
    ];
    void submit(cmds).then((ok) => {
      if (ok) {
        setActiveSheetId(newId);
        setMenuNotice(`已复制工作表「${source.name}」`);
      }
    });
  }, [session.fullModel, setActiveSheetId, submit]);

  const renameSheet = useCallback((sheetId: string, name: string) => {
    setRenameSheetId(null);
    const trimmed = name.trim();
    if (!trimmed) return;
    const target = model?.sheets.find((candidate) => candidate.id === sheetId);
    if (target?.name === trimmed) return;
    void submit([renameSheetCommand(sheetId, trimmed)]);
  }, [model, submit]);

  const deleteSheet = useCallback((sheetId: string) => {
    if (!model || model.sheets.length <= 1) return;
    void submit([deleteSheetCommand(sheetId)]);
  }, [model, submit]);

  // File Menu operations (Title Rename, Create New, Duplicate Workbook, Export, History)
  const createNewWorkbook = useCallback(async () => {
    try {
      const created = await api.create("spreadsheet", "未命名表格");
      onOpenArtifact?.(created.id, created.title, "spreadsheet");
    } catch (reason) {
      session.reportError(reason instanceof Error ? reason.message : "新建表格失败");
    }
  }, [onOpenArtifact, session]);

  const copyRevision = useRevisionCopy(id, "spreadsheet", onOpenArtifact);
  const duplicateWorkbook = useCallback(async () => {
    try {
      await chartEdits.current;
      await copyRevision(await syncedRevision(session.offlineSession));
    } catch (reason) {
      session.reportError(reason instanceof Error ? reason.message : "生成副本失败");
    }
  }, [copyRevision, session]);

  const triggerExport = useCallback(async (format: SpreadsheetExport, targetSheetId?: string) => {
    const runtime = session.offlineSession;
    try {
      // The exporter reads the server snapshot. Never download a stale copy
      // when a chart field has just blurred or offline edits are still queued.
      await chartEdits.current;
      await runtime.retry();
      const state = runtime.readState();
      if (state.pendingCount || state.conflicts || state.saving || state.offline) {
        setMenuNotice("工作簿尚未同步，导出可能缺少最新更改。请同步后再导出。");
        return;
      }
      const valuesOnly = format === "xlsxValues";
      const withNotes = format === "xlsxNotes";
      const extension = valuesOnly || withNotes ? "xlsx" : format;
      const url = api.exportSpreadsheet(id, format, extension === "xlsx" ? undefined : (targetSheetId ?? activeSheetId ?? undefined));
      const response = await authFetch(url);
      if (!response.ok) {
        const problem = await response.json().catch(() => null);
        throw new Error(problem?.message || problem?.error?.message || `导出失败（${response.status}）`);
      }
      const link = document.createElement("a");
      link.href = URL.createObjectURL(await response.blob());
      link.download = `${docTitle || "spreadsheet"}${valuesOnly ? "-仅值" : withNotes ? "-含批注" : ""}.${extension}`;
      startFileDownload(link);
      window.setTimeout(() => URL.revokeObjectURL(link.href), 2000);
      setMenuNotice(withNotes ? "正在下载含批注的 Excel 副本，未解决的讨论按单元格合并为纯文字备注。" : valuesOnly ? "正在下载 Excel 副本，单元格公式已替换为计算结果。" : `正在下载 ${format.toUpperCase()} 文件…`);
    } catch (reason) {
      session.reportError(reason instanceof Error ? reason.message : "导出工作簿失败，请重试。");
    }
  }, [activeSheetId, docTitle, id, session]);

  const showHistory = useCallback((nameCurrent: boolean) => {
    setNameRequest(n => nameCurrent ? n + 1 : 0);
    setChartPanelOpen(false);
    setHistoryOpen(true);
  }, []);
  const openHistoryDrawer = useCallback(() => showHistory(false), [showHistory]);

  const restoreHistoryVersion = useCallback(async (version: number) => {
    setHistoryBusy(true);
    try {
      await api.restoreSnapshot(id, version, revision);
      await session.refresh();
      setMenuNotice(`已恢复到历史版本 #${version}`);
    } catch (reason) {
      session.reportError(reason instanceof Error ? reason.message : "恢复历史版本失败");
    } finally {
      setHistoryBusy(false);
    }
  }, [id, revision, session]);

  const fallbackActiveSheetId = useMemo(() => {
    if (!model || model.sheets.length === 0) return null;
    if (activeSheetId && model.sheets.some((candidate) => candidate.id === activeSheetId)) return activeSheetId;
    return model.sheets[0].id;
  }, [activeSheetId, model]);

  const effectiveSheetId = activeSheetId ?? fallbackActiveSheetId;
  const tableStyleVisible = !!(
    tableStyleContext &&
    activeSheetId === tableStyleContext.sheetId &&
    range &&
    range.startRow <= tableStyleContext.range.endRow &&
    range.endRow >= tableStyleContext.range.startRow &&
    range.startColumn <= tableStyleContext.range.endColumn &&
    range.endColumn >= tableStyleContext.range.startColumn
  );
  useEffect(() => {
    if (!tableStyleVisible && ribbonTab === "tableStyle") setRibbonTab("home");
  }, [tableStyleVisible, ribbonTab]);

  const applyTableStyle = async (preset: TableStylePreset, options: TableStyleOptions, target = range) => {
    if (!activeSheetId || !target) return;
    const previous = tableStyleContext;
    const updatingContext = previous?.range === target && previous.sheetId === activeSheetId;
    if (updatingContext) setTableStyleContext({ ...previous, preset, options });
    if (await submit(tableStyleCommands(activeSheetId, target, preset, options))) {
      setTableStyleContext({ sheetId: activeSheetId, range: target, preset, options });
      setRibbonTab("tableStyle");
    } else if (updatingContext) {
      setTableStyleContext(previous);
    }
  };

  // Row & Column context menu handlers
  const restoreGridFocus = (selector: string) => {
    const editor = document.querySelector<HTMLElement>(selector)?.closest("main");
    window.requestAnimationFrame(() => {
      if (editor?.isConnected && !editor.querySelector("dialog[open]")) {
        editor.querySelector<HTMLElement>(".ss-grid__viewport")?.focus({ preventScroll: true });
      }
    });
  };
  const closeLink = () => {
    restoreGridFocus(".ss-link-dialog[open]");
    setLinkTarget(null);
  };
  const closePivot = () => {
    restoreGridFocus(".ss-pivot[open]");
    setPivotDialogOpen(false);
  };
  const closeRowMenu = () => {
    setRowMenu(null);
    document.querySelector<HTMLElement>(".ss-grid__viewport")?.focus();
  };
  const closeColMenu = () => {
    setColMenu(null);
    document.querySelector<HTMLElement>(".ss-grid__viewport")?.focus();
  };
  const updateRows = (startRow: number, endRow: number, patch: { height?: number; resetHeight?: boolean; hidden?: boolean }) => {
    if (activeSheetId && !saving) void submit([setRowLayoutCommand(activeSheetId, startRow, endRow, patch)]);
  };

  const rowMenuAction = (action: RowMenuAction, count = 1) => {
    if (!rowMenu || !activeSheetId || saving) return;
    const { startRow, endRow } = rowMenu;
    closeRowMenu();
    if (action === "copy") void copySelection();
    else if (action === "cut") cutSelection();
    else if (action === "paste" || action === "pasteValues" || action === "pasteFormats") {
      void pasteClipboard(action === "pasteValues" ? "values" : action === "pasteFormats" ? "formats" : "all");
    } else if (action === "insertAbove" || action === "insertBelow") {
      void submit([insertRowsCommand(activeSheetId, action === "insertAbove" ? startRow : endRow + 1, count)]);
    } else if (action === "delete") {
      void submit([deleteRowsCommand(activeSheetId, startRow, endRow - startRow + 1)]);
    } else if (action === "hide") updateRows(startRow, endRow, { hidden: true });
    else if (action === "unhide") {
      const hidden = new Set(sheet?.metadata.rowLayout?.filter((entry) => entry.hidden).map((entry) => entry.row));
      let first = startRow;
      let last = endRow;
      while (first > 0 && hidden.has(first - 1)) first--;
      while (hidden.has(last + 1)) last++;
      updateRows(first, last, { hidden: false });
    } else if (action === "autoHeight") updateRows(startRow, endRow, { resetHeight: true });
    else if (action === "height" || action === "format") {
      setRowInput(action === "height" ? String(sheet?.metadata.rowLayout?.find((entry) => entry.row === startRow)?.height ?? 21) : "General");
      setRowDialog({ type: action, startRow, endRow });
    } else if (action === "clearContents") clearSelectionContents();
    else if (action === "clearFormats") clearSelectionFormatting();
    else if (action === "clearAll" && range) clearAreas("all");
    else if (action === "merge") toggleMerge();
    else if (action === "link") {
      const url = new URL(window.location.href);
      url.hash = new URLSearchParams({ sheet: activeSheetId, rows: `${startRow}:${endRow}` }).toString();
      void navigator.clipboard.writeText(url.toString()).then(
        () => setMenuNotice("范围链接已复制"),
        () => setMenuNotice("无法访问系统剪贴板，请允许浏览器复制权限"),
      );
    }
  };

  const { pendingCount, offline, conflicts, committedSnapshot } = session.offlineState;
  const syncNotice = conflicts ? "待处理保存冲突"
    : saving ? "正在保存…"
    : pendingCount ? `${offline ? "离线 · " : ""}${pendingCount} 项待同步`
    : offline ? "离线副本"
    : committedSnapshot?.artifact.revision !== revision ? "等待同步" : null;
  const SyncIcon = syncNotice ? ClockIcon : CheckCircleIcon;
  const canManagePrivacy = !policy && !saving && !editing && !session.offlineState.offline && !session.offlineState.pendingCount && !session.offlineState.conflicts;
  const openPrivacy = (column: number) => {
    if (!sheet || !canManagePrivacy) return;
    setPanel(null);
    setPrivacyTarget({ sheetId: sheet.id, name: sheet.name, column, expectedRevision: revision });
  };
  const colMenuAction = (action: ColumnMenuAction, count = 1) => {
    if (!colMenu || !activeSheetId || saving) return;
    const { column } = colMenu;
    closeColMenu();
    if (action === "privacy") openPrivacy(column);
    else if (action === "copy") void copySelection();
    else if (action === "cut") cutSelection();
    else if (action === "paste" || action === "pasteValues" || action === "pasteFormats") {
      void pasteClipboard(action === "pasteValues" ? "values" : action === "pasteFormats" ? "formats" : "all");
    } else if (action === "insertLeft") insertColumn(column, count);
    else if (action === "insertRight") insertColumn(column + 1, count);
    else if (action === "delete") deleteColumn(column, 1);
    else if (action === "autoWidth") handleAutoFitColumnWidth(column);
    else if (action === "width") {
      setRowInput(String(sheetColWidths[activeSheetId]?.get(column) ?? 100));
      setRowDialog({ type: "colWidth", startRow: 0, endRow: 0, column });
    } else if (action === "sortAsc" || action === "sortDesc") {
      const used = inferUsedRange(fullActiveSheetCells, sheet?.metadata.media);
      if (used) sortSelection(action === "sortAsc" ? "ascending" : "descending", column, used);
    } else if (action === "clearContents") clearSelectionContents();
    else if (action === "clearFormats") clearSelectionFormatting();
  };

  useEffect(() => {
    if (!model) return;
    const hash = new URLSearchParams(window.location.hash.slice(1));
    const linkedSheet = hash.get("sheet");
    const rows = hash.get("rows")?.match(/^(\d+):(\d+)$/);
    if (!rows || !model.sheets.some((s) => s.id === linkedSheet)) return;
    const first = Number(rows[1]);
    const last = Number(rows[2]);
    if (first > last || last >= (model.sheets.find((s) => s.id === linkedSheet)?.metadata.rowCount ?? DEFAULT_ROWS)) return;
    setActiveSheetId(linkedSheet);
    setSelection({ kind: "row", row: first, endRow: last });
    setActiveCell({ row: first, column: 0 });
    setSearchDestination({ row: first, column: 0 });
  }, [id, !!model]);

  const [dismissedSmart, dismissSmart] = useState<string>();
  const [creatingSmart, createPending] = useState(false);
  const activeSmart = session.fullModel?.sheets.find(item => item.id === activeSheetId && item.metadata.smartTable);
  const canCreateSmart = !protectedWorkbook && !editing && !saving && !creatingSmart && capabilities.has("spreadsheet.setSheetMetadata");
  const createSmart = async (sourceId?: string, selected?: GridRange) => {
    setContextMenu(null);
    setSheetMenu(null);
    if (!canCreateSmart || !session.fullModel) return;
    createPending(true);
    try {
      const source = session.fullModel.sheets.find(item => item.id === sourceId);
      const data = selected ?? (source ? inferUsedRange(source.cells) : undefined);
      if (source && !data) throw new Error("请先填写表头与数据，或在工作表下方新建空白智能表");
      if (data && (data.endColumn - data.startColumn >= 128 ||
        (data.endRow - data.startRow + 1) * (data.endColumn - data.startColumn + 1) > 100_000)) {
        throw new Error("一次最多生成 128 列、100,000 个单元格，请缩小选区");
      }
      const windows = source && data ? await projectRange(source.id, data) : undefined;
      if (session.offlineSession.readState().snapshot?.artifact.revision !== revision) throw new Error("工作表已更新，请重新选择数据");
      const sheetId = "sheet-" + crypto.randomUUID();
      let n = 1;
      while (model?.sheets.some(s => s.name === "智能表" + n)) n++;
      const commands = [createSheetCommand(sheetId,"智能表" + n),...smartCommands(sheetId,data ?? undefined,windows)];
      if (await submit(commands)) {
        setActiveSheetId(sheetId);
        setSelection({kind:"cells",anchor:{row:0,column:0},focus:{row:0,column:0}});
        setActiveCell({row:0,column:0});
        dismissSmart(undefined);
      }
    } catch (e) {
      setMenuNotice(e instanceof Error ? e.message : "智能表生成失败");
    } finally { createPending(false); }
  };

  const rangeLabel =
    range && (range.startRow !== range.endRow || range.startColumn !== range.endColumn)
      ? `${cellRef(range.startRow, range.startColumn)}:${cellRef(range.endRow, range.endColumn)}`
      : null;

  const selectionStats = useMemo(
    () => computeSelectionStats(cellsByCoordinate, evaluatedValues, range),
    [cellsByCoordinate, evaluatedValues, range],
  );

  if (loading || !capabilitiesLoaded) return <MainShell onBack={onBack} title={docTitle}><p className="ss-status">正在加载表格…</p></MainShell>;
  if (!model) return <MainShell onBack={onBack} title={docTitle}><p className="ss-status">{error ?? "无法加载表格。"}</p></MainShell>;

  return (
    <main className="ss" aria-label="电子表格编辑器" onKeyDown={handleKeyDown}>
      {activeSmart && dismissedSmart !== activeSmart.id && !collectionOpen && <SmartTableDesk
        key={activeSmart.id} bookId={id} ownerBook={!policy ? id : undefined} sheet={activeSmart} revision={revision} saving={saving} error={error}
        editable={!restrictedSheet && !resultSheet} manage={!protectedWorkbook && !restrictedSheet && !resultSheet}
        submit={commands => submit(commands, "local", { expectedSnapshot: session.offlineState.snapshot?.artifact })}
        close={() => dismissSmart(activeSmart.id)}/>}
      {mediaPicker.input}
      <header className="ss__header">
        <button className="editor__topbar-icon-btn" type="button" onClick={onBack} aria-label="所有文件" title="返回文件列表"><HomeIcon /></button>
        <button className="editor__topbar-icon-btn" type="button" onClick={() => void createNewWorkbook()} aria-label="新建表格" title="新建空白表格"><PlusIcon /></button>
        <span className="editor__topbar-sep" aria-hidden="true" />
        <input
          className="ss__title-input"
          aria-label="表格标题"
          {...titleInput}
        />
        <span className={`ss__status${syncNotice ? " is-saving" : ""}`} aria-live="polite">
          <SyncIcon className="editor__status-icon" />
          <span>{syncNotice ?? `已同步 · revision ${revision}`}</span>
        </span>
        {warnings?.length && !showImportReport ? (
          <span className="ss-import-entry">
            <button type="button" className="ss__status-btn" aria-label="查看导入报告" onClick={() => setShowImportReport(true)}>
              导入报告 · {warnings.length}
            </button>
          </span>
        ) : null}
        {resultSheet && <span className="ss__permission">收集结果 · 自动更新，只读</span>}
        {partialView && <span className="ss__permission" title="隐藏区域未参与本地计算，部分公式结果可能不完整">部分数据不可见，公式结果可能不完整</span>}
        <span className="editor__spacer" />
        <div className="editor__topbar-actions" role="group" aria-label="表格快捷操作">
          {(ribbonTab !== "home" || toolbarMode === "hidden") && <>
            <button type="button" className="editor__topbar-icon-btn" aria-label="撤销" title="撤销"
              disabled={saving || !canUndo || !availableCapabilities.has("spreadsheet.history")}
              onClick={() => void submitHistory("undo")}><UndoIcon /></button>
            <button type="button" className="editor__topbar-icon-btn" aria-label="重做" title="重做"
              disabled={saving || !canRedo || !availableCapabilities.has("spreadsheet.history")}
              onClick={() => void submitHistory("redo")}><RedoIcon /></button>
          </>}
          <Popover
            open={fileMenuOpen}
            onOpenChange={setFileMenuOpen}
            placement="bottom-end"
            role="menu"
            content={
              <div className="ssr__optionlist ss__filemenu" aria-label="文件菜单">
                <button type="button" role="menuitem" className="ssr__option" onClick={() => { setFileMenuOpen(false); void createNewWorkbook(); }}>
                  新建表格
                </button>
                <button type="button" role="menuitem" className="ssr__option" disabled={Boolean(policy)} onClick={() => { setFileMenuOpen(false); void duplicateWorkbook(); }}>
                  生成副本
                </button>
                <button type="button" role="menuitem" className="ssr__option" onClick={() => { setFileMenuOpen(false); setTemplatesOpen(true); }}>
                  免费表格模板…
                </button>
                <hr className="ss__menu-hr" />
                <button type="button" role="menuitem" className="ssr__option" onClick={() => { setFileMenuOpen(false); triggerExport("xlsx"); }}>
                  导出 Excel (.xlsx)
                </button>
                {!policy && <button type="button" role="menuitem" className="ssr__option"
                  aria-label="导出 Excel（含批注）"
                  title="未解决的批注及回复会按单元格合并为纯文字备注，不包含账号和提及通知"
                  onClick={() => { setFileMenuOpen(false); triggerExport("xlsxNotes"); }}>
                  导出 Excel（含批注）
                </button>}
                <button type="button" role="menuitem" className="ssr__option" aria-label={valuesExportLabel} title="将所有工作表的单元格公式替换为当前计算结果，跨文件数据将不再更新" onClick={() => { setFileMenuOpen(false); triggerExport("xlsxValues"); }}>
                  {valuesExportLabel}
                </button>
                <button type="button" role="menuitem" className="ssr__option" onClick={() => { setFileMenuOpen(false); triggerExport("csv"); }}>
                  导出当前表 CSV (.csv)
                </button>
                <button type="button" role="menuitem" className="ssr__option" onClick={() => { setFileMenuOpen(false); triggerExport("tsv"); }}>
                  导出当前表 TSV (.tsv)
                </button>
                <button type="button" role="menuitem" className="ssr__option" onClick={() => { setFileMenuOpen(false); triggerExport("html"); }}>
                  导出网页 (.html)
                </button>
                <button type="button" role="menuitem" className="ssr__option" onClick={() => { setFileMenuOpen(false); window.print(); }}>
                  打印 / 另存 PDF
                </button>
                <hr className="ss__menu-hr" />
                <button type="button" role="menuitem" className="ssr__option" disabled={partialView} onClick={() => { setFileMenuOpen(false); showHistory(true); }}>
                  保存版本
                </button>
                <button type="button" role="menuitem" className="ssr__option" disabled={partialView} onClick={() => { setFileMenuOpen(false); openHistoryDrawer(); }}>
                  历史版本
                </button>
                <button type="button" role="menuitem" className="ssr__option" onClick={() => { setFileMenuOpen(false); setInfoOpen(true); }}>
                  工作簿信息
                </button>
                <button type="button" role="menuitem" className="ssr__option" onClick={() => { setFileMenuOpen(false); setShortcutsOpen(true); }}>
                  快捷键指南
                </button>
              </div>
            }
          >
            <button type="button" className="editor__topbar-icon-btn" aria-label="文件" title="文件与导出菜单">
              <HamburgerIcon />
            </button>
          </Popover>
          <button type="button" className="editor__topbar-icon-btn" disabled={partialView} onClick={openHistoryDrawer} aria-label="历史" title="历史版本">
            <ClockIcon />
          </button>
          <button
            type="button"
            className={`editor__topbar-icon-btn${chartPanelOpen ? " is-active" : ""}`}
            aria-label="图表"
            aria-pressed={chartPanelOpen}
            disabled={!activeSheetCharts.length && !canWriteChart}
            title={activeSheetCharts.length > 0 ? `图表 (${activeSheetCharts.length})` : "插入图表"}
            onClick={() => {
              if (chartPanelOpen) setChartPanelOpen(false);
              else if (activeSheetCharts.length > 0) { setHistoryOpen(false); setChartPanelOpen(true); }
              else openOrCreateChart("column");
            }}
          >
            <ChartBarIcon />
          </button>
          <ThemeSwitcher compact />
          <button type="button" className="editor__topbar-icon-btn" onClick={() => void session.refresh()} aria-label="刷新" title="刷新同步">
            <RefreshIcon />
          </button>
          <button type="button" className="editor__share-btn" onClick={() => triggerExport("xlsx")}>
            导出
          </button>
          <EditorAccountBadge />
        </div>
      </header>

      <FloatingNoticeStack>
        {showImportReport && warnings && warnings.length > 0 &&
          <SpreadsheetImportReport id={id} title={docTitle} warnings={warnings} close={() => setShowImportReport(false)} />}
        {!policy && <OfflineSyncPanel allowDraft session={session.offlineSession} embedded preview={spreadsheetConflictPreview} targetLabel={target => spreadsheetConflictLabel(session.fullModel, target)} />}
        {extraRanges.length > 0 && range && activeSheetId && (
          <FloatingNoticeCard as="section" tone="info" ariaLabel="多区域选区" title={"已选 " + areas.length + " 个区域"}
            onClose={() => setExtraRanges([])} actions={<>
              <button type="button" disabled={saving || !selectionWritable} onClick={() => {
                if (!checkAreas()) return;
                const source = areas[0];
                void submit(areas.slice(1).map(area => fillRangeCommand(activeSheetId,source,activeSheetId,area)));
              }}>用首个区域填充</button>
              <button type="button" disabled={saving || !selectionWritable} onClick={clearSelection}>清除内容</button>
              <button type="button" onClick={() => setExtraRanges([])}>取消多选</button>
            </>}>
            <p>清除、移动单元格和常用格式会应用到所有选区。其他操作针对最后选区。</p>
          </FloatingNoticeCard>
        )}
        {menuNotice && (
          <FloatingToast tone="info" role="status" onClose={() => setMenuNotice("")}>
            {menuNotice}
          </FloatingToast>
        )}
        {inputDraft.warning && (
          <FloatingToast tone="warning" role="alert">
            {inputDraft.warning}
          </FloatingToast>
        )}
        {inputDraft.conflicted && inputDraft.draft && (
          <FloatingNoticeCard
            as="section"
            tone="warning"
            role="alert"
            ariaLabel="单元格输入冲突"
            title="单元格输入冲突"
            actions={
              <>
                <button type="button" className="oo-notify-btn--primary" disabled={inputDraft.missingSheet} onClick={() => { inputDraft.acceptRemoteBaseline(); setMenuNotice("已保留输入，请按 Enter 保存。"); }}>保留输入并继续</button>
                <button type="button" onClick={() => { inputDraft.clear(); formulaDraftRef.current = null; setFormulaDraft(null); setEditing(null); }}>采用当前单元格</button>
              </>
            }
          >
            <p>{inputDraft.missingSheet ? "输入所属的工作表已被删除，草稿仍保存在本机。" : "输入期间，这个单元格已被其他编辑者修改。"}</p>
            <p>我的输入：{inputDraft.draft.value}</p>
            <p>当前内容：{inputDraft.currentText || "（空白）"}</p>
          </FloatingNoticeCard>
        )}
        {error && (policy || error !== session.offlineState.error) && (
          <FloatingToast tone="danger" role="alert">
            {error}
          </FloatingToast>
        )}
      </FloatingNoticeStack>

      {panel === "share" && <DocumentSharePanel id={id}
          revision={editing || saving || session.offlineState.offline || session.offlineState.pendingCount || session.offlineState.conflicts ? null : revision} kind="表格" role={policy ? "editor" : "owner"} onClose={() => setPanel(null)} />}
      {panel === "protect" && activeSheetId && <SpreadsheetProtection id={id} owner={!policy} sheets={model.sheets}
        revision={revision} sheetId={activeSheetId} range={protectionRange}
        onClose={() => setPanel(null)} onShare={() => setPanel("share")} />}
      {collectionOpen && !policy && <CollectionDialog id={id} title={docTitle}
        headers={fullActiveSheetCells.filter(c => c.row === 0 && typeof c.value === "string" && c.value.trim() && !c.formula)
          .sort((a,b) => a.column - b.column).slice(0, 60).map(c => String(c.value).slice(0, 200))}
        close={() => openCollection(false)}
        refresh={(sheetId, newTitle) => {
          if (newTitle && docTitle === "未命名收集表" && newTitle !== docTitle) {
            void commitArtifactTitle(id, newTitle, docTitle).then(meta => acceptInitialTitle(meta.title))
              .catch(() => setMenuNotice("收集表已保存，工作簿标题未同步，请在顶栏改名。"));
          }
          setOwnerProtection(old => ({ ...old, version: old?.version ?? 0, rules: old?.rules ?? [], collectionSheetId: sheetId }));
          void session.refresh();
        }}
        showResults={sheetId => {
          openCollection(false);
          setActiveSheetId(sheetId);
          setSelection(null);
          void session.refresh();
        }} />}
      {privacyTarget && <SpreadsheetPrivacy id={id} target={privacyTarget} close={() => setPrivacyTarget(null)}
        saved={(next, message) => { setOwnerProtection(next); setMenuNotice(message); setPrivacyTarget(null); }} />}
      {toolbarMode !== "hidden" && <SpreadsheetToolbar
        simple={toolbarMode === "simple"}
        disabled={saving}
        readOnlyCell={permission !== "edit" || (!!range && !selectionWritable)}
        availableCapabilities={availableCapabilities}
        styleState={toolbarStyleState(currentStyle(focusedCell.row, focusedCell.column))}
        selectionActive={selection !== null}
        canMergeToggle={canMerge || activeCellInsideMerge !== null}
        mergeActive={activeCellInsideMerge !== null}
        filterActive={filterActive}
        frozen={isFrozen}
        canUndo={canUndo && !hasPrivacy}
        canRedo={canRedo && !hasPrivacy}
        clipboardHasContent={clipboardHasContent}
        tab={ribbonTab}
        onTabChange={setRibbonTab}
        onUndo={() => void submitHistory("undo")}
        onRedo={() => void submitHistory("redo")}
        onCopy={() => void copySelection()}
        onCut={cutSelection}
        onPaste={() => void pasteClipboard()}
        onClearContents={clearSelectionContents}
        onClearFormatting={clearSelectionFormatting}
        onTableStyle={(preset, options) => void applyTableStyle(preset, options)}
        tableStyleContext={tableStyleVisible ? tableStyleContext : null}
        onContextTableStyle={(preset, options) => {
          if (tableStyleContext) void applyTableStyle(preset, options, tableStyleContext.range);
        }}
        onClearTableStyle={() => {
          if (tableStyleContext) {
            void submit([
              formatRangeCommand(tableStyleContext.sheetId, tableStyleContext.range, EMPTY_CELL_STYLE, ["fillBackground", "fontColor", "fontBold", "borders"]),
              ...(tableStyleContext.options.filter ? [setAutoFilterCommand(tableStyleContext.sheetId, null)] : []),
            ]).then((ok) => {
              if (ok) {
                setTableStyleContext(null);
                setRibbonTab("home");
              }
            });
          }
        }}
        onFontFamily={applyFontFamily}
        onFontSize={applyFontSize}
        onBold={toggleBold}
        onItalic={toggleItalic}
        onStrikethrough={() => toggleDecoration("strikethrough")}
        onUnderline={() => toggleDecoration("underline")}
        onFontColor={applyFontColor}
        onFillColor={applyFill}
        onBorderPreset={applyBorderPreset}
        onAlignHorizontal={applyAlign}
        onAlignVertical={applyVerticalAlign}
        onWrap={toggleWrap}
        onMergeToggle={toggleMerge}
        onMergeCenter={() => {
          if (activeSheetId && range && canMerge) {
            void submit([
              mergeCellsCommand(activeSheetId, range),
              formatRangeCommand(activeSheetId, range, { ...EMPTY_CELL_STYLE, alignment: mergeAlignment(null, { horizontal: "center" }) }, ["horizontalAlignment"]),
            ]);
          }
        }}
        onMergeIdentical={handleMergeIdentical}
        onNumberFormat={applyNumberFormat}
        onFindReplace={() => setFindReplaceOpen(true)}
        onSort={(dir) => sortSelection(dir)}
        onFilterToggle={toggleFilter}
        onFreezeToggle={toggleFreeze}
        onFreezePreset={applyFreezePreset}
        onAutoSum={autoSumSelection}
        onUpsertConditionalFormat={applyConditionalFormat}
        onUpsertConditionalRule={upsertConditionalRule}
        onHighlightDuplicates={highlightDuplicates}
        onHighlightBlanks={highlightBlanks}
        onDeleteConditionalFormat={removeConditionalFormat}
        onClearConditionalFormats={() => {
          if (activeSheetId && sheet) void submit(sheet.metadata.conditionalFormats.map((rule) => deleteConditionalFormatCommand(activeSheetId, rule.id)));
        }}
        conditionalFormatRules={conditionalFormatRules}
        filterRule={filterRule}
        onApplyFilterRule={applyFilterRule}
        onClearFilterRule={clearFilterRule}
        dataValidationRules={dataValidationRules}
        onApplyDataValidation={applyDataValidation}
        onDeleteDataValidation={removeDataValidation}
        onPaintFormatToggle={togglePaintFormat}
        paintFormatArmed={paintStyle !== null}
        onShiftCells={shiftCells}
        onInsertRowAbove={splitsPivot(pivots, "row", focusedCell.row) ? undefined : () => insertRow(focusedCell.row)}
        onInsertRowBelow={splitsPivot(pivots, "row", focusedCell.row + 1) ? undefined : () => insertRow(focusedCell.row + 1)}
        onDeleteRow={splitsPivot(pivots, "row", rowForDelete, true) ? undefined : () => deleteRow(rowForDelete)}
        onInsertColumnLeft={splitsPivot(pivots, "column", focusedCell.column) ? undefined : () => insertColumn(focusedCell.column)}
        onInsertColumnRight={splitsPivot(pivots, "column", focusedCell.column + 1) ? undefined : () => insertColumn(focusedCell.column + 1)}
        onDeleteColumn={splitsPivot(pivots, "column", columnForDelete, true) ? undefined : () => deleteColumn(columnForDelete)}
        onInsertFunction={insertFunctionFromCatalog}
        onOpenFunctionDialog={() => setFunctionDialogOpen(true)}
        calculationMode={model.metadata.calculationMode}
        onRecalculate={recalculate}
        onSetCalculationMode={(mode) => {
          if ((model.metadata.calculationMode ?? "automatic") === mode) return;
          void submit([setCalculationModeCommand(mode)]).then((ok) => {
            if (ok) setMenuNotice(mode === "manual" ? "已切换为手动计算模式" : "已切换为自动计算模式");
          });
        }}
        onOpenChart={openOrCreateChart}
        onOpenPivot={openPivot}
        onOpenSplitColumn={() => setSplitDialogOpen(true)}
        onOpenRemoveDuplicates={() => setDedupeDialogOpen(true)}
        onToggleCheckboxCells={handleToggleCheckboxCells}
        onQuickDropdownValidation={quickDropdownValidation}
        onTransposePaste={handleTransposePaste}
        onCleanRange={handleCleanRange}
        onOpenTemplates={() => setTemplatesOpen(true)}
        onExport={(fmt) => triggerExport(fmt)}
        onPrint={() => window.print()}
        onShare={() => setPanel("share")}
        onMedia={insertMedia}
        onLink={canLink ? openLink : undefined}
        onAddReview={addReview}
        onListReviews={() => reviews.show({ kind: "list" })}
        onProtect={() => setPanel("protect")}
        onCollection={canManagePrivacy ? () => { setPanel(null); openCollection(true); } : undefined}
        onPrivacy={canManagePrivacy && !resultSheet ? () => openPrivacy(protectionRange.startColumn) : undefined}
        onOpenHistory={partialView ? undefined : openHistoryDrawer}
        onOpenInfo={() => setInfoOpen(true)}
        onOpenShortcuts={() => setShortcutsOpen(true)}
        onDuplicateWorkbook={policy ? undefined : () => void duplicateWorkbook()}
        onCopyShareLink={async () => {
          try {
            await navigator.clipboard.writeText(documentShareUrl(id));
            setMenuNotice("工作簿链接已复制到剪贴板");
          } catch {
            setPanel("share");
            setMenuNotice("无法访问剪贴板，请手动复制表格链接");
          }
        }}
        spotlight={spotlight}
        onToggleSpotlight={() => setSpotlight((v) => !v)}
        showGridlines={showGridlines}
        showFloatingImages={showFloatingImages}
        onToggleFloatingImages={() => setShowFloatingImages(value => !value)}
        showCharts={showCharts}
        onToggleCharts={() => { chartGrid.current?.clear(); setShowCharts(visible => !visible); }}
        onToggleGridlines={() => setShowGridlines((v) => !v)}
        showFormulas={showFormulas}
        onToggleFormulas={() => setShowFormulas((v) => !v)}
        showZeroValues={showZeroValues}
        onToggleZeroValues={() => setShowZeroValues((v) => !v)}
        themeName={theme}
        themeLabel={themeLabel}
        darkTheme={darkTheme}
        onToggleTheme={toggleTheme}
        zoom={zoom}
        onZoomChange={setZoom}
      />}

      <div className="ss__formula-bar">
        <ToolbarModeMenu mode={toolbarMode} expandedLabel="经典工具栏" onChange={changeToolbarMode} />
        {toolbarMode === "hidden" && (
          <button className="ssr__home-mini" type="button" onClick={() => changeToolbarMode("pro")}>展开工具栏</button>
        )}
        {selectedPivot ? <div className="ss__pivot-tools">
          <button type="button" className="ss-btn ss-btn--sm" disabled={!openPivot || saving} onClick={openPivot}>编辑透视表</button>
        </div> : permission !== "edit" && <span className="ss__permission">{permission === "hidden" ? "受保护 · 不可查看" : "受保护 · 只读"}</span>}
        <span className="ss__formula-cell">{formulaDraft ? cellRef(formulaDraft.cell.row, formulaDraft.cell.column) : activeLabel}</span>
        <button
          type="button"
          className="ss__formula-fn-btn"
          title="插入函数"
          aria-label="插入函数" disabled={permission !== "edit"}
          onClick={() => setFunctionDialogOpen(true)}
        >
          ƒx
        </button>
        <div className="ss__formula-input-wrap">
          <input
            ref={formulaInputRef}
            className="ss__formula-input"
            readOnly={saving || permission !== "edit"}
            value={formulaBarValue}
            placeholder="输入值或 =公式（支持 100+ 函数自动补全）"
            onChange={(event) => {
              if (!activeSheetId) return;
              setAcDismissed(false);
              const draft = {
                sheetId: formulaDraftRef.current?.sheetId ?? activeSheetId,
                cell: formulaDraftRef.current?.cell ?? { ...focusedCell },
                value: event.target.value,
              };
              inputDraft.update("formula", draft.sheetId, draft.cell, draft.value);
              formulaDraftRef.current = draft;
              setFormulaDraft(draft);
            }}
            onKeyDown={handleFormulaBarKey}
            onBlur={() => {
              // Slight delay lets autocomplete clicks complete before blur commits.
              window.setTimeout(() => {
                if (document.activeElement !== formulaInputRef.current && !document.querySelector(".ss-import-dialog[open]") && !document.activeElement?.matches(".ss-import-trigger")) {
                  void commitFormulaBar();
                }
              }, 120);
            }}
            aria-label="公式栏"
          />
          {formulaAutocomplete && formulaAutocomplete.entries.length > 0 && (
            <div className="ss__formula-ac" role="listbox" aria-label="函数自动补全">
              {formulaAutocomplete.entries.map((entry, idx) => (
                <button
                  key={entry.name}
                  type="button"
                  role="option"
                  aria-selected={idx === acIndex}
                  className={`ss__formula-ac-item${idx === acIndex ? " is-active" : ""}`}
                  onMouseDown={(event) => {
                    event.preventDefault();
                    applyAutocompleteEntry(entry);
                  }}
                >
                  <span className="ss__formula-ac-name">{entry.name}</span>
                  <span className="ss__formula-ac-sig">{entry.signature}</span>
                  <span className="ss__formula-ac-desc">{entry.summary}</span>
                </button>
              ))}
            </div>
          )}
        </div>
        {formulaDraft && /\bIMPORTRANGE\s*\(\s*$/i.test(formulaDraft.value) &&
          <button type="button" className="ss-btn ss-btn--sm ss-import-trigger" onMouseDown={event=>event.preventDefault()} onClick={()=>setImportPicker(true)}>选择源表格</button>}
      </div>
      {importPicker && <ImportRangeDialog id={id} close={args=>{
        setImportPicker(false);
        const draft=formulaDraftRef.current;
        if(args && draft){
          const next={...draft,value:draft.value+args};
          formulaDraftRef.current=next;
          setFormulaDraft(next);
          inputDraft.update("formula",next.sheetId,next.cell,next.value);
        }
        window.requestAnimationFrame(()=>formulaInputRef.current?.focus());
      }} />}

      {findReplaceOpen && (
        <SpreadsheetFindPanel
          cells={fullActiveSheetCells}
          selection={range}
          saving={saving}
          onSelect={(cell) => {
            setSearchDestination({ row: cell.row, column: cell.column });
            setActiveCell(cell);
            setSelection({ kind: "cells", anchor: cell, focus: cell });
          }}
          onReplace={replaceMatches}
          onClose={() => setFindReplaceOpen(false)}
        />
      )}

      {rowMenu && (
        <SpreadsheetRowMenu
          {...rowMenu}
          busy={saving}
          canPaste={clipboardHasContent}
          canMerge={canMerge}
          onAction={rowMenuAction}
          onClose={closeRowMenu}
        />
      )}

      {colMenu && (
        <SpreadsheetColumnMenu
          {...colMenu}
          canManage={canManagePrivacy && !resultSheet} protectedWorkbook={protectedWorkbook} privacyEnabled={hasPrivacy}
          busy={saving}
          canPaste={clipboardHasContent}
          onAction={colMenuAction}
          onClose={closeColMenu}
        />
      )}

      {rowDialog && (
        <div className="ss__row-dialog" onPointerDown={(event) => { if (event.target === event.currentTarget) setRowDialog(null); }}>
          <form
            role="dialog"
            aria-modal="true"
            aria-label={rowDialog.type === "height" ? "设置行高" : rowDialog.type === "colWidth" ? "设置列宽" : "设置单元格格式"}
            onKeyDown={(event) => {
              event.stopPropagation();
              if (event.key === "Escape") {
                event.preventDefault();
                setRowDialog(null);
              }
            }}
            onSubmit={(event) => {
              event.preventDefault();
              if (rowDialog.type === "height") updateRows(rowDialog.startRow, rowDialog.endRow, { height: Number(rowInput) });
              else if (rowDialog.type === "colWidth" && rowDialog.column != null) handleResizeColumnWidth(rowDialog.column, Number(rowInput));
              else applyNumberFormat(rowInput);
              setRowDialog(null);
              document.querySelector<HTMLElement>(".ss-grid__viewport")?.focus();
            }}
          >
            <h2>{rowDialog.type === "height" ? "设置行高" : rowDialog.type === "colWidth" ? "设置列宽" : "设置单元格格式"}</h2>
            {rowDialog.type === "height" ? (
              <label>
                行高（磅）
                <input autoFocus required type="number" min="0.75" max="409.5" step="0.25" value={rowInput} onChange={(event) => setRowInput(event.target.value)} />
              </label>
            ) : rowDialog.type === "colWidth" ? (
              <label>
                列宽（像素）
                <input autoFocus required type="number" min="44" max="520" step="1" value={rowInput} onChange={(event) => setRowInput(event.target.value)} />
              </label>
            ) : (
              <label>
                数字格式
                <Select autoFocus aria-label="数字格式" value={rowInput} onChange={(event) => setRowInput(event.target.value)}>
                  <option value="General">常规</option>
                  <option value="0.00">数值</option>
                  <option value="¥#,##0.00">货币</option>
                  <option value="0.00%">百分比</option>
                  <option value="yyyy-mm-dd">日期</option>
                  <option value="@">文本</option>
                </Select>
              </label>
            )}
            <footer>
              <button type="button" onClick={() => setRowDialog(null)}>取消</button>
              <button type="submit" disabled={saving}>确定</button>
            </footer>
          </form>
        </div>
      )}

      {linkTarget && <SpreadsheetLinkDialog policy={policy} id={id} session={session} target={linkTarget} close={closeLink} />}
      {contextMenu && (
        <>
          <div
            className="ss__ctxmenu-overlay"
            onPointerDown={() => setContextMenu(null)}
            onContextMenu={(event) => { event.preventDefault(); setContextMenu(null); }}
          />
          <div
            className="ss__ctxmenu"
            role="menu"
            aria-label="单元格菜单"
            style={{
              left: `clamp(6px, ${contextMenu.x}px, 100vw - 196px)`,
              top: menuTop,
              maxHeight: `calc(100dvh - ${menuTop} - 6px)`,
            }}
            onKeyDown={e => {
              e.stopPropagation();
              const target = e.target as HTMLElement;
              if (e.key === "ArrowRight" && target.getAttribute("aria-haspopup") === "menu") {
                e.preventDefault();
                if (target.getAttribute("aria-expanded") !== "true") target.click();
                requestAnimationFrame(() => target.nextElementSibling?.querySelector<HTMLElement>("button:enabled")?.focus());
                return;
              }
              const submenu = target.closest('[role="menu"]');
              if ((e.key === "ArrowLeft" || e.key === "Escape") && submenu && submenu !== e.currentTarget) {
                e.preventDefault();
                const trigger = submenu.previousElementSibling as HTMLElement | null;
                setContextMenu({ ...contextMenu, submenu: undefined });
                trigger?.focus();
                return;
              }
              if (e.key === "ArrowDown" && target.getAttribute("aria-expanded") === "true") {
                const first = target.nextElementSibling?.querySelector<HTMLElement>("button:enabled");
                if (first) {
                  e.preventDefault();
                  first.focus();
                  return;
                }
              }
              if (e.key === "Escape" || e.key === "Tab") {
                e.preventDefault();
                setContextMenu(null);
                e.currentTarget.closest("main")?.querySelector<HTMLElement>(".ss-grid__viewport")?.focus();
              }
              navigateMenu(e);
            }}
            onPointerDown={(event) => event.stopPropagation()}
          >
            <button role="menuitem" autoFocus aria-haspopup="menu" aria-expanded={contextMenu.submenu === "插入"} aria-label="插入"
              onClick={() => setContextMenu({ ...contextMenu, submenu: contextMenu.submenu === "插入" ? undefined : "插入" })}>
              插入 <span style={{ float: "right" }}>{contextMenu.submenu === "插入" ? "▴" : "▾"}</span>
            </button>
            {contextMenu.submenu === "插入" && <div role="menu" aria-label="插入">
              <button role="menuitem" disabled={!addReview} onClick={addReview}>批注</button>
              <button role="menuitem" disabled={!canLink} onClick={() => openLink(false)}>{linkCell?.attrs.hyperlink || linkCell?.attrs.internalLink ? "编辑链接" : "链接"}</button>
              <button role="menuitem" disabled={!canLink} onClick={() => openLink(true)}>在线文档</button>
              <button role="menuitem" disabled={!insertMedia} onClick={() => insertMedia?.("cellImage")}>单元格图片</button>
              <button role="menuitem" disabled={!insertMedia} onClick={() => insertMedia?.("floatingImage")}>浮动图片</button>
              <button role="menuitem" disabled={!insertMedia} onClick={() => insertMedia?.("attachment")}>本地文件</button>
            </div>}
            {pivotAt(sheet?.metadata.pivots, reviewCell.row, reviewCell.column) && (
              <button role="menuitem" disabled={!openPivot} onClick={() => {
                setActiveCell(reviewCell);
                setSelection({ kind: "cells", anchor: reviewCell, focus: reviewCell });
                setContextMenu(null);
                openPivot?.();
              }}>编辑或刷新透视表</button>
            )}
            <button role="menuitem" onClick={() => { void copySelection(); setContextMenu(null); }}>复制</button>
            <button role="menuitem" disabled={!selectionWritable} onClick={() => { cutSelection(); setContextMenu(null); }}>剪切</button>
            <button role="menuitem" disabled={permission !== "edit"} onClick={() => { void pasteClipboard("all"); setContextMenu(null); }}>粘贴</button>
            <button role="menuitem" disabled={permission !== "edit" || !clipboardHasContent} onClick={() => { void pasteClipboard("values"); setContextMenu(null); }}>仅粘贴数值</button>
            <button role="menuitem" disabled={permission !== "edit" || !clipboardHasContent} onClick={() => { void pasteClipboard("formats"); setContextMenu(null); }}>仅粘贴格式</button>
            <button role="menuitem" disabled={permission !== "edit" || !range} onClick={() => { handleTransposePaste(); setContextMenu(null); }}>转置粘贴</button>
            <span className="ss__separator" />
            <button role="menuitem" disabled={!selectionWritable} onClick={() => { clearSelectionContents(); setContextMenu(null); }}>清除内容</button>
            <button role="menuitem" disabled={!selectionWritable} onClick={() => { clearSelectionFormatting(); setContextMenu(null); }}>清除格式</button>
            <span className="ss__separator" />
            {cellShiftGroups.map(({ title, options }) => {
              const expanded = contextMenu.submenu === title;
              return <div key={title} className="ss__cell-shift">
                <button role="menuitem" aria-haspopup="menu" aria-label={title} aria-expanded={expanded}
                  disabled={!shiftCells} onClick={() => setContextMenu({ ...contextMenu, submenu: expanded ? undefined : title })}>
                  {title}<span aria-hidden="true" style={{ float: "right" }}>{expanded ? "▴" : "▾"}</span>
                </button>
                {expanded && <div role="menu" aria-label={title}>
                  {options.map(({ direction, label }) => <button key={direction} role="menuitem"
                    disabled={!shiftCells} onClick={event => {
                      event.currentTarget.closest("main")?.querySelector<HTMLElement>(".ss-grid__viewport")?.focus({ preventScroll: true });
                      shiftCells?.(direction);
                    }}>{label}</button>)}
                </div>}
              </div>;
            })}
            <button role="menuitem" disabled={protectedWorkbook || splitsPivot(pivots, "row", focusedCell.row)} onClick={() => { insertRow(focusedCell.row); setContextMenu(null); }}>在上方插入行</button>
            <button role="menuitem" disabled={protectedWorkbook || splitsPivot(pivots, "row", focusedCell.row + 1)} onClick={() => { insertRow(focusedCell.row + 1); setContextMenu(null); }}>在下方插入行</button>
            <button role="menuitem" disabled={protectedWorkbook || splitsPivot(pivots, "row", rowForDelete, true)} onClick={() => { deleteRow(rowForDelete); setContextMenu(null); }}>删除行</button>
            <span className="ss__separator" />
            <button role="menuitem" disabled={protectedWorkbook || splitsPivot(pivots, "column", focusedCell.column)} onClick={() => { insertColumn(focusedCell.column); setContextMenu(null); }}>在左侧插入列</button>
            <button role="menuitem" disabled={protectedWorkbook || splitsPivot(pivots, "column", focusedCell.column + 1)} onClick={() => { insertColumn(focusedCell.column + 1); setContextMenu(null); }}>在右侧插入列</button>
            <button role="menuitem" disabled={protectedWorkbook || splitsPivot(pivots, "column", columnForDelete, true)} onClick={() => { deleteColumn(columnForDelete); setContextMenu(null); }}>删除列</button>
            <span className="ss__separator" />
            <button role="menuitem" disabled={permission !== "edit" || !range} onClick={() => { handleToggleCheckboxCells(); setContextMenu(null); }}>插入/切换复选框</button>
            <button role="menuitem" disabled={permission !== "edit" || !range} onClick={() => { handleMergeIdentical(); setContextMenu(null); }}>合并相同单元格</button>
            <button role="menuitem" disabled={!canCreateSmart || resultSheet || !range}
              onClick={() => void createSmart(sheet?.id, range ?? undefined)}>用所选数据新建智能表</button>
            <button role="menuitem" disabled={!canWriteChart} onClick={() => { void openOrCreateChart("column"); setContextMenu(null); }}>创建图表</button>
            <span className="ss__separator" />
            <button role="menuitem" disabled={hasPrivacy || permission !== "edit" || !range} onClick={() => { sortSelection("ascending"); setContextMenu(null); }}>升序排序</button>
            <button role="menuitem" disabled={hasPrivacy || permission !== "edit" || !range} onClick={() => { sortSelection("descending"); setContextMenu(null); }}>降序排序</button>
          </div>
        </>
      )}

      {sheetMenu && (
        <>
          <div className="ss__ctxmenu-overlay" onPointerDown={() => setSheetMenu(null)} />
          <div
            className="ss__ctxmenu"
            role="menu"
            aria-label="工作表操作"
            style={{ left: Math.min(sheetMenu.x, window.innerWidth - 180), top: Math.max(8, sheetMenu.y - 181) }}
            onPointerDown={(event) => event.stopPropagation()}
          >
            <button role="menuitem" disabled={protectedWorkbook || sheetMenu.sheetId === protection?.collectionSheetId} onClick={() => { setRenameSheetId(sheetMenu.sheetId); setSheetMenu(null); }}>重命名工作表</button>
            <button role="menuitem" disabled={!canCreateSmart || sheetMenu.sheetId === protection?.collectionSheetId}
              onClick={() => void createSmart(sheetMenu.sheetId)}>生成智能表</button>
            <button role="menuitem" onClick={() => { duplicateSheet(sheetMenu.sheetId); setSheetMenu(null); }}>复制工作表</button>
            <button role="menuitem" onClick={() => { triggerExport("csv", sheetMenu.sheetId); setSheetMenu(null); }}>导出本表 CSV</button>
            <button role="menuitem" disabled={protectedWorkbook || sheetMenu.sheetId === protection?.collectionSheetId || model.sheets.length <= 1} onClick={() => { deleteSheet(sheetMenu.sheetId); setSheetMenu(null); }}>删除工作表</button>
          </div>
        </>
      )}

      <div className="ss__workspace-shell">
        <div className="ss__workspace">
          {sheet && (
            <SpreadsheetGrid
              onRevealFloating={() => setShowFloatingImages(true)}
              showFloatingImages={showFloatingImages}
              submitMedia={canManageMedia ? commands => submit(commands, "local", {
                expectedSnapshot: session.offlineState.snapshot?.artifact,
              }) : undefined}
              revealCell={searchDestination}
              linkSheets={model.sheets}
              onFollowLink={({ sheetId, range }) => {
                const target = model.sheets.find(s => s.id === sheetId);
                if (!target) return;
                const anchor = mergedAnchor({ row: range.startRow, column: range.startColumn }, target.metadata.mergedRanges);
                setActiveSheetId(sheetId);
                setActiveCell(anchor);
                setSelection({ kind: "cells", anchor, focus: { row: range.endRow, column: range.endColumn } });
                setSearchDestination(anchor);
              }}
              onPivotFilter={openPivot && !resultSheet ? (row, column) => {
                const anchor = { row, column };
                setSelection({ kind: "cells", anchor, focus: anchor });
                setActiveCell(anchor);
                setPivotDialogOpen("filter");
              } : undefined}
              reviewMarkers={reviews.markers}
              onReview={(threadId, row, column) => {
                locateReview({ sheetId: sheet.id, row, column });
                reviews.show({ kind: "thread", id: threadId });
              }}
              id={id}
              sheetId={sheet.id}
              sheet={sheet}
              renderBounds={bounds}
              fullSheetCells={fullActiveSheetCells}
              revision={revision}
              selection={selection}
              extraRanges={extraRanges}
              editing={editing}
              accessAt={resultSheet || policy || pivots?.length ? accessAt : undefined}
              canEdit={!saving && !resultSheet}
              editingInitial={editingInitial}
              onCellContextMenu={(row, column, position) => {
                setRowMenu(null);
                setColMenu(null);
                // Right-clicking a selected range must not collapse it or apply the format painter.
                const cell = { row, column };
                if (!areas.some(area => row >= area.startRow && row <= area.endRow && column >= area.startColumn && column <= area.endColumn)) {
                  setSelection({ kind: "cells", anchor: cell, focus: cell });
                  setActiveCell(cell);
                }
                setContextMenu({ ...position, cell });
              }}
              onRowContextMenu={(row, position) => {
                setContextMenu(null);
                setColMenu(null);
                const preserve = selection?.kind === "row" && range && row >= range.startRow && row <= range.endRow;
                const startRow = preserve ? range.startRow : row;
                const endRow = preserve ? range.endRow : row;
                setEditing(null);
                setSelection({ kind: "row", row: startRow, endRow });
                setActiveCell({ row: startRow, column: 0 });
                setRowMenu({ ...position, startRow, endRow });
              }}
              privateColumns={privateColumns}
              onColumnContextMenu={(column, position) => {
                setContextMenu(null);
                setRowMenu(null);
                setColMenu({ ...position, column });
              }}
              onUnhideRows={(first, last) => updateRows(first, last, { hidden: false })}
              onSelect={selectCell}
              onSelectionEnd={paintStyle ? (target) => {
                if (!saving && activeSheetId && permission === "edit") {
                  void submit([formatRangeCommand(activeSheetId, target, paintStyle)]);
                }
                setPaintStyle(null);
              } : undefined}
              onSelectRow={selectRow}
              onSelectColumn={selectColumn}
              onSelectAll={selectAll}
              onActivate={activateCell}
              onEditCommit={commitEdit}
              onEditCancel={() => { inputDraft.clear(); setEditing(null); }}
              onEditChange={(value) => {
                setEditingValue(value);
                if (activeSheetId && editing) inputDraft.update("grid", activeSheetId, editing, value);
              }}
              onProjectionCells={receiveProjectionCells}
              onValuesUpdate={setEvaluatedValues}
              chartTools={{
                actions: chartGrid,
                visible: showCharts,
                canEdit: canWriteChart,
                canDelete: canDeleteChart,
                select: (chartId, open) => {
                  setActiveChartId(chartId);
                  if (open) { setHistoryOpen(false); setChartPanelOpen(true); }
                },
                move: (chartId, frame) => editChart(chartId, { frame }),
                remove: chartId => editChart(chartId, null),
              }}
              projectWindow={projectWindow}
              onFillRange={handleFillRange}
              onToggleCheckbox={handleToggleCheckbox}
              onPickValidationOption={handlePickValidationOption}
              onApplyColumnFilter={applyColumnFilterPopover}
              onSortColumn={hasPrivacy ? undefined : (col, dir) => {
                const af = sheet.metadata.autoFilter;
                if (af && af.range.endRow > af.range.startRow) {
                  sortSelection(dir, col, { ...af.range, startRow: af.range.startRow + 1 });
                } else {
                  sortSelection(dir, col);
                }
              }}
              onResizeRowHeight={(row, heightPt) => updateRows(row, row, { height: heightPt })}
              columnWidths={activeSheetId ? sheetColWidths[activeSheetId] : undefined}
              onResizeColumnWidth={handleResizeColumnWidth}
              onAutoFitColumnWidth={handleAutoFitColumnWidth}
              spotlight={spotlight}
              showGridlines={showGridlines}
              showZeroValues={showZeroValues}
              showFormulas={showFormulas}
              zoom={zoom}
            />
          )}
          {!sheet && <p className="ss-status">请选择一个工作表。</p>}
        </div>

        <SpreadsheetReviews reviews={reviews} sheets={model.sheets} policy={policy ?? (hasPrivacy ? { version: 0, rules: [], privateColumns: protection?.privateColumns } : undefined)} revision={revision}
          start={addReview} locate={locateReview}
          synced={!saving && !session.offlineState.offline && !session.offlineState.pendingCount && !session.offlineState.conflicts} />
        {chartPanelOpen && activeSheetId && (
          <SpreadsheetChartPanel
            key={activeSheetId}
            sheetId={activeSheetId}
            charts={activeSheetCharts}
            activeChartId={activeChartId}
            projectWindow={projectWindow}
            canEdit={canWriteChart}
            canDelete={canDeleteChart}
            onSelectChart={chartId => {
              setActiveChartId(chartId);
              setShowCharts(true);
              chartGrid.current?.reveal(chartId);
            }}
            onUpdateChart={editChart}
            onDeleteChart={(chartId) => editChart(chartId, null)}
            onCreateFromSelection={(type) => openOrCreateChart(type)}
            onClose={() => setChartPanelOpen(false)}
          />
        )}

        {historyOpen && (
          <SpreadsheetHistoryDrawer
            key={nameRequest} kind="spreadsheet" title={docTitle} nameRequest={nameRequest} onOpenArtifact={onOpenArtifact}
            id={id}
            revision={saving || session.offlineState.offline || session.offlineState.pendingCount || session.offlineState.conflicts ? null : revision}
            busy={historyBusy}
            onRestore={(v) => void restoreHistoryVersion(v)}
            onClose={() => setHistoryOpen(false)}
          />
        )}
      </div>

      {/* Modals */}
      {functionDialogOpen && (
        <SpreadsheetFunctionDialog
          onInsert={insertFunctionFromCatalog}
          onClose={() => setFunctionDialogOpen(false)}
        />
      )}

      {pivotDialogOpen && activeSheetId && session.fullModel && (
        <SpreadsheetPivotDialog
          range={effectiveDataRange}
          session={session}
          existing={selectedPivot}
          startWithFilter={pivotDialogOpen === "filter"}
          onSaved={(sheetId, row, column, message) => {
            setActiveSheetId(sheetId);
            const anchor = { row, column };
            setActiveCell(anchor);
            setSelection({ kind: "cells", anchor, focus: anchor });
            setSearchDestination(anchor);
            setMenuNotice(message);
            closePivot();
          }}
          onClose={closePivot}
        />
      )}

      {splitDialogOpen && range && (
        <SplitColumnDialog
          range={range}
          cellsByKey={cellsByCoordinate}
          busy={saving}
          onApply={handleSplitColumn}
          onClose={() => setSplitDialogOpen(false)}
        />
      )}

      {dedupeDialogOpen && range && (
        <RemoveDuplicatesDialog
          range={range}
          cellsByKey={cellsByCoordinate}
          busy={saving}
          onApply={handleRemoveDuplicates}
          onClose={() => setDedupeDialogOpen(false)}
        />
      )}

      {templatesOpen && (
        <SpreadsheetTemplatesDialog
          newSheet={templateInNewSheet}
          busy={saving}
          onApplyTemplate={handleApplyTemplate}
          onClose={() => setTemplatesOpen(false)}
        />
      )}

      {infoOpen && session.fullModel && (
        <SpreadsheetInfoDialog
          title={docTitle}
          revision={revision}
          model={session.fullModel}
          activeSheetId={activeSheetId}
          onClose={() => setInfoOpen(false)}
        />
      )}

      {shortcutsOpen && <SpreadsheetShortcutsDialog onClose={() => setShortcutsOpen(false)} />}

      <div className="ss__statusbar" aria-live="polite">
        <div className="ss__statusbar-info" tabIndex={0} role="group" aria-label="当前选区与统计"
          onKeyDown={event => {
            const bar = event.currentTarget;
            if (event.key === "Home") bar.scrollLeft = 0;
            else if (event.key === "End") bar.scrollLeft = bar.scrollWidth;
            else if (event.key === "ArrowLeft" || event.key === "ArrowRight") bar.scrollLeft += event.key === "ArrowLeft" ? -80 : 80;
            else return;
            event.preventDefault();
            event.stopPropagation();
          }}>
          <span>单元格 {activeLabel}</span>
          {rangeLabel && <span>选区 {rangeLabel}</span>}
          {model.metadata.calculationMode === "manual" && (
            <button type="button" className="ss__status-btn is-active" onClick={recalculate}
              aria-label="手动计算 · 立即计算 (F9)" title="输入值变化后保留上次结果，按 F9 重新计算。重新打开时按最新数据计算。">
              手动计算 · 立即计算 (F9)
            </button>
          )}
          <span className="ss__statusbar-spacer" />
          {selectionStats.count > 0 && (
            <div className="ss__statusbar-stats" aria-label="选区统计">
              <span>计数: <strong>{selectionStats.count}</strong></span>
              {selectionStats.numericCount > 0 && (
                <>
                  <span>求和: <strong>{formatStatNumber(selectionStats.sum)}</strong></span>
                  <span>平均值: <strong>{formatStatNumber(selectionStats.average)}</strong></span>
                  <span>最大: <strong>{formatStatNumber(selectionStats.max)}</strong></span>
                  <span>最小: <strong>{formatStatNumber(selectionStats.min)}</strong></span>
                </>
              )}
            </div>
          )}
        </div>
        <button
          type="button"
          className={`ss__status-btn${spotlight ? " is-active" : ""}`}
          onClick={() => setSpotlight((v) => !v)}
          aria-pressed={spotlight} aria-label="聚光灯"
          title="聚光灯：高亮当前单元格所在行和列"
        >
          聚光灯
        </button>
        <div className="ss__zoom-ctrl" aria-label="缩放比例">
          <button type="button" aria-label="缩小" disabled={zoom <= 50} onClick={() => setZoom((z) => Math.max(50, z - 10))}>−</button>
          <button type="button" aria-label="重置缩放" onClick={() => setZoom(100)}>{zoom}%</button>
          <button type="button" aria-label="放大" disabled={zoom >= 200} onClick={() => setZoom((z) => Math.min(200, z + 10))}>＋</button>
        </div>
        <span className="ss__status-meta">{model.sheets.length} 个工作表</span>
        <span className="ss__status-meta">revision {revision}</span>
      </div>

      <footer className="ss__sheetbar">
        {model.sheets.map((sheetItem) => (
          <div
            key={sheetItem.id}
            className={`ss__sheet-tab${sheetItem.id === effectiveSheetId ? " is-active" : ""}`}
            onClick={() => {
              dismissSmart(undefined);
              setSelection({ kind: "cells", anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
              setActiveCell({ row: 0, column: 0 });
              setEditing(null);
              setActiveSheetId(sheetItem.id);
            }}
            onContextMenu={(event) => {
              event.preventDefault();
              setSheetMenu({ sheetId: sheetItem.id, x: event.clientX, y: event.clientY });
            }}
          >
            {renameSheetId === sheetItem.id ? (
              <input
                className="ss__sheet-rename"
                defaultValue={sheetItem.name}
                autoFocus
                onClick={(event) => event.stopPropagation()}
                onBlur={(event) => renameSheet(sheetItem.id, event.target.value)}
                onKeyDown={(event) => {
                  if (event.key === "Enter") event.currentTarget.blur();
                  if (event.key === "Escape") setRenameSheetId(null);
                }}
              />
            ) : (
              <span
                title={protectedWorkbook ? "受保护的工作簿不能重命名工作表" : "双击重命名，右键更多操作"}
                onDoubleClick={(event) => {
                  event.stopPropagation();
                  if (!protectedWorkbook && sheetItem.id !== protection?.collectionSheetId) setRenameSheetId(sheetItem.id);
                }}
              >
                {sheetItem.name}
              </span>
            )}
            {model.sheets.length > 1 && (
              <button
                className="ss__sheet-close" disabled={protectedWorkbook || sheetItem.id === protection?.collectionSheetId}
                title="删除工作表"
                onClick={(event) => {
                  event.stopPropagation();
                  deleteSheet(sheetItem.id);
                }}
              >
                ×
              </button>
            )}
          </div>
        ))}
        <button className="ss__sheet-add" title="新建工作表" onClick={addSheet}>＋</button>
        <button className="ss__smart" disabled={!canCreateSmart} aria-label="新建智能表" onClick={() => void createSmart()}>＋ 智能表</button>
        {activeSmart && <button className="ss__smart" disabled={!!editing || saving} onClick={() => dismissSmart(undefined)}>打开智能表</button>}
      </footer>
    </main>
  );
}

function MainShell({ onBack, title, children }: { onBack: () => void; title: string; children: ReactNode }) {
  return (
    <main className="ss" aria-label="电子表格编辑器">
      <header className="ss__header">
        <button className="ss__back" type="button" onClick={onBack}>‹ 所有文件</button>
        <div className="ss__title">
          <span className="ss__eyebrow">电子表格</span>
          <strong>{title || "未命名表格"}</strong>
        </div>
      </header>
      <div className="ss__workspace">{children}</div>
      <div className="ss__statusbar" />
      <footer className="ss__sheetbar" />
    </main>
  );
}

function navKeyFromEvent(event: ReactKeyboardEvent): NavKey | null {
  switch (event.key) {
    case "ArrowUp": return "up";
    case "ArrowDown": return "down";
    case "ArrowLeft": return "left";
    case "ArrowRight": return "right";
    case "Home": return "home";
    case "End": return "end";
    case "PageUp": return "pageUp";
    case "PageDown": return "pageDown";
    case "Tab": return event.shiftKey ? "shiftTab" : "tab";
    default: return null;
  }
}

function parseCellValue(text: string): unknown {
  const trimmed = text.trim();
  if (/^[+-]?\d+(\.\d+)?$/.test(trimmed)) return Number(trimmed);
  if (trimmed === "TRUE") return true;
  if (trimmed === "FALSE") return false;
  return text;
}

function cellDisplayValue(value: unknown): string {
  if (value === null || value === undefined) return "";
  if (typeof value === "string") return value;
  if (typeof value === "number") return String(value);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return String(value);
}
