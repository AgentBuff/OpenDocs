import { useFormulaTrace } from "./formulaTrace.js";
import { FormulaTracePanel } from "./FormulaTracePanel.js";
import { workbookLocation } from "./workbookLocation.js";
import { specialSelection } from "./specialSelection.js";
import { visibleNames } from "./namedRanges.js";
import { NameBox, NameManager, type NamesProps } from "./SpreadsheetNames.js";
import { CellHistoryDialog } from "./CellHistoryDialog.js";
import { restoreInputCommand, type HistoryAddress } from "./cellHistory.js";
import { useSheetMentions } from "./sheetMentions.js";
import { spreadsheetValidationOptions } from "@open-office/artifact-engine";
import { inputSummary } from "./rowInputs.js";
import { nextRosterBlank } from "./rosterTools.js";
import { RemoveDuplicatesDialog, type DuplicatePlan } from "./SpreadsheetDedupeDialog.js";
import { SplitColumnDialog } from "./SpreadsheetSplitDialog.js";
import { splitCommands, type SplitPlan } from "./spreadsheetSplit.js";
import { ValidationDialog } from "./SpreadsheetValidationDialog.js";
import { ValidationRulesDialog } from "./ValidationRulesDialog.js";
import { SubtotalDialog } from "./SubtotalDialog.js";
import { ImportDataDialog } from "./ImportDataDialog.js";
import { type ColumnSpan, columnSpans, fitWidths, hiddenColumns, hiddenRuns, layoutChanges } from "./columnLayout.js";
import { collectCollapsedOutlineIndices, hasMatchingOutlineGroup, validateNewOutlineGroup } from "./spreadsheetOutline.js";
import { DATE_FORMAT, temporalFormat, fieldsFor, validationHint, temporalEditText, listType, rulesAt, validationKind, type ValidationFields } from "./spreadsheetValidation.js";
import { SpreadsheetPrint, usePrintShortcut } from "./SpreadsheetPrint.js";
import type { PrintSource } from "./spreadsheetPrintData.js";
import { movedRosterDraft, reconnectedDraft, type RosterDraft } from "./movedRosterDraft.js";
import { loadArtifactEngine } from "@open-office/artifact-engine";
import { PasteSpecialDialog, type SpecialOptions } from "./PasteSpecialDialog.js";
import { clipboardTable, formulaContents, linkClipboard, pasteTranslation, repeatClipboard, pastedWidths, pasteValues, readSheetClipboard, writeSheetClipboard,
  type ClipboardTable, type PasteChoice, type Widths } from "./spreadsheetClipboard.js";
import { entryAttrs, entryFormat, externalPaste, mixedEntries, typedEntry } from "./spreadsheetInput.js";
import { groupedAmounts, percentEditText, timestampKey } from "./numericEntry.js";
import { buildPersonalSort, personalSortColumn, sortDescription } from "./personalOrder.js";
import { SavedFilterViews, SavedFilterViewsDialog } from "./SavedFilterViews.js";
import type { ColumnFilterTab } from "./ColumnFilterMenu.js";
import { changedFilter, inferredFilter, splitProjection, useFilterView } from "./spreadsheetFilterView.js";
import { SpreadsheetFormulaSuggestions } from "./SpreadsheetFormulaSuggestions.js";
import { closeFormulaCalls } from "./formulaReferences.js";
import { SpreadsheetPeople, useSpreadsheetPresence } from "./SpreadsheetPresence.js";
import { extendSelection, selectionTip } from "./gridNavigation.js";
import { useGridNavigation } from "./useGridNavigation.js";
import { useFormulaPointing } from "./useFormulaPointing.js";
import { DEFAULT_ROWS, MAX_ROWS, MAX_COLUMNS } from "./sheetDimensions.js";
import { startFileDownload } from "../interaction/fileDownload.js";
import { SheetAgentButton } from "./SheetAgentButton.js";
import { authFetch, EditorAccountBadge, useOptionalAuth } from "../auth/index.js";
import { studioCells } from "./studioCells.js";
import { AgentProposalBanner } from "../chrome/AgentProposalBanner.js";
import { useStudioSession } from "../hooks/useStudioSession.js";
import { buildOfficeAgentContext } from "../runtime/agentContext.js";
import type { StudioConnection } from "../studioBridge.js";
import { SpreadsheetImportReport } from "./SpreadsheetImportReport.js";
import { ImportRangeDialog } from "./ImportRangeDialog.js";
import { useArtifactVisit } from "../hooks/useArtifactVisit.js";
import { SpreadsheetCellFormatDialog, type FormatTarget } from "./SpreadsheetCellFormatDialog.js";
import { cellContent, formulaErrorText } from "./spreadsheetCellDisplay.js";
import { spreadsheetCellText, useSpreadsheetInputDraft } from "./useSpreadsheetInputDraft.js";
import { OfflineSyncPanel } from "../chrome/OfflineSyncPanel.js";
import { FloatingNoticeCard, FloatingNoticeStack, FloatingToast } from "../chrome/FloatingNotice.js";
import { SpreadsheetRowMenu, type RowMenuAction } from "./SpreadsheetRowMenu.js";
import { commitArtifactTitle } from "../interaction/artifactTitleCommits.js";
import { SmartTableDesk } from "./SmartTableDesk.js";
import { smartCommands } from "./smartTable.js";
import { CollectionDialog } from "../collection/CollectionDialog.js";
import { SpreadsheetPrivacy, useOwnerProtection, type PrivacyTarget } from "./SpreadsheetPrivacy.js";
import { personalSortScope, sortBody, sortScope, type SortScope } from "./spreadsheetSort.js";
import { SpreadsheetSortDialog } from "./SpreadsheetSortDialog.js";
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
  DateSystem, DataValidationRule,
  FilterPredicate,
  GridRange,
  OutlineAxis,
  SheetModel,
} from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue, SpreadsheetGridCell } from "@open-office/schema/api";
import { directionalFill, fillExtension, fillSize, quickFillPreview, type FillDirection, type FillPlan } from "./spreadsheetFill.js";
import type { SemanticCommandInput } from "@open-office/sdk";
import { Popover, ThemeSwitcher, useThemeRuntime } from "@open-office/ui";
import { ChartBarIcon, CheckCircleIcon, ClockIcon, HamburgerIcon, HomeIcon, PlusIcon, RedoIcon, RefreshIcon, UndoIcon } from "../icons/index.js";

import { syncedRevision, useRevisionCopy } from "../hooks/useRevisionCopy.js";
import { SpreadsheetProtection, cellAccess, privateColumn, rangeEditable, rangeVisible } from "./SpreadsheetProtection.js";
import { DocumentSharePanel, documentShareUrl } from "../chrome/DocumentSharePanel.js";
import { useArtifactTitleInput } from "../interaction/useArtifactTitleInput.js";
import { api, type ArtifactKind, type SpreadsheetPolicy } from "../api.js";
import { SpreadsheetFindPanel, useSpreadsheetFind } from "./SpreadsheetFindPanel.js";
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
  buildHighlightDuplicatesRule,
  buildMergeIdenticalCommands,
  buildRejectDuplicatesRule,
  buildSpreadsheetTemplateCommands,
  buildToggleCheckboxCommands,
  buildTransposeCommands,
  findDuplicateHighlightRuleIds,
  findRejectDuplicatesRuleIds,
  resolveDuplicatesScope,
  SPREADSHEET_TEMPLATES,
  type SpreadsheetTemplateDescriptor,
} from "./spreadsheetDataTools.js";
import { clearConditionalAreas } from "./spreadsheetConditionalRules.js";
import { autoSumPlan } from "./autoSumPlan.js";
import { useSelectionStats } from "./useSelectionStats.js";
import { spreadsheetConflictLabel, spreadsheetConflictPreview } from "./spreadsheetConflictPreview.js";
import { type ChartType, type SpreadsheetChartSpec } from "./chartEngine.js";
import { buildCloneSheetCommands } from "./spreadsheetDuplicate.js";
import {
  upsertChartCommand,
  deleteChartCommand,
  setColumnLayoutCommand, setRowLayoutCommand,
  autoFunctions, type AutoFunction, type SumDirection,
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
  rangeRef as namedRangeLabel,
  parseRangeRef,
  editNamedRangeCommand,
  setCalculationModeCommand,
  setRowDimensionsCommand, setColumnDimensionsCommand,
  setCellCommand,
  setAutoFilterCommand,
  upsertFilterColumnCommand,
  clearFilterColumnCommand,
  upsertDataValidationCommand,
  deleteDataValidationCommand,
  groupAxisCommand,
  ungroupAxisCommand,
  setAxisGroupCollapsedCommand,
  setOutlineLevelCommand,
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
  mergedAnchor,
  projectClipboardRange,
  parseSpreadsheetClipboard,
  transposeSpreadsheetClipboard,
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

interface Props {
  studio?: StudioConnection;
  rosterDraft?: { current: RosterDraft | null };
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

export function SpreadsheetStudio({ studio, id, title, importWarnings, onBack: back, onOpenArtifact: openArtifact, policy, rosterDraft }: Props) {
  const auth = useOptionalAuth();
  const [askedStudio, setAskedStudio] = useState(0);
  const [showImportReport, setShowImportReport] = useState(true);
  const warnings = policy ? undefined : importWarnings;
  const { theme, themeLabel, toggleTheme } = useThemeRuntime();
  const darkTheme = theme.includes("dark");
  const session = useSpreadsheetSession(id, Boolean(policy), JSON.stringify(policy ?? {}), policy?.version, policy?.cellWriteMode === "ss-cell-v1");
  useArtifactVisit(id, !studio && !!session.model);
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
  useLayoutEffect(() => {
    if (!policy && (hasPrivacy || ownerProtection?.rules.length || ownerProtection?.collectionSheetId)) {
      session.offlineSession.restrictSheetCopies();
    }
  }, [policy, hasPrivacy, ownerProtection, session.offlineSession]);
  const rowPrivacy = protection?.privateColumns?.find(c => c.sheetId === activeSheetId && c.wholeRow);
  const privateColumns = useMemo(() => protection?.privateColumns?.filter(c => c.sheetId === activeSheetId).map(c => c.column), [protection, activeSheetId]);
  const protectedWorkbook = hasPrivacy || Boolean(policy?.rules.length);
  const protectedAxes = resultSheet || (!!policy && protectedWorkbook);
  const partialView = Boolean(policy && hasPrivacy) || Boolean(policy?.rules.some(r => r.defaultAccess === "hidden"));
  const restrictedSheet = Boolean(policy && privateColumns?.length) || Boolean(policy?.rules.some(r => r.sheetId === activeSheetId && r.defaultAccess !== "edit"));
  const availableCapabilities = useMemo(() => {
    if (!protectedWorkbook) return capabilities;
    const allowed = new Set(capabilities);
    if (hasPrivacy) {
      allowed.delete("spreadsheet.sortRange");
      allowed.delete("spreadsheet.history");
    }
    for (const command of ["upsertPivot", "detachPivot", "upsertMedia", "deleteMedia", "setSheetMetadata", "shiftCells", "insertRows", "deleteRows", "insertColumns", "deleteColumns", "renameSheet", "deleteSheet", "editNamedRange", "setCalculationMode"]) {
      if (!protectedAxes && ["insertRows", "deleteRows", "insertColumns", "deleteColumns"].includes(command)) continue;
      allowed.delete("spreadsheet." + command);
    }
    if (restrictedSheet) for (const command of ["setRowLayout", "setColumnLayout", "upsertChart", "deleteChart", "setFreezePane",
      "setAutoFilter", "upsertFilterColumn", "clearFilterColumn", "setRowDimensions", "setColumnDimensions",
      "upsertConditionalFormat", "deleteConditionalFormat", "upsertDataValidation", "deleteDataValidation",
      "groupAxis", "ungroupAxis", "setAxisGroupCollapsed", "setOutlineLevel"]) {
      allowed.delete("spreadsheet." + command);
    }
    return allowed;
  }, [capabilities, protectedWorkbook, restrictedSheet, hasPrivacy, protectedAxes]);

  // Title editing & File menu
  const { value: docTitle, input: titleInput, acceptInitialTitle } = useArtifactTitleInput(
    id, title, "未命名表格", Boolean(policy), () => setMenuNotice("工作簿标题已更新"),
    message => session.reportError(message),
  );
  const [fileMenuOpen, setFileMenuOpen] = useState(false);

  const [extraRanges, setExtraRanges] = useState<GridRange[]>([]);
  // Point-and-click adds the active area last. Automatic selections start
  // at the first match and keep their remaining areas in reading order.
  const [located,setLocated]=useState<{sheetId:string; matches:GridRange[]; index:number; extras:GridRange[]}>();
  useLayoutEffect(()=>{
    setLocated(undefined);
    setExtraRanges([]);
  },[id,policy?.version,protection?.version]);
  useLayoutEffect(()=>{
    if (located?.sheetId===activeSheetId && located.extras===extraRanges) return;
    setLocated(undefined);
    setExtraRanges([]);
  },[activeSheetId]);
  const setSelection = useCallback((value: React.SetStateAction<CellSelection | null>) => {
    setExtraRanges([]);
    setPrimarySelection(value);
  }, []);
  const [selection, setPrimarySelection] = useState<CellSelection | null>({ kind: "cells", anchor: { row: 0, column: 0 }, focus: { row: 0, column: 0 } });
  const [activeCell, setActiveCell] = useState<CellCoordinate>({ row: 0, column: 0 });
  const [editing, setEditing] = useState<CellCoordinate | null>(null);
  const [editingValue, setEditingValue] = useState("");
  const [formulaDraft, setFormulaDraft] = useState<{ sheetId: string; cell: CellCoordinate; value: string; referenceSheetId?: string } | null>(null);
  const formulaDraftRef = useRef<typeof formulaDraft>(null);
  const formulaInputRef = useRef<HTMLInputElement>(null);
  const gridEditor = useRef<HTMLInputElement>(null);
  const [barFocused, setBarFocused] = useState(false);
  const [importPicker,setImportPicker] = useState(false);
  const [importFromMenu, setImportFromMenu] = useState(false);
  const importWasOpen = useRef(false);
  useLayoutEffect(() => {
    // A checked range returns asynchronously. requestAnimationFrame may run
    // while the modal still makes the parent inert. Focus after its removal.
    if (!importPicker && importWasOpen.current && formulaDraftRef.current) {
      const field = formulaInputRef.current;
      field?.focus({ preventScroll: true });
      if (field) field.setSelectionRange(field.value.length, field.value.length);
    }
    importWasOpen.current = importPicker;
  }, [importPicker]);
  const [acIndex, setAcIndex] = useState(0);
  const [acDismissed, setAcDismissed] = useState(false);

  const cellCommitInFlight = useRef(false);
  // Capture the edit baseline before the first keystroke. An untouched
  // double-click must never submit the old value after a remote update.
  const pristineGridBaseline = useRef<string | null>(null);
  const inputDraft = useSpreadsheetInputDraft(id, session.offlineState.ownerId, session.fullModel, !policy && !loading && Boolean(session.fullModel), session.offlineSession.readState);
  const { confirmLeave } = inputDraft;
  const onBack = useCallback(() => { if (confirmLeave()) back(); }, [back, confirmLeave]);
  const onOpenArtifact = useMemo(() => openArtifact && ((...args: Parameters<typeof openArtifact>) => {
    if (confirmLeave()) openArtifact(...args);
  }), [openArtifact, confirmLeave]);
  const principal = auth?.actor && JSON.stringify([auth.actor.tenantId, auth.actor.userId]);
  const [movedDraft, setMovedDraft] = useState(() => {
    const saved = rosterDraft?.current;
    if (!saved || !principal || saved.principal !== principal) return;
    return reconnectedDraft(saved, id, principal, policy) ?? movedRosterDraft(saved, id, policy);
  });
  // A peer can claim an empty row without a protection version bump.
  // Unmounting the grid cell alone leaves its formula bar and draft alive.
  useLayoutEffect(() => {
    if (!policy) return;
    const lost = (sheet: string, cell: CellCoordinate) => cellAccess(policy, sheet, cell.row, cell.column) !== "edit";
    if (movedDraft && lost(movedDraft.sheetId, movedDraft.cell)) setMovedDraft(undefined);
    const target = formulaDraft ?? inputDraft.draft;
    if (!(target && lost(target.sheetId, target.cell)) && !(editing && activeSheetId && lost(activeSheetId, editing))) return;
    formulaDraftRef.current = null;
    pristineGridBaseline.current = null;
    setFormulaDraft(null);
    setEditing(null);
    setEditingInitial(null);
    setEditingValue("");
    setBarFocused(false);
    inputDraft.clear();
  }, [policy, activeSheetId, editing, formulaDraft, movedDraft, inputDraft.draft, inputDraft.clear]);
  useLayoutEffect(() => {
    if (!rosterDraft) return;
    const draft = inputDraft.draft ?? movedDraft;
    rosterDraft.current = draft && principal && policy && !saving && draft.value !== draft.baseline
      ? { id, policy, draft, principal } : null;
  }, [rosterDraft, policy, id, principal, inputDraft.draft, movedDraft, saving]);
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
  const [tableStyleContext, setTableStyleContext] = useState<{ sheetId: string; areas: GridRange[]; preset: TableStylePreset; options: TableStyleOptions } | null>(null);
  const [toolbarMode, changeToolbarMode] = useToolbarMode("agentbuff.sheet.toolbarMode");
  const [ribbonTab, setRibbonTab] = useState<RibbonTab>("home");
  const [searchDestination, setSearchDestination] = useState<CellCoordinate | null>(null);
  const find = useSpreadsheetFind(!!session.fullModel && !editing && !formulaDraft && !inputDraft.conflicted);
  const [clipboardHasContent, setClipboardHasContent] = useState(false);
  const [typedToEdit, setTypedToEdit] = useState(false);
  const [editingInitial, setEditingInitial] = useState<string | null>(null);
  const [rowMenu, setRowMenu] = useState<{ x: number; y: number; startRow: number; endRow: number } | null>(null);
  const [colMenu, setColMenu] = useState<{ x: number; y: number; column: number } | null>(null);
  const [rowDialog, setRowDialog] = useState<{ type: "height" | "colWidth"; startRow: number; endRow: number; column?: number } | null>(null);
  const [rowInput, setRowInput] = useState("21");
  const [menuNotice, setMenuNotice] = useState("");
  const canPaste = clipboardHasContent || typeof navigator.clipboard?.readText==="function" || typeof navigator.clipboard?.read==="function";
  const copiedCellsRef = useRef<SpreadsheetClipboardProjection[] | null>(null);
  const copiedWidths = useRef<Widths[]>([]);
  const copiedStamp = useRef<string>();
  const copiedTextRef = useRef<string | null>(null);
  const copiedValuesRef = useRef<SpreadsheetClipboardProjection[] | null>(null);
  const [contextMenu, setContextMenu] = useState<{ x: number; y: number; submenu?: string; cell: CellCoordinate } | null>(null);
  const reviewsSynced = !saving && !session.offlineState.offline && !session.offlineState.pendingCount && !session.offlineState.conflicts;
  const reviews = useSpreadsheetReviews(id, activeSheetId, revision, true, undefined, reviewsSynced);
  const [paintStyle, setPaintStyle] = useState<CellStyle | null>(null);
  const [projectedCells, setProjectedCells] = useState<ReadonlyMap<string, CellModel & Pick<SpreadsheetGridCell, "spillAnchor">>>(new Map());
  const [evaluatedValues, setEvaluatedValues] = useState<ReadonlyMap<string, SpreadsheetCalculatedValue>>(new Map());

  const sheetColWidths = useMemo(() => Object.fromEntries((model?.sheets ?? []).map(sheet => {
    const widths = new Map<number,number>();
    for (const c of sheet.metadata.columnLayout ?? []) if (c.width != null) widths.set(c.column,c.width);
    return [sheet.id,widths] as const;
  })), [model]);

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
  const [dataTarget, setDataTarget] = useState<{
    sheetId:string; range:GridRange; revision:number; version?:number;
  } & ({kind:"split"|"dedupe"} | {kind:"sort"; scope:SortScope})>();
  const dataDialogOpen = !!dataTarget;
  const [templatesOpen, setTemplatesOpen] = useState(false);
  const [infoOpen, setInfoOpen] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);
  const [nameRequest, setNameRequest] = useState(0);
  const [cellHistory, setCellHistory] = useState<HistoryAddress & {
    book: string; revision: number; version?: number;
  }>();
  const [namesOpen, setNamesOpen] = useState(false);
  const [historyOpen, setHistoryOpen] = useState(false);
  const [historyBusy, setHistoryBusy] = useState(false);
  const [circleInvalidData, setCircleInvalidData] = useState(false);
  const [savedFilterViewsOpen, setSavedFilterViewsOpen] = useState(false);
  const [validationRulesOpen, setValidationRulesOpen] = useState(false);
  const [subtotalTarget, setSubtotalTarget] = useState<{ sheetId: string; range: GridRange; revision: number } | null>(null);
  const [importDataOpen, setImportDataOpen] = useState(false);
  const [personalSortOpen, setPersonalSortOpen] = useState(false);
  const [openFilterRequest, setOpenFilterRequest] = useState<{ column: number; initialTab?: ColumnFilterTab; nonce: number } | null>(null);
  const filterRequestNonceRef = useRef(0);

  useEffect(() => {
    setCircleInvalidData(false);
    setSavedFilterViewsOpen(false);
    setValidationRulesOpen(false);
    setSubtotalTarget(null);
    setPersonalSortOpen(false);
  }, [id, activeSheetId]);

  useEffect(() => {
    if (subtotalTarget && (subtotalTarget.sheetId !== activeSheetId || subtotalTarget.revision !== revision)) {
      setSubtotalTarget(null);
    }
  }, [subtotalTarget, activeSheetId, revision]);

  useEffect(() => {
    if (hasPrivacy || partialView) {
      setSavedFilterViewsOpen(false);
      setPersonalSortOpen(false);
    }
  }, [hasPrivacy, partialView]);

  // Close topmost Spreadsheet modal on Escape regardless of focus location
  useEffect(() => {
    if (!panel && !functionDialogOpen && !pivotDialogOpen && !dataDialogOpen && !templatesOpen && !infoOpen && !shortcutsOpen && !validationRulesOpen && !subtotalTarget && !importDataOpen && !personalSortOpen && !savedFilterViewsOpen) return;
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape" || event.defaultPrevented) return;
      event.preventDefault();
      if (panel) setPanel(null);
      else if (shortcutsOpen) setShortcutsOpen(false);
      else if (infoOpen) setInfoOpen(false);
      else if (templatesOpen) setTemplatesOpen(false);
      else if (savedFilterViewsOpen) setSavedFilterViewsOpen(false);
      else if (validationRulesOpen) setValidationRulesOpen(false);
      else if (subtotalTarget) setSubtotalTarget(null);
      else if (importDataOpen) setImportDataOpen(false);
      else if (personalSortOpen) setPersonalSortOpen(false);
      else if (dataDialogOpen) setDataTarget(undefined);
      else if (pivotDialogOpen) setPivotDialogOpen(false);
      else if (functionDialogOpen) setFunctionDialogOpen(false);
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [panel, functionDialogOpen, infoOpen, pivotDialogOpen, shortcutsOpen, dataDialogOpen, templatesOpen, validationRulesOpen, subtotalTarget, importDataOpen, personalSortOpen, savedFilterViewsOpen]);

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
          spillAnchor: cell.spillAnchor,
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
  const filterView = useFilterView(session.fullModel?.sheets.find(s => s.id === activeSheetId), projectWindow, editing?.row ?? formulaDraft?.cell.row, !hasPrivacy && !partialView);
  const personalSort=filterView.own?.sort;
  const rowOrder=filterView.order;
  const axesLocked=protectedAxes || !!personalSort;
  const savedFilterViews = activeSheetId && !hasPrivacy && !partialView && <SavedFilterViews key={activeSheetId}
    id={id} sheetId={activeSheetId} revision={revision} spec={filterView.spec} apply={filterView.update}
    disabled={saving || !!editing || !!formulaDraft || !!session.offlineState.pendingCount || session.offlineState.offline}/>;
  const canShareFilter = !filterView.stale && !resultSheet && !hasPrivacy && !partialView && !restrictedSheet && availableCapabilities.has("spreadsheet.setAutoFilter");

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
    () => mergedAnchor(selection?.kind === "cells" ? selection.active ?? selection.anchor : activeCell, sheet?.metadata.mergedRanges ?? []),
    [activeCell, selection, sheet],
  );
  const focusedCellModel = findCell(focusedCell.row, focusedCell.column);
  const pivots = sheet?.metadata.pivots;
  const spillCells = useMemo(() => new Map([...projectedCells].filter(([,cell]) => cell.spillAnchor)), [projectedCells]);
  const spillAnchor = spillCells.get(focusedCell.row+":"+focusedCell.column)?.spillAnchor;
  const accessAt = useCallback((row: number, column: number) => {
    const access = cellAccess(policy, activeSheetId ?? "", row, column);
    return access === "edit" && (resultSheet || spillCells.has(row+":"+column) || pivotAt(pivots, row, column)) ? "view" : access;
  }, [policy, activeSheetId, pivots, resultSheet, spillCells]);
  const permission = accessAt(focusedCell.row, focusedCell.column);
  // Remember a cursor, never a draft or a bulk write selection. Formula
  // previews leave activeSheetId on the destination and must not move the
  // cursor remembered for the sheet supplying the reference.
  const sheetCursors = useRef(new Map<string, CellCoordinate>());
  useLayoutEffect(() => {
    sheetCursors.current.clear();
  }, [id, principal, policy?.version, protection?.version]);
  useLayoutEffect(() => {
    if (!activeSheetId || sheet?.id !== activeSheetId) return;
    if (permission === "hidden") sheetCursors.current.delete(activeSheetId);
    else sheetCursors.current.set(activeSheetId, focusedCell);
  }, [activeSheetId, sheet?.id, focusedCell, permission]);
  const reviewCell = contextMenu?.cell ?? focusedCell;
  const mediaPicker = useMediaPicker(id, session, setMenuNotice, () => setShowFloatingImages(true));
  const canManageMedia = !editing && availableCapabilities.has("spreadsheet.upsertMedia")
    && availableCapabilities.has("spreadsheet.deleteMedia");
  const insertMedia = canManageMedia && !mediaPicker.busy && accessAt(reviewCell.row, reviewCell.column) === "edit"
    ? (kind: MediaKind) => {
      setContextMenu(null);
      mediaPicker.open(kind, reviewCell);
    } : undefined;
  const sourceRange = useMemo(() => selectionRange(selection, bounds, sheet?.metadata.mergedRanges), [bounds, selection, sheet]);
  // Visual neighbours need not be neighbours in the workbook. Only expose
  // a contiguous source range to write commands. Copy uses display slots.
  // Reinterpreting a visual block in natural order could select thousands
  // of intervening source rows when the order is removed or replaced.
  const priorSort=useRef({activeSheetId,personalSort});
  useLayoutEffect(()=>{
    const prior=priorSort.current;
    priorSort.current={activeSheetId,personalSort};
    if (prior.activeSheetId!==activeSheetId || prior.personalSort===personalSort) return;
    if (extraRanges.length || (sourceRange && sourceRange.startRow!==sourceRange.endRow))
      setSelection({kind:"cells",anchor:focusedCell,focus:focusedCell});
  },[activeSheetId,personalSort,sourceRange,focusedCell,extraRanges,setSelection]);
  const sortedBlock=!!personalSort && !!sourceRange && sourceRange.startRow!==sourceRange.endRow;
  const range=sortedBlock ? null : sourceRange;
  const copyBlock=sortedBlock && sourceRange ? (selection?.kind==="column" || selection?.kind==="all" ?
    sourceRange : rowOrder.displayRange(sourceRange)) : null;
  const togglePersonal = () => {
    if (filterView.own) return filterView.update();
    const next = filterView.spec ?? inferredFilter(fullActiveSheetCells, range);
    if (next) filterView.update(next);
    else setMenuNotice("请选择需要筛选的数据区域。");
  };
  useEffect(() => {
    if (editing || formulaDraft || !filterView.rows.has(focusedCell.row)) return;
    // A merged cell can still be visible when its original anchor was filtered out.
    const merge = sheet?.metadata.mergedRanges.find(m => m.startRow === focusedCell.row && m.startColumn === focusedCell.column);
    let row = filterView.rows.skip(focusedCell.row);
    if (merge && row <= merge.endRow) return;
    if (row >= bounds.rows) row = filterView.rows.skip(focusedCell.row, -1);
    if (row < 0) return;
    const next = { row, column: focusedCell.column };
    setActiveCell(next);
    setSelection({ kind: "cells", anchor: next, focus: next });
    setSearchDestination(next);
  }, [filterView.rows, focusedCell, bounds.rows, editing, formulaDraft, setSelection, sheet]);
  const crossesFilteredRows = useCallback((area: GridRange) =>
    filterView.rows.before(area.endRow + 1) > filterView.rows.before(area.startRow), [filterView.rows]);
  const mayWriteRange = useCallback((area: GridRange) => !!activeSheetId && !resultSheet &&
    (!personalSort || area.startRow===area.endRow) &&
    ![...spillCells.values()].some(({row,column,spillAnchor:a}) => a &&
      row>=area.startRow && row<=area.endRow && column>=area.startColumn && column<=area.endColumn &&
      (a.row<area.startRow || a.column<area.startColumn)) &&
    !crossesFilteredRows(area) && rangeEditable(policy, activeSheetId, area, pivots), [spillCells,personalSort,activeSheetId, resultSheet, policy, pivots, crossesFilteredRows]);
  const currentLocation=located?.extras===extraRanges && selection?.kind==="cells" && range &&
    sameArea(located.matches[located.index],range) ? located : undefined;
  const areas = useMemo(() => !range ? [] : currentLocation?.matches ?? [...extraRanges,range],
    [range, extraRanges,currentLocation]);
  const selectionWritable = !!range && areas.every(mayWriteRange);
  const checkWrite = useCallback((area: GridRange) => {
    if (mayWriteRange(area)) return true;
    setMenuNotice(personalSort && area.startRow!==area.endRow ? "请先清除个人排序，再跨行修改。" : crossesFilteredRows(area) ? "目标区域跨过已筛掉的行，请调整选区或清除筛选。" : "目标区域包含只读或不可见的单元格，未修改任何内容。");
    return false;
  }, [mayWriteRange, crossesFilteredRows,personalSort]);
  const checkAreas = useCallback(() => {
    if (sortedBlock) { setMenuNotice("请先清除个人排序，再跨行修改。"); return false; }
    if (!areas.length || !areas.every(checkWrite)) return false;
    if (spreadsheetAreasOverlap(areas)) {
      setMenuNotice("所选区域重叠，请重新选择互不重叠的区域。");
      return false;
    }
    return true;
  }, [sortedBlock,areas,checkWrite]);
  const trace=useFormulaTrace(session.offlineState.snapshot, JSON.stringify([id,policy?.version,protection?.version]),
    !partialView && !personalSort && !!session.fullModel && !loading);
  const traceReady=!!activeSheetId && !partialView && !personalSort && !editing && !formulaDraft &&
    !inputDraft.conflicted && !!session.fullModel && !loading;
  const startTrace=useCallback((downstream:boolean)=>{
    if (!traceReady || !activeSheetId) return;
    const root={sheetId:activeSheetId,...focusedCell};
    const prior=trace.request;
    if (prior?.downstream===downstream && prior.root.sheetId===activeSheetId && prior.root.row===root.row &&
        prior.root.column===root.column && !trace.result?.more) return;
    trace.start(root,downstream);
  },[traceReady,activeSheetId,focusedCell,trace.request,trace.result,trace.start]);
  const historyReady = !editing && !formulaDraft && !inputDraft.conflicted && !partialView &&
    !session.offlineState.offline && !session.offlineState.pendingCount && !session.offlineState.conflicts;
  const sheetContextKey = [id, activeSheetId, revision, protection?.version].join(":");
  useEffect(() => setNamesOpen(false), [sheetContextKey, partialView]);
  const locateRange = (sheetId: string, range: GridRange) => {
    const target = model?.sheets.find(s => s.id === sheetId && s.metadata.visibility === "visible");
    if (!target) { setMenuNotice("请先取消隐藏目标工作表。"); return; }
    const anchor = mergedAnchor({row: range.startRow, column: range.startColumn}, target.metadata.mergedRanges);
    setActiveSheetId(sheetId);
    setActiveCell(anchor);
    setSelection({kind: "cells", anchor, focus: {row: range.endRow, column: range.endColumn}});
    setSearchDestination(anchor);
  };
  const locateTrace=(sheetId:string,area:GridRange)=>{
    const {rows,columns}=session.boundsFor(sheetId);
    if (area.startRow>=rows || area.startColumn>=columns) {
      setMenuNotice("引用位置在现有工作表之外，请先添加行列。");
      return;
    }
    locateRange(sheetId,{...area,endRow:Math.min(area.endRow,rows-1),endColumn:Math.min(area.endColumn,columns-1)});
  };
  const applyLocation=(sheetId:string,matches:GridRange[])=>{
    const [first,...extras]=matches;
    const anchor={row:first.startRow,column:first.startColumn};
    // A sheet switch remounts the viewport. Wait for the destination grid.
    returnToGrid.current=document.activeElement?.closest(".ss") ?? null;
    dismissSmart(sheetId);
    setActiveSheetId(sheetId);
    setLocated({sheetId,matches,index:0,extras});
    setExtraRanges(extras);
    setPrimarySelection({kind:"cells",anchor,focus:{row:first.endRow,column:first.endColumn}});
    setActiveCell(anchor);
    setSearchDestination(anchor);
  };
  const goToAddress=async (text:string,signal:AbortSignal)=>{
    if (!session.fullModel || !activeSheetId || partialView) throw Error("暂时无法定位。");
    const {sheet:target,address}=workbookLocation(session.fullModel,activeSheetId,text,true);
    const result=await specialSelection({
      sheet:target,revision,project:projectWindow,bounds:session.boundsFor(target.id),focus:focusedCell,selection:[],
      personal:filterView.personal.get(target.id)?.spec,policy,
    },{kind:"address",scope:"custom",address,editable:false,types:[],same:false},signal);
    signal.throwIfAborted();
    if (!result.areas.length) throw Error("未找到符合条件的可见单元格。");
    applyLocation(target.id,result.areas);
  };
  const nameTools: NamesProps | undefined = model && activeSheetId && !partialView && !editing && !formulaDraft ? {
    book: model, sheetId: activeSheetId,
    selected: areas.length === 1 && range ? range : undefined,
    locate: ({sheetId, range}) => locateRange(sheetId, range),
    save: historyReady && !saving && availableCapabilities.has("spreadsheet.editNamedRange")
      ? async (before, after) => {
          const expectedSnapshot = session.offlineState.snapshot?.artifact;
          if (!expectedSnapshot || expectedSnapshot.revision !== revision) return false;
          const ok = await submit([editNamedRangeCommand(before, after)], "local",
            { expectedSnapshot, serverValidated: true });
          if (ok) setMenuNotice(after ? "已保存名称「" + after.name + "」。" : "已删除名称，单元格内容已保留。");
          return ok;
        } : undefined,
  } : undefined;
  const logAddress = cellHistory && historyReady && cellHistory.book === id &&
    cellHistory.sheetId === activeSheetId && cellHistory.revision === revision &&
    cellHistory.version === protection?.version ? cellHistory : undefined;
  const logCell = logAddress && cellsByCoordinate.get(`${logAddress.row}:${logAddress.column}`);
  useEffect(() => {
    if (cellHistory && !logAddress) setCellHistory(undefined);
  }, [cellHistory, logAddress]);

  const linkCell = findCell(reviewCell.row, reviewCell.column);
  const selectionSize = areas.reduce((n, area) => n + linkAreaSize(area), 0);
  const canLink = useMemo(() => {
    if (!activeSheetId || editing || selection?.kind !== "cells" || !selectionWritable || !availableCapabilities.has("spreadsheet.setCellLink")) return false;
    // Bound the entire selection before visiting any single cell.
    return selectionSize > MAX_LINK_CELLS || areas.every(area => linkAreaEditable(area, (row, column) =>
      !rowPrivacy && !privateColumns?.includes(column) && accessAt(row, column) === "edit" && findCell(row, column)?.attrs.widget !== "checkbox"));
  }, [activeSheetId, editing, selection, selectionWritable, selectionSize, areas, availableCapabilities, rowPrivacy, privateColumns, accessAt, findCell]);
  const openLink = useCallback((picker: boolean) => {
    if (!canLink || !activeSheetId || !checkAreas()) return;
    setContextMenu(null);
    if (selectionSize > MAX_LINK_CELLS) {
      setMenuNotice("一次最多为 10,000 个单元格设置链接，请缩小选区。");
      return;
    }
    try {
      setLinkTarget(captureLinkTarget(activeSheetId, areas, sheet?.metadata.mergedRanges ?? [], fullActiveSheetCells, revision, picker));
    } catch (error) {
      setMenuNotice(error instanceof Error ? error.message : "请重新选择链接区域");
    }
  }, [activeSheetId, canLink, checkAreas, areas, selectionSize, fullActiveSheetCells, revision, sheet]);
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
  const dateSystem = model?.metadata.dateSystem ?? "excel1900";
  const inputHint = permission==="edit" && !formulaDraft && !editing ?
    rulesAt(sheet?.metadata.dataValidations ?? [],focusedCell.row,focusedCell.column).map(r=>validationHint(r,dateSystem)).join("，") : "";
  const activeFormula = (spillAnchor ? findCell(spillAnchor.row,spillAnchor.column) : focusedCellModel)?.formula ?? "";
  const activeValue = focusedCellModel?.value;

  const formulaBarValue = formulaDraft?.value ?? (editing ? editingValue : (activeFormula || cellDisplayValue(activeValue,focusedCellModel?.style?.numberFormat,dateSystem)));
  const protectionRange = useMemo(() => ({
    startRow: range?.startRow ?? focusedCell.row, endRow: range?.endRow ?? focusedCell.row,
    startColumn: range?.startColumn ?? focusedCell.column, endColumn: range?.endColumn ?? focusedCell.column,
  }), [range?.startRow, range?.endRow, range?.startColumn, range?.endColumn, focusedCell.row, focusedCell.column]);

  // Both entry points edit a single draft and share the same suggestion list.
  const nameSuggestions = useMemo<FormulaEntry[]>(() => {
    if (!model || !activeSheetId || partialView) return [];
    const titles = new Map(model.sheets.map(s => [s.id, s.name]));
    return visibleNames(model.metadata.namedRanges, activeSheetId).map(n => ({
      name: n.name, category: "lookup", namedRange: true, snippet: n.name,
      signature: titles.get(n.sheetId) + "!" + namedRangeLabel(n.range),
      summary: n.scopeSheetId ? "工作表名称" : "工作簿名称",
    }));
  }, [model, activeSheetId, partialView]);
  const formulaAutocomplete = useMemo(() => {
    if ((!editing && !formulaDraft) || acDismissed || inputDraft.conflicted) return null;
    return matchFormulaAutocomplete(formulaBarValue, nameSuggestions);
  }, [nameSuggestions, acDismissed, editing, formulaDraft, formulaBarValue, inputDraft.conflicted]);

  useEffect(() => {
    setAcIndex(0);
  }, [formulaAutocomplete?.prefix]);

  const applyAutocompleteEntry = useCallback((entry: FormulaEntry) => {
    const draft = formulaDraftRef.current;
    const match = formulaAutocomplete;
    if (!match) return;
    const suffix = entry.namedRange ? entry.name : entry.snippet.endsWith("()") ? `${entry.name}()` : `${entry.name}(`;
    const nextValue = formulaBarValue.slice(0, match.tokenStart) + suffix;
    if (editing && activeSheetId && !draft) {
      const input = gridEditor.current;
      if (!input || input.readOnly || input.value !== formulaBarValue) return;
      input.setRangeText(suffix, match.tokenStart, input.value.length, "end");
      input.focus({ preventScroll: true });
      setEditingValue(nextValue);
      inputDraft.update("grid", activeSheetId, editing, nextValue, pristineGridBaseline.current ?? undefined);
      pristineGridBaseline.current = null;
      setAcDismissed(true);
      return;
    }
    if (!draft) return;
    const nextDraft = { ...draft, value: nextValue };
    formulaDraftRef.current = nextDraft;
    setFormulaDraft(nextDraft);
    setAcDismissed(true);
    inputDraft.update("formula", nextDraft.sheetId, nextDraft.cell, nextValue);
    formulaInputRef.current?.focus();
  }, [inputDraft, activeSheetId, editing, formulaBarValue, formulaAutocomplete]);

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

  const [formatTarget, setFormatTarget] = useState<FormatTarget | null>(null);
  const canFormatCells = permission === "edit" && !resultSheet && !editing && !formulaDraft &&
    availableCapabilities.has("spreadsheet.formatRange");
  const openFormatDialog = useCallback(() => {
    setContextMenu(null);
    if (!canFormatCells || saving || !activeSheetId || !checkAreas()) return;
    const computed = evaluatedValues.get(focusedCell.row + ":" + focusedCell.column);
    setFormatTarget({
      context: sheetContextKey, sheetId: activeSheetId, areas,
      initial: focusedCellModel?.style ?? EMPTY_CELL_STYLE,
      value: cellContent(focusedCellModel ?? undefined, computed),
      error: computed?.type === "error",
    });
  }, [canFormatCells, saving, activeSheetId, checkAreas, evaluatedValues, focusedCell, sheetContextKey, areas, focusedCellModel]);
  const closeFormatDialog = useCallback(() => {
    setFormatTarget(null);
    requestAnimationFrame(() => document.querySelector<HTMLElement>(".ss-grid__viewport")?.focus({ preventScroll:true }));
  }, []);
  const formatCurrent = formatTarget && canFormatCells && formatTarget.context === sheetContextKey &&
    formatTarget.areas.every(mayWriteRange);
  useEffect(() => {
    if (formatTarget && !formatCurrent) {
      closeFormatDialog();
      if (!saving) setMenuNotice("表格版本或编辑权限已变化，请重新选择单元格。");
    }
  }, [formatTarget, formatCurrent, saving, closeFormatDialog]);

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
    const single = areas.length === 1 && range && range.startRow === range.endRow && range.startColumn === range.endColumn;
    submitRangeFormat(cell => ({ ...cell, alignment: mergeAlignment(cell.alignment, {
      horizontal: single && cell.alignment?.horizontal === horizontal ? null : horizontal,
    }) }), ["horizontalAlignment"]);
  }, [submitRangeFormat, areas, range]);

  const selectCell = useCallback((row: number, column: number, extend: boolean, append = false) => {
    if (append && !personalSort && !editing && selection?.kind === "cells" && range) {
      if (areas.length >= 32) { setMenuNotice("一次最多选择 32 个区域。"); return; }
      setExtraRanges(areas);
      setPrimarySelection({ kind:"cells", anchor:{row,column}, focus:{row,column} });
      setActiveCell({row,column});
      return;
    }
    setEditing(null);
    if (extend && selection?.kind === "cells") {
      setPrimarySelection({ kind: "cells", anchor: focusedCell, focus: { row, column } });
    } else if (extend && selection) {
      setSelection({ kind: "cells", anchor: focusedCell, focus: { row, column } });
    } else {
      setSelection({ kind: "cells", anchor: { row, column }, focus: { row, column } });
      setActiveCell({ row, column });
    }
  }, [focusedCell, selection, areas, editing, range, setSelection,personalSort]);

  const selectRow = useCallback((row: number, extend = false) => {
    setEditing(null);
    setSelection((current) => ({ kind: "row", row: extend && current?.kind === "row" ? current.row : row, endRow: row }));
    if (!extend || selection?.kind !== "row") setActiveCell({ row, column: 0 });
  }, [selection,setSelection]);

  const selectColumn = useCallback((column: number, extend = false, append = false) => {
    setEditing(null);
    if (append && !personalSort && selection?.kind === "column") {
      if (extraRanges.length >= 31) { setMenuNotice("一次最多选择 32 个区域。"); return; }
      const anchor = selection.column, focus = selection.endColumn ?? anchor;
      setExtraRanges([...extraRanges,{startRow:0,endRow:bounds.rows-1,
        startColumn:Math.min(anchor,focus),endColumn:Math.max(anchor,focus)}]);
    } else if (!extend) setExtraRanges([]);
    setPrimarySelection(current => extend && current?.kind === "column"
      ? {kind:"column",column:current.column,endColumn:column} : {kind:"column",column});
    if (!extend || selection?.kind !== "column") setActiveCell((current) => ({ row: current.row, column }));
  }, [selection,extraRanges,bounds.rows,personalSort]);

  const selectAll = useCallback(() => {
    setEditing(null);
    setSelection({ kind: "all" });
  }, []);

  const activateCell = useCallback((row: number, column: number, keyboard = false) => {
    if (inputDraft.conflicted || !activeSheetId || accessAt(row, column) !== "edit") return;
    pristineGridBaseline.current = spreadsheetCellText(session.fullModel, activeSheetId, { row, column });
    const cell = findCell(row, column);
    const text = cell?.formula ?? cellDisplayValue(cell?.value,cell?.style?.numberFormat,dateSystem);
    if (!keyboard || selection?.kind !== "cells")
      setSelection({ kind: "cells", anchor: { row, column }, focus: { row, column } });
    setActiveCell({ row, column });
    setEditing({ row, column });
    setAcDismissed(false);
    setEditingValue(text);
    setTypedToEdit(keyboard);
    setEditingInitial(text);
  }, [findCell, accessAt, session.fullModel, activeSheetId, inputDraft.conflicted,dateSystem,selection,setSelection]);

  // Local writes are durable before the HTTP acknowledgement arrives. Keep
  // typing available during that round trip, while online-only and history
  // operations continue to wait for authoritative coordinates and permissions.
  const inputBlocked = saving && (!session.offlineState.syncingLocalEdits || !!policy);
  const typeToEdit = useCallback((row: number, column: number, character: string) => {
    if (inputBlocked || inputDraft.conflicted || accessAt(row, column) !== "edit") return;
    pristineGridBaseline.current = null;
    if (selection?.kind !== "cells") setSelection({ kind: "cells", anchor: { row, column }, focus: { row, column } });
    setActiveCell({ row, column });
    setEditing({ row, column });
    setAcDismissed(false);
    setEditingValue(character);
    setTypedToEdit(true);
    setEditingInitial(character);
    if (activeSheetId) inputDraft.update("grid", activeSheetId, { row, column }, character);
  }, [inputBlocked, activeSheetId, inputDraft.update, inputDraft.conflicted, accessAt, selection, setSelection]);

  const canFill = !personalSort && selection?.kind === "cells" && availableCapabilities.has("spreadsheet.fillRange");
  const checkFill = useCallback((sources: GridRange[], targets: GridRange[]) => {
    if (!activeSheetId || !canFill || inputBlocked || inputDraft.conflicted) {
      setMenuNotice("当前无法填充，请先完成编辑并确认工作表权限。");
      return false;
    }
    if (targets.reduce((count, r) => count + fillSize(r), 0) > 100_000 || sources.some(r => fillSize(r) > 100_000)) {
      setMenuNotice("一次最多填充 100,000 个单元格，请缩小选区。");
      return false;
    }
    if (spreadsheetAreasOverlap(targets)) {
      setMenuNotice("填充区域重叠，请重新选择。");
      return false;
    }
    for (const r of [...sources, ...targets]) {
      if (rowPrivacy || privateColumns?.some(c => c >= r.startColumn && c <= r.endColumn)) {
        setMenuNotice("隐私填写区域仅支持逐格输入，不能作为填充来源或目标。");
        return false;
      }
      if (!rangeVisible(policy, activeSheetId, r) || crossesFilteredRows(r) ||
          sheet?.metadata.rowLayout?.some(l => l.hidden && l.row >= r.startRow && l.row <= r.endRow)) {
        setMenuNotice("填充区域包含不可见或已筛掉的单元格，请调整选区。");
        return false;
      }
      if (sheet?.metadata.mergedRanges.some(m => spreadsheetAreasOverlap([m, r]))) {
        setMenuNotice("填充区域包含合并单元格，请调整选区或先取消合并。");
        return false;
      }
    }
    return targets.every(checkWrite);
  }, [activeSheetId, canFill, inputBlocked, inputDraft.conflicted, rowPrivacy, privateColumns, policy, crossesFilteredRows, sheet, checkWrite]);

  const batchRevision = useRef<number>();
  const batchPending = useRef(false);
  const entering = !!editing || !!formulaDraft;
  useLayoutEffect(() => {
    if (entering) batchRevision.current ??= revision;
    else {
      batchRevision.current = undefined;
      batchPending.current = false;
    }
  }, [entering, revision]);

  const mentionCell = formulaDraft?.cell ?? editing;
  const mentionSheet = formulaDraft?.sheetId ?? activeSheetId;
  const cellMentions = useSheetMentions({
    id, field: formulaDraft ? formulaInputRef : gridEditor, text: formulaBarValue, cell:true,
    typed: !!formulaDraft || typedToEdit,
    point: mentionCell && mentionSheet && !inputDraft.conflicted && !privateColumn(protection,mentionSheet,mentionCell.column)
      && !sheet?.metadata.smartTable ? {sheetId:mentionSheet,...mentionCell} : undefined,
    change: value => formulaDraft ? updateFormula(value) : updateGridDraft(value),
  });
  const submitCellText = useCallback(async (sheetId: string, cell: CellCoordinate, text: string, batch = false) => {
    const { row, column } = cell;
    const trimmed = closeFormulaCalls(text.trim());
    const targetSheet = session.fullModel?.sheets.find((s) => s.id === sheetId);
    const existing = targetSheet?.cells.find((c) => c.row === row && c.column === column);
    if (inputDraft.conflicted) {
      setMenuNotice("单元格已有远端修改，请先处理输入草稿冲突。");
      return false;
    }
    const bulk = batch && (areas.length > 1 || (range && fillSize(range) > 1));
    const source = { startRow: row, endRow: row, startColumn: column, endColumn: column };
    const mentions = cellMentions.selected({sheetId,row,column},trimmed);
    if (mentions.length && bulk) {
      setMenuNotice("请按 Enter 单独保存提及，不能批量填充提醒。");
      return false;
    }
    if (bulk) {
      batchPending.current = true;
      if (sheetId !== activeSheetId || batchRevision.current !== revision || !range ||
          row < range.startRow || row > range.endRow || column < range.startColumn || column > range.endColumn) {
        setMenuNotice("编辑期间工作表已变化，请重新选择填充区域。");
        return false;
      }
      if (!checkFill([source], areas)) return false;
      if (!trimmed) return submit(areas.map(r => clearRangeCommand(sheetId, r, "contents")), "local",
        { expectedSnapshot: session.offlineState.snapshot?.artifact });
    }
    const send = (commands: SemanticCommandInput[]) => bulk
      ? submit([...commands, ...areas.map(r => fillRangeCommand(sheetId, source, sheetId, r, "all", "entry"))],
          "local", { expectedSnapshot: session.offlineState.snapshot?.artifact })
      : submit(commands);
    if (!trimmed) {
      return !existing || send([clearRangeCommand(sheetId, { startRow: row, endRow: row, startColumn: column, endColumn: column }, "contents")]);
    }
    const attrs = entryAttrs(existing);
    const rules = targetSheet?.metadata.dataValidations ?? [];
    const privacy = privateColumn(protection, sheetId, column);
    const entry = typedEntry(trimmed,rules,row,column,existing,privacy,dateSystem);
    const {value,numberFormat}=entry;
    if (bulk && !trimmed.startsWith("=")) {
      const mixed=mixedEntries(sheetId,areas,trimmed,entry,rules,findCell,dateSystem);
      if (mixed) return submit(mixed,"local",{expectedSnapshot:session.offlineState.snapshot?.artifact});
    }
    if (mentions.length && typeof value === "string") {
      const saved = await submit([setCellCommand(sheetId, row, column, value, attrs)], "local",
        { mentions, expectedSnapshot: session.offlineState.snapshot?.artifact });
      if (saved) {
        void reviews.refreshAfterWrite();
        setMenuNotice("已保存，并向 " + mentions.length + " 位协作者发送批注提醒");
      }
      return saved;
    }
    if (value !== undefined) {
      const commands=[setCellCommand(sheetId,row,column,value,attrs)];
      if (numberFormat) {
        for (const area of bulk ? areas : [source]) commands.push(entryFormat(sheetId,area,numberFormat));
      }
      return send(commands);
    }
    if (privacy) {
      if (!privacy.wholeRow) { setMenuNotice("隐私列仅支持直接填写内容，请勿使用公式。"); return false; }
      try {
        const engine=await loadArtifactEngine();
        if (!engine.privateRowFormula(row,column,trimmed)) {
          setMenuNotice("整行隐私只支持本行公式。请检查函数和引用，不能引用自身、其他行、工作表或文件。");
          return false;
        }
      } catch {
        setMenuNotice("无法检查公式，请刷新表格后重试。");
        return false;
      }
    }
    return existing?.formula === trimmed ? (!bulk || send([])) : send([setCellFormulaCommand(sheetId, row, column, trimmed, attrs)]);
  }, [session.fullModel, inputDraft.conflicted, submit, protection, dateSystem, activeSheetId, areas, range, revision, findCell, checkFill, session.offlineState.snapshot, cellMentions, reviews]);

  // A frame callback can run before React detaches the input. Restore focus
  // in the commit that closes it, only if the user hasn't focused another control.
  const returnToGrid = useRef<Element | null>(null);
  useLayoutEffect(() => {
    const scope = returnToGrid.current;
    returnToGrid.current = null;
    if (!editing && scope?.isConnected && document.activeElement === document.body)
      scope.querySelector<HTMLElement>(".ss-grid__viewport")?.focus({preventScroll:true});
  }, [editing,located]);

  const commitEdit = useCallback(async (text: string, batch = false, focusScope?: HTMLElement) => {
    if (!editing || !activeSheetId || cellCommitInFlight.current || formulaDraftRef.current) return;
    if (!batch && pristineGridBaseline.current !== null && text === editingInitial) {
      returnToGrid.current = focusScope ?? null;
      setEditing(null);
      return true;
    }
    const target = editing;
    cellCommitInFlight.current = true;
    try {
      if (await submitCellText(activeSheetId, target, text, batch)) {
        inputDraft.clearIf(activeSheetId, target, text);
        returnToGrid.current = focusScope ?? null;
        setEditing((current) => (current === target ? null : current));
        return true;
      }
    } finally {
      cellCommitInFlight.current = false;
    }
  }, [activeSheetId, editing, editingInitial, submitCellText, inputDraft.clearIf]);

  const updateFormula = (value: string) => {
    if (!activeSheetId) return;
    setAcDismissed(false);
    const draft = {
      referenceSheetId: formulaDraftRef.current?.referenceSheetId,
      sheetId: formulaDraftRef.current?.sheetId ?? activeSheetId,
      cell: formulaDraftRef.current?.cell ?? { ...focusedCell },
      value,
    };
    inputDraft.update("formula", draft.sheetId, draft.cell, value);
    formulaDraftRef.current = draft;
    setFormulaDraft(draft);
  };
  const updateGridDraft = (value: string) => {
    setAcDismissed(false);
    setEditingValue(value);
    if (activeSheetId && editing) {
      inputDraft.update("grid", activeSheetId, editing, value, pristineGridBaseline.current ?? undefined);
      pristineGridBaseline.current = null;
    }
  };

  // The preview sheet only supplies projected cells. All edits, permissions
  // and conflict checks stay tied to the original sheet and cell.
  const referenceSheet = formulaDraft?.referenceSheetId && formulaDraft.referenceSheetId !== activeSheetId
    ? model?.sheets.find(item => item.id === formulaDraft.referenceSheetId) : undefined;
  const referenceBounds = useMemo(() => referenceSheet && session.boundsFor(referenceSheet.id),
    [referenceSheet, session.boundsFor]);
  const sourceSheet = session.fullModel?.sheets.find(s => s.id === (referenceSheet?.id ?? activeSheetId));
  const referenceView = useFilterView(referenceSheet ? sourceSheet : undefined,projectWindow,undefined,false);
  const navigation = useGridNavigation(sourceSheet,referenceBounds ?? bounds,referenceSheet ? referenceView : filterView,
    policy,projectWindow,revision);
  // Selecting part of a saved formula in the bar must support pointing
  // before onChange has created a draft. Focusing alone is never a write.
  const pointing = useFormulaPointing(editing ? editingValue : formulaDraft?.value ?? (barFocused ? activeFormula : undefined),
    editing ? updateGridDraft : updateFormula, sheet, editing ?? formulaDraft?.cell ?? focusedCell,
    navigation.travel,
    area => rangeVisible(policy, referenceSheet?.id ?? activeSheetId ?? "", area), referenceSheet, setMenuNotice);
  const pointingTab = useRef<string | null>(null);

  function continueInFormulaBar(referenceSheetId?: string) {
    if (!activeSheetId) return;
    const current = formulaDraftRef.current;
    const draft = { sheetId: current?.sheetId ?? activeSheetId, cell: current?.cell ?? editing ?? focusedCell,
      value: current?.value ?? formulaBarValue, referenceSheetId };
    formulaDraftRef.current = draft;
    setFormulaDraft(draft);
    inputDraft.update("formula", draft.sheetId, draft.cell, draft.value, editing ? pristineGridBaseline.current ?? undefined : undefined);
    pristineGridBaseline.current = null;
    setEditing(null);
    setSearchDestination(draft.cell);
  }

  const resumeConflictedInput = () => {
    const draft = inputDraft.draft;
    if (!draft || inputDraft.missingSheet) return;
    inputDraft.acceptRemoteBaseline();
    setActiveSheetId(draft.sheetId);
    setActiveCell(draft.cell);
    setSelection({ kind: "cells", anchor: draft.cell, focus: draft.cell });
    setSearchDestination(draft.cell);
    if (draft.kind === "formula") {
      formulaDraftRef.current = draft;
      setFormulaDraft(draft);
      formulaInputRef.current?.focus();
    } else {
      pristineGridBaseline.current = null;
      setEditing(draft.cell);
      setEditingInitial(draft.value);
      setEditingValue(draft.value);
      setTypedToEdit(true);
      gridEditor.current?.focus();
    }
    setMenuNotice("已保留输入，请按 Enter 保存。");
  };

  const commitFormulaBar = useCallback(async (batch = false) => {
    const draft = formulaDraftRef.current;
    if (!draft || cellCommitInFlight.current) return;
    cellCommitInFlight.current = true;
    try {
      if (await submitCellText(draft.sheetId, draft.cell, draft.value, batch) && formulaDraftRef.current === draft) {
        inputDraft.clearIf(draft.sheetId, draft.cell, draft.value);
        formulaDraftRef.current = null;
        setFormulaDraft(null);
      }
    } finally {
      cellCommitInFlight.current = false;
    }
  }, [submitCellText, inputDraft.clearIf]);

  // An edit can wait for validation or a server response. Never move a
  // selection the user or a collaborator has since replaced.
  const cursorEpoch = useRef(0);
  useLayoutEffect(() => () => { cursorEpoch.current++; }, [id,activeSheetId,selection,extraRanges,policy?.version]);
  const advanceCursor = useCallback((byRow:boolean,reverse:boolean,afterEdit=false) => {
    const block = copyBlock ?? range;
    const multi = extraRanges.length && !personalSort && selection?.kind === "cells" ? currentLocation : undefined;
    const within = block && (!extraRanges.length || multi) && selection?.kind === "cells"
      ? navigation.cycle(focusedCell,block,byRow,reverse,!multi) : undefined;
    if (multi && !within) {
      // Keep clipboard and fill order independent of the current stop.
      const {matches}=multi;
      for (let n=1;n<=matches.length;n++) {
        const index=(multi.index+(reverse ? -n:n)+matches.length)%matches.length;
        const area=matches[index], next=navigation.entry(area,byRow,reverse);
        if (!next) continue;
        const extras=matches.filter((_,i)=>i!==index);
        setLocated({sheetId:multi.sheetId,matches,index,extras});
        setExtraRanges(extras);
        setPrimarySelection({kind:"cells",anchor:{row:area.startRow,column:area.startColumn},
          focus:{row:area.endRow,column:area.endColumn},active:next});
        setActiveCell(next);
        setSearchDestination(next);
        return;
      }
      return;
    }
    // Enter on a single edited cell confirms in place, as in the formula bar.
    if (!within && afterEdit && !byRow) return;
    const next = within ?? navigation.travel(focusedCell,byRow ? (reverse ? "left":"right") : (reverse ? "up":"down"));
    setSearchDestination(next);
    setActiveCell(next);
    if (within && selection?.kind === "cells") setPrimarySelection({...selection,active:next});
    else setSelection({kind:"cells",anchor:next,focus:next});
  },[copyBlock,range,extraRanges,selection,navigation,focusedCell,setSelection,currentLocation,personalSort]);

  function selectSheetTab(id: string) {
    dismissSmart(undefined);
    const saved = sheetCursors.current.get(id);
    const target = model?.sheets.find(item => item.id === id);
    let cell = { row: 0, column: 0 };
    if (saved && target) {
      const limit = session.boundsFor(id);
      const anchor = mergedAnchor(saved, target.metadata.mergedRanges);
      if (anchor.row < limit.rows && anchor.column < limit.columns &&
          cellAccess(policy, id, anchor.row, anchor.column) !== "hidden") cell = { ...anchor };
    }
    setSelection({ kind: "cells", anchor: cell, focus: cell });
    setActiveCell(cell);
    setSearchDestination(cell);
    setEditing(null);
    setActiveSheetId(id);
  }

  const handleFormulaKeys = (event: ReactKeyboardEvent<HTMLElement>) => {
    if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
    if (cellMentions.keyDown(event)) return;
    if ((event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey &&
        (event.key === "PageUp" || event.key === "PageDown") && model && sheet && activeSheetId) {
      const input = event.target === gridEditor.current || event.target === formulaInputRef.current;
      const grid = event.target instanceof HTMLElement && event.target.matches(".ss-grid__viewport");
      if (!input && !grid) return;
      event.preventDefault();
      event.stopPropagation();
      const index = model.sheets.findIndex(item => item.id === (referenceSheet?.id ?? activeSheetId));
      const next = model.sheets[index + (event.key === "PageUp" ? -1 : 1)];
      if (index < 0 || !next || inputDraft.conflicted || creatingSheet) return;
      if (input) {
        if (inputBlocked || !pointing.prepareSheet(event.currentTarget, formulaInputRef.current)) return;
        pointingTab.current = null;
        continueInFormulaBar(next.id);
      } else if (!editing && !formulaDraft) {
        selectSheetTab(next.id);
      }
      return;
    }
    const stamp=timestampKey(event);
    const field=event.target;
    if (stamp && field instanceof HTMLInputElement && !field.readOnly &&
        (field===gridEditor.current || field===formulaInputRef.current)) {
      event.preventDefault();
      event.stopPropagation();
      if (inputBlocked || inputDraft.conflicted) return;
      const from=field.selectionStart ?? field.value.length, to=field.selectionEnd ?? from;
      const next=field.value.slice(0,from)+stamp+field.value.slice(to);
      if (field===gridEditor.current) {
        field.setRangeText(stamp,from,to,"end");
        updateGridDraft(next);
      } else {
        updateFormula(next);
        requestAnimationFrame(()=>{
          if (field.value===next && document.activeElement===field) field.setSelectionRange(from+stamp.length,from+stamp.length);
        });
      }
      return;
    }
    const input = formulaDraft ? formulaInputRef.current : gridEditor.current;
    if (input && event.target === input && event.key === "Enter" && (event.ctrlKey || event.metaKey) &&
        !event.altKey && !event.shiftKey && (formulaDraft || editing)) {
      event.preventDefault();
      event.stopPropagation();
      if (formulaDraft) void commitFormulaBar(true);
      else void commitEdit(input.value, true);
      return;
    }
    const entries = formulaAutocomplete?.entries;
    if (entries?.length && input && event.target === input && input.selectionStart === input.value.length &&
        !event.altKey && !event.ctrlKey && !event.metaKey && !event.shiftKey &&
        ["ArrowDown", "ArrowUp", "Tab"].includes(event.key)) {
      event.preventDefault();
      event.stopPropagation();
      if (event.key === "Tab") applyAutocompleteEntry(entries[acIndex] ?? entries[0]);
      else setAcIndex(index => (index + (event.key === "ArrowDown" ? 1 : -1) + entries.length) % entries.length);
      return;
    }
    if (editing && input && event.target === input && !event.metaKey && !event.ctrlKey && !event.altKey &&
        (event.key === "Tab" || event.key === "Enter")) {
      event.preventDefault();
      event.stopPropagation();
      const scope = event.currentTarget;
      const epoch = cursorEpoch.current;
      const tab = event.key === "Tab", reverse = event.shiftKey;
      void commitEdit(input.value, false, scope).then(saved => {
        if (!saved || epoch !== cursorEpoch.current || !scope.isConnected) return;
        advanceCursor(tab,reverse,true);
      });
      return;
    }
    pointing.keyDown(event);
  };
  const handleFormulaBarKey = useCallback((event: ReactKeyboardEvent<HTMLInputElement>) => {
    if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
    if (event.key === "Enter") {
      event.preventDefault();
      setBarFocused(false);
      void commitFormulaBar();
    } else if (event.key === "Escape") {
      setBarFocused(false);
      event.preventDefault();
      inputDraft.clear();
      formulaDraftRef.current = null;
      setFormulaDraft(null);
    }
  }, [commitFormulaBar, inputDraft.clear]);

  // Clipboard access and confirmation of the previous local edit can finish
  // in either order. Keep the original target only while it remains current.
  const copySequence = useRef(0);
  // The grid may still be fetching the selected cells when Paste is pressed.
  const preparingCopy = useRef<Promise<unknown>>();
  // Never put collaboration identifiers on the system clipboard. A token
  // only correlates the immediate in-app paste with the acknowledged cut.
  const pendingCut = useRef<{id:string;revision:number;book:string}>();
  const clipboardGeneration = useRef(0);
  // A live link may only originate from a known continuous selection in this
  // workbook. System clipboard markup never supplies a sheet or workbook id.
  const [linkSource,setLinkSource] = useState<{sheetId:string;area:GridRange}|null>(null);
  const linkSheet = linkSource && model?.sheets.find(s=>s.id===linkSource.sheetId);
  const canPasteLinks = !!linkSheet && !!linkSource &&
    linkSource.area.endRow<(linkSheet.metadata.rowCount??MAX_ROWS) &&
    linkSource.area.endColumn<(linkSheet.metadata.columnCount??MAX_COLUMNS) &&
    rangeVisible(policy,linkSheet.id,linkSource.area) &&
    !protection?.privateColumns?.some(col=>col.sheetId===linkSheet.id && !col.wholeRow &&
      col.column>=linkSource.area.startColumn && col.column<=linkSource.area.endColumn);
  const [specialTarget,setSpecialTarget] = useState<number|null>(null);
  const openPasteSpecial = useCallback(()=>setSpecialTarget(clipboardGeneration.current),[]);
  const internalClipboardOnly = useRef(false);
  // An in-memory fallback belongs to the permissions under which it was copied.
  useLayoutEffect(() => {
    copySequence.current++;
    preparingCopy.current = undefined;
    pendingCut.current = undefined;
    copiedTextRef.current = null;
    copiedStamp.current = undefined;
    copiedValuesRef.current = copiedCellsRef.current = null;
    copiedWidths.current = [];
    internalClipboardOnly.current = false;
    setClipboardHasContent(false);
    setLinkSource(null);
  }, [id, protection?.version]);
  useLayoutEffect(() => () => {
    clipboardGeneration.current++;
  }, [id, activeSheetId, selection, extraRanges, revision, editing, formulaDraft, protection?.version]);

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
    if (cut && copyBlock) { setMenuNotice("请先清除个人排序，再跨行剪切。"); return false; }
    const ordered = copyBlock ? [copyBlock] : spreadsheetReadingOrder(areas);
    const sequence = ++copySequence.current;
    preparingCopy.current = undefined;
    pendingCut.current = undefined;
    const generation = clipboardGeneration.current;
    if ((!range && !copyBlock) || !activeSheetId || (cut && !checkAreas())) return false;
    const excluded = filterView.rows;
    const height = (a: GridRange) => a.endRow - a.startRow + 1 - (excluded.before(a.endRow + 1) - excluded.before(a.startRow));
    if (ordered.some(a => !height(a))) { setMenuNotice("所选区域没有可见行。"); return false; }
    const cellCount = ordered.reduce((sum,a) => sum + height(a)*(a.endColumn-a.startColumn+1), 0);
    if (cellCount > 100_000) {
      setMenuNotice("单次复制最多支持 100,000 个单元格");
      return false;
    }
    let windows: Awaited<ReturnType<typeof projectRange>>;
    try {
      const requests = ordered.flatMap(area => splitProjection({ ...area, sheetId: activeSheetId,
        endRow: area.endRow + 1, endColumn: area.endColumn + 1 }, excluded, copyBlock ? rowOrder : undefined));
      const ready = Promise.all(requests.map(projectWindow));
      preparingCopy.current = ready;
      windows = (await ready).map(result => result.data);
    } catch (reason) {
      setMenuNotice(reason instanceof Error ? reason.message : "复制失败，请重试");
      return false;
    } finally {
      if (sequence === copySequence.current) preparingCopy.current = undefined;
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
    const anchors = new Map(cells.map(c => [c.address.row+":"+c.address.column,c.spillAnchor]));
    const projections = ordered.map(area => {
      if (!copyBlock && !crossesFilteredRows(area)) return projectClipboardRange(area, (row, column) => {
        const key = row+":"+column, item = lookup.get(key), anchor = anchors.get(key), result = calculated.get(key);
        if (!item || !anchor || !result || (anchor.row>=area.startRow && anchor.column>=area.startColumn)) return item ?? null;
        return { ...item, value: result.type === "blank" ? null : result.type === "error" ? formulaErrorText(result.value.code) : result.value };
      });
      // Discontiguous source rows cannot share a formula translation origin. Copy displayed values.
      const source: number[] = [];
      for (let r = excluded.skip(area.startRow); r <= area.endRow; r = excluded.skip(r + 1)) source.push(copyBlock ? rowOrder.source(r) : r);
      return projectClipboardRange({ ...area, endRow: area.startRow + source.length - 1 }, (row, column) => {
        const key = source[row - area.startRow] + ":" + column;
        const cell = lookup.get(key);
        if (!cell || (!cell.formula && !anchors.get(key))) return cell ?? null;
        const result = calculated.get(key);
        const value = !result || result.type === "blank" ? null : result.type === "error" ? formulaErrorText(result.value.code) : result.value;
        return { ...cell, formula: null, value };
      });
    });
    const text = serializeSpreadsheetAreas(projections);
    setLinkSource(!cut && !copyBlock && ordered.length===1 && !crossesFilteredRows(ordered[0])
      ? {sheetId:activeSheetId,area:ordered[0]} : null);
    copiedCellsRef.current = projections;
    copiedTextRef.current = text;
    copiedWidths.current = ordered.map(a => Array.from({length:a.endColumn-a.startColumn+1},
      (_,i) => sheetColWidths[activeSheetId]?.get(a.startColumn+i) ?? null));
    // Keep formula results from the same projection as the clipboard. A
    // later edit, cut or sheet switch must not change the pasted values.
    copiedValuesRef.current = projections.map((projection, index) => ({
      sourceOrigin: projection.sourceOrigin,
      rowCount: projection.rowCount, columnCount: projection.columnCount,
      cells: projection.cells.map(({ rowOffset, columnOffset, value, formula, style }) => {
        const result = calculated.get(`${ordered[index].startRow + rowOffset}:${ordered[index].startColumn + columnOffset}`);
        if ((formula || (!copyBlock && !crossesFilteredRows(ordered[index]) && anchors.get((ordered[index].startRow+rowOffset)+":"+(ordered[index].startColumn+columnOffset)))) && result) value = result.type === "blank" ? null : result.type === "error" ? formulaErrorText(result.value.code) : result.value;
        return { rowOffset, columnOffset, value, attrs: {}, style };
      }),
    }));
    internalClipboardOnly.current = true;
    setClipboardHasContent(true);
    try {
      const stamp = await writeSheetClipboard(text,projections,copiedValuesRef.current,copiedWidths.current);
      if (sequence === copySequence.current) copiedStamp.current = stamp;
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
      // While addresses refresh after a structural edit, let the server
      // associate the actual threads in the cut range at commit time.
      const hasNotes = reviews.page?.threads.some(({anchor}) => reviews.page?.revision !== revision ||
        (anchor.sheetId === activeSheetId && ordered.some(area => anchor.row >= area.startRow && anchor.row <= area.endRow
          && anchor.column >= area.startColumn && anchor.column <= area.endColumn)));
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
  }, [sheetColWidths,copyBlock,rowOrder,filterView.rows, crossesFilteredRows, activeSheetId, checkAreas, clipboardTargetIsCurrent, projectWindow, range, submit, areas, reviews.page, protection, hasPrivacy, revision, id]);

  const pasteClipboard = useCallback(async (choice: PasteChoice = "all", transpose = false, special?:SpecialOptions) => {
    if (!activeSheetId) return;
    const mode = choice === "values" || choice === "formats" ? choice : "all";
    const withWidths = choice === "widths" || choice === "keepWidths";
    if (withWidths && (resultSheet || restrictedSheet || !availableCapabilities.has("spreadsheet.setColumnLayout"))) {
      setMenuNotice("当前工作表不允许修改列宽。");
      return;
    }
    if (copyBlock) { setMenuNotice("请先清除个人排序，再跨行粘贴。"); return; }
    if (transpose && areas.length > 1) { setMenuNotice("转置粘贴需要单个连续区域。"); return; }
    if (areas.length > 1 && !checkAreas()) return;
    const generation = clipboardGeneration.current;
    const sequence = copySequence.current;
    const preparing = preparingCopy.current;
    if (preparing) {
      try { await preparing; } catch { return; } // Copy already reports the projection error.
      if (sequence !== copySequence.current) return;
    }
    const listRules = sheet?.metadata.dataValidations.filter(r=>listType(r.kind)) ?? [];
    let externalText = false;
    let source = pasteValues(choice) ? copiedValuesRef.current : copiedCellsRef.current;
    let widths = copiedWidths.current;
    let table: ClipboardTable | undefined;
    const system = internalClipboardOnly.current ? undefined : await readSheetClipboard().catch(() => undefined);
    if (sequence !== copySequence.current) return;
    const stamp = copiedStamp.current;
    if (system && (system.text.replace(/\r\n?/g,"\n") !== copiedTextRef.current?.replace(/\r\n?/g,"\n") ||
      (stamp && system.html !== undefined ? !system.html.includes('data-ab-copy="'+stamp+'"') : !!system.html))) {
      pendingCut.current = undefined;
      setLinkSource(null);
      if (choice==="links") {
        setMenuNotice("剪贴板内容已变化，请在当前工作簿内重新复制要链接的区域。");
        return;
      }
      const multi = areas.length > 1
        ? areas.every(area=>rulesAt(listRules,area.startRow,area.startColumn).some(r=>r.multiple))
        : rulesAt(listRules,focusedCell.row,focusedCell.column).some(r=>r.multiple);
      try {
        table = clipboardTable(system.html ?? "",system.text,choice);
        const external = table?.source ?? parseSpreadsheetClipboard(system.text,{
          tabDelimited:multi || groupedAmounts(system.text,findCell(focusedCell.row,focusedCell.column)?.style?.numberFormat),
          asText:true,
        });
        externalText = true;
        widths = table ? [table.widths] : [];
        source = external ? [external] : null;
      } catch (error) {
        setMenuNotice(error instanceof Error ? error.message : "无法读取剪贴板表格，请重新复制。");
        return;
      }
    }
    if (sequence !== copySequence.current) return;
    if (!await clipboardTargetIsCurrent(generation) || sequence !== copySequence.current) {
      setMenuNotice("选区或内容已变化，请重新选择粘贴位置");
      return;
    }
    if (transpose && !source && range && !special) {
      // The existing selection-only action places its result below the source.
      const destRow = range.endRow + 2, destCol = range.startColumn;
      const target = { startRow: destRow, startColumn: destCol,
        endRow: destRow + range.endColumn - range.startColumn, endColumn: destCol + range.endRow - range.startRow };
      if (target.endRow >= bounds.rows || target.endColumn >= bounds.columns || fillSize(range) > 100_000) {
        setMenuNotice("转置选区过大或超出当前工作表，请先复制，再选择粘贴位置。");
        return;
      }
      if (!checkWrite(target)) return;
      const cmds = buildTransposeCommands(activeSheetId, cellsByCoordinate, evaluatedValues, range, destRow, destCol);
      if (cmds.length && await submit(cmds)) setMenuNotice(`已转置写入至 ${cellRef(destRow, destCol)}`);
      return;
    }
    if (!source) { setMenuNotice("未读取到剪贴板内容，请复制单元格后再粘贴。"); return; }
    if (choice === "widths") {
      source = source.map(item => ({...item,rowCount:1,cells:[]}));
    }
    if (transpose) {
      if (source.length !== 1) { setMenuNotice("转置粘贴需要单个连续区域。"); return; }
      source = [transposeSpreadsheetClipboard(source[0])];
    }
    if (choice==="links") {
      if (!canPasteLinks || !linkSheet || !linkSource || source.length!==1 || externalText || special?.operation) {
        setMenuNotice("请在当前工作簿内复制一个可见、连续的区域后再粘贴链接。");
        return;
      }
      source=[linkClipboard(source[0],linkSheet.id===activeSheetId?undefined:linkSheet.name,
        transpose,!!special?.skipBlanks)];
    }
    let plans: ReturnType<typeof planSpreadsheetPaste>;
    try {
      // The finite blank canvas is not the format limit. Never trim clipboard data to fit.
      plans = planSpreadsheetPaste(source, areas, focusedCell,
        protectedWorkbook ? bounds : { rows: MAX_ROWS, columns: MAX_COLUMNS },
        selection?.kind==="cells" && !pendingCut.current && choice!=="widths");
    } catch (error) {
      setMenuNotice(error instanceof Error ? error.message : "请重新选择粘贴目标");
      return;
    }
    if (!plans.every(plan => checkWrite(plan.area))) return;
    if (choice==="links" && linkSource) {
      if (linkSource.sheetId===activeSheetId && plans.some(({area})=>spreadsheetAreasOverlap([area,linkSource.area]))) {
        setMenuNotice("链接目标与源区域重叠，请选择其他位置。");
        return;
      }
      const privateRows = rowPrivacy || protection?.privateColumns?.some(c=>c.sheetId===linkSource.sheetId && c.wholeRow);
      if (privateRows && (linkSource.sheetId!==activeSheetId || linkSource.area.startRow!==linkSource.area.endRow ||
        plans.some(({area})=>area.startRow!==linkSource.area.startRow || area.endRow!==linkSource.area.startRow))) {
        setMenuNotice("整行隐私只支持链接到本行可见的单元格。");
        return;
      }
      if (plans.some(({area})=>protection?.privateColumns?.some(c=>c.sheetId===activeSheetId &&
        !c.wholeRow && c.column>=area.startColumn && c.column<=area.endColumn))) {
        setMenuNotice("隐私列不允许粘贴链接。");
        return;
      }
    }
    const cut = pendingCut.current;
    if (special?.operation && plans.some(({area}) => protection?.privateColumns?.some(c=>
      c.sheetId===activeSheetId && !c.wholeRow && c.column>=area.startColumn && c.column<=area.endColumn))) {
      setMenuNotice("隐私列不支持粘贴运算。请重新选择目标区域。");
      return;
    }
    const transfer = cut && !special?.operation && !special?.skipBlanks && (choice === "all" || choice === "keepWidths") && source === copiedCellsRef.current;
    if (transfer && (cut.book !== id || cut.revision !== revision || plans.length !== source.length
      || plans.some((p,i) => p.source !== source![i]) || hasPrivacy || protection?.rules.length)) {
      setMenuNotice("工作簿或剪切区域已变化，未移动批注。可仅粘贴值或重新剪切。");
      return;
    }
    const rows = plans.reduce((end, p) => Math.max(end, p.area.endRow + 1), 0);
    const columns = plans.reduce((end, p) => Math.max(end, p.area.endColumn + 1), 0);
    // Sparse sheets grow from their cells. Explicit dimensions need to change in the same undo step.
    const grow = [];
    if (choice !== "widths" && sheet?.metadata.rowCount != null && rows > sheet.metadata.rowCount)
      grow.push(setRowDimensionsCommand(activeSheetId, rows));
    if (sheet?.metadata.columnCount != null && columns > sheet.metadata.columnCount)
      grow.push(setColumnDimensionsCommand(activeSheetId, columns));
    if (grow.length && (protectedWorkbook || grow.some(cmd => !availableCapabilities.has(cmd.typeId)))) {
      setMenuNotice("没有扩展工作表的权限，未粘贴任何内容。");
      return;
    }
    let commands: SemanticCommandInput[];
    try {
      if (withWidths) {
        const entries = pastedWidths(plans,source,widths,sheet?.metadata.columnLayout);
        if (entries.length) grow.push(setColumnLayoutCommand(activeSheetId,entries));
        if (!grow.length && choice === "widths") { setMenuNotice("目标列宽与源列宽一致。"); return; }
      }
      const engine = externalText && rowPrivacy && mode === "all" && !pasteValues(choice) &&
        source.some(s => s.cells.some(c => typeof c.value === "string" && c.value.startsWith("=")))
        ? await loadArtifactEngine() : undefined;
      if (engine && (!await clipboardTargetIsCurrent(generation) || sequence !== copySequence.current)) {
        setMenuNotice("选区、内容或权限已变化，请重新选择粘贴位置");
        return;
      }
      commands = choice === "widths" ? [] : plans.map(({area,source}) => {
        const {expanded,sourcePeriod} = repeatClipboard(source,area);
        const sourceTransposed = transpose && !!source.sourceOrigin && mode==="all" && !pasteValues(choice);
        const normalized = externalText
          ? externalPaste(expanded, area, mode, sheet?.metadata.dataValidations ?? [], findCell,
              column => privateColumn(protection, activeSheetId, column),
              engine && ((r,c,text) => {
                const delta=pasteTranslation(source,area,r,c,sourceTransposed);
                return engine.privateRowFormula(r,c,expanded.sourceOrigin
                  ? engine.translateSpreadsheetFormula(text,delta.rows,delta.columns) : text);
              }), dateSystem,
              table && {strings:table.strings,transpose,keepStyle:choice!=="formulas",values:pasteValues(choice),period:sourcePeriod})
          : choice === "formulas" || choice === "links" ? formulaContents(expanded,area,findCell) : expanded;
        return pasteRangeCommand(activeSheetId, area.startRow, area.startColumn, normalized, mode,
          transfer ? cut.id : undefined,{...special,sourcePeriod,...(sourceTransposed?{sourceTransposed}: {})});
      });
    } catch (error) {
      setMenuNotice(error instanceof Error ? error.message : "无法检查粘贴内容，请重新复制。");
      return;
    }
    const ok = await submit([...grow, ...commands], "local", grow.length || choice === "formulas" || choice === "links" || externalText || special?.operation || special?.skipBlanks
      ? { expectedSnapshot: session.offlineState.snapshot?.artifact }
      : { retryOnConflict: !cut && plans.length === 1 });
    if (ok && pendingCut.current === cut) pendingCut.current = undefined;
  }, [canPasteLinks,linkSource,linkSheet,selection,resultSheet,restrictedSheet,copyBlock,activeSheetId, bounds, protectedWorkbook, sheet, findCell, dateSystem, availableCapabilities, session.offlineState.snapshot, checkAreas, checkWrite, clipboardTargetIsCurrent, focusedCell, submit, areas, hasPrivacy, protection, rowPrivacy, revision, id, range, evaluatedValues, cellsByCoordinate]);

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

  const executeFill = useCallback(async (plans: FillPlan[], copy: boolean) => {
    if (!activeSheetId || editing || formulaDraft || !plans.length) return false;
    const sources = plans.map(p => p.source);
    const destinations = plans.map(p => p.destination);
    if (sources.some(s => destinations.some(d => spreadsheetAreasOverlap([s, d])))) {
      setMenuNotice("一个区域的填充结果会改写另一区域的来源，请分开填充。");
      return false;
    }
    if (!checkFill(sources, destinations)) return false;
    return submit(plans.map(({ source, destination }) =>
      fillRangeCommand(activeSheetId, source, activeSheetId, destination, "all", copy ? "copy" : "auto")),
      "local", { expectedSnapshot: session.offlineState.snapshot?.artifact });
  }, [activeSheetId, editing, formulaDraft, checkFill, submit, session.offlineState.snapshot]);

  const fillDirection = useCallback((direction: FillDirection) => {
    const plans: FillPlan[] = [];
    for (const area of areas) {
      const plan = directionalFill(area, direction, bounds);
      if (!plan) return setMenuNotice("已到工作表边界，请选中包含填充来源的区域。");
      plans.push(plan);
    }
    void executeFill(plans, true);
  }, [areas, bounds, executeFill]);

  const sumPending = useRef(false);
  const sumSuggestion = useRef<string>();
  useEffect(() => {
    const text = sumSuggestion.current;
    if (!text) return;
    sumSuggestion.current = undefined;
    // EditOverlay sets its starting caret on mount. Select only the argument
    // so a mouse drag can replace it without losing SUBTOTAL's function code.
    const field = gridEditor.current;
    if (editing && field?.value === text) {
      const start = Math.max(text.indexOf("("), text.lastIndexOf(",")) + 1;
      field.setSelectionRange(start, text.length - 1);
    }
  }, [editing]);
  const autoSumSelection = useCallback(async (fn:AutoFunction="SUM", direction:SumDirection="auto") => {
    if (sumPending.current || saving || !activeSheetId || !selection || !sheet || !availableCapabilities.has("spreadsheet.setCell")) return;
    if (entering || inputDraft.conflicted) return setMenuNotice("请先结束当前单元格的编辑。");
    if (personalSort) return setMenuNotice("请先清除个人排序，再自动汇总。");
    const expectedSnapshot=session.offlineState.snapshot?.artifact;
    if (!expectedSnapshot || resultSheet) return;
    const generation=clipboardGeneration.current;
    sumPending.current=true;
    try {
      const grid=sheet.metadata;
      const plans=await autoSumPlan({sheetId:activeSheetId,cells:fullActiveSheetCells,media:grid.media,
        areas,kind:selection.kind,fn,direction:rowPrivacy && direction==="auto" ? "rows" : direction,
        bounds,filter:grid.autoFilter?.range,project:projectWindow,revision,spillExtent:session.spillExtent});
      const hidden=collectCollapsedOutlineIndices(grid.rowGroups);
      for (const item of grid.rowLayout??[]) if (item.hidden) hidden.add(item.row);
      const omittedColumns=hiddenColumns(grid);
      const commands:SemanticCommandInput[]=[];
      const engine=rowPrivacy ? await loadArtifactEngine() : undefined;
      if (!await clipboardTargetIsCurrent(generation)) return setMenuNotice("选区或工作表已变化，请重新汇总。");
      if (!plans.length) {
        if (privateColumn(protection,activeSheetId,focusedCell.column) && !rowPrivacy) {
          return setMenuNotice("隐私列仅支持直接填写内容。");
        }
        if (permission==="edit" && !spillAnchor) typeToEdit(focusedCell.row,focusedCell.column,"="+fn+"(");
        else setMenuNotice("当前单元格只读，请选择空白可写位置。");
        return;
      }
      for (const {row,column,range:source,formula} of plans) {
        const dest={startRow:row,endRow:row,startColumn:column,endColumn:column};
        if (!rangeVisible(policy,activeSheetId,source)) return setMenuNotice("汇总范围包含不可见的数据，请调整选区。");
        if (filterView.own && source.startRow!==source.endRow && crossesFilteredRows(source)) {
          return setMenuNotice("个人筛选不会改变共享公式。请先退出个人筛选或发布筛选条件。");
        }
        if (!checkWrite(dest)) return;
        if (hidden.has(row) || omittedColumns.has(column) || grid.mergedRanges.some(m=>spreadsheetAreasOverlap([m,dest]))) {
          return setMenuNotice(cellRef(row,column)+" 已隐藏或合并，请为汇总留出可见的独立空格。");
        }
        if (privateColumn(protection,activeSheetId,column)) {
          if (!engine) return setMenuNotice("隐私列仅支持直接填写内容。");
          if (!engine.privateRowFormula(row,column,formula)) return setMenuNotice("整行隐私仅支持汇总本行可见数据。");
        }
        commands.push(setCellFormulaCommand(activeSheetId,row,column,formula));
      }
      const first=plans[0];
      if (areas.length===1 && selection.kind==="cells" && areas[0].startRow===areas[0].endRow &&
          areas[0].startColumn===areas[0].endColumn && first.row===focusedCell.row && first.column===focusedCell.column) {
        sumSuggestion.current=first.formula;
        typeToEdit(first.row,first.column,first.formula);
        return;
      }
      const saved=await submit(commands,"local",{expectedSnapshot});
      if (!saved) return;
      const address=cellRef(first.row,first.column);
      const subtotal=plans.some(p=>p.formula.startsWith("=SUBTOTAL("));
      setMenuNotice((plans.length===1 ? "已在 "+address+" 写入" : "已写入 "+plans.length+" 个")+
        autoFunctions[fn].label+"公式"+(subtotal ? "，仅统计共享筛选后的可见行。" : "。"));
    } catch (error) {
      setMenuNotice(error instanceof Error ? error.message : "无法自动汇总，请检查选区。");
    } finally { sumPending.current=false; }
  }, [saving,activeSheetId,selection,sheet,availableCapabilities,entering,inputDraft.conflicted,personalSort,session.offlineState.snapshot,
    resultSheet,fullActiveSheetCells,areas,rowPrivacy,bounds,projectWindow,revision,session.spillExtent,clipboardTargetIsCurrent,
    protection,focusedCell,permission,spillAnchor,typeToEdit,policy,filterView.own,crossesFilteredRows,checkWrite,submit]);

  const handleKeyDown = useCallback((event: ReactKeyboardEvent<HTMLElement>) => {
    // Portaled menus bubble through the sheet, but own their keyboard navigation.
    if (event.defaultPrevented || !event.currentTarget.contains(event.target as Node)) return;
    if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
    if (editing || rowMenu || colMenu || rowDialog || importPicker || functionDialogOpen || pivotDialogOpen || dataDialogOpen || templatesOpen || infoOpen || shortcutsOpen || validationRulesOpen || subtotalTarget || importDataOpen || personalSortOpen || savedFilterViewsOpen) return;
    const target = event.target as HTMLElement;
    if (target.tagName === "INPUT" || target.tagName === "TEXTAREA" || target.tagName === "SELECT") return;
    if (target.closest("a")) return;
    if (target.closest("button") && ["Enter", " ", "Delete", "Backspace"].includes(event.key)) return;
    const mod = event.metaKey || event.ctrlKey;
    const lower = event.key.toLowerCase();
    const gridKey = !event.altKey && !!target.closest(".ss-grid") && !target.closest("button,[contenteditable=true]");
    if (gridKey && mod && !event.shiftKey && (event.key==="[" || event.key==="]") && traceReady) {
      event.preventDefault();
      startTrace(event.key==="]");
      return;
    }
    if (gridKey && event.key==="Escape" && trace.request) {
      event.preventDefault();
      trace.close();
      return;
    }
    const stamp=gridKey && timestampKey(event);
    if (stamp) {
      event.preventDefault();
      if (!spillAnchor && !pivotAt(sheet?.metadata.pivots,focusedCell.row,focusedCell.column)) {
        typeToEdit(focusedCell.row,focusedCell.column,stamp);
      }
      return;
    }
    if (gridKey && !mod && !event.shiftKey && event.key === "F2") {
      event.preventDefault();
      if (!inputBlocked) {
        setSearchDestination({...focusedCell});
        activateCell(focusedCell.row,focusedCell.column,true);
      }
      return;
    }
    if (gridKey && mod && (lower === "a" || (event.shiftKey && (event.key === "*" || event.code === "Digit8")))) {
      event.preventDefault();
      if (lower === "a" && selection?.kind === "all") return;
      const region = navigation.region(focusedCell);
      const current = copyBlock ?? sourceRange;
      if (region && (lower !== "a" || !current || !sameArea(region,current) || extraRanges.length)) {
        setSelection({kind:"cells", active:focusedCell,
          anchor:{row:rowOrder.source(region.startRow),column:region.startColumn},
          focus:{row:rowOrder.source(region.endRow),column:region.endColumn}});
      } else if (lower === "a") selectAll();
      return;
    }
    if (gridKey && event.key === " " && (mod || event.shiftKey)) {
      event.preventDefault();
      const tip = selectionTip(selection,focusedCell);
      const start = selection?.kind === "cells" ? selection.anchor : focusedCell;
      if ((mod && event.shiftKey) || (mod && selection?.kind === "row") ||
          (event.shiftKey && selection?.kind === "column")) selectAll();
      else if (mod) setSelection({kind:"column",column:start.column,endColumn:tip.column});
      else setSelection({kind:"row",row:start.row,endRow:tip.row});
      return;
    }
    if (!mod && !event.shiftKey && event.altKey && (event.key==="=" || event.code==="Equal")) {
      event.preventDefault();
      void autoSumSelection();
      return;
    }
    if (mod && !event.shiftKey && !event.altKey && lower === "1") {
      event.preventDefault();
      openFormatDialog();
      return;
    }
    if (mod && !event.shiftKey && !event.altKey && (lower === "d" || lower === "r") && target.closest(".ss-grid")) {
      event.preventDefault();
      fillDirection(lower === "d" ? "down" : "right");
      return;
    }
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
        : state.pendingCount ? `${state.pendingCount} 项待同步` : state.offline ? (state.memoryOnly ? "断网后仅在当前页面保留更改" : "正在查看离线副本") : "所有更改已自动实时同步");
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
      if (event.altKey) {
        if (permission==="edit" && canPaste && availableCapabilities.has("spreadsheet.pasteRange")) openPasteSpecial();
      } else void pasteClipboard(event.shiftKey ? "values" : "all");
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
      event.preventDefault();
      typeToEdit(focusedCell.row, focusedCell.column, event.key);
      return;
    }
    if (!mod && !event.altKey && event.key === " ") {
      event.preventDefault();
      typeToEdit(focusedCell.row, focusedCell.column, " ");
      return;
    }
    if (gridKey && !mod && (event.key === "Tab" || event.key === "Enter")) {
      event.preventDefault();
      advanceCursor(event.key === "Tab",event.shiftKey);
      return;
    }
    const navKey = navKeyFromEvent(event);
    if (navKey && !event.altKey) {
      event.preventDefault();
      setEditing(null);
      const extend = gridKey && event.shiftKey && navKey !== "shiftTab";
      const from = extend ? selectionTip(selection,focusedCell) : focusedCell;
      const next = navigation.travel(from,navKey,gridKey && mod);
      setSearchDestination(next);
      if (extend) {
        setPrimarySelection(extendSelection(selection,focusedCell,next,navKey));
      } else {
        setActiveCell(next);
        setSelection({kind:"cells",anchor:next,focus:next});
      }
    }
  }, [
    traceReady, startTrace, trace.request, trace.close,
    navigation, selection, sourceRange, copyBlock, selectAll, setSelection, advanceCursor, activateCell, inputBlocked,
    autoSumSelection, fillDirection, rowOrder, filterView.rows, extraRanges, recalculate, bounds, canRedo, canUndo, hasPrivacy, openLink, addReview, clearSelection, colMenu, copySelection, cutSelection,
    editing, focusedCell, spillAnchor, importPicker, functionDialogOpen, infoOpen, pasteClipboard,
    openPasteSpecial, permission, availableCapabilities, canPaste,
    openFormatDialog, pivotDialogOpen, range, rowDialog, rowMenu, saving, sheet, shortcutsOpen, dataDialogOpen,
    validationRulesOpen, subtotalTarget, importDataOpen, personalSortOpen, savedFilterViewsOpen,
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

  // A mixed selection of merged and unmerged rectangles has no single toggle action.
  const mergeAction = useMemo(() => {
    if (!sheet || !areas.length || !selectionWritable || spreadsheetAreasOverlap(areas)) return;
    let merged = 0;
    for (const area of areas) {
      if (area.startRow === area.endRow && area.startColumn === area.endColumn) return;
      const match = sheet.metadata.mergedRanges.find(r => spreadsheetAreasOverlap([area, r]));
      if (match && !sameArea(area, match)) return;
      if (match) merged++;
    }
    return merged === areas.length ? "unmerge" : merged === 0 ? "merge" : undefined;
  }, [areas, sheet, selectionWritable]);
  const canMerge = mergeAction === "merge";
  const mergeAreas = useCallback((center: boolean) => {
    if (!activeSheetId || !mergeAction || !checkAreas()) return;
    const commands: SemanticCommandInput[] = [];
    for (const area of areas) {
      if (mergeAction === "unmerge") {
        commands.push(unmergeCellsCommand(activeSheetId, area));
      } else {
        commands.push(mergeCellsCommand(activeSheetId, area));
        if (center) commands.push(formatRangeCommand(activeSheetId, area,
          { ...EMPTY_CELL_STYLE, alignment: mergeAlignment(null, { horizontal: "center" }) }, ["horizontalAlignment"]));
      }
    }
    void submit(commands);
  }, [activeSheetId, areas, checkAreas, mergeAction, submit]);
  const toggleMerge = useCallback(() => mergeAreas(false), [mergeAreas]);

  const shiftCells = !personalSort && activeSheetId && range && selection?.kind === "cells" && !editing && !saving && permission === "edit" &&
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
  const disableInsertRowAbove = saving || axesLocked || (rowPrivacy?.publicHeader && focusedCell.row === 0) || splitsPivot(pivots, "row", focusedCell.row);
  const disableInsertRowBelow = saving || axesLocked || splitsPivot(pivots, "row", focusedCell.row + 1);
  const disableDeleteRow = saving || axesLocked || (rowPrivacy?.publicHeader && rowForDelete === 0) || splitsPivot(pivots, "row", rowForDelete, true);
  const disableInsertColumnLeft = saving || axesLocked || splitsPivot(pivots, "column", focusedCell.column);
  const disableInsertColumnRight = saving || axesLocked || splitsPivot(pivots, "column", focusedCell.column + 1);
  const disableDeleteColumn = saving || axesLocked || splitsPivot(pivots, "column", columnForDelete, true);
  const editAxis = async (rows: boolean, insert: boolean, at: number, count: number) => {
    if (personalSort) { setMenuNotice("请先清除个人排序，再插入或删除行列。");return; }
    if (!activeSheetId || !sheet || axesLocked || saving) return;
    const end = at + count;
    const inBand = (index: number) => at <= index && index < end;
    if (rows && rowPrivacy?.publicHeader && at === 0) {
      setMenuNotice("请保留公开表头，从第二行开始调整。");
      return;
    }
    if (!insert && !rows && rowPrivacy?.inputPolicy?.columns.some(inBand)) {
      setMenuNotice("不能删除可填写列，请先调整填写范围。");
      return;
    }
    if (!insert && (rows && rowPrivacy?.assignments?.some(a => inBand(a.row)) ||
        !rows && !rowPrivacy && privateColumns?.some(inBand))) {
      setMenuNotice("不能删除已分配的行或隐私列，请先调整隐私设置。");
      return;
    }
    if (!insert && rows && filterView.rows.before(end) !== filterView.rows.before(at)) {
      setMenuNotice("请清除筛选并核对要删除的行。");
      return;
    }
    const extent = rows ? bounds.rows : bounds.columns;
    if (insert && extent + count > (rows ? MAX_ROWS : MAX_COLUMNS)) {
      setMenuNotice("插入后会超出工作表上限。");
      return;
    }
    const commands: SemanticCommandInput[] = [];
    // Materialize a sparse axis before moving blank assignments, so even
    // an entirely empty roster has a real, revisioned geometry change.
    if (rows && sheet.metadata.rowCount !== extent)
      commands.push(setRowDimensionsCommand(activeSheetId, extent));
    if (!rows && sheet.metadata.columnCount !== extent)
      commands.push(setColumnDimensionsCommand(activeSheetId, extent));
    const move = rows ? (insert ? insertRowsCommand : deleteRowsCommand)
      : (insert ? insertColumnsCommand : deleteColumnsCommand);
    commands.push(move(activeSheetId, at, count));
    const verify = !policy && (hasPrivacy || !!ownerProtection?.rules.length);
    const ok = await submit(commands, "local", verify
      ? { expectedSnapshot: session.offlineState.snapshot?.artifact, serverValidated: true } : undefined);
    if (!ok || !verify) return;
    try {
      const latest = await api.spreadsheetProtections(id);
      setOwnerProtection(old => old && old.version > latest.version ? old : latest);
      if (privateColumns?.length) setMenuNotice("行列已调整，隐私填写权限已同步。");
    } catch { setMenuNotice("行列已保存，请联网后核对最新保护范围。"); }
  };
  const insertRow = (at: number, count = 1) => void editAxis(true, true, at, count);
  const deleteRow = (at: number, count = 1) => void editAxis(true, false, at, count);
  const insertColumn = (at: number, count = 1) => void editAxis(false, true, at, count);
  const deleteColumn = (at: number, count = 1) => void editAxis(false, false, at, count);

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

  const canSort = !!activeSheetId && !hasPrivacy && !filterView.own && !filterView.stale &&
    !resultSheet && !entering && availableCapabilities.has("spreadsheet.sortRange");
  const sortIssue = (body: GridRange) => {
    if (!canSort || !activeSheetId) return "当前工作表无法排序。";
    if (body.startRow >= body.endRow) return "请至少选择两行数据。";
    if (!rangeEditable(policy, activeSheetId, body, pivots)) return "排序范围包含只读、不可见或透视表单元格。";
    if (sheet?.metadata.mergedRanges.some(m=>spreadsheetAreasOverlap([m,body]))) return "请先取消排序范围中的合并单元格。";
    if (sheet?.metadata.rowLayout?.some(r=>r.hidden && r.row>=body.startRow && r.row<=body.endRow)) return "请先取消隐藏行，再排序。";
    const filter = sheet?.metadata.autoFilter?.range;
    if (filter && spreadsheetAreasOverlap([filter,body]) && body.startRow <= filter.startRow) return "排序范围不能移动筛选表头。";
    return "";
  };
  const sortSelection = (direction: "ascending" | "descending", mode: "quick" | "custom" | "filter" | "column" = "quick",
    column = focusedCell.column) => {
    if (filterView.own) return setMenuNotice("请先退出个人筛选，再更改共享行顺序。");
    if (hasPrivacy) return setMenuNotice("开启隐私填写期间无法排序。");
    if (!activeSheetId || !sheet || !range || !selection || saving || !canSort) return;
    if (extraRanges.length) return setMenuNotice("请选择一个连续区域进行排序。");
    const chosen = mode === "column"
      ? { startRow:0, endRow:bounds.rows-1, startColumn:column, endColumn:column } : range;
    const scope = sortScope({ ...sheet, cells:fullActiveSheetCells }, chosen,
      mode === "column" ? "column" : selection.kind, { column, direction }, mode === "filter");
    if (!scope) return setMenuNotice("请选中连续数据区域中的单元格，至少包含两行数据。");
    if (!rangeVisible(policy,activeSheetId,scope.area)) return setMenuNotice("排序范围包含不可见的单元格，请调整选区。");
    const body = sortBody(scope.area,scope.header);
    if (mode === "custom" || scope.confirm || crossesFilteredRows(body) || (scope.header && body.startRow >= body.endRow)) {
      setDataTarget({kind:"sort",scope,range:scope.area,sheetId:activeSheetId,revision,version:protection?.version});
      return;
    }
    const issue = sortIssue(body);
    if (issue) return setMenuNotice(issue);
    void submit([sortRangeCommand(activeSheetId,body,[scope.key])],"local",
      {expectedSnapshot:session.offlineState.snapshot?.artifact});
  };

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
  const upsertConditionalRule = useCallback(async (rule: Omit<ConditionalFormatRule, "range">) => {
    if (!activeSheetId || !checkAreas()) return false;
    const expectedSnapshot = session.offlineState.snapshot?.artifact;
    if (!expectedSnapshot || expectedSnapshot.revision !== revision) return false;
    try {
      const engine = areas.length > 1 && rule.predicate.type === "formula" ? await loadArtifactEngine() : undefined;
      const [first] = areas;
      const commands = areas.map((area, index) => {
        const predicate = rule.predicate;
        return upsertConditionalFormatCommand(activeSheetId, {
          ...rule, range: area, id: index ? rule.id + "-" + index : rule.id,
          predicate: engine && index && predicate.type === "formula" ? {
            type: "formula", value: engine.translateSpreadsheetFormula(predicate.value,
              area.startRow - first.startRow, area.startColumn - first.startColumn),
          } : predicate,
        }, index);
      });
      return await submit(commands, "local", { expectedSnapshot });
    } catch {
      setMenuNotice("无法应用条件格式，请重新核对公式与选区。");
      return false;
    }
  }, [activeSheetId, areas, checkAreas, revision, session.offlineState.snapshot, submit]);

  const applyConditionalFormat = useCallback(({
    id, threshold, operator = "greaterThan", background = "#fff1f0", color = "#f53f3f",
  }: {
    id: string; threshold: number; operator?: ComparisonOperator; background?: string; color?: string;
  }) => {
    void upsertConditionalRule({
      id, predicate: { type: "cellIs", value: { operator, value: threshold } },
      style: {
        numberFormat: null,
        font: { family: null, size: null, bold: true, italic: false, strikethrough: false, underline: false, color },
        fill: { foreground: null, background }, alignment: null, borders: null,
      },
    });
  }, [upsertConditionalRule]);

  const duplicateAreas = useCallback(() => {
    if (!range || !checkAreas()) return [];
    if (areas.length > 1) return areas;
    const inferred = resolveDuplicatesScope(range, fullActiveSheetCells, filterView.spec?.range);
    return checkWrite(inferred) ? [inferred] : [];
  }, [areas, range, checkAreas, checkWrite, filterView.spec?.range, fullActiveSheetCells]);

  const highlightDuplicates = useCallback((source: "conditional" | "data") => {
    if (!activeSheetId || !sheet) return;
    const existing = [...sheet.metadata.conditionalFormats];
    const commands = duplicateAreas().map(area => {
      const rule = buildHighlightDuplicatesRule(activeSheetId, area, existing, Date.now(), source);
      existing.push(rule);
      return upsertConditionalFormatCommand(activeSheetId, rule);
    });
    if (commands.length) void submit(commands).then(ok => {
      if (ok) setMenuNotice("已应用高亮重复项条件格式");
    });
  }, [activeSheetId, duplicateAreas, sheet, submit]);

  const duplicateHighlightRuleIds = useMemo(
    () => sheet && areas.length ? findDuplicateHighlightRuleIds(sheet.metadata.conditionalFormats, areas) : [],
    [sheet, areas],
  );

  const clearDuplicateHighlight = useCallback(() => {
    if (!activeSheetId || !duplicateHighlightRuleIds.length || !checkAreas()) return;
    void submit(duplicateHighlightRuleIds.map((ruleId) => deleteConditionalFormatCommand(activeSheetId, ruleId))).then((ok) => {
      if (ok) setMenuNotice("已取消高亮重复项");
    });
  }, [activeSheetId, checkAreas, duplicateHighlightRuleIds, submit]);

  const rejectDuplicates = useCallback(() => {
    if (!activeSheetId || !sheet) return;
    const existing = [...sheet.metadata.dataValidations];
    const commands = duplicateAreas().map(area => {
      const rule = buildRejectDuplicatesRule(area, existing);
      existing.push(rule);
      return upsertDataValidationCommand(activeSheetId, rule);
    });
    if (commands.length) void submit(commands).then(ok => {
      if (ok) setMenuNotice("已设置拒绝录入重复项");
    });
  }, [activeSheetId, duplicateAreas, sheet, submit]);

  const rejectDuplicateRuleIds = useMemo(
    () => sheet && areas.length ? findRejectDuplicatesRuleIds(sheet.metadata.dataValidations, areas) : [],
    [sheet, areas],
  );

  const clearRejectDuplicates = useCallback(() => {
    if (!activeSheetId || !rejectDuplicateRuleIds.length || !checkAreas()) return;
    void submit(rejectDuplicateRuleIds.map((ruleId) => deleteDataValidationCommand(activeSheetId, ruleId))).then((ok) => {
      if (ok) setMenuNotice("已取消拒绝录入重复项");
    });
  }, [activeSheetId, checkAreas, rejectDuplicateRuleIds, submit]);

  const highlightBlanks = useCallback(() => {
    if (!areas.length) return;
    const topLeft = cellRef(areas[0].startRow, areas[0].startColumn);
    void upsertConditionalRule({
      id: `cf-blank-${Date.now()}`,
      predicate: { type: "formula", value: `=ISBLANK(${topLeft})` },
      style: {
        numberFormat: null,
        font: { family: null, size: null, bold: false, italic: false, strikethrough: false, underline: false, color: "#165dff" },
        fill: { foreground: null, background: "#e8f3ff" },
        alignment: null,
        borders: null,
      },
    }).then(ok => { if (ok) setMenuNotice("已应用高亮空值条件格式"); });
  }, [areas, upsertConditionalRule]);

  const removeConditionalFormat = useCallback((ruleId: string) => {
    if (!activeSheetId) return;
    void submit([deleteConditionalFormatCommand(activeSheetId, ruleId)]);
  }, [activeSheetId, submit]);

  const saveConditionalRule = async (rule: ConditionalFormatRule, position?: number) => {
    if (!activeSheetId || !availableCapabilities.has("spreadsheet.upsertConditionalFormat") ||
        !checkWrite(rule.range) || saving) return false;
    return submit([upsertConditionalFormatCommand(activeSheetId, rule, position)], "local",
      { expectedSnapshot: session.offlineState.snapshot?.artifact });
  };

  const clearSelectedRules = async () => {
    if (!activeSheetId || !sheet || !checkAreas() || saving) return;
    const expectedSnapshot = session.offlineState.snapshot?.artifact;
    if (!expectedSnapshot || expectedSnapshot.revision !== revision) return;
    try {
      const engine = await loadArtifactEngine();
      const commands = clearConditionalAreas(activeSheetId, sheet.metadata.conditionalFormats,
        areas, engine.translateSpreadsheetFormula);
      if (!commands.length) return setMenuNotice("当前选区没有条件格式规则。");
      await submit(commands, "local", { expectedSnapshot });
    } catch {
      setMenuNotice("清除所选区域规则失败，请重新选择。");
    }
  };

  // Filtering & Data Validation
  const filterActive = !!filterView.spec;
  const hasAnyColumnFilter = Boolean(filterView.spec?.columns.length);
  const filterRule = useMemo(() => {
    const rule = filterView.spec?.columns.find((entry) => entry.column === focusedCell.column);
    return rule ? { column: rule.column, label: `${columnToLetters(rule.column)} 列` } : null;
  }, [focusedCell.column, filterView.spec]);

  const applyColumnFilterPopover = (column: number, predicate: FilterPredicate | null, personal: boolean) => {
    if (!activeSheetId || !filterView.spec) return;
    const next = changedFilter(filterView.spec, column, predicate);
    if (personal || !canShareFilter) return filterView.update(next);
    if (filterView.own) {
      const commands = [setAutoFilterCommand(activeSheetId, next.range),
        ...next.columns.map(c => upsertFilterColumnCommand(activeSheetId, c.column, c.predicate))];
      void submit(commands, "local", { expectedSnapshot: session.offlineState.snapshot?.artifact })
        .then(accepted => { if (accepted) filterView.update(); });
    } else if (predicate) {
      void submit([upsertFilterColumnCommand(activeSheetId, column, predicate)]);
    } else if (filterView.spec.columns.some(c => c.column === column)) {
      void submit([clearFilterColumnCommand(activeSheetId, column)]);
    }
  };

  const clearFilterRule = () => {
    if (filterRule) applyColumnFilterPopover(filterRule.column, null, !!filterView.own);
  };

  const clearAllFilters = () => {
    if (!activeSheetId || !filterView.spec?.columns.length) return;
    if (filterView.own) {
      filterView.update({ ...filterView.own, columns: [] });
      return;
    }
    if (!canShareFilter || !availableCapabilities.has("spreadsheet.clearFilter")) return;
    void submit([clearFilterColumnCommand(activeSheetId, null)]);
  };

  const openConditionFilter = async () => {
    if (!activeSheetId || !sheet || saving) return;
    let activeSpec = filterView.spec;
    if (!activeSpec) {
      const inferred = inferUsedRange(fullActiveSheetCells);
      const isSingleCell = range && range.startRow === range.endRow && range.startColumn === range.endColumn;
      const targetRange = !isSingleCell && range
        ? range
        : inferred ?? {
            startRow: 0,
            startColumn: 0,
            endRow: Math.max(0, (sheet.metadata.rowCount ?? DEFAULT_ROWS) - 1),
            endColumn: Math.max(0, (sheet.metadata.columnCount ?? 20) - 1),
          };
      if (canShareFilter) {
        const ok = await submit([setAutoFilterCommand(activeSheetId, targetRange)]);
        if (!ok) return;
        activeSpec = { range: targetRange, columns: [] };
      } else {
        filterView.update({ range: targetRange, columns: [] });
        activeSpec = { range: targetRange, columns: [] };
      }
    }
    const column = focusedCell.column;
    if (column < activeSpec.range.startColumn || column > activeSpec.range.endColumn) {
      setMenuNotice("当前列不在筛选范围内，请先选中筛选区域内的列。");
      return;
    }
    const nonce = ++filterRequestNonceRef.current;
    setOpenFilterRequest({ column, initialTab: "condition", nonce });
  };

  const handlePersonalSortColumn = (direction: "ascending" | "descending") => {
    if (!filterView.own) return;
    if (filterView.sortIssue) {
      setMenuNotice(filterView.sortIssue);
      return;
    }
    const column = personalSortColumn(filterView.own, focusedCell.column);
    setSelection({ kind: "cells", anchor: focusedCell, focus: focusedCell });
    filterView.sortBy(column, { column, direction });
  };

  const [validationTarget,setValidationTarget] = useState<{
    sheetId:string; revision:number; rule?:DataValidationRule; areas:GridRange[]; initialKind?: DataValidationKind["type"];
  }>();
  const canValidate = !resultSheet && !editing && !formulaDraft && availableCapabilities.has("spreadsheet.upsertDataValidation");
  const hasSelectionValidation = useMemo(
    () => Boolean(sheet && areas.length && sheet.metadata.dataValidations.some(
      (rule) => areas.some((area) => spreadsheetAreasOverlap([rule.range, area])) && mayWriteRange(rule.range),
    )),
    [sheet, areas, mayWriteRange],
  );
  useEffect(()=>{
    if (validationTarget && (!canValidate || validationTarget.revision!==revision || validationTarget.sheetId!==activeSheetId ||
      !validationTarget.areas.every(mayWriteRange))) {
      setValidationTarget(undefined);
      if (!saving) setMenuNotice("表格或权限已更新，请重新核对验证规则。");
    }
  },[validationTarget,canValidate,revision,activeSheetId,mayWriteRange,saving]);
  const openValidationDialog = (ruleId?:string, initialKind?: DataValidationKind["type"], forceNew = false) => {
    if (!activeSheetId || !canValidate || saving) return;
    const rule = forceNew ? undefined : (
      sheet?.metadata.dataValidations.find(v=>ruleId ? v.id===ruleId : areas.length===1 && sameArea(areas[0],v.range))
      ?? (!ruleId && areas.length === 1 && areas[0]!.startRow === areas[0]!.endRow && areas[0]!.startColumn === areas[0]!.endColumn
        ? rulesAt(sheet?.metadata.dataValidations ?? [], focusedCell.row, focusedCell.column)[0]
        : undefined)
    );
    if (ruleId && !rule) return;
    if (rule ? !checkWrite(rule.range) : !checkAreas()) return;
    setContextMenu(null);
    setValidationTarget({sheetId:activeSheetId,revision,rule,areas:rule?[rule.range]:areas,initialKind});
  };
  const applyDataValidation = async (input:ValidationFields, target?:typeof validationTarget, areasOverride?: GridRange[]) => {
    if (!activeSheetId || !canValidate || saving) return false;
    const selected = areasOverride?.length ? areasOverride : (target?.areas ?? areas);
    if (target ? target.revision!==revision || target.sheetId!==activeSheetId || !selected.every(checkWrite) : !checkAreas()) return false;
    try {
      const original=target?.rule;
      const kind=original?.kind.type==="list" && input.type==="list" && input.first===fieldsFor(original,dateSystem).first
        ? original.kind : validationKind(input,dateSystem);
      const options=kind.type==="list" ? new Set(kind.value) : undefined;
      const colors=Object.entries(input.optionColors ?? {}).filter(([key])=>options?.has(key) || kind.type==="listRange");
      const commands = selected.map((area, idx)=>{
        const existing=(idx === 0 ? target?.rule : undefined) ?? sheet?.metadata.dataValidations.find(r=>sameArea(r.range,area));
        return upsertDataValidationCommand(activeSheetId,{
          id:existing?.id ?? "validation-"+crypto.randomUUID(), range:area, kind,
          ...(input.multiple && listType(kind) && {multiple:true}),
          ...(colors.length && {optionColors:Object.fromEntries(colors)}),
          ...(input.warningOnly && {warningOnly:true}),
          allowBlank:input.allowBlank, errorMessage:input.errorMessage.trim() || null,
        });
      });
      return await submit(commands,"local",{expectedSnapshot:session.offlineState.snapshot?.artifact});
    } catch (error) {
      session.reportError(error instanceof Error ? error.message : "验证规则无效。");
      return false;
    }
  };
  const openDropdownValidation = () => {
    const existing = sheet?.metadata.dataValidations.find(r => areas.some(a => sameArea(r.range, a)))
      ?? (areas.length === 1 && areas[0]!.startRow === areas[0]!.endRow && areas[0]!.startColumn === areas[0]!.endColumn
        ? rulesAt(sheet?.metadata.dataValidations ?? [], focusedCell.row, focusedCell.column)[0]
        : undefined);
    openValidationDialog(existing?.id, "list");
  };

  const removeDataValidation = useCallback((ruleId: string) => {
    if (!activeSheetId) return;
    void submit([deleteDataValidationCommand(activeSheetId, ruleId)]);
  }, [activeSheetId, submit]);

  const clearSelectionValidation = useCallback(() => {
    if (!activeSheetId || !sheet || !areas.length) return;
    const matching = sheet.metadata.dataValidations.filter(
      (rule) => areas.some((area) => spreadsheetAreasOverlap([rule.range, area])) && mayWriteRange(rule.range),
    );
    if (!matching.length) return;
    void submit(matching.map((rule) => deleteDataValidationCommand(activeSheetId, rule.id))).then((ok) => {
      if (ok) setMenuNotice("已清除选区数据验证");
    });
  }, [activeSheetId, areas, mayWriteRange, sheet, submit]);

  // Outline Grouping (行/列大纲分组)
  const canGroupAxis = availableCapabilities.has("spreadsheet.groupAxis") && !axesLocked && !editing && !formulaDraft;
  const canUngroupAxis = availableCapabilities.has("spreadsheet.ungroupAxis") && !axesLocked && !editing && !formulaDraft;
  const canToggleOutline = availableCapabilities.has("spreadsheet.setAxisGroupCollapsed") && !editing && !formulaDraft;
  const canSetOutlineLevel = availableCapabilities.has("spreadsheet.setOutlineLevel") && !editing && !formulaDraft;
  const hasOutlineGroups = Boolean((sheet?.metadata.rowGroups?.length ?? 0) > 0 || (sheet?.metadata.columnGroups?.length ?? 0) > 0);
  const canUngroupRows = Boolean(canUngroupAxis && sheet && range && hasMatchingOutlineGroup(sheet.metadata.rowGroups, range.startRow, range.endRow));
  const canUngroupColumns = Boolean(canUngroupAxis && sheet && range && hasMatchingOutlineGroup(sheet.metadata.columnGroups, range.startColumn, range.endColumn));

  const groupAxisRange = useCallback((axis: OutlineAxis, start: number, end: number) => {
    if (!activeSheetId || !sheet || saving || !canGroupAxis) return;
    const groups = axis === "row" ? sheet.metadata.rowGroups : sheet.metadata.columnGroups;
    const limit = axis === "row" ? bounds.rows : bounds.columns;
    const issue = validateNewOutlineGroup(groups, start, end, limit, axis === "row" ? "行" : "列");
    if (issue) {
      setMenuNotice(issue);
      return;
    }
    const cmd = groupAxisCommand(activeSheetId, axis, start, end);
    void submit([{ typeId: cmd.typeId, payload: { ...cmd.payload } }]).then((ok) => {
      if (ok) setMenuNotice(axis === "row" ? `已创建第 ${start + 1}–${end + 1} 行分组` : `已创建第 ${columnToLetters(start)}–${columnToLetters(end)} 列分组`);
    });
  }, [activeSheetId, bounds.columns, bounds.rows, canGroupAxis, saving, sheet, submit]);

  const ungroupAxisRange = useCallback((axis: OutlineAxis, start: number, end: number) => {
    if (!activeSheetId || !sheet || saving || !canUngroupAxis) return;
    const groups = axis === "row" ? sheet.metadata.rowGroups : sheet.metadata.columnGroups;
    if (!hasMatchingOutlineGroup(groups, start, end)) {
      setMenuNotice(axis === "row" ? "所选行没有可取消的分组。" : "所选列没有可取消的分组。");
      return;
    }
    const cmd = ungroupAxisCommand(activeSheetId, axis, start, end);
    void submit([{ typeId: cmd.typeId, payload: { ...cmd.payload } }]).then((ok) => {
      if (ok) setMenuNotice(axis === "row" ? "已取消行分组" : "已取消列分组");
    });
  }, [activeSheetId, canUngroupAxis, saving, sheet, submit]);

  const toggleOutlineGroup = useCallback((axis: OutlineAxis, start: number, end: number, collapsed: boolean) => {
    if (!activeSheetId || saving || !canToggleOutline) return;
    const cmd = setAxisGroupCollapsedCommand(activeSheetId, axis, start, end, collapsed);
    void submit([{ typeId: cmd.typeId, payload: { ...cmd.payload } }]);
  }, [activeSheetId, canToggleOutline, saving, submit]);

  const applyOutlineLevel = useCallback((axis: OutlineAxis | "both", maxExpandedLevel: number) => {
    if (!activeSheetId || saving || !canSetOutlineLevel) return;
    const cmd = setOutlineLevelCommand(activeSheetId, axis, maxExpandedLevel);
    void submit([{ typeId: cmd.typeId, payload: { ...cmd.payload } }]);
  }, [activeSheetId, canSetOutlineLevel, saving, submit]);

  const openSubtotalDialog = useCallback(() => {
    if (!activeSheetId || !sheet || saving) return;
    const target = range
      ? resolveDuplicatesScope(range, fullActiveSheetCells, filterView.spec?.range)
      : inferUsedRange(fullActiveSheetCells);
    if (!target || target.endRow <= target.startRow) {
      setMenuNotice("请先选中包含表头和至少一行数据的区域，再执行分类汇总。");
      return;
    }
    if (!checkWrite(target)) return;
    setSubtotalTarget({ sheetId: activeSheetId, range: target, revision });
  }, [activeSheetId, checkWrite, filterView.spec?.range, fullActiveSheetCells, range, revision, saving, sheet]);

  const openImportRangeFromMenu = useCallback(() => {
    if (!activeSheetId || permission !== "edit" || saving) return;
    const draft = { sheetId: activeSheetId, cell: { ...focusedCell }, value: "=IMPORTRANGE(" };
    formulaDraftRef.current = draft;
    setFormulaDraft(draft);
    setAcDismissed(true);
    setImportFromMenu(true);
    setImportPicker(true);
  }, [activeSheetId, focusedCell, permission, saving]);

  const toggleFilter = useCallback(() => {
    if (filterView.own) return filterView.update();
    if (!canShareFilter) return;
    if (!activeSheetId) return;
    if (!filterActive && areas.length > 1) {
      setMenuNotice("请选择一个连续区域进行筛选。");
      return;
    }
    const inferred = inferUsedRange(fullActiveSheetCells);
    const isSingleCell = range && range.startRow === range.endRow && range.startColumn === range.endColumn;
    const filterRange = !isSingleCell && range
      ? range
      : inferred ?? (sheet ? { startRow: 0, startColumn: 0, endRow: Math.max(0, sheet.metadata.rowCount ?? 1) - 1, endColumn: Math.max(0, sheet.metadata.columnCount ?? 1) - 1 } : null);
    void submit([setAutoFilterCommand(activeSheetId, filterActive ? null : filterRange)]);
  }, [filterView, canShareFilter, activeSheetId, filterActive, fullActiveSheetCells, range, areas, sheet, submit]);

  // Formatting helpers
  const applyFontFamily = useCallback((family: string) => {
    submitRangeFormat((cell) => ({ ...cell, font: mergeFontStyle(cell.font, { family }) }), ["fontFamily"]);
  }, [submitRangeFormat]);

  const applyBorderPreset = useCallback((preset: BorderPreset) => {
    if (activeSheetId && checkAreas()) void submit(areas.map(area => borderPresetCommand(activeSheetId, area, preset)));
  }, [activeSheetId, areas, checkAreas, submit]);

  // Grid interactive callbacks (Auto-Fill, Checkboxes, Validation Dropdown, Column Widths)
  const handleFillRange = useCallback((source: GridRange, preview: GridRange, copy: boolean) => {
    const destination = fillExtension(source, preview);
    if (!destination) return;
    void executeFill([{ source, destination }], copy).then(ok => {
      if (!ok) return;
      setPrimarySelection(current => current !== selection ? current : {
        kind: "cells", anchor: { row: preview.startRow, column: preview.startColumn },
        focus: { row: preview.endRow, column: preview.endColumn },
      });
    });
  }, [executeFill, selection]);
  const handleQuickFill = useCallback((source: GridRange, copy: boolean) => {
    const preview = quickFillPreview(source, bounds, findCell);
    if (preview) handleFillRange(source, preview, copy);
    else setMenuNotice("下方没有可填充的空白区域或相邻列没有连续数据。");
  }, [bounds, findCell, handleFillRange]);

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

  const handlePickValidationOption = (row:number,column:number,value:string|number|null) => {
    const point={startRow:row,endRow:row,startColumn:column,endColumn:column};
    if (!activeSheetId || saving || editing || formulaDraft || inputDraft.conflicted || !checkWrite(point)) return;
    const existing=findCell(row,column);
    const commands = value===null ? [clearRangeCommand(activeSheetId,point,"contents")] :
      typeof value==="number" ? dateCommands(activeSheetId,row,column,value,existing ?? undefined) :
        [setCellCommand(activeSheetId,row,column,value,existing?.attrs)];
    void submit(commands,"local",{expectedSnapshot:session.offlineState.snapshot?.artifact});
  };

  const canLayout = !resultSheet && !restrictedSheet && !editing && !formulaDraft &&
    availableCapabilities.has("spreadsheet.setColumnLayout");
  const columnLayout = sheet?.metadata.columnLayout;
  const hiddenBands = useMemo(() => hiddenRuns(columnLayout), [columnLayout]);
  const menuSpans = columnSpans(colMenu?.column ?? focusedCell.column,selection,extraRanges);
  const nearbyHidden = hiddenBands.filter(run => menuSpans.some(span => run.start <= span.end+1 && run.end >= span.start-1));
  const obscured = useMemo(() => sheet ? hiddenColumns(sheet.metadata) : new Set<number>(), [sheet?.metadata]);
  // A remote change, undo, or opening a workbook with A hidden must not leave
  // keyboard input pointing at an invisible cell. A visible merge retains its anchor.
  useLayoutEffect(() => {
    if (!sheet || editing || formulaDraft || !obscured.has(focusedCell.column)) return;
    const merge = sheet.metadata.mergedRanges.find(m => m.startRow === focusedCell.row && m.startColumn === focusedCell.column);
    if (merge) {
      for (let c=merge.startColumn;c<=merge.endColumn;c++) if (!obscured.has(c)) return;
    }
    let column = focusedCell.column;
    while (column < bounds.columns && obscured.has(column)) column++;
    if (column >= bounds.columns) {
      column = focusedCell.column-1;
      while (column >= 0 && obscured.has(column)) column--;
    }
    if (column < 0) return;
    const next = {row:focusedCell.row,column};
    setActiveCell(next);
    if (selection?.kind !== "row" && selection?.kind !== "all")
      setSelection({kind:"cells",anchor:next,focus:next});
    setSearchDestination(next);
  },[sheet,editing,formulaDraft,obscured,focusedCell,bounds.columns,selection,setSelection]);

  const applyColumns = (spans: ColumnSpan[], patch: Parameters<typeof layoutChanges>[2]) => {
    if (!activeSheetId || !canLayout || saving) return;
    const entries = layoutChanges(columnLayout,spans,patch);
    if (!entries.length) return;
    const hidden = new Set(obscured);
    for (const e of entries) if (e.hidden) hidden.add(e.column); else hidden.delete(e.column);
    if (hidden.size >= bounds.columns && entries.some(e => e.hidden && !obscured.has(e.column))) {
      setMenuNotice("请至少保留一列可见。");
      return;
    }
    void submit([setColumnLayoutCommand(activeSheetId,entries)],"local",
      {expectedSnapshot:session.offlineState.snapshot?.artifact});
  };
  const showColumns = (start:number,end:number) => applyColumns([{start,end}],()=>({hidden:false}));
  const resizeSpan = (column:number) => selection?.kind === "all" ?
    [{start:0,end:bounds.columns-1}] : columnSpans(column,selection,extraRanges);
  const handleResizeColumnWidth = (column:number,width:number) =>
    applyColumns(resizeSpan(column),()=>({width}));

  const pendingFit = useRef<AbortController | null>(null);
  useLayoutEffect(() => () => pendingFit.current?.abort(), [id,activeSheetId,revision,policy,selection]);
  const handleAutoFitColumnWidth = (column:number) => {
    const source = session.fullModel?.sheets.find(s => s.id === activeSheetId);
    if (!source || !canLayout || saving) return;
    const span = resizeSpan(column);
    pendingFit.current?.abort();
    const controller = new AbortController();
    pendingFit.current = controller;
    void fitWidths(source,span,{project:projectWindow,revision,dateSystem,formulas:showFormulas,zero:showZeroValues,
      readable:(row,col) => accessAt(row,col) !== "hidden"},controller.signal).then(patch => {
        if (!controller.signal.aborted) applyColumns(span,patch);
      }).catch(() => {
        if (!controller.signal.aborted) setMenuNotice("无法读取最新计算结果，请重新调整列宽。");
      });
  };

  // Tencent Docs Data & Efficiency tools
  const readableForStats = useCallback((row: number, column: number) =>
    !filterView.rows.has(row) && accessAt(row, column) !== "hidden", [filterView.rows, accessAt]);
  const { stats: selectionStats, values: selectionValues, notice: statsNotice } =
    useSelectionStats(session, areas, cellsByCoordinate, evaluatedValues, readableForStats);

  const handleMergeIdentical = useCallback(() => {
    if (!activeSheetId || !sheet || !checkAreas()) return;
    if (!selectionValues) {
      setMenuNotice(statsNotice);
      return;
    }
    const cmds = areas.flatMap(area => buildMergeIdenticalCommands(activeSheetId, cellsByCoordinate, selectionValues, area, sheet.metadata.mergedRanges));
    if (cmds.length === 0) {
      setMenuNotice("选区内没有连续相同的非空单元格可合并");
      return;
    }
    void submit(cmds).then((ok) => {
      if (ok) setMenuNotice(`已合并 ${cmds.length} 组相同单元格`);
    });
  }, [activeSheetId, cellsByCoordinate, selectionValues, statsNotice, areas, checkAreas, sheet, submit]);

  const dataSheet = dataTarget && session.fullModel?.sheets.find(s=>s.id===dataTarget.sheetId);
  const splitAccess = useMemo(()=>({
    bounds, editable:mayWriteRange, privateAt:(column:number)=>!!rowPrivacy || !!privateColumns?.includes(column),
    canExpand:!protectedWorkbook && availableCapabilities.has("spreadsheet.setRowDimensions")
      && availableCapabilities.has("spreadsheet.setColumnDimensions"),
  }),[bounds,mayWriteRange,rowPrivacy,privateColumns,protectedWorkbook,availableCapabilities]);
  const canSplit = !editing && !formulaDraft && !resultSheet && availableCapabilities.has("spreadsheet.pasteRange");
  const canDedupe = canSplit && !privateColumns?.length && availableCapabilities.has("spreadsheet.clearRange");
  const dataCurrent = dataTarget && dataSheet && dataTarget.sheetId===activeSheetId &&
    dataTarget.revision===revision && dataTarget.version===protection?.version &&
    (dataTarget.kind==="sort" ? canSort && rangeVisible(policy,dataTarget.sheetId,dataTarget.range) :
      (dataTarget.kind==="split" ? canSplit : canDedupe) && mayWriteRange(dataTarget.range) &&
      !dataSheet.metadata.rowLayout?.some(r=>r.hidden && r.row>=dataTarget.range.startRow && r.row<=dataTarget.range.endRow));
  useEffect(()=>{
    if (dataTarget && !dataCurrent) {
      setDataTarget(undefined);
      if (!saving) setMenuNotice("表格、筛选或权限已更新，请重新核对预览。");
    }
  },[dataTarget,dataCurrent,saving]);
  const openDataDialog = (kind:"split"|"dedupe") => {
    if (!range || !activeSheetId || !canSplit || saving) return;
    if (areas.length !== 1) { setMenuNotice("请选择一个连续区域。"); return; }
    const targetRange = kind === "dedupe"
      ? resolveDuplicatesScope(range, fullActiveSheetCells, filterView.spec?.range)
      : range;
    if (!checkWrite(targetRange)) return;
    if (sheet?.metadata.rowLayout?.some(r=>r.hidden && r.row>=targetRange.startRow && r.row<=targetRange.endRow)) {
      setMenuNotice("选区包含隐藏行，请调整选区或先取消隐藏。"); return;
    }
    if (sheet?.metadata.mergedRanges.some(m=>m.startRow<=targetRange.endRow && m.endRow>=targetRange.startRow &&
        m.startColumn<=targetRange.endColumn && m.endColumn>=targetRange.startColumn)) {
      setMenuNotice("选区包含合并单元格，请调整选区或先取消合并。"); return;
    }
    if (kind==="dedupe") {
      if (!canDedupe) return;
      const touches = (r:GridRange)=>r.startRow<=targetRange.endRow && r.endRow>=targetRange.startRow &&
        r.startColumn<=targetRange.endColumn && r.endColumn>=targetRange.startColumn;
      if (sheet?.metadata.media.some(media=>touches(media.anchor))) {
        setMenuNotice("选区包含图片或附件，请先调整范围。"); return;
      }
      // Row-specific grants stay at their original coordinates. Do not move
      // records between protected and unprotected rows, even for an owner.
      if (protection?.rules.some(r=>r.sheetId===activeSheetId && r.range && touches(r.range) &&
        (r.range.startRow>targetRange.startRow || r.range.endRow<targetRange.endRow))) {
        setMenuNotice("选区跨越不同的行权限，请调整范围。"); return;
      }
    }
    setDataTarget({kind,sheetId:activeSheetId,range:targetRange,revision,version:protection?.version});
  };
  const submitDataPreview = async (commands:SemanticCommandInput[]) => {
    if (!dataCurrent || !dataTarget || saving || !commands.length ||
        !commands.every(command=>availableCapabilities.has(command.typeId))) return false;
    const expectedSnapshot=session.offlineState.snapshot?.artifact;
    if (!expectedSnapshot) return false;
    // A roster edit changes the permission version without advancing the
    // workbook revision. Check it even if its event has not arrived yet.
    if (!session.offlineState.offline) {
      let latest:SpreadsheetPolicy;
      try { latest=await api.spreadsheetProtections(id); }
      catch { return false; }
      if (latest.version !== (dataTarget.version ?? 0) || latest.collectionSheetId === dataTarget.sheetId) {
        if (!policy) setOwnerProtection(old=>old && old.version>latest.version ? old : latest);
        setDataTarget(undefined);
        setMenuNotice("权限已更新，请重新核对预览。");
        return false;
      }
    } else if (policy || protectedWorkbook) return false;
    return submit(commands,"local",{expectedSnapshot});
  };
  const handleSplitColumn = async (plan:SplitPlan) => {
    if (!dataSheet) return false;
    const ok = await submitDataPreview(splitCommands(dataSheet,plan));
    if (ok) setMenuNotice(`分列完成，已处理 ${plan.rows.length} 行`);
    return ok;
  };

  const handleRemoveDuplicates = async (plan:DuplicatePlan) => {
    if (!canDedupe || !plan.removedCount) return false;
    const ok = await submitDataPreview(plan.commands);
    if (ok) setMenuNotice(`已删除 ${plan.removedCount} 条重复行`);
    return ok;
  };

  const handleToggleCheckboxCells = useCallback(() => {
    if (!activeSheetId || !checkAreas()) return;
    if (selectionSize > 10000) {
      setMenuNotice("一次最多插入 10000 个复选框，请分批选择");
      return;
    }
    if (areas.length > 1 && sheet?.metadata.mergedRanges.some(r => areas.some(a => spreadsheetAreasOverlap([r, a])))) {
      setMenuNotice("多区域插入复选框前，请先取消选区内的合并。");
      return;
    }
    const cmds = areas.flatMap(area => buildToggleCheckboxCommands(activeSheetId, cellsByCoordinate, area));
    if (cmds.length > 0) void submit(cmds);
  }, [activeSheetId, areas, cellsByCoordinate, checkAreas, selectionSize, sheet, submit]);

  const handleTransposePaste = useCallback(() => {
    void pasteClipboard("values", true);
  }, [pasteClipboard]);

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

  // Creating a sheet can await WASM initialization or a shared server write.
  // Keep the old grid visible but inert until the command and tab switch
  // finish together. A rapid click must never edit the previous sheet.
  const [creatingSheet, setCreatingSheet] = useState(false);
  const sheetSurface = useCallback((node: HTMLElement | null) => {
    if (node) node.inert = creatingSheet;
  }, [creatingSheet]);
  const createAndSelectSheet = useCallback(async (newId: string, commands: SemanticCommandInput[]) => {
    if (creatingSheet) return false;
    setCreatingSheet(true);
    try {
      if (!await submit(commands)) return false;
      const anchor = { row: 0, column: 0 };
      setActiveSheetId(newId);
      setSelection({ kind: "cells", anchor, focus: anchor });
      setActiveCell(anchor);
      setSearchDestination(anchor);
      return true;
    } finally { setCreatingSheet(false); }
  }, [creatingSheet, submit, setActiveSheetId, setSelection]);
  const addSheet = useCallback(() => {
    if (!model || !activeSheetId) return;
    const names = new Set(model.sheets.map(s => s.name.toLowerCase()));
    let nextIndex = model.sheets.length + 1;
    while (names.has("sheet " + nextIndex)) nextIndex++;
    const newId = `sheet-${crypto.randomUUID?.() ?? `${Date.now()}-${nextIndex}`}`;
    void createAndSelectSheet(newId, [createSheetCommand(newId, `Sheet ${nextIndex}`)]);
  }, [activeSheetId, model, createAndSelectSheet]);

  const duplicateSheet = useCallback((sourceSheetId: string) => {
    const source = session.fullModel?.sheets.find((s) => s.id === sourceSheetId);
    if (!source || !session.fullModel) return;
    const newId = `sheet-${crypto.randomUUID?.() ?? Date.now()}`;
    const names = new Set(session.fullModel.sheets.map(s => s.name.toLowerCase()));
    let name = source.name + " 副本", suffix = 1;
    while (names.has(name.toLowerCase())) name = source.name + " 副本 " + (++suffix);
    void createAndSelectSheet(newId, [
      createSheetCommand(newId, name),
      ...session.fullModel.metadata.namedRanges.filter(n => n.scopeSheetId === source.id).map(n =>
        editNamedRangeCommand(null, { ...n, scopeSheetId: newId, sheetId: n.sheetId === source.id ? newId : n.sheetId })),
      ...buildCloneSheetCommands(source, newId, { renameTarget: false }),
    ]).then(ok => { if (ok) setMenuNotice(`已复制工作表「${source.name}」`); });
  }, [session.fullModel, createAndSelectSheet]);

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
    range && tableStyleContext.areas.every(mayWriteRange) &&
    areas.length === tableStyleContext.areas.length &&
    (areas.length === 1
      ? spreadsheetAreasOverlap([range, tableStyleContext.areas[0]])
      : areas.every((area, index) => sameArea(area, tableStyleContext.areas[index])))
  );
  useEffect(() => {
    if (!tableStyleVisible && ribbonTab === "tableStyle") setRibbonTab("home");
  }, [tableStyleVisible, ribbonTab]);

  const applyTableStyle = async (preset: TableStylePreset, options: TableStyleOptions, targets = areas) => {
    if (!activeSheetId || !checkAreas() || !targets.every(checkWrite)) return;
    if (targets.length > 1 && options.filter) {
      setMenuNotice("筛选按钮只能用于一个连续区域。");
      return;
    }
    const previous = tableStyleContext;
    const updatingContext = previous?.areas === targets && previous.sheetId === activeSheetId;
    if (updatingContext) setTableStyleContext({ ...previous, preset, options });
    // A worksheet has only one filter. Styling disjoint areas must preserve it.
    const commands = targets.flatMap(area => tableStyleCommands(activeSheetId, area, preset, options))
      .filter(command => targets.length === 1 || command.typeId !== "spreadsheet.setAutoFilter");
    if (await submit(commands)) {
      setTableStyleContext({ sheetId: activeSheetId, areas: targets, preset, options });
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
      insertRow(action === "insertAbove" ? startRow : endRow + 1, count);
    } else if (action === "delete") {
      deleteRow(startRow, endRow - startRow + 1);
    } else if (action === "hide") updateRows(startRow, endRow, { hidden: true });
    else if (action === "groupRows") groupAxisRange("row", startRow, endRow);
    else if (action === "ungroupRows") ungroupAxisRange("row", startRow, endRow);
    else if (action === "unhide") {
      const hidden = new Set(sheet?.metadata.rowLayout?.filter((entry) => entry.hidden).map((entry) => entry.row));
      let first = startRow;
      let last = endRow;
      while (first > 0 && hidden.has(first - 1)) first--;
      while (hidden.has(last + 1)) last++;
      updateRows(first, last, { hidden: false });
    } else if (action === "autoHeight") updateRows(startRow, endRow, { resetHeight: true });
    else if (action === "format") openFormatDialog();
    else if (action === "height") {
      setRowInput(String(sheet?.metadata.rowLayout?.find((entry) => entry.row === startRow)?.height ?? 21));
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
    : offline ? (session.offlineState.memoryOnly ? "离线 · 仅当前页面" : "离线副本")
    : committedSnapshot?.artifact.revision !== revision ? "等待同步" : null;
  const SyncIcon = syncNotice ? ClockIcon : CheckCircleIcon;
  const canManagePrivacy = !policy && !saving && !editing && !session.offlineState.offline && !session.offlineState.pendingCount && !session.offlineState.conflicts;
  const openPrivacy = (column: number) => {
    if (!sheet || !canManagePrivacy) return;
    setPanel(null);
    setPrivacyTarget({ sheetId: sheet.id, name: sheet.name, column, expectedRevision: revision, rows: bounds.rows, columns: bounds.columns, row: protectionRange.startRow });
  };
  const colMenuAction = (action: ColumnMenuAction, count = 1) => {
    if (!colMenu || !activeSheetId || saving) return;
    const { column } = colMenu;
    closeColMenu();
    if (action === "privacy") openPrivacy(column);
    else if (action === "validation") openValidationDialog();
    else if (action === "copy") void copySelection();
    else if (action === "cut") cutSelection();
    else if (action === "paste" || action === "pasteValues" || action === "pasteFormats") {
      void pasteClipboard(action === "pasteValues" ? "values" : action === "pasteFormats" ? "formats" : "all");
    } else if (action === "insertLeft") insertColumn(column, count);
    else if (action === "insertRight") insertColumn(column + 1, count);
    else if (action === "delete") deleteColumn(column, 1);
    else if (action === "groupColumns") groupAxisRange("column", menuSpans[0].start, menuSpans[0].end);
    else if (action === "ungroupColumns") ungroupAxisRange("column", menuSpans[0].start, menuSpans[0].end);
    else if (action === "hide") applyColumns(menuSpans,()=>({hidden:true}));
    else if (action === "unhide" && nearbyHidden.length)
      applyColumns(nearbyHidden,()=>({hidden:false}));
    else if (action === "resetWidth") applyColumns(resizeSpan(column),()=>({width:null}));
    else if (action === "autoWidth") handleAutoFitColumnWidth(column);
    else if (action === "width") {
      setRowInput(String(sheetColWidths[activeSheetId]?.get(column) ?? 100));
      setRowDialog({ type: "colWidth", startRow: 0, endRow: 0, column });
    } else if (action === "sortAsc" || action === "sortDesc") {
      sortSelection(action === "sortAsc" ? "ascending" : "descending", "column", column);
    } else if (action === "clearContents") clearSelectionContents();
    else if (action === "clearFormats") clearSelectionFormatting();
  };

  useEffect(() => {
    if (!model) return;
    const fragment = window.location.hash.slice(1);
    const hash = new URLSearchParams(fragment);
    const linkedSheet = hash.get("sheet");
    const address = hash.get("range") ?? (fragment.includes("=") ? "" : fragment.replace(/%3a/ig, ":"));
    if (/^[a-z]{1,3}[1-9]\d{0,6}(:[a-z]{1,3}[1-9]\d{0,6})?$/i.test(address)) {
      const target = linkedSheet ?? activeSheetId ?? model.sheets[0]?.id;
      if (!target || !model.sheets.some(s => s.id === target)) return;
      const area = parseRangeRef(address.toUpperCase());
      const bounds = session.boundsFor(target);
      if (area.endRow < bounds.rows && area.endColumn < bounds.columns) locateRange(target, area);
      return;
    }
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

  const [printSource, preview] = useState<PrintSource>();
  function openPrint() {
    if (!activeSheetId || !session.fullModel) return;
    if (editing || formulaDraft) { setMenuNotice("请先确认或取消正在编辑的内容。"); return; }
    if (saving || session.offlineState.pendingCount || session.offlineState.conflicts || session.offlineState.offline) {
      setMenuNotice("请联网并等待工作簿完成同步后再打印。");
      return;
    }
    preview({ id, active:activeSheetId, model:session.fullModel, project:projectWindow, policy, revision,
      areas:copyBlock ? [copyBlock] : areas, widths:sheetColWidths, personal:filterView.personal, allowPersonalSort:!hasPrivacy && !partialView, zero:showZeroValues, formulas:showFormulas,
      charts:showCharts, images:showFloatingImages });
  }
  useEffect(() => {
    if (printSource && (revision !== printSource.revision || policy !== printSource.policy)) {
      preview(undefined);
      setMenuNotice("工作簿或权限已更新，请重新预览。");
    }
  },[printSource,revision,policy]);
  usePrintShortcut(openPrint);

  const draftCell = editing ?? formulaDraft?.cell;
  const peers = useSpreadsheetPresence(id, session, policy, (activeSmart && dismissedSmart !== activeSmart.id) || collectionOpen
    ? null : draftCell ? { startRow: draftCell.row, endRow: draftCell.row,
        startColumn: draftCell.column, endColumn: draftCell.column } : range, !!draftCell);

  const rangeLabel = areas.length > 1 ? null :
    range && (range.startRow !== range.endRow || range.startColumn !== range.endColumn)
      ? `${cellRef(range.startRow, range.startColumn)}:${cellRef(range.endRow, range.endColumn)}`
      : null;

  useStudioSession(studio, session.offlineSession, {
    ready: Boolean(model && !loading),
    // The formula bar commits on a delayed blur, including cross-sheet
    // picking after the inline editor has already been unmounted.
    editing: Boolean(editing || formulaDraft || inputDraft.conflicted),
  });

  const buildSheetAgentContext = useCallback(() => {
    const activeRange: GridRange = range ?? {
      startRow: focusedCell.row,
      endRow: focusedCell.row,
      startColumn: focusedCell.column,
      endColumn: focusedCell.column,
    };
    const a1Range = namedRangeLabel(activeRange);
    const hidden = collectCollapsedOutlineIndices(sheet?.metadata.rowGroups);
    for (const item of sheet?.metadata.rowLayout ?? []) if (item.hidden) hidden.add(item.row);
    const { selectionText, reviewCells, partialSelection } = studioCells(activeRange, findCell,
      (row, column) => hidden.has(row) || filterView.rows.has(row) || obscured.has(column) ||
        accessAt(row, column) === "hidden");
    return buildOfficeAgentContext({
      tenant: auth?.actor?.tenantCode ?? auth?.actor?.tenantId,
      format: "sheet",
      artifactId: id,
      anchor: a1Range,
      title: `${docTitle || "未命名表格"} · ${sheet?.name || "Sheet1"} (${a1Range})`,
      selectionText,
      prompt: `请分析或处理表格「${docTitle || "未命名表格"}」中 ${sheet?.name || "当前工作表"} 的选区 ${a1Range}：`,
      metadata: {
        sheetId: activeSheetId,
        sheetName: sheet?.name,
        range: a1Range, reviewCells, partialSelection,
        revision,
      },
    });
  }, [activeSheetId, auth?.actor?.tenantCode, auth?.actor?.tenantId, docTitle, focusedCell.column, focusedCell.row, id, range, revision, sheet, findCell, filterView.rows, obscured, accessAt]);

  if (loading || !capabilitiesLoaded) return <MainShell onBack={onBack} title={docTitle}><p className="ss-status">正在加载表格…</p></MainShell>;
  if (!model) return <MainShell onBack={onBack} title={docTitle}><p className="ss-status">{error ?? "无法加载表格。"}</p></MainShell>;

  return (
    <main className="ss" ref={sheetSurface} aria-busy={creatingSheet} aria-label="电子表格编辑器" onKeyDownCapture={handleFormulaKeys} onKeyDown={handleKeyDown}>
      {cellMentions.popup}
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
          <span>{creatingSheet ? "正在创建工作表…" : syncNotice ?? `已同步 · revision ${revision}`}</span>
          {session.offlineState.memoryOnly && <span title="未同步的更改只保留在当前页面，请在关闭或退出登录前完成同步。">不保存离线副本</span>}
        </span>
        {warnings?.length && !showImportReport ? (
          <span className="ss-import-entry">
            <button type="button" className="ss__status-btn" aria-label="查看导入报告" onClick={() => setShowImportReport(true)}>
              导入报告 · {warnings.length}
            </button>
          </span>
        ) : null}
        {movedDraft && session.fullModel && !editing && !formulaDraft && <span className="ss-filter-view" role="status">
          {"reconnected" in movedDraft ? "已重连，有未提交的输入" : "行列已调整"}
          <button type="button" disabled={saving} onClick={() => {
            const {sheetId, cell, value, baseline} = movedDraft;
            if (!session.fullModel?.sheets.some(s => s.id === sheetId) ||
                cellAccess(policy, sheetId, cell.row, cell.column) !== "edit") {
              setMovedDraft(undefined);
              return;
            }
            setActiveSheetId(sheetId);
            setActiveCell(cell);
            setSelection({kind:"cells",anchor:cell,focus:cell});
            setSearchDestination(cell);
            pristineGridBaseline.current = null;
            setEditing(cell);
            setEditingInitial(value);
            setEditingValue(value);
            inputDraft.update("grid",sheetId,cell,value,baseline);
            setMovedDraft(undefined);
          }}>继续填写 {cellRef(movedDraft.cell.row, movedDraft.cell.column)}</button>
          <button type="button" onClick={() => setMovedDraft(undefined)}>放弃草稿</button>
        </span>}
        {filterView.error && <span role="alert">{filterView.error}</span>}
        {resultSheet && <span className="ss__permission">收集结果 · 自动更新，只读</span>}
        {rowPrivacy?.assignedRows?.length ? <button type="button" className="ss__status-btn" disabled={!!draftCell}
          title="按行号依次定位分配给我的行" onClick={() => {
            const rows = rowPrivacy.assignedRows!;
            const row = rows.find(row => row > focusedCell.row) ?? rows[0];
            const column = rowPrivacy.inputPolicy?.columns.find(c => accessAt(row, c) === "edit") ?? 0;
            const anchor = { row, column };
            setActiveCell(anchor);
            setSelection({ kind: "cells", anchor, focus: anchor });
            setSearchDestination(anchor);
          }}>定位我的行（{rowPrivacy.assignedRows.length}）</button>
          : rowPrivacy && <span className="ss__permission">{rowPrivacy.assignedRows ? "尚未分配填写行"
            : policy ? (rowPrivacy.maskRules?.length ? "整行隐私 · 他人记录仅显示指定尾号" : "整行隐私 · 仅本人填写行可见") : rowPrivacy.assignments ? "按名单分配整行" : "整行隐私已开启"}</span>}
        {!!rowPrivacy?.assignedRows?.length && rowPrivacy.inputPolicy && !rowPrivacy.inputPolicy.allColumns &&
          !rowPrivacy.inputPolicy.paused && !resultSheet && policy && <button type="button" className="ss__status-btn ss-roster-next"
            disabled={!!draftCell || inputBlocked || !!syncNotice}
            title="在本人已分配行中循环查找可填写的空白格，跳过隐藏行和筛掉的行"
            onClick={() => {
              const hidden = new Set(sheet?.metadata.rowLayout?.filter(r => r.hidden).map(r => r.row));
              const next = nextRosterBlank({
                rows: rowPrivacy.assignedRows!, columns: rowPrivacy.inputPolicy!.columns, focus: focusedCell,
                visible: row => !hidden.has(row) && !filterView.rows.has(row),
                editable: (row, column) => accessAt(row, column) === "edit",
                read: findCell,
                restrictions: policy.rules.filter(r => r.sheetId === activeSheetId && r.defaultAccess !== "edit").map(r => r.range),
              });
              if (!next) { setMenuNotice("本人当前可见的填写行中没有可填空白格。"); return; }
              setActiveCell(next);
              setSelection({kind:"cells", anchor:next, focus:next});
              setSearchDestination(next);
            }}>下一处空白</button>}
        {rowPrivacy?.inputPolicy && <span className="ss__permission">{inputSummary(rowPrivacy.inputPolicy)}</span>}
        {partialView && <span className="ss__permission" title="隐藏区域未参与本地计算，部分公式结果可能不完整">部分数据不可见，公式结果可能不完整</span>}
        <span className="editor__spacer" />
        <SpreadsheetPeople peers={peers} sheets={model.sheets} editing={!!draftCell} locate={grid => {
          const anchor = { row: grid.startRow, column: grid.startColumn };
          setActiveSheetId(grid.sheetId);
          setActiveCell(anchor);
          setSelection({ kind: "cells", anchor, focus: { row: grid.endRow, column: grid.endColumn } });
          setSearchDestination(anchor);
          dismissSmart(grid.sheetId);
        }} />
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
                <button type="button" role="menuitem" className="ssr__option" onClick={() => { setFileMenuOpen(false); openPrint(); }}>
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
          {!studio && (
            <SheetAgentButton context={buildSheetAgentContext} sheetId={activeSheetId ?? ""} notice={setMenuNotice}
              scope={JSON.stringify([id, principal, policy?.version, protection?.version, revision])}
              allowSources={!!activeSheetId && model.sheets.length > 1 && !hasPrivacy && !partialView && !filterView.stale && !personalSort}
              disabled={!reviewsSynced || !!syncNotice || !!editing || !!formulaDraft} onPrepared={() => setAskedStudio(Date.now())} />
          )}
          <ThemeSwitcher compact />
          <button type="button" className="editor__topbar-icon-btn" onClick={() => void session.refresh()} aria-label="刷新" title="刷新同步">
            <RefreshIcon />
          </button>
          {!studio && (
            <button type="button" className="editor__share-btn" onClick={() => triggerExport("xlsx")}>
              导出
            </button>
          )}
          {!studio && <EditorAccountBadge />}
        </div>
      </header>
      {auth?.actor?.apps.includes("studio") && <AgentProposalBanner
        key={JSON.stringify([id, auth.actor.tenantId, auth.actor.userId, protection?.version])}
        artifactId={id} revision={revision} askedAt={askedStudio}
        blocked={syncNotice ?? (editing || formulaDraft ? "请先完成当前编辑" : null)}
        locateCell={(sheetId, address) => locateRange(sheetId, parseRangeRef(address))}
        onSaved={async (cell) => {
          await session.refresh();
          setMenuNotice(`已保存 Studio 对 ${cell} 的修改`);
        }}
      />}

      {/* A persistent sync card must not cover File, chart controls or the formula bar. */}
      <FloatingNoticeStack aboveStatusBar={!policy && !!(offline || conflicts?.length ||
        session.offlineState.error || session.offlineState.recoveryWarning || pendingCount)}>
        {showImportReport && warnings && warnings.length > 0 &&
          <SpreadsheetImportReport id={id} title={docTitle} warnings={warnings} close={() => setShowImportReport(false)} />}
        {!policy && <OfflineSyncPanel allowDraft session={session.offlineSession} embedded preview={spreadsheetConflictPreview} targetLabel={target => spreadsheetConflictLabel(session.fullModel, target)} />}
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
                <button type="button" className="oo-notify-btn--primary" disabled={inputDraft.missingSheet} onMouseDown={event => event.preventDefault()} onClick={resumeConflictedInput}>保留输入并继续</button>
                <button type="button" onMouseDown={event => event.preventDefault()} onClick={() => {
                  // Keep focus in the editor until the choice is applied. A blur
                  // would try to submit the conflicted draft during the click.
                  inputDraft.clear();
                  formulaDraftRef.current = null;
                  setFormulaDraft(null);
                  setEditing(null);
                  if (policy && session.offlineState.error) void session.refresh();
                }}>采用当前单元格</button>
              </>
            }
          >
            <p>{inputDraft.missingSheet ? "输入所属的工作表已被删除，请复制下方输入。" : "输入期间，这个单元格已被其他编辑者修改。"}</p>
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
        onLocate={(sheetId, area) => {
          if (editing || formulaDraft) { setMenuNotice("请先完成当前单元格的编辑。"); return; }
          const {rows, columns} = session.boundsFor(sheetId);
          if (area.startRow >= rows || area.startColumn >= columns) {
            setMenuNotice("保护范围在表格之外，请先扩展行列。");
            return;
          }
          setPanel(null);
          locateRange(sheetId, {...area, endRow: Math.min(rows - 1, area.endRow), endColumn: Math.min(columns - 1, area.endColumn)});
        }}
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
        sheet={session.fullModel?.sheets.find(s=>s.id===privacyTarget.sheetId)} revision={revision} locate={locateReview}
        saved={(next, message) => { setOwnerProtection(next); setMenuNotice(message); setPrivacyTarget(null); }} />}
      {toolbarMode !== "hidden" && <SpreadsheetToolbar
        simple={toolbarMode === "simple"}
        disabled={saving}
        readOnlyCell={sortedBlock || permission !== "edit" || (!!range && !selectionWritable)}
        availableCapabilities={availableCapabilities}
        styleState={toolbarStyleState(currentStyle(focusedCell.row, focusedCell.column))}
        selectionActive={selection !== null}
        multiAreaOrigin={areas.length > 1 ? cellRef(areas[0].startRow, areas[0].startColumn) : undefined}
        canMergeToggle={!!mergeAction}
        mergeActive={mergeAction === "unmerge"}
        personalFilter={!!filterView.own} canShareFilter={canShareFilter} onPersonalFilter={togglePersonal}
        onOpenSavedFilterViews={!hasPrivacy && !partialView ? () => setSavedFilterViewsOpen(true) : undefined}
        filterActive={filterActive}
        hasAnyColumnFilter={hasAnyColumnFilter}
        onOpenConditionFilter={() => void openConditionFilter()}
        onClearAllFilters={clearAllFilters}
        frozen={isFrozen}
        canUndo={canUndo && !hasPrivacy}
        canRedo={canRedo && !hasPrivacy}
        clipboardHasContent={canPaste}
        tab={ribbonTab}
        onTabChange={setRibbonTab}
        onUndo={() => void submitHistory("undo")}
        onRedo={() => void submitHistory("redo")}
        onCopy={() => void copySelection()}
        onCut={cutSelection}
        onPaste={choice => void pasteClipboard(choice)}
        onPasteSpecial={openPasteSpecial}
        canPasteWidths={canLayout}
        canPasteLinks={canPasteLinks}
        onClearContents={clearSelectionContents}
        onClearFormatting={clearSelectionFormatting}
        onTableStyle={(preset, options) => void applyTableStyle(preset, options)}
        tableStyleContext={tableStyleVisible ? tableStyleContext : null}
        onContextTableStyle={(preset, options) => {
          if (tableStyleContext) void applyTableStyle(preset, options, tableStyleContext.areas);
        }}
        onClearTableStyle={() => {
          if (tableStyleVisible && tableStyleContext && tableStyleContext.areas.every(checkWrite)) {
            void submit([
              ...tableStyleContext.areas.map(area => formatRangeCommand(tableStyleContext.sheetId, area, EMPTY_CELL_STYLE, ["fillBackground", "fontColor", "fontBold", "borders"])),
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
        onMergeCenter={() => mergeAreas(true)}
        onMergeIdentical={handleMergeIdentical}
        onNumberFormat={applyNumberFormat}
        onOpenCellFormat={openFormatDialog}
        onFindReplace={() => find.open("find")}
        onSort={(dir) => sortSelection(dir)}
        onCustomSort={canSort ? ()=>sortSelection("ascending","custom") : undefined}
        onPersonalSortColumn={!hasPrivacy && !partialView && !filterView.sortIssue ? handlePersonalSortColumn : undefined}
        onOpenPersonalSortDialog={!hasPrivacy && !partialView && !filterView.sortIssue ? () => setPersonalSortOpen(true) : undefined}
        onFilterToggle={toggleFilter}
        onFreezeToggle={toggleFreeze}
        onFreezePreset={applyFreezePreset}
        onAutoSum={autoSumSelection}
        onUpsertConditionalFormat={applyConditionalFormat}
        onUpsertConditionalRule={upsertConditionalRule}
        onHighlightDuplicates={highlightDuplicates}
        hasDuplicateHighlight={duplicateHighlightRuleIds.length > 0}
        onClearDuplicateHighlight={clearDuplicateHighlight}
        onRejectDuplicates={canValidate ? rejectDuplicates : undefined}
        hasRejectDuplicates={rejectDuplicateRuleIds.length > 0}
        onClearRejectDuplicates={clearRejectDuplicates}
        onHighlightBlanks={highlightBlanks}
        onDeleteConditionalFormat={removeConditionalFormat}
        onClearConditionalFormats={() => {
          if (activeSheetId && sheet) void submit(sheet.metadata.conditionalFormats.map((rule) => deleteConditionalFormatCommand(activeSheetId, rule.id)));
        }}
        conditionalManager={{ rules: sheet?.metadata.conditionalFormats ?? [], areas, bounds,
          version: sheetContextKey, save: saveConditionalRule }}
        onClearSelectedRules={() => void clearSelectedRules()}
        filterRule={filterRule}
        onClearFilterRule={clearFilterRule}
        onEditDataValidation={canValidate ? openValidationDialog : undefined}
        onOpenDropdownValidation={canValidate && selectionWritable ? openDropdownValidation : undefined}
        onOpenValidationRules={() => setValidationRulesOpen(true)}
        circleInvalidData={circleInvalidData}
        onToggleCircleInvalidData={() => setCircleInvalidData((v) => !v)}
        hasSelectionValidation={hasSelectionValidation}
        onClearSelectionValidation={clearSelectionValidation}
        onGroupRows={canGroupAxis && range ? () => groupAxisRange("row", range.startRow, range.endRow) : undefined}
        onGroupColumns={canGroupAxis && range ? () => groupAxisRange("column", range.startColumn, range.endColumn) : undefined}
        canUngroupRows={canUngroupRows}
        canUngroupColumns={canUngroupColumns}
        onUngroupRows={canUngroupRows && range ? () => ungroupAxisRange("row", range.startRow, range.endRow) : undefined}
        onUngroupColumns={canUngroupColumns && range ? () => ungroupAxisRange("column", range.startColumn, range.endColumn) : undefined}
        hasOutlineGroups={hasOutlineGroups}
        onExpandAllGroups={canSetOutlineLevel && hasOutlineGroups ? () => applyOutlineLevel("both", 8) : undefined}
        onCollapseAllGroups={canSetOutlineLevel && hasOutlineGroups ? () => applyOutlineLevel("both", 0) : undefined}
        onOpenSubtotal={!axesLocked && availableCapabilities.has("spreadsheet.insertRows") ? openSubtotalDialog : undefined}
        onOpenImportData={availableCapabilities.has("spreadsheet.setCell") ? () => setImportDataOpen(true) : undefined}
        onOpenImportRange={availableCapabilities.has("spreadsheet.setCell") ? openImportRangeFromMenu : undefined}
        onPaintFormatToggle={togglePaintFormat}
        paintFormatArmed={paintStyle !== null}
        onShiftCells={shiftCells}
        onInsertRowAbove={disableInsertRowAbove ? undefined : () => insertRow(focusedCell.row)}
        onInsertRowBelow={disableInsertRowBelow ? undefined : () => insertRow(focusedCell.row + 1)}
        onDeleteRow={disableDeleteRow ? undefined : () => deleteRow(rowForDelete)}
        onInsertColumnLeft={disableInsertColumnLeft ? undefined : () => insertColumn(focusedCell.column)}
        onInsertColumnRight={disableInsertColumnRight ? undefined : () => insertColumn(focusedCell.column + 1)}
        onDeleteColumn={disableDeleteColumn ? undefined : () => deleteColumn(columnForDelete)}
        onInsertFunction={insertFunctionFromCatalog}
        onOpenFunctionDialog={() => setFunctionDialogOpen(true)}
        calculationMode={model.metadata.calculationMode}
        onRecalculate={recalculate}
        onOpenNames={nameTools ? () => setNamesOpen(true) : undefined}
        onSetCalculationMode={(mode) => {
          if ((model.metadata.calculationMode ?? "automatic") === mode) return;
          void submit([setCalculationModeCommand(mode)]).then((ok) => {
            if (ok) setMenuNotice(mode === "manual" ? "已切换为手动计算模式" : "已切换为自动计算模式");
          });
        }}
        onOpenChart={openOrCreateChart}
        onOpenPivot={openPivot}
        onOpenSplitColumn={canSplit ? ()=>openDataDialog("split") : undefined}
        onOpenRemoveDuplicates={canDedupe ? ()=>openDataDialog("dedupe") : undefined}
        onToggleCheckboxCells={handleToggleCheckboxCells}
        onTransposePaste={handleTransposePaste}
        onDirectionalFill={canFill && !entering ? fillDirection : undefined}
        onCleanRange={handleCleanRange}
        onOpenTemplates={() => setTemplatesOpen(true)}
        onExport={(fmt) => triggerExport(fmt)}
        onPrint={openPrint}
        onShare={() => setPanel("share")}
        onMedia={insertMedia}
        onLink={canLink ? openLink : undefined}
        onAddReview={addReview}
        onListReviews={() => reviews.show({ kind: "list" })}
        onProtect={() => setPanel("protect")}
        onCollection={canManagePrivacy ? () => { setPanel(null); openCollection(true); } : undefined}
        onPrivacy={canManagePrivacy ? () => openPrivacy(protectionRange.startColumn) : undefined}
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
        onTrace={traceReady ? startTrace:undefined}
        onRemoveTrace={trace.request ? trace.close:undefined}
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
        </div> : permission !== "edit" && <span className="ss__permission">{permission === "hidden" ? "受保护 · 不可查看" : spillAnchor ? "展开结果 · 请编辑 " + cellRef(spillAnchor.row,spillAnchor.column) : "受保护 · 只读"}</span>}
        {referenceSheet && <span className="ss__reference-destination" title={sheet?.name}>写入 {sheet?.name}</span>}
        {nameTools ? <NameBox key={sheetContextKey} {...nameTools} goTo={goToAddress} label={activeLabel} manage={() => setNamesOpen(true)} /> :
          <span className="ss__formula-cell">{formulaDraft ? cellRef(formulaDraft.cell.row, formulaDraft.cell.column) : activeLabel}</span>}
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
            readOnly={inputBlocked || permission !== "edit"}
            value={formulaBarValue}
            placeholder="输入值或 =公式（支持 100+ 函数自动补全）"
            onFocus={() => setBarFocused(true)}
            onPointerDown={() => setBarFocused(true)}
            onChange={event => updateFormula(event.target.value)}
            onKeyDown={handleFormulaBarKey}
            onBlur={() => {
              setBarFocused(false);
              if (importPicker || importWasOpen.current) return;
              const pending = formulaDraftRef.current;
              // A delayed blur may only commit the exact draft it left.
              window.setTimeout(() => {
                if (!batchPending.current && pending && pending === formulaDraftRef.current && !importWasOpen.current &&
                  document.activeElement !== formulaInputRef.current && !document.activeElement?.matches(".ss-import-trigger")) {
                  void commitFormulaBar();
                }
              }, 120);
            }}
            aria-label="公式栏"
            aria-autocomplete="list"
            aria-controls={formulaDraft && formulaAutocomplete ? "ss-formula-options" : undefined}
            aria-activedescendant={formulaDraft && formulaAutocomplete ? "ss-formula-option-" + acIndex : undefined}
          />
        </div>
        {inputHint && <span className="ss-validation-note" title={inputHint}>{inputHint}</span>}
        {(formulaDraft || editing) && /^\s*=.*\bIMPORTRANGE\s*\(\s*$/i.test(formulaBarValue) &&
          <button type="button" className="ss-btn ss-btn--sm ss-import-trigger" onMouseDown={event => event.preventDefault()}
            onClick={() => {
              if (editing) continueInFormulaBar();
              setImportFromMenu(false);
              setImportPicker(true);
            }}>选择源表格</button>}
      </div>
      {filterView.own && (
        <div className="ss__personal-banner" role="status" aria-label="个人筛选模式">
          <div className="ss__personal-banner-main">
            <span className="ss__personal-banner-badge">
              {filterView.stale ? "共享筛选已变更，退出后查看" : "个人筛选模式（仅自己可见）"}
            </span>
            {filterView.summary && (
              <span className="ss__personal-banner-summary" title={filterView.summary}>
                {filterView.summary}
              </span>
            )}
          </div>
          <div className="ss__personal-banner-actions">
            {personalSort && (
              <button
                type="button"
                className="ss__personal-banner-btn ss__personal-banner-btn--chip"
                aria-label="清除个人排序"
                title={sortDescription(personalSort) + "。恢复原行序，保留个人筛选条件"}
                onClick={() => filterView.own && filterView.update({ range: filterView.own.range, columns: filterView.own.columns })}
              >
                {sortDescription(personalSort, true)} ×
              </button>
            )}
            {savedFilterViews}
            <button type="button" className="ss__personal-banner-btn" onClick={togglePersonal}>
              退出个人筛选
            </button>
          </div>
        </div>
      )}
      {formulaAutocomplete && <SpreadsheetFormulaSuggestions entries={formulaAutocomplete.entries}
        field={formulaDraft ? formulaInputRef : gridEditor} active={acIndex} choose={applyAutocompleteEntry} />}
      {importPicker && <ImportRangeDialog id={id} close={args=>{
        setImportPicker(false);
        const openedFromMenu = importFromMenu;
        setImportFromMenu(false);
        const draft=formulaDraftRef.current;
        if(args && draft){
          const next={...draft,value:draft.value+args};
          formulaDraftRef.current=next;
          setFormulaDraft(next);
          inputDraft.update("formula",next.sheetId,next.cell,next.value);
        } else if (!args && openedFromMenu && draft?.value === "=IMPORTRANGE(") {
          formulaDraftRef.current = null;
          setFormulaDraft(null);
        }
      }} />}

      {validationTarget && validationTarget.sheetId===activeSheetId && validationTarget.revision===revision && canValidate &&
        <ValidationDialog
          system={dateSystem}
          rule={validationTarget.rule}
          areas={validationTarget.areas}
          initialKind={validationTarget.initialKind}
          sheets={session.fullModel?.sheets}
          activeSheetId={activeSheetId ?? undefined}
          snapshot={session.offlineState.snapshot ?? undefined}
          namedRanges={session.fullModel?.metadata.namedRanges}
          busy={saving}
          save={(input, areasOverride)=>applyDataValidation(input,validationTarget,areasOverride)}
          onDelete={validationTarget.rule ? async (ruleId) => {
            const ok = await submit([deleteDataValidationCommand(activeSheetId, ruleId)]);
            if (ok) setValidationTarget(undefined);
            return ok;
          } : undefined}
          close={()=>setValidationTarget(undefined)}
        />}
      {validationRulesOpen && sheet && activeSheetId && (
        <ValidationRulesDialog
          rules={sheet.metadata.dataValidations}
          system={dateSystem}
          busy={saving}
          canEdit={mayWriteRange}
          onSelectRange={(targetRange) => {
            const anchor = { row: targetRange.startRow, column: targetRange.startColumn };
            setActiveCell(anchor);
            setSelection({ kind: "cells", anchor, focus: { row: targetRange.endRow, column: targetRange.endColumn } });
            setSearchDestination(anchor);
          }}
          onEditRule={(ruleId) => {
            setValidationRulesOpen(false);
            openValidationDialog(ruleId);
          }}
          onDeleteRule={removeDataValidation}
          onCreateRule={() => {
            setValidationRulesOpen(false);
            openValidationDialog(undefined, undefined, true);
          }}
          onClearAllRules={() => {
            const editable = sheet.metadata.dataValidations.filter((r) => mayWriteRange(r.range));
            if (editable.length) void submit(editable.map((r) => deleteDataValidationCommand(activeSheetId, r.id)));
          }}
          onClose={() => setValidationRulesOpen(false)}
        />
      )}
      {savedFilterViewsOpen && activeSheetId && !hasPrivacy && !partialView && (
        <SavedFilterViewsDialog
          id={id}
          sheetId={activeSheetId}
          revision={revision}
          spec={filterView.spec}
          apply={filterView.update}
          close={() => setSavedFilterViewsOpen(false)}
        />
      )}
      {personalSortOpen && filterView.own && !hasPrivacy && !partialView && (
        <SpreadsheetSortDialog
          cells={fullActiveSheetCells}
          colorSource={sheet ? {sheetId:sheet.id,formats:sheet.metadata.conditionalFormats,project:projectWindow} : undefined}
          personal={filterView.own.sort ?? { column: personalSortColumn(filterView.own, focusedCell.column), direction: "ascending" }}
          scope={personalSortScope({ cells: fullActiveSheetCells }, filterView.own, personalSortColumn(filterView.own, focusedCell.column))}
          busy={false}
          issue={() => filterView.sortIssue || ""}
          filtered={() => false}
          submit={async (_, keys, criteria) => {
            const next = buildPersonalSort(keys, criteria);
            setSelection({ kind: "cells", anchor: focusedCell, focus: focusedCell });
            filterView.sortBy(next.column, next);
            return true;
          }}
          close={() => setPersonalSortOpen(false)}
        />
      )}
      {subtotalTarget && sheet && session.fullModel && (
        <SubtotalDialog
          sheet={session.fullModel.sheets.find((s) => s.id === subtotalTarget.sheetId) ?? sheet}
          range={subtotalTarget.range}
          busy={saving}
          project={projectWindow}
          revision={revision}
          onApply={async (commands, summary) => {
            const ok = await submit(commands, "local", { expectedSnapshot: session.offlineState.snapshot?.artifact });
            if (ok) setMenuNotice(summary);
            return ok;
          }}
          onClose={() => setSubtotalTarget(null)}
        />
      )}
      {importDataOpen && sheet && session.fullModel && (
        <ImportDataDialog
          sheet={session.fullModel.sheets.find((s) => s.id === sheet.id) ?? sheet}
          sheets={session.fullModel.sheets}
          activeCell={focusedCell}
          busy={saving}
          onImport={async (result) => {
            const ok = await submit(result.commands, "local", { expectedSnapshot: session.offlineState.snapshot?.artifact });
            if (ok) {
              if (result.switchToSheetId) {
                const anchor = { row: 0, column: 0 };
                setActiveSheetId(result.switchToSheetId);
                setSelection({ kind: "cells", anchor, focus: anchor });
                setActiveCell(anchor);
                setSearchDestination(anchor);
              }
              setMenuNotice(`已导入 ${result.rowCount} 行 × ${result.columnCount} 列数据`);
            }
            return ok;
          }}
          onClose={() => setImportDataOpen(false)}
        />
      )}
      {find.tab && session.fullModel && activeSheetId && (
        <SpreadsheetFindPanel
          locator={{bounds,boundsFor:session.boundsFor,snapshot:session.offlineState.snapshot ?? undefined,
            focus:focusedCell,apply:applyLocation}}
          sample={permission!=="hidden" && !filterView.rows.has(focusedCell.row) && !obscured.has(focusedCell.column) ? focusedCell : undefined}
          canFormat={availableCapabilities.has("spreadsheet.formatRange")}
          tab={find.tab} open={find.open} highlight={find.highlight} onClose={find.onClose}
          model={session.fullModel} revision={revision} active={activeSheetId} areas={areas}
          policy={policy} protection={protection} project={projectWindow} personal={filterView.personal}
          saving={saving || !!editing || !!formulaDraft || inputDraft.conflicted} zero={showZeroValues}
          onSelect={cell => {
            if (editing || formulaDraft) return;
            dismissSmart(cell.sheetId);
            locateReview(cell);
          }}
          onReplace={availableCapabilities.has("spreadsheet.setCell") ? commands =>
            submit(commands,"local",{expectedSnapshot:session.offlineState.snapshot?.artifact}) : undefined}
        />
      )}

      {rowMenu && (
        <SpreadsheetRowMenu
          {...rowMenu}
          axesLocked={axesLocked} publicHeader={rowPrivacy?.publicHeader}
          canGroupRows={canGroupAxis}
          canUngroupRows={Boolean(canUngroupAxis && sheet && hasMatchingOutlineGroup(sheet.metadata.rowGroups, rowMenu.startRow, rowMenu.endRow))}
          busy={saving}
          canPaste={canPaste}
          canMerge={canMerge}
          onAction={rowMenuAction}
          onClose={closeRowMenu}
        />
      )}

      {colMenu && (
        <SpreadsheetColumnMenu
          {...colMenu}
          spans={menuSpans} canLayout={canLayout} canUnhide={!!nearbyHidden.length}
          canValidate={canValidate && selectionWritable}
          canManage={canManagePrivacy && !resultSheet} protectedWorkbook={axesLocked} canSort={canSort}
          canGroupColumns={canGroupAxis && menuSpans.length === 1}
          canUngroupColumns={Boolean(canUngroupAxis && sheet && menuSpans.length === 1 && hasMatchingOutlineGroup(sheet.metadata.columnGroups, menuSpans[0].start, menuSpans[0].end))}
          busy={saving}
          canPaste={canPaste}
          onAction={colMenuAction}
          onClose={closeColMenu}
        />
      )}

      {formatTarget && formatCurrent && <SpreadsheetCellFormatDialog {...formatTarget} dateSystem={dateSystem}
        busy={saving} close={closeFormatDialog} apply={async (style, fields, border) => {
          const expectedSnapshot = session.offlineState.snapshot?.artifact;
          if (!expectedSnapshot || expectedSnapshot.revision !== revision || !formatTarget.areas.every(mayWriteRange)) return false;
          const commands = formatTarget.areas.flatMap(area => [
            ...(fields.length ? [formatRangeCommand(formatTarget.sheetId, area, style, fields)] : []),
            ...(border ? [borderPresetCommand(formatTarget.sheetId, area, border)] : []),
          ]);
          return submit(commands, "local", {expectedSnapshot});
        }} />}
      {rowDialog && (
        <div className="ss__row-dialog" onPointerDown={(event) => { if (event.target === event.currentTarget) setRowDialog(null); }}>
          <form
            role="dialog"
            aria-modal="true"
            aria-label={rowDialog.type === "height" ? "设置行高" : "设置列宽"}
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
              setRowDialog(null);
              document.querySelector<HTMLElement>(".ss-grid__viewport")?.focus();
            }}
          >
            <h2>{rowDialog.type === "height" ? "设置行高" : "设置列宽"}</h2>
            {rowDialog.type === "height" ? (
              <label>
                行高（磅）
                <input autoFocus required type="number" min="0.75" max="409.5" step="0.25" value={rowInput} onChange={(event) => setRowInput(event.target.value)} />
              </label>
            ) : (
              <label>
                列宽（像素）
                <input autoFocus required type="number" min="1" max="1785" step="1" value={rowInput} onChange={(event) => setRowInput(event.target.value)} />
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
          <div className="ss__ctxmenu-frame" style={{ left: `clamp(6px, ${contextMenu.x}px, 100vw - 196px)` }}>
          <div aria-hidden="true" style={{ height: Math.max(0, contextMenu.y - 6) }} />
          <div
            className="ss__ctxmenu"
            role="menu"
            aria-label="单元格菜单"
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
            <button role="menuitem" disabled={permission !== "edit" || !canPaste} onClick={() => { void pasteClipboard("values"); setContextMenu(null); }}>仅粘贴数值</button>
            <button role="menuitem" disabled={permission !== "edit" || !canPaste} onClick={() => { void pasteClipboard("formats"); setContextMenu(null); }}>仅粘贴格式</button>
            <button role="menuitem" disabled={permission !== "edit" || !range} onClick={() => { handleTransposePaste(); setContextMenu(null); }}>转置粘贴</button>
            <button role="menuitem" disabled={permission !== "edit" || !canPaste} onClick={() => { openPasteSpecial(); setContextMenu(null); }}>选择性粘贴…</button>
            <button role="menuitem" disabled={!sheet || !revision || saving || !historyReady}
              title={partialView ? "部分数据不可见，无法查看编辑记录" : undefined}
              onClick={() => {
                if (!sheet || !revision) return;
                const cell = mergedAnchor(contextMenu.cell, sheet.metadata.mergedRanges ?? []);
                setCellHistory({ ...cell, sheetId: sheet.id, book: id, revision, version: protection?.version });
                setContextMenu(null);
              }}>查看编辑记录</button>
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
            <button role="menuitem" disabled={disableInsertRowAbove} onClick={() => { insertRow(focusedCell.row); setContextMenu(null); }}>在上方插入行</button>
            <button role="menuitem" disabled={disableInsertRowBelow} onClick={() => { insertRow(focusedCell.row + 1); setContextMenu(null); }}>在下方插入行</button>
            <button role="menuitem" disabled={disableDeleteRow} onClick={() => { deleteRow(rowForDelete); setContextMenu(null); }}>删除行</button>
            <span className="ss__separator" />
            <button role="menuitem" disabled={disableInsertColumnLeft} onClick={() => { insertColumn(focusedCell.column); setContextMenu(null); }}>在左侧插入列</button>
            <button role="menuitem" disabled={disableInsertColumnRight} onClick={() => { insertColumn(focusedCell.column + 1); setContextMenu(null); }}>在右侧插入列</button>
            <button role="menuitem" disabled={disableDeleteColumn} onClick={() => { deleteColumn(columnForDelete); setContextMenu(null); }}>删除列</button>
            <span className="ss__separator" />
            <button role="menuitem" disabled={!canFormatCells || !selectionWritable || saving} onClick={openFormatDialog}>设置单元格格式…</button>
            <button role="menuitem" disabled={!canValidate || !selectionWritable || saving} onClick={()=>{
              const rule=areas.length===1 && range && sheet?.metadata.dataValidations.find(r=>sameArea(r.range,range)) ||
                (areas.length===1 && range && range.startRow===range.endRow && range.startColumn===range.endColumn &&
                  rulesAt(sheet?.metadata.dataValidations ?? [],contextMenu.cell.row,contextMenu.cell.column)[0]);
              openValidationDialog(rule ? rule.id : undefined);
            }}>数据验证</button>
            <button role="menuitem" disabled={permission !== "edit" || !range} onClick={() => { handleToggleCheckboxCells(); setContextMenu(null); }}>插入/切换复选框</button>
            <button role="menuitem" disabled={permission !== "edit" || !range} onClick={() => { handleMergeIdentical(); setContextMenu(null); }}>合并相同单元格</button>
            <button role="menuitem" disabled={!canCreateSmart || resultSheet || !range}
              onClick={() => void createSmart(sheet?.id, range ?? undefined)}>用所选数据新建智能表</button>
            <button role="menuitem" disabled={!canWriteChart} onClick={() => { void openOrCreateChart("column"); setContextMenu(null); }}>创建图表</button>
            <span className="ss__separator" />
            <button role="menuitem" disabled={saving || !canSort || permission !== "edit" || !range} onClick={() => { sortSelection("ascending"); setContextMenu(null); }}>升序排序</button>
            <button role="menuitem" disabled={saving || !canSort || permission !== "edit" || !range} onClick={() => { sortSelection("descending"); setContextMenu(null); }}>降序排序</button>
          </div>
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
          {referenceSheet ? (
            <SpreadsheetGrid dateSystem={dateSystem} key={referenceSheet.id} id={id} sheetId={referenceSheet.id}
              peers={peers} sheet={referenceSheet} renderBounds={referenceBounds} revision={revision} filterView={{...referenceView,personal:false,canShare:false}}
              selection={null} editing={null} canEdit={false} pointing={pointing}
              projectWindow={projectWindow} columnWidths={sheetColWidths[referenceSheet.id]}
              accessAt={(row, column) => cellAccess(policy, referenceSheet.id, row, column)}
              showGridlines={showGridlines} showZeroValues={showZeroValues} zoom={zoom}
              showFloatingImages={false} canDownloadMedia={false}
              onSelect={() => {}} onSelectRow={() => {}} onSelectColumn={() => {}} onSelectAll={() => {}}
              onActivate={() => {}} onEditCommit={() => {}} onEditCancel={() => {}} />
          ) : sheet && (
            <SpreadsheetGrid
              onRevealFloating={() => setShowFloatingImages(true)}
              showFloatingImages={showFloatingImages}
              submitMedia={canManageMedia ? commands => submit(commands, "local", {
                expectedSnapshot: session.offlineState.snapshot?.artifact,
              }) : undefined}
              peers={peers} revealCell={searchDestination} search={find.matches}
              traceArrows={traceReady ? trace.arrows:undefined} onTraceArrow={a=>trace.follow(a,sheet.id,locateTrace)}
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
              sheet={sheet} dateSystem={dateSystem}
              resolveOptions={(row,column)=>{
                const snapshot=session.offlineState.snapshot;
                if (!snapshot || snapshot.artifact.revision!==revision) return Promise.reject(Error("工作表已更新"));
                return spreadsheetValidationOptions(snapshot,sheet.id,row,column);
              }}
              renderBounds={bounds}
              appending={saving || !!editing || !!formulaDraft}
              appendRows={availableCapabilities.has("spreadsheet.setRowDimensions") && !axesLocked
                ? count => void submit([setRowDimensionsCommand(sheet.id, bounds.rows + count)], "local",
                  { expectedSnapshot: session.offlineState.snapshot?.artifact }) : undefined}
              appendColumn={availableCapabilities.has("spreadsheet.setColumnDimensions") && !axesLocked
                ? () => void submit([setColumnDimensionsCommand(sheet.id, bounds.columns + 1)], "local",
                  { expectedSnapshot: session.offlineState.snapshot?.artifact }) : undefined}
              filterView={{ ...filterView, personal: !!filterView.own, canShare: canShareFilter }}
              fullSheetCells={fullActiveSheetCells}
              revision={revision}
              selection={selection}
              extraRanges={extraRanges}
              editing={editing}
              accessAt={resultSheet || policy || pivots?.length ? accessAt : undefined}
              canEdit={!saving && !resultSheet} canType={!inputBlocked && !resultSheet}
              gridEditor={gridEditor} activeSuggestion={formulaAutocomplete && !formulaDraft ? acIndex : undefined}
              editingInitial={editingInitial} typedToEdit={typedToEdit}
              onCellContextMenu={(row, column, position) => {
                setRowMenu(null);
                setColMenu(null);
                // Right-clicking a selected range must not collapse it or apply the format painter.
                const cell = { row, column };
                const slot=rowOrder.slot(row);
                const insideBlock=copyBlock && slot>=copyBlock.startRow && slot<=copyBlock.endRow &&
                  column>=copyBlock.startColumn && column<=copyBlock.endColumn;
                if (!insideBlock && !areas.some(area => row >= area.startRow && row <= area.endRow && column >= area.startColumn && column <= area.endColumn)) {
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
              maskVersion={policy?.privateColumns?.some(c => c.sheetId === activeSheetId && c.maskRules?.length) ? policy.version : undefined}
              privateColumns={privateColumns} wholeRowPrivacy={!!rowPrivacy}
              onColumnContextMenu={(column, position) => {
                setContextMenu(null);
                setRowMenu(null);
                setColMenu({ ...position, column });
              }}
              onUnhideRows={(first, last) => updateRows(first, last, { hidden: false })}
              onSelect={selectCell}
              onSelectionEnd={paintStyle ? (target) => {
                if (!saving && activeSheetId && permission === "edit" && checkWrite(target)) {
                  void submit([formatRangeCommand(activeSheetId, target, paintStyle)]);
                }
                setPaintStyle(null);
              } : undefined}
              onSelectRow={selectRow}
              onSelectColumn={selectColumn}
              onSelectAll={selectAll}
              onActivate={activateCell}
              onEditCommit={(text, blur) => { if (!blur || !batchPending.current) void commitEdit(text); }}
              onEditCancel={() => {
                returnToGrid.current = gridEditor.current?.closest(".ss-grid") ?? null;
                inputDraft.clear();
                setEditing(null);
              }}
              onEditChange={updateGridDraft}
              pointing={pointing}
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
              onFillRange={canFill && !entering && !extraRanges.length ? handleFillRange : undefined}
              onQuickFill={handleQuickFill}
              onToggleCheckbox={handleToggleCheckbox}
              onPickValidationOption={formulaDraft || inputDraft.conflicted ? undefined : handlePickValidationOption}
              onApplyColumnFilter={applyColumnFilterPopover}
              onPersonalSort={hasPrivacy || partialView || entering || !filterView.spec ? undefined : (column,sort,predicate)=>{
                if (!filterView.spec || filterView.sortIssue) return;
                setSelection({kind:"cells",anchor:focusedCell,focus:focusedCell});
                filterView.sortBy(column,sort,predicate);
              }}
              onSortColumn={saving || hasPrivacy || !canShareFilter ? undefined : (col, dir) => sortSelection(dir, "filter", col)}
              onResizeRowHeight={(row, heightPt) => updateRows(row, row, { height: heightPt })}
              columnWidths={activeSheetId ? sheetColWidths[activeSheetId] : undefined}
              onUnhideColumns={canLayout ? showColumns : undefined}
              onResizeColumnWidth={canLayout ? handleResizeColumnWidth : undefined}
              onAutoFitColumnWidth={handleAutoFitColumnWidth}
              spotlight={spotlight}
              showGridlines={showGridlines}
              showZeroValues={showZeroValues}
              showFormulas={showFormulas}
              zoom={zoom}
              circleInvalidData={circleInvalidData}
              workbookSheets={session.fullModel?.sheets}
              onToggleOutlineGroup={canToggleOutline ? toggleOutlineGroup : undefined}
              onSetOutlineLevel={canSetOutlineLevel ? (axis, level) => applyOutlineLevel(axis, level) : undefined}
              openFilterRequest={openFilterRequest}
              onOpenFilterRequestHandled={() => setOpenFilterRequest(null)}
            />
          )}
          {!sheet && <p className="ss-status">请选择一个工作表。</p>}
        </div>

        {trace.request && activeSheetId && session.fullModel && <FormulaTracePanel
          key={JSON.stringify([trace.request.root,trace.request.downstream])}
          trace={trace} book={session.fullModel} active={{sheetId:activeSheetId,...focusedCell}}
          disabled={!traceReady} locate={locateTrace}/>}
        <SpreadsheetReviews reviews={reviews} sheets={model.sheets} policy={policy ?? (hasPrivacy ? { version: 0, rules: [], privateColumns: protection?.privateColumns } : undefined)} revision={revision}
          start={addReview} locate={locateReview}
          synced={reviewsSynced} />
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

        {namesOpen && nameTools && <NameManager {...nameTools} close={() => setNamesOpen(false)} />}
        {logAddress && sheet && (
          <CellHistoryDialog id={id} address={logAddress} sheetName={sheet.name}
            revision={logAddress.revision} current={logCell} close={() => setCellHistory(undefined)}
            restore={accessAt(logAddress.row, logAddress.column) !== "edit" ||
              !availableCapabilities.has("spreadsheet.setCell") ? undefined : async value => {
              const { row, column } = logAddress;
              const expectedSnapshot = session.offlineState.snapshot?.artifact;
              if (saving || !expectedSnapshot || expectedSnapshot.revision !== logAddress.revision ||
                  !checkWrite({ startRow: row, endRow: row, startColumn: column, endColumn: column })) return false;
              const ok = await submit([restoreInputCommand(logAddress, logCell, value)], "local",
                { expectedSnapshot, serverValidated: true });
              if (ok) setMenuNotice(`已恢复 ${cellRef(row, column)} 的内容。`);
              return ok;
            }} />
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

      {printSource && <SpreadsheetPrint source={printSource} grid={showGridlines} close={()=>preview(undefined)} />}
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

      {dataTarget?.kind==="sort" && dataCurrent && <SpreadsheetSortDialog
        colorSource={sheet ? {sheetId:sheet.id,formats:sheet.metadata.conditionalFormats,project:projectWindow} : undefined}
        scope={dataTarget.scope} cells={fullActiveSheetCells} busy={saving} filtered={crossesFilteredRows} issue={sortIssue}
        submit={(body,keys,criteria)=>sortIssue(body) ? Promise.resolve(false) :
          submitDataPreview([sortRangeCommand(dataTarget.sheetId,body,keys,criteria)])}
        close={()=>setDataTarget(undefined)} />}

      {dataTarget?.kind==="split" && dataSheet && dataCurrent && <SplitColumnDialog sheet={dataSheet}
        selection={dataTarget.range} revision={dataTarget.revision} project={projectWindow} access={splitAccess}
        busy={saving} save={handleSplitColumn} close={()=>setDataTarget(undefined)} />}

      {dataTarget?.kind==="dedupe" && dataSheet && dataCurrent && <RemoveDuplicatesDialog sheet={dataSheet}
        range={dataTarget.range} revision={dataTarget.revision} project={projectWindow}
        busy={saving} save={handleRemoveDuplicates} close={()=>setDataTarget(undefined)} />}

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

      {specialTarget!==null && <PasteSpecialDialog canLayout={canLayout} canLink={canPasteLinks}
        target={areas.length>1 ? areas.length+" 个区域" : rangeLabel ?? cellRef(focusedCell.row,focusedCell.column)}
        onClose={()=>setSpecialTarget(null)}
        onPaste={(choice,transpose,options)=>{
          setSpecialTarget(null);
          if (specialTarget!==clipboardGeneration.current) {
            setMenuNotice("选区、内容或权限已变化，请重新选择粘贴位置");
            return;
          }
          void pasteClipboard(choice,transpose,options);
        }}/>}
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
          {extraRanges.length > 0 && range && activeSheetId && (
            <div role="group" aria-label="多区域选区" className="ss__multi-select">
              <strong title={areas.map(namedRangeLabel).join("、")}>已选 {areas.length} 个区域</strong>
              <button className="ss__status-btn" type="button" disabled={saving || !selectionWritable}
                title="将首个选区的内容与格式复制到其他选区" onClick={() => {
                  const [source, ...destinations] = areas;
                  if (!checkAreas() || !checkFill([source], destinations)) return;
                  void submit(destinations.map(area => fillRangeCommand(activeSheetId, source, activeSheetId, area)),
                    "local", {expectedSnapshot:session.offlineState.snapshot?.artifact});
                }}>用首个区域填充</button>
              <button className="ss__status-btn" type="button" disabled={saving || !selectionWritable} onClick={clearSelection}>清除内容</button>
              <button className="ss__status-btn" type="button" onClick={() => setExtraRanges([])}>取消多选</button>
            </div>
          )}
          {pointing.formula && (editing || barFocused) && (
            <span>{pointing.textMode ? "方向键移动光标 · F2 切换至引用" : "F2 切换至光标编辑"}</span>
          )}
          <span>单元格 {activeLabel}</span>
          {rangeLabel && <span>选区 {rangeLabel}</span>}
          {model.metadata.calculationMode === "manual" && (
            <button type="button" className="ss__status-btn is-active" onClick={recalculate}
              aria-label="手动计算 · 立即计算 (F9)" title="输入值变化后保留上次结果，按 F9 重新计算。重新打开时按最新数据计算。">
              手动计算 · 立即计算 (F9)
            </button>
          )}
          <span className="ss__statusbar-spacer" />
          {statsNotice && <span>{statsNotice}</span>}
          {selectionStats && selectionStats.count > 0 && (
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
            className={`ss__sheet-tab${sheetItem.id === (referenceSheet?.id ?? effectiveSheetId) ? " is-active" : ""}`}
            onPointerDown={event => {
              pointingTab.current = null;
              if (event.button !== 0 || !event.isPrimary || !activeSheetId || !sheet ||
                  (event.target as HTMLElement).closest("button,input") ||
                  !pointing.prepareSheet(event.currentTarget, formulaInputRef.current)) return;
              event.preventDefault();
              pointingTab.current = sheetItem.id;
              continueInFormulaBar(sheetItem.id);
            }}
            onClick={() => {
              if (pointingTab.current === sheetItem.id) return;
              selectSheetTab(sheetItem.id);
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
                  if (!pointingTab.current && !protectedWorkbook && sheetItem.id !== protection?.collectionSheetId) setRenameSheetId(sheetItem.id);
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

function cellDisplayValue(value: unknown,format?:string|null,system?:DateSystem): string {
  if (typeof value === "number") return temporalEditText(value,format,system) ?? percentEditText(value,format) ?? String(value);
  if (value === null || value === undefined) return "";
  if (typeof value === "string") return value;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return String(value);
}

function sameArea(a:GridRange,b:GridRange) {
  return a.startRow===b.startRow && a.endRow===b.endRow && a.startColumn===b.startColumn && a.endColumn===b.endColumn;
}

function dateCommands(sheetId:string,row:number,column:number,value:number,existing?:CellModel) {
  const commands = [setCellCommand(sheetId,row,column,value,existing?.attrs)];
  if (!temporalFormat(existing?.style?.numberFormat)) {
    commands.push(entryFormat(sheetId,{startRow:row,endRow:row,startColumn:column,endColumn:column},DATE_FORMAT));
  }
  return commands;
}
