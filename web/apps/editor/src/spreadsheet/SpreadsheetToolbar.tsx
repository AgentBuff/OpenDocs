import type { PasteChoice } from "./spreadsheetClipboard.js";
import { VisualGallery } from "./VisualFields.js";
import { FontPicker } from "../typography/FontPicker.js";
import { useId, useState, type ReactNode } from "react";
import type { ComparisonOperator, ConditionalFormatRule } from "@open-office/schema/artifact";
import { ConditionalRuleManager, type ConditionalManagerProps } from "./ConditionalRuleManager.js";
import { QuickConditions } from "./QuickConditions.js";
import { StatisticalFields, validStatistic, type StatisticalPredicate } from "./StatisticalFields.js";
import { conditionalLabel } from "./spreadsheetConditionalRules.js";
import { SpreadsheetTableStyles } from "./SpreadsheetTableStyles.js";
import { Popover, Select } from "@open-office/ui";
import {
  NUMBER_FORMAT_PRESETS,
  type SpreadsheetSemanticCommand,
  autoFunctions, type AutoFunction, type SumDirection,
  type CellShift,
  type TableStyleOptions,
  type TableStylePreset,
  RIBBON_TABS,
  type BorderPreset,
  type RibbonTabId,
  type ToolbarStyleState,
} from "@open-office/spreadsheet-ui";
import {
  functionsByCategory,
  type FormulaCategoryId,
  type FormulaEntry,
} from "./formulaCatalog.js";
import type { ChartType } from "./chartEngine.js";

export type RibbonTab = RibbonTabId | "tableStyle";

export type SpreadsheetExport = "xlsx" | "xlsxNotes" | "xlsxValues" | "csv" | "tsv" | "html";
export const valuesExportLabel = "导出 Excel（仅保留值）";

export interface SpreadsheetToolbarProps {
  simple?: boolean;
  tableStyleContext?: { preset: TableStylePreset; options: TableStyleOptions } | null;
  onContextTableStyle: (preset: TableStylePreset, options: TableStyleOptions) => void;
  onClearTableStyle: () => void;
  onTableStyle: (preset: TableStylePreset, options: TableStyleOptions) => void;
  disabled: boolean;
  styleState: ToolbarStyleState;
  selectionActive: boolean;
  multiAreaOrigin?: string;
  canMergeToggle: boolean;
  mergeActive: boolean;
  filterActive: boolean;
  frozen: boolean;
  canUndo: boolean;
  canRedo: boolean;
  clipboardHasContent: boolean;
  tab: RibbonTab;
  onTabChange: (tab: RibbonTab) => void;
  /** 服务端 `/api/capabilities` 发布的 spreadsheet typeId 集合。缺席即不可调度。 */
  availableCapabilities: ReadonlySet<string>;
  onUndo: () => void;
  onRedo: () => void;
  onCopy: () => void;
  onCut: () => void;
  onPaste: (choice?:PasteChoice) => void;
  onPasteSpecial: () => void;
  canPasteWidths?: boolean;
  canPasteLinks?: boolean;
  onClearContents: () => void;
  onClearFormatting: () => void;
  onFontFamily: (family: string) => void;
  onFontSize: (size: number) => void;
  onBold: () => void;
  onItalic: () => void;
  onStrikethrough: () => void;
  onUnderline: () => void;
  onFontColor: (color: string | null) => void;
  onFillColor: (color: string | null) => void;
  onBorderPreset: (preset: BorderPreset) => void;
  onAlignHorizontal: (value: "left" | "center" | "right") => void;
  onAlignVertical: (value: "top" | "middle" | "bottom") => void;
  onWrap: () => void;
  onMergeToggle: () => void;
  onMergeCenter: () => void;
  onMergeIdentical?: () => void;
  onNumberFormat: (format: string) => void;
  onOpenCellFormat?: () => void;
  onShiftCells?: (direction: CellShift) => void;
  onInsertRowAbove?: () => void;
  onInsertRowBelow?: () => void;
  onDeleteRow?: () => void;
  onInsertColumnLeft?: () => void;
  onInsertColumnRight?: () => void;
  onDeleteColumn?: () => void;
  onFindReplace: () => void;
  onCustomSort?: () => void;
  onSort: (direction: "ascending" | "descending") => void;
  onPersonalSortColumn?: (direction: "ascending" | "descending") => void;
  onOpenPersonalSortDialog?: () => void;
  personalFilter?: boolean;
  canShareFilter?: boolean;
  onPersonalFilter?: () => void;
  onOpenSavedFilterViews?: () => void;
  onFilterToggle: () => void;
  onOpenConditionFilter?: () => void;
  hasAnyColumnFilter?: boolean;
  onClearAllFilters?: () => void;
  onFreezeToggle: () => void;
  onFreezePreset?: (mode: "topRow" | "firstCol" | "atSelection" | "unfreeze") => void;
  onAutoSum: (fn?:AutoFunction, direction?:SumDirection) => void;
  /** 条件格式：CellIs / Formula / ColorScale 规则 upsert。 */
  onUpsertConditionalFormat: (rule: {
    id: string;
    threshold: number;
    operator?: ComparisonOperator;
    background?: string;
    color?: string;
  }) => void;
  onUpsertConditionalRule?: (rule: Omit<ConditionalFormatRule, "range">) => void;
  onHighlightDuplicates?: (source: "conditional" | "data") => void;
  hasDuplicateHighlight?: boolean;
  onClearDuplicateHighlight?: () => void;
  onRejectDuplicates?: () => void;
  hasRejectDuplicates?: boolean;
  onClearRejectDuplicates?: () => void;
  onHighlightBlanks?: () => void;
  /** 删除一条条件格式规则。 */
  onDeleteConditionalFormat: (ruleId: string) => void;
  onClearConditionalFormats: () => void;
  /** 当前 sheet 的条件格式规则投影。 */
  conditionalManager: Omit<ConditionalManagerProps, "disabled" | "canDelete" | "remove">;
  onClearSelectedRules: () => void;
  filterRule: { column: number; label: string } | null;
  onClearFilterRule: () => void;
  onEditDataValidation?: (ruleId?: string) => void;
  onOpenDropdownValidation?: () => void;
  onOpenValidationRules?: () => void;
  circleInvalidData?: boolean;
  onToggleCircleInvalidData?: () => void;
  hasSelectionValidation?: boolean;
  onClearSelectionValidation?: () => void;
  onGroupRows?: () => void;
  onGroupColumns?: () => void;
  canUngroupRows?: boolean;
  canUngroupColumns?: boolean;
  onUngroupRows?: () => void;
  onUngroupColumns?: () => void;
  hasOutlineGroups?: boolean;
  onExpandAllGroups?: () => void;
  onCollapseAllGroups?: () => void;
  onOpenSubtotal?: () => void;
  onOpenImportData?: () => void;
  onOpenImportRange?: () => void;
  /** 格式刷：复制聚焦样式，下一次选区应用。 */
  onPaintFormatToggle: () => void;
  paintFormatArmed: boolean;
  /** 腾讯文档免费功能扩展回调 */
  onInsertFunction?: (entry: FormulaEntry) => void;
  onOpenFunctionDialog?: () => void;
  onRecalculate?: () => void;
  calculationMode?: "automatic" | "manual";
  onOpenNames?: () => void;
  onSetCalculationMode?: (mode: "automatic" | "manual") => void;
  onOpenChart?: (type?: ChartType) => void;
  onOpenPivot?: () => void;
  onOpenSplitColumn?: () => void;
  onOpenRemoveDuplicates?: () => void;
  onToggleCheckboxCells?: () => void;
  onTransposePaste?: () => void;
  onDirectionalFill?: (direction: import("./spreadsheetFill.js").FillDirection) => void;
  onCleanRange?: (mode: "trim" | "upper" | "lower" | "fillZero") => void;
  onOpenTemplates?: () => void;
  onExport?: (format: SpreadsheetExport) => void;
  onPrint?: () => void;
  onShare?: () => void;
  onMedia?: (kind: import("./SpreadsheetMedia.js").MediaKind) => void;
  onLink?: (picker: boolean) => void;
  onAddReview?: () => void;
  onListReviews?: () => void;
  onCollection?: () => void;
  onPrivacy?: () => void;
  onProtect?: () => void;
  readOnlyCell?: boolean;
  onOpenHistory?: () => void;
  onOpenInfo?: () => void;
  onOpenShortcuts?: () => void;
  onDuplicateWorkbook?: () => void;
  onCopyShareLink?: () => void;
  spotlight?: boolean;
  onToggleSpotlight?: () => void;
  showFloatingImages?: boolean;
  onToggleFloatingImages?: () => void;
  showCharts?: boolean;
  onToggleCharts?: () => void;
  showGridlines?: boolean;
  onToggleGridlines?: () => void;
  showFormulas?: boolean;
  onToggleFormulas?: () => void;
  onTrace?: (downstream:boolean)=>void;
  onRemoveTrace?: ()=>void;
  showZeroValues?: boolean;
  onToggleZeroValues?: () => void;
  themeName?: string;
  themeLabel?: string;
  darkTheme?: boolean;
  onToggleTheme?: () => void;
  zoom?: number;
  onZoomChange?: (zoom: number) => void;
}

type Icon = "traceIn" | "traceOut" | "attachment" | "fill" | "undo" | "redo" | "paste" | "copy" | "cut" | "table" | "cell" | "chart" | "spark" | "shape" | "link" | "pin" | "image" | "comment" | "filter" | "filterView" | "sort" | "columns" | "duplicates" | "dropdown" | "group" | "outline" | "validate" | "check" | "shield" | "history" | "import" | "sum" | "formula" | "search" | "eye" | "freeze" | "moon" | "tool" | "eraser" | "pdf" | "magic" | "print" | "grid" | "more" | "alignLeft" | "alignCenter" | "alignRight" | "alignTop" | "alignMiddle" | "alignBottom" | "wrap" | "merge" | "currency" | "percent" | "thousands";
type Action = {
  label: string;
  icon: Icon;
  menu?: boolean;
  disabled?: boolean;
  onClick?: () => void;
  pressed?: boolean;
  /** 该动作对应的语义命令；缺席表示纯占位/尚未接入引擎。 */
  capability?: SpreadsheetSemanticCommand["typeId"];
};
type MenuEntry = Action | { divider: true; key: string };

/** 过滤掉服务端未发布对应命令的动作，避免渲染必然 400 的按钮。 */
function gateActions(actions: Action[], available: ReadonlySet<string>): Action[] {
  return actions.filter((action) => !action.capability || available.has(action.capability));
}

function Glyph({ name }: { name: Icon }) {
  const p = { fill: "none", stroke: "currentColor", strokeWidth: 1.45, strokeLinecap: "round" as const, strokeLinejoin: "round" as const };
  const paths: Record<Icon, ReactNode> = {
    attachment: <path {...p} d="m13.5 7-6.7 6.7a3.5 3.5 0 0 1-5-5L8 2.5a4.5 4.5 0 0 1 6.4 6.4L8 15.3M5 10.5 11 4.5" transform="translate(1 0)" />,
    fill: <><path {...p} d="m7 2 7 7-6 6-6-6 6-6M3 9h10M14 11s-2 2-2 3a2 2 0 0 0 4 0c0-1-2-3-2-3Z" /></>,
    undo: <path {...p} d="M8 4 4.5 7.5 8 11M5 7.5h5a3.5 3.5 0 1 1 0 7H8" />, redo: <path {...p} d="m10 4 3.5 3.5L10 11m3-3.5H8a3.5 3.5 0 1 0 0 7h2" />,
    paste: <><rect {...p} x="5" y="4" width="8" height="10" rx="1" /><path {...p} d="M7 4V2.5h4V4M7 8h4M7 10.5h4" /></>, copy: <><rect {...p} x="6" y="5" width="7.5" height="8" rx=".8" /><path {...p} d="M4 11V3.8c0-.5.3-.8.8-.8H11" /></>, cut: <><circle {...p} cx="5" cy="12" r="1.6" /><circle {...p} cx="12" cy="12" r="1.6" /><path {...p} d="m6.3 10.9 5.1-7M11.7 10.9 6.6 3.9" /></>,
    table: <><rect {...p} x="2.7" y="3" width="12.6" height="12" rx=".7" /><path {...p} d="M2.7 7h12.6M2.7 11h12.6M7 3v12M11 3v12" /></>, cell: <><rect {...p} x="3" y="3" width="12" height="12" rx=".7" /><path {...p} d="M6 6h6M6 9h6M6 12h3" /></>, chart: <path {...p} d="M3 15V3M3 15h12M6 12V9M9 12V5M12 12V7" />, spark: <><path {...p} d="m2.5 12 3-3.5 2.6 1.7L11 5l4.5 2" /><path {...p} d="M2.5 15h13" /></>, shape: <><circle {...p} cx="6" cy="6" r="2.6" /><rect {...p} x="9" y="9" width="5.5" height="5.5" rx=".5" /></>, link: <><path {...p} d="M7.2 11.2 6 12.4a2.4 2.4 0 0 1-3.4-3.4l2.8-2.8A2.4 2.4 0 0 1 8.8 6" /><path {...p} d="m10.8 6.8 1.2-1.2A2.4 2.4 0 1 1 15.4 9l-2.8 2.8A2.4 2.4 0 0 1 9.2 12" /><path {...p} d="m6.7 11.3 4.6-4.6" /></>, pin: <><circle {...p} cx="9" cy="8" r="4.8" /><path {...p} d="M9 12.8v2M7.3 8h3.4M9 6.3v3.4" /></>, image: <><rect {...p} x="2.5" y="3" width="13" height="12" rx="1" /><circle {...p} cx="6.2" cy="6.8" r="1.1" /><path {...p} d="m3 13 3.5-3.5 2.4 2 2.1-1.8 4 3.3" /></>, comment: <><path {...p} d="M3 3.5h12v8H8l-3.5 3v-3H3z" /><path {...p} d="M6 6.5h6M6 8.5h4" /></>,
    filter: <path {...p} d="M2.5 3.5h13l-5.1 5.7v4l-2.8 1.3V9.2z" />,
    filterView: <><path {...p} d="M2.5 3.5h10.5L9 8.1v3.3l-2.2 1.1V8.1z" /><circle {...p} cx="13.2" cy="12.5" r="2.2" /><path {...p} d="M13.2 12.5h.01" /></>,
    sort: <path {...p} d="M5 3v11M2.8 11.8 5 14l2.2-2.2M11 3h4M11 6h3M11 9h2" />,
    columns: <path {...p} d="M4 3v12M9 3v12M14 3v12M2.5 5.5h3M7.5 8h3M12.5 11h3" />,
    duplicates: <><rect {...p} x="2.8" y="3.2" width="8.4" height="8.4" rx="1.2" /><path {...p} d="M6.8 11.6v2.2a1.2 1.2 0 0 0 1.2 1.2h6a1.2 1.2 0 0 0 1.2-1.2v-6a1.2 1.2 0 0 0-1.2-1.2h-2.8" /><path {...p} d="M5.2 7.4h3.6" /></>,
    dropdown: <><rect {...p} x="2.5" y="4.5" width="13" height="9" rx="2" /><path {...p} d="M5.2 9h4M11.3 8.1 12.8 9.7 14.3 8.1" /></>,
    group: <><rect {...p} x="3" y="3" width="5.5" height="5.5" rx=".8" /><rect {...p} x="9.5" y="9.5" width="5.5" height="5.5" rx=".8" /><path {...p} d="m8.5 6 2 2" /></>,
    outline: <><rect {...p} x="2.5" y="10.2" width="5" height="5" rx=".9" /><path {...p} d="M4 12.7h2M5 10.2V4.5h2M9.5 4.5h6M9.5 8.5h6M9.5 12.7h6" /></>,
    validate: <><rect {...p} x="3" y="3" width="12" height="12" rx=".8" /><path {...p} d="m5.5 9 2 2 5-5" /></>, check: <path {...p} d="m3 9 3.5 3.5L15 4" />, shield: <><path {...p} d="M9 2.5 14 4v4c0 3.3-2 5.7-5 7.5C6 13.7 4 11.3 4 8V4z" /><path {...p} d="M9 6v4M9 12h.01" /></>, history: <path {...p} d="M3 8.5A6 6 0 1 0 5 4M3 3.5V8h4.5" />, import: <path {...p} d="M9 2.5v9M5.5 8 9 11.5 12.5 8M3 14.5h12" />,
    traceIn: <path {...p} d="M2 2h5v4H2zM2 12h5v4H2zM8 4h2l5 5-5 5H8M9 9h6m-2-2 2 2-2 2" />,
    traceOut: <path {...p} d="M11 2h5v4h-5zM11 12h5v4h-5zM2 9h3l4-5M5 9l4 5M6 4h3v3M6 14h3v-3" />,
    sum: <path {...p} d="M13.5 3.5h-8L10 9l-4.5 5.5h8" />, formula: <path {...p} d="M4 3.5h10M5 14.5l5-11M7 8.5h5M4 14.5h10" />, search: <><circle {...p} cx="7.5" cy="7.5" r="4" /><path {...p} d="m10.5 10.5 4 4" /></>, eye: <><path {...p} d="M2.5 9s2.3-4 6.5-4 6.5 4 6.5 4-2.3 4-6.5 4-6.5-4-6.5-4Z" /><circle {...p} cx="9" cy="9" r="1.6" /></>, freeze: <path {...p} d="M9 2.5v13M3.4 5.8l11.2 6.4M14.6 5.8 3.4 12.2M4.7 3.6l8.6 10.8M13.3 3.6 4.7 14.4" />, moon: <path {...p} d="M14 11.6A5.5 5.5 0 0 1 6.4 4 5.5 5.5 0 1 0 14 11.6Z" />, tool: <path {...p} d="m11.8 3.2 3 3-7.9 7.9-3.2.2.2-3.2zM10.4 4.6l3 3" />, eraser: <><path {...p} d="m4 11 6.8-7 3.3 3.2-6.7 7H4.8L3 12.4z" /><path {...p} d="m8.2 6.7 3.3 3.2M7.5 14.2H15" /></>, pdf: <><path {...p} d="M5 2.5h5l3 3V15H5a1 1 0 0 1-1-1V3.5a1 1 0 0 1 1-1Z" /><path {...p} d="M10 2.5v3h3M6 11h6M6 8h3" /></>, magic: <path {...p} d="m4 14 7.7-7.7M10.5 3.8l.5-1.3.5 1.3 1.3.5-1.3.5-.5 1.3-.5-1.3-1.3-.5zM4.2 7.4l.7-1.9.7 1.9 1.9.7-1.9.7-.7 1.9-.7-1.9-1.9-.7z" />, print: <path {...p} d="M5 6V2.8h8V6M5 12H3.5v-5h11v5H13M5 10h8v5H5z" />, grid: <><rect {...p} x="3" y="3" width="12" height="12" rx=".6" /><path {...p} d="M3 7h12M3 11h12M7 3v12M11 3v12" /></>, more: <><circle fill="currentColor" cx="4" cy="9" r="1" /><circle fill="currentColor" cx="9" cy="9" r="1" /><circle fill="currentColor" cx="14" cy="9" r="1" /></>,
    alignLeft: <path {...p} d="M3 4h10M3 7.3h7M3 10.7h11.5M3 14h8" />, alignCenter: <path {...p} d="M4 4h10M5.5 7.3h7M3 10.7h12M5 14h8" />, alignRight: <path {...p} d="M5 4h10M8 7.3h7M3.5 10.7H15M7 14h8" />,
    alignTop: <path {...p} d="M3 3.5h12M6 6h6M7 8.8h4M8 11.6h2M9 15V6" />, alignMiddle: <path {...p} d="M3 9h12M6 4.5h6M7 6.8h4M7 11.2h4M6 13.5h6" />, alignBottom: <path {...p} d="M3 14.5h12M6 12h6M7 9.2h4M8 6.4h2M9 3v9" />,
    wrap: <path {...p} d="M3 4.5h10a2.5 2.5 0 0 1 0 5H7M9.5 7 7 9.5 9.5 12M3 13.5h3" />, merge: <><rect {...p} x="2.8" y="4" width="12.4" height="10" rx=".6" /><path {...p} d="M6.2 4v10M11.8 4v10M4.5 9h9M7.8 7.3 6.2 9l1.6 1.7M10.2 7.3 11.8 9l-1.6 1.7" /></>,
    currency: <><path {...p} d="m5 4 4 5 4-5M9 9v6M5.5 10.5h7M5.5 13h7" /></>, percent: <><circle {...p} cx="5.3" cy="5.3" r="1.6" /><circle {...p} cx="12.7" cy="12.7" r="1.6" /><path {...p} d="M13.5 3.5 4.5 14.5" /></>, thousands: <><path {...p} d="M5.8 12.8c1.4-1 2-2.1 2-3.2 0-.9-.5-1.4-1.3-1.4-.7 0-1.3.5-1.3 1.2 0 .8.5 1.3 1.4 1.3M11.5 5v9" /></>,
  };
  return <svg className="ssr__glyph" viewBox="0 0 18 18" aria-hidden="true">{paths[name]}</svg>;
}

function ActionButton({ label, icon, menu, disabled, onClick, pressed }: Action) {
  return (
    <button
      type="button"
      className={`ssr__action${pressed ? " is-pressed" : ""}`}
      title={label}
      aria-label={label}
      aria-pressed={pressed}
      disabled={disabled}
      onClick={onClick}
    >
      <Glyph name={icon} />
      {menu && <i className="ssr__chevron" />}
      <span>{label}</span>
    </button>
  );
}

function HomeMini({ label, icon, disabled, onClick, active, menu, iconOnly }: Action & { active?: boolean; iconOnly?: boolean }) {
  return (
    <button
      type="button"
      className={`ssr__home-mini${active ? " is-active" : ""}`}
      disabled={disabled}
      onClick={onClick}
      title={label}
      aria-label={label}
      aria-pressed={active}
    >
      <Glyph name={icon} />
      {!iconOnly && <span>{label}</span>}
      {menu && <i className="ssr__mini-chevron" />}
    </button>
  );
}

function HomeTile({ label, icon, disabled, onClick, menu, active }: Action & { active?: boolean }) {
  return (
    <button
      type="button"
      className={`ssr__home-tile${active ? " is-active" : ""}`}
      disabled={disabled}
      onClick={onClick}
      title={label}
      aria-label={label}
      aria-pressed={active}
    >
      <Glyph name={icon} />
      <span>{label}</span>
      {menu && <i className="ssr__chevron" />}
    </button>
  );
}

function HomeText({ label, children, disabled, onClick, active }: { label: string; children: ReactNode; disabled?: boolean; onClick?: () => void; active?: boolean }) {
  return (
    <button
      type="button"
      className={`ssr__home-text${active ? " is-active" : ""}`}
      title={label}
      aria-label={label}
      disabled={disabled}
      onClick={onClick}
      aria-pressed={active}
    >
      {children}
    </button>
  );
}

export const cellShiftGroups = [
  { title: "插入单元格", options: [
    { direction: "right", label: "现有单元格右移" },
    { direction: "down", label: "现有单元格下移" },
  ] },
  { title: "删除单元格", options: [
    { direction: "left", label: "右侧单元格左移" },
    { direction: "up", label: "下方单元格上移" },
  ] },
] as const;

function rowColumnActions(props: SpreadsheetToolbarProps): Action[] {
  const shifts: Action[] = cellShiftGroups.flatMap(group => group.options.map(({ direction, label }): Action => ({
    label: group.title + "，" + label, icon: "cell", capability: "spreadsheet.shiftCells",
    disabled: !props.onShiftCells, onClick: () => props.onShiftCells?.(direction),
  })));
  return [
    ...shifts,
    { label: "在上方插入行", icon: "table", capability: "spreadsheet.insertRows", disabled: !props.onInsertRowAbove, onClick: props.onInsertRowAbove },
    { label: "在下方插入行", icon: "table", capability: "spreadsheet.insertRows", disabled: !props.onInsertRowBelow, onClick: props.onInsertRowBelow },
    { label: "在左侧插入列", icon: "columns", capability: "spreadsheet.insertColumns", disabled: !props.onInsertColumnLeft, onClick: props.onInsertColumnLeft },
    { label: "在右侧插入列", icon: "columns", capability: "spreadsheet.insertColumns", disabled: !props.onInsertColumnRight, onClick: props.onInsertColumnRight },
    { label: "删除所选行", icon: "table", capability: "spreadsheet.deleteRows", disabled: !props.onDeleteRow, onClick: props.onDeleteRow },
    { label: "删除所选列", icon: "columns", capability: "spreadsheet.deleteColumns", disabled: !props.onDeleteColumn, onClick: props.onDeleteColumn },
  ];
}

function renderMenuEntries(entries: MenuEntry[], disabled: boolean | undefined, close: () => void) {
  return entries.map((entry) => {
    if ("divider" in entry) {
      return <hr key={entry.key} className="ssr__menu-divider" />;
    }
    return (
      <button
        key={entry.label}
        type="button"
        role="menuitem"
        className={`ssr__option${entry.pressed ? " is-active" : ""}`}
        aria-pressed={entry.pressed}
        disabled={disabled || entry.disabled}
        onClick={() => {
          entry.onClick?.();
          close();
        }}
      >
        {entry.label}
      </button>
    );
  });
}

function ActionMenu({
  label,
  icon,
  disabled,
  actions,
  tile = false,
  active = false,
}: Action & { actions: MenuEntry[]; tile?: boolean; active?: boolean }) {
  const [open, setOpen] = useState(false);
  return (
    <Popover
      open={open}
      onOpenChange={setOpen}
      placement="bottom-start"
      role="menu"
      content={
        <div aria-label={label} className="ssr__optionlist">
          {renderMenuEntries(actions, disabled, () => setOpen(false))}
        </div>
      }
    >
      <button
        type="button"
        className={`${tile ? "ssr__home-tile" : "ssr__home-mini"}${active ? " is-active" : ""}`}
        title={label}
        aria-label={label}
        disabled={disabled}
      >
        <span className="ssr__tile-icon">
          <Glyph name={icon} />
          {tile && <i className="ssr__chevron" />}
        </span>
        <span>{label}</span>
        {!tile && <i className="ssr__chevron" />}
      </button>
    </Popover>
  );
}

function SplitTile({
  label,
  menuLabel,
  icon,
  primaryTitle,
  active = false,
  primaryDisabled,
  menuDisabled,
  onPrimaryClick,
  actions,
}: {
  label: string;
  menuLabel: string;
  icon: Icon;
  primaryTitle?: string;
  active?: boolean;
  primaryDisabled?: boolean;
  menuDisabled?: boolean;
  onPrimaryClick?: () => void;
  actions: MenuEntry[];
}) {
  const [open, setOpen] = useState(false);
  return (
    <div className={`ssr__split-tile${active ? " is-active" : ""}`}>
      <button
        type="button"
        className={`ssr__split-main${active ? " is-active" : ""}`}
        title={primaryTitle ?? label}
        aria-label={label}
        aria-pressed={active}
        disabled={primaryDisabled}
        onClick={onPrimaryClick}
      >
        <Glyph name={icon} />
        <span>{label}</span>
      </button>
      <Popover
        open={open}
        onOpenChange={setOpen}
        placement="bottom-start"
        role="menu"
        content={
          <div aria-label={menuLabel} className="ssr__optionlist">
            {renderMenuEntries(actions, menuDisabled, () => setOpen(false))}
          </div>
        }
      >
        <button
          type="button"
          className={`ssr__split-caret${active ? " is-active" : ""}`}
          title={menuLabel}
          aria-label={menuLabel}
          disabled={menuDisabled}
        >
          <i className="ssr__chevron" />
        </button>
      </Popover>
    </div>
  );
}

const FONT_SIZES = [10, 11, 12, 14, 16, 18, 20, 24, 28, 36] as const;
const PALETTE = ["#1d2129", "#f53f3f", "#ff7d00", "#fadc19", "#00b42a", "#0fc6c2", "#165dff", "#722ed1", "#86909c", "#ffffff"] as const;

function StyleSelect({
  label,
  current,
  value = current,
  options,
  wide,
  onPick,
  disabled,
}: {
  label: string;
  current: string;
  value?: string;
  options: ReadonlyArray<{ value: string; label: string }>;
  wide?: boolean;
  onPick: (value: string) => void;
  disabled: boolean;
}) {
  const [open, setOpen] = useState(false);
  return (
    <Popover
      open={open}
      onOpenChange={setOpen}
      placement="bottom-start"
      role="listbox"
      content={
        <div className="ssr__optionlist" role="listbox" aria-label={label}>
          {options.map((option) => (
            <button
              key={option.value}
              type="button"
              role="option"
              aria-selected={option.value === value}
              className={`ssr__option${option.value === value ? " is-active" : ""}`}
              onClick={() => {
                onPick(option.value);
                setOpen(false);
              }}
            >
              {option.label}
            </button>
          ))}
        </div>
      }
    >
      <button type="button" className={`ssr__select${wide ? " is-wide" : ""}`} title={label} aria-label={label} disabled={disabled}>
        {current}
        <i className="ssr__chevron" />
      </button>
    </Popover>
  );
}

function ColorSwatch({
  label,
  glyph,
  current,
  onPick,
  disabled,
}: {
  label: string;
  glyph: ReactNode;
  current: string | null;
  onPick: (color: string | null) => void;
  disabled: boolean;
}) {
  const [open, setOpen] = useState(false);
  const [draft, setDraft] = useState("");
  const [recent, setRecent] = useState<string[]>([]);
  const fallback = label === "字体颜色" ? "#1d2129" : "#fadc19";
  const valid = /^#[0-9a-f]{6}$/i.test(draft);
  const pick = (color: string | null) => {
    if (disabled) return;
    if (color) setRecent((items) => [color, ...items.filter((item) => item !== color)].slice(0, 5));
    onPick(color);
    setOpen(false);
  };
  const swatch = (color: string, history = false) => (
    <button
      key={color}
      type="button"
      role="option"
      aria-selected={current?.toLowerCase() === color}
      aria-label={history ? "最近使用 " + color : color}
      className="ssr__colorcell"
      style={{ background: color }}
      onClick={() => pick(color)}
    />
  );
  return (
    <Popover
      open={open}
      onOpenChange={(next) => {
        if (next) setDraft(current ?? fallback);
        setOpen(next);
      }}
      placement="bottom-start"
      content={
        <div className="ssr__color-panel">
          <div role="listbox" aria-label={label}>
            <button type="button" className={`ssr__option${!current ? " is-active" : ""}`} role="option" aria-selected={!current} onClick={() => pick(null)}>
              {label === "字体颜色" ? "自动字体颜色" : "无填充"}
            </button>
            <div className="ssr__colorgrid">{PALETTE.map((color) => swatch(color))}</div>
          </div>
          {recent.length > 0 && <div role="listbox" aria-label="最近使用">
            <span>最近使用</span>
            <div className="ssr__colorgrid">{recent.map((color) => swatch(color, true))}</div>
          </div>}
          <form onSubmit={(event) => {
            event.preventDefault();
            if (valid) pick(draft.toLowerCase());
          }}>
            <input type="color" aria-label="选择颜色" value={valid ? draft : fallback} onChange={(event) => setDraft(event.target.value)} />
            <input type="text" aria-label="自定义颜色" placeholder="#RRGGBB" aria-invalid={!valid}
              value={draft} onChange={(event) => setDraft(event.target.value.trim())} />
            <button type="submit" disabled={!valid}>应用颜色</button>
          </form>
        </div>
      }
    >
      <button type="button" className="ssr__home-mini ssr__color-button" title={label} aria-label={label} disabled={disabled}>
        <span className="ssr__color-icon">
          {glyph}
          <span className="ssr__color-indicator" style={{ background: current ?? (label === "字体颜色" ? fallback : "transparent") }} />
        </span>
        <i className="ssr__chevron" />
      </button>
    </Popover>
  );
}

const CF_PRESET_STYLES = [
  { id: "red", label: "浅红填充深红字", bg: "#fff1f0", fg: "#f53f3f" },
  { id: "green", label: "浅绿填充深绿字", bg: "#e8ffea", fg: "#009a29" },
  { id: "yellow", label: "浅黄填充深黄字", bg: "#fff7e8", fg: "#d25f00" },
  { id: "blue", label: "浅蓝填充深蓝字", bg: "#e8f3ff", fg: "#165dff" },
] as const;

function ConditionalFormatPanel({ props, inactive }: { props: SpreadsheetToolbarProps; inactive: boolean }) {
  const thresholdId = useId();
  const [statistic, setStatistic] = useState<StatisticalPredicate>({ type: "top10", value: { bottom: false, rank: 10, percent: false } });
  const [operator, setOperator] = useState<ComparisonOperator>("greaterThan");
  const [view, setView] = useState<"menu" | "new" | "formula" | "dataBar" | "iconSet" | "colorScale" | "statistic" | "quick" | "manage">("menu");
  const operators: Array<[ComparisonOperator, string]> = [
    ["greaterThan", "大于"],
    ["lessThan", "小于"],
    ["equal", "等于"],
    ["notEqual", "不等于"],
    ["greaterThanOrEqual", "大于或等于"],
    ["lessThanOrEqual", "小于或等于"],
  ];
  const [threshold, setThreshold] = useState("0");
  const [stylePreset, setStylePreset] = useState<(typeof CF_PRESET_STYLES)[number]["id"]>("red");
  const [customFormula, setCustomFormula] = useState("=A1>100");
  const parsed = Number(threshold);
  const valid = threshold !== "" && Number.isFinite(parsed);
  const canUpsert = props.availableCapabilities.has("spreadsheet.upsertConditionalFormat");
  const canDelete = !props.disabled && props.availableCapabilities.has("spreadsheet.deleteConditionalFormat");
  const chosenStyle = CF_PRESET_STYLES.find((s) => s.id === stylePreset) ?? CF_PRESET_STYLES[0];

  const applyStyled = (predicate: ConditionalFormatRule["predicate"]) => props.onUpsertConditionalRule?.({
    id: "cf-" + crypto.randomUUID(), predicate,
    style: {
      numberFormat: null, alignment: null, borders: null,
      font: { family: null, size: null, bold: true, italic: false, strikethrough: false, underline: false, color: chosenStyle.fg },
      fill: { foreground: null, background: chosenStyle.bg },
    },
  });
  const presets = (
    <div className="ssr__cf-presets">
      {CF_PRESET_STYLES.map((preset) => (
        <button
          key={preset.id}
          type="button"
          className={`ssr__cf-swatch${stylePreset === preset.id ? " is-active" : ""}`}
          style={{ background: preset.bg, color: preset.fg }}
          onClick={() => setStylePreset(preset.id)}
        >
          {preset.label.slice(0, 2)}
        </button>
      ))}
    </div>
  );

  return (
    <div className="ssr__cformat">
      {view === "menu" && (
        <div className="ssr__condition-menu">
          <button type="button" aria-label="突出显示单元格" onClick={() => setView("new")}>
            突出显示单元格 <span>›</span>
          </button>
          <button
            type="button"
            disabled={inactive || !canUpsert}
            onClick={() => props.onHighlightDuplicates?.("conditional")}
          >
            高亮重复值
          </button>
          <button
            type="button"
            disabled={inactive || !canUpsert}
            onClick={() => props.onHighlightBlanks?.()}
          >
            高亮空值
          </button>
          <button type="button" onClick={() => setView("quick")}>区间、文本与错误值 <span>›</span></button>
          <button type="button" onClick={() => {
            setStatistic({ type: "top10", value: { bottom: false, rank: 10, percent: false } });
            setView("statistic");
          }}>前后排名 <span>›</span></button>
          <button type="button" onClick={() => {
            setStatistic({ type: "aboveAverage", value: { above: true, equal: false, deviations: 0 } });
            setView("statistic");
          }}>平均值 <span>›</span></button>
          <button type="button" onClick={() => setView("formula")}>
            自定义公式 <span>›</span>
          </button>
          <button type="button" onClick={() => setView("dataBar")}>数据条 <span>›</span></button>
          <button type="button" onClick={() => setView("iconSet")}>图标集 <span>›</span></button>
          <button type="button" onClick={() => setView("colorScale")}>
            色阶 <span>›</span>
          </button>
          <hr />
          <button type="button" onClick={() => setView("new")}>新建条件格式</button>
          <button type="button" onClick={() => setView("manage")}>管理条件格式</button>
          <button type="button" disabled={inactive || !canDelete || !canUpsert || !props.conditionalManager.rules.length}
            onClick={props.onClearSelectedRules}>
            清除所选区域规则
          </button>
          <button
            type="button"
            disabled={inactive || !props.conditionalManager.rules.length || !props.availableCapabilities.has("spreadsheet.deleteConditionalFormat")}
            onClick={props.onClearConditionalFormats}
          >
            清除本工作表规则
          </button>
        </div>
      )}

      {view !== "menu" && (
        <div className={"ssr__condition-editor" + (["manage","colorScale","dataBar","iconSet"].includes(view) ? " is-managing" : "")}>
          <button type="button" className="ssr__condition-back" onClick={() => setView("menu")}>
            ‹ 条件格式
          </button>
          <strong>
            {view === "new"
              ? "突出显示单元格"
              : view === "formula"
                ? "自定义公式条件格式"
                : view === "colorScale"
                  ? "色阶渐变规则"
                  : view === "dataBar" ? "数据条" : view === "iconSet" ? "图标集"
                  : view === "quick" ? "区间、文本与错误值"
                  : view === "statistic" ? (statistic.type === "top10" ? "前后排名" : "平均值") : "当前工作表规则"}
          </strong>

          {view === "new" && (
            <>
              <div className="ssr__cformat-row">
                <label className="ssr__cformat-label" htmlFor={thresholdId}>
                  {operators.find((entry) => entry[0] === operator)?.[1]}
                </label>
                <Select inline size="sm" aria-label="条件类型" value={operator} onChange={(event) => setOperator(event.target.value as ComparisonOperator)}>
                  {operators.map(([value, label]) => (
                    <option key={value} value={value}>{label}</option>
                  ))}
                </Select>
                <input
                  id={thresholdId}
                  className="ssr__cformat-input"
                  type="number"
                  value={threshold}
                  disabled={inactive}
                  onChange={(event) => setThreshold(event.target.value)}
                />
                <button
                  type="button"
                  className="ssr__home-mini"
                  disabled={inactive || !valid || !canUpsert}
                  title="对选区应用条件格式"
                  onClick={() =>
                    props.onUpsertConditionalFormat({
                      id: `cf-${Date.now()}`,
                      threshold: parsed,
                      operator,
                      background: chosenStyle.bg,
                      color: chosenStyle.fg,
                    })
                  }
                >
                  应用
                </button>
              </div>
              {presets}
              <p>应用到当前选区，满足条件自动高亮显示。</p>
            </>
          )}

          {view === "quick" && <div className="ss-cf-edit">
            {presets}
            <QuickConditions origin={props.conditionalManager.areas[0]} disabled={inactive || !canUpsert}
              apply={value => applyStyled({type: "formula", value})} />
            <p>保存后可在管理条件格式中编辑公式。</p>
          </div>}

          {view === "statistic" && <div className="ss-cf-edit">
            <StatisticalFields predicate={statistic} change={setStatistic} />
            {presets}
            <p>{statistic.type === "top10" ? "按区域分别排名，并列数字一起高亮。" : "按区域分别计算，忽略文本和空白。"}</p>
            <div className="ss-cf-line ss-cf-actions">
              <button type="button" className="primary" disabled={inactive || !canUpsert || !validStatistic(statistic)}
                onClick={() => applyStyled(statistic)}>应用</button>
            </div>
          </div>}

          {view === "formula" && (
            <>
              <div className="ssr__cformat-row">
                <input
                  type="text"
                  aria-label="条件公式"
                  className="ssr__cformat-input"
                  style={{ flex: 1, width: "auto" }}
                  value={customFormula}
                  placeholder="=A1>100"
                  onChange={(event) => setCustomFormula(event.target.value)}
                />
                <button
                  type="button"
                  className="ssr__home-mini"
                  disabled={inactive || !customFormula.trim().startsWith("=") || !canUpsert}
                  onClick={() => applyStyled({ type: "formula", value: customFormula.trim() })}
                >
                  应用
                </button>
              </div>
              {presets}
              <p>{props.multiAreaOrigin ? "以首个区域的 " + props.multiAreaOrigin + " 为起点，其他区域自动调整相对引用。" : "公式相对于选区左上角求值，返回 TRUE 时高亮。"}</p>
            </>
          )}

          {(view === "colorScale" || view === "dataBar" || view === "iconSet") &&
            <VisualGallery kind={view} disabled={inactive || !canUpsert} apply={predicate =>
              props.onUpsertConditionalRule?.({id: "cf-" + crypto.randomUUID(), predicate,
                style: { numberFormat:null, font:null, fill:null, alignment:null, borders:null }})}/>}
          {view === "manage" && <ConditionalRuleManager {...props.conditionalManager}
            disabled={props.disabled || !canUpsert} canDelete={canDelete} remove={props.onDeleteConditionalFormat} />}
          {view !== "manage" && props.conditionalManager.rules.length > 0 && (
            <div className="ssr__cformat-rules" role="list" aria-label="现有规则">
              {props.conditionalManager.rules.map((rule) => (
                <div key={rule.id} className="ssr__cformat-rule" role="listitem">
                  <span>
                    {conditionalLabel(rule)}
                  </span>
                  <button
                    type="button"
                    className="ssr__cformat-delete"
                    title="删除规则"
                    disabled={!canDelete}
                    onClick={() => props.onDeleteConditionalFormat(rule.id)}
                  >
                    ×
                  </button>
                </div>
              ))}
            </div>
          )}
        </div>
      )}
    </div>
  );
}

function freezeMenuActions(props: SpreadsheetToolbarProps): Action[] {
  return [
    { label: "冻结首行", icon: "freeze", onClick: () => props.onFreezePreset?.("topRow") },
    { label: "冻结首列", icon: "freeze", onClick: () => props.onFreezePreset?.("firstCol") },
    { label: "冻结至当前单元格", icon: "freeze", onClick: () => props.onFreezePreset?.("atSelection") },
    { label: "取消冻结", icon: "freeze", disabled: !props.frozen, onClick: () => props.onFreezePreset?.("unfreeze") },
  ];
}

function chartMenuActions(props: SpreadsheetToolbarProps): Action[] {
  return [
    { label: "柱状图", icon: "chart", onClick: () => props.onOpenChart?.("column") },
    { label: "条形图", icon: "chart", onClick: () => props.onOpenChart?.("bar") },
    { label: "折线图", icon: "spark", onClick: () => props.onOpenChart?.("line") },
    { label: "面积图", icon: "spark", onClick: () => props.onOpenChart?.("area") },
    { label: "饼图", icon: "chart", onClick: () => props.onOpenChart?.("pie") },
    { label: "环形图", icon: "chart", onClick: () => props.onOpenChart?.("donut") },
    { label: "散点图", icon: "spark", onClick: () => props.onOpenChart?.("scatter") },
  ];
}

function AutoSumButton({props,tile=false}:{props:SpreadsheetToolbarProps;tile?:boolean}) {
  const disabled=props.disabled || !props.availableCapabilities.has("spreadsheet.setCell");
  const actions:MenuEntry[]=[
    ...(Object.keys(autoFunctions) as AutoFunction[]).map(fn=>({
      label:fn==="COUNT" ? "计数（数字）" : autoFunctions[fn].label,
      icon:"sum" as const,onClick:()=>props.onAutoSum(fn),
    })),
    {divider:true,key:"direction"},
    {label:"按行求和",icon:"sum",onClick:()=>props.onAutoSum("SUM","rows")},
    {label:"按列求和",icon:"sum",onClick:()=>props.onAutoSum("SUM","columns")},
    {divider:true,key:"functions"},
    {label:"其他函数…",icon:"formula",disabled:props.readOnlyCell,onClick:props.onOpenFunctionDialog},
  ];
  const apply=()=>props.onAutoSum("SUM");
  return tile ? <SplitTile label="自动求和" menuLabel="自动汇总选项" primaryTitle="自动求和 (Alt + =)" icon="sum"
    primaryDisabled={disabled} menuDisabled={disabled} onPrimaryClick={apply} actions={actions}/> :
    <div className="ssr__merge-split">
      <HomeMini label="求和" icon="sum" disabled={disabled} onClick={apply}/>
      <ActionMenu label="自动汇总选项" icon="more" disabled={disabled} actions={actions}/>
    </div>;
}

function HomeRibbon({ props, inactive }: { props: SpreadsheetToolbarProps; inactive: boolean }) {
  const [borderOpen, setBorderOpen] = useState(false);
  const [tableOpen, setTableOpen] = useState(false);
  const can = (typeId: string) => props.availableCapabilities.has(typeId);
  const canFormat = can("spreadsheet.formatRange");
  const canMerge = can("spreadsheet.mergeCells") && can("spreadsheet.unmergeCells");
  const sizeLabel = props.styleState.size != null ? String(props.styleState.size) : "10";
  const noPaste = props.readOnlyCell || props.disabled || !props.clipboardHasContent || !can("spreadsheet.pasteRange");
  const formatLabel = props.styleState.numberFormat
    ? (NUMBER_FORMAT_PRESETS.find((preset) => preset.key === props.styleState.numberFormat)?.label ?? props.styleState.numberFormat)
    : "常规";

  return (
    <div className="ssr__homebar" role="toolbar" aria-label="开始">
      <div className="ssr__home-stack">
        <div className="ssr__paste">
          <HomeMini iconOnly label="粘贴" icon="paste" disabled={noPaste} onClick={()=>props.onPaste()} />
          <ActionMenu label="选择性粘贴" icon="more" disabled={noPaste} actions={[
            {label:"仅粘贴数值",icon:"paste",onClick:()=>props.onPaste("values")},
            {label:"仅粘贴公式",icon:"paste",onClick:()=>props.onPaste("formulas")},
            {label:"仅粘贴格式",icon:"paste",onClick:()=>props.onPaste("formats")},
            {label:"粘贴数值和格式",icon:"paste",onClick:()=>props.onPaste("valuesFormats")},
            {divider:true,key:"width"},
            {label:"保留源列宽粘贴",icon:"columns",disabled:!props.canPasteWidths,onClick:()=>props.onPaste("keepWidths")},
            {label:"仅粘贴列宽",icon:"columns",disabled:!props.canPasteWidths,onClick:()=>props.onPaste("widths")},
            {divider:true,key:"transpose"},
            {label:"转置粘贴",icon:"table",onClick:props.onTransposePaste},
            {label:"粘贴链接",icon:"paste",disabled:!props.canPasteLinks,onClick:()=>props.onPaste("links")},
            {label:"选择性粘贴…",icon:"paste",onClick:props.onPasteSpecial},
          ]}/>
        </div>
        <div>
          <HomeMini iconOnly label="剪切" icon="cut" disabled={inactive || !can("spreadsheet.clearRange")} onClick={props.onCut} />
          <HomeMini iconOnly label="复制" icon="copy" disabled={props.disabled || !props.selectionActive} onClick={props.onCopy} />
        </div>
      </div>

      <div className="ssr__home-stack">
        <div>
          <HomeMini iconOnly label="撤销" icon="undo" disabled={props.disabled || !props.canUndo || !can("spreadsheet.history")} onClick={props.onUndo} />
          <HomeMini iconOnly label="重做" icon="redo" disabled={props.disabled || !props.canRedo || !can("spreadsheet.history")} onClick={props.onRedo} />
        </div>
        <div>
          <HomeMini iconOnly label="格式刷" icon="tool" disabled={inactive || !canFormat} onClick={props.onPaintFormatToggle} active={props.paintFormatArmed} />
          <HomeMini iconOnly label="清除格式" icon="eraser" disabled={inactive || !canFormat} onClick={props.onClearFormatting} />
        </div>
      </div>

      <div className="ssr__home-font">
        <div className="ssr__home-fontrow">
          <FontPicker value={props.styleState.family ?? ""} disabled={inactive || !canFormat} onChange={props.onFontFamily} />
          <StyleSelect
            label="字号"
            current={sizeLabel}
            disabled={inactive || !canFormat}
            options={FONT_SIZES.map((size) => ({ value: String(size), label: String(size) }))}
            onPick={(value) => props.onFontSize(Number(value))}
          />
          <Popover
            open={borderOpen}
            onOpenChange={setBorderOpen}
            placement="bottom-start"
            role="menu"
            content={
              <>
                {([
                  ["所有框线", { side: "all", style: "thin" }],
                  ["外侧框线", { side: "outer", style: "thin" }],
                  ["粗外侧框线", { side: "outer", style: "medium" }],
                  ["上框线", { side: "top", style: "thin" }],
                  ["下框线", { side: "bottom", style: "thin" }],
                  ["左框线", { side: "left", style: "thin" }],
                  ["右框线", { side: "right", style: "thin" }],
                  ["虚线框线", { side: "all", style: "dashed" }],
                  ["双线框线", { side: "outer", style: "double" }],
                  ["无框线", { side: "none", style: "thin" }],
                ] as Array<[string, BorderPreset]>).map(([label, preset]) => (
                  <button
                    key={label}
                    type="button"
                    role="menuitem"
                    className="ssr__option"
                    onClick={() => {
                      props.onBorderPreset(preset);
                      setBorderOpen(false);
                    }}
                  >
                    {label}
                  </button>
                ))}
              </>
            }
          >
            <button type="button" className="ssr__home-mini" title="边框" aria-label="边框" disabled={inactive || !canFormat}>
              <Glyph name="grid" />
              <i className="ssr__chevron" />
            </button>
          </Popover>
          <Popover
            popupClassName="ssr__wide-popup"
            open={tableOpen}
            onOpenChange={setTableOpen}
            placement="bottom-start"
            content={
              <SpreadsheetTableStyles
                allowFilter={!props.multiAreaOrigin}
                onPick={(preset, options) => {
                  props.onTableStyle(preset, options);
                  setTableOpen(false);
                }}
                onClear={() => {
                  props.onClearFormatting();
                  setTableOpen(false);
                }}
              />
            }
          >
            <button type="button" className="ssr__home-mini" title="表格样式" aria-label="表格样式" disabled={inactive || !canFormat}>
              <Glyph name="table" />
              <span>表格样式</span>
              <i className="ssr__chevron" />
            </button>
          </Popover>
        </div>

        <div className="ssr__home-fontrow">
          <HomeText label="加粗" disabled={inactive || !canFormat} onClick={props.onBold} active={props.styleState.bold}><b>B</b></HomeText>
          <HomeText label="斜体" disabled={inactive || !canFormat} onClick={props.onItalic} active={props.styleState.italic}><i>I</i></HomeText>
          <HomeText label="下划线" disabled={inactive || !canFormat} onClick={props.onUnderline} active={props.styleState.underline}><u>U</u></HomeText>
          <HomeText label="删除线" disabled={inactive || !canFormat} onClick={props.onStrikethrough} active={props.styleState.strikethrough}><s>S</s></HomeText>
          <ColorSwatch label="字体颜色" glyph={<span className="ssr__letter-color">A</span>} current={props.styleState.fontColor} onPick={props.onFontColor} disabled={inactive || !canFormat} />
          <ColorSwatch label="填充颜色" glyph={<Glyph name="fill" />} current={props.styleState.fillColor} onPick={props.onFillColor} disabled={inactive || !canFormat} />
          <Popover
            placement="bottom-start"
            popupClassName="ssr__wide-popup"
            content={<ConditionalFormatPanel props={props} inactive={inactive} />}
          >
            <button type="button" className="ssr__home-mini" title="条件格式" disabled={props.disabled || !can("spreadsheet.upsertConditionalFormat")}>
              <Glyph name="table" />
              <span>条件格式</span>
              <i className="ssr__mini-chevron" />
            </button>
          </Popover>
        </div>
      </div>

      <div className="ssr__home-alignment">
        <div className="ssr__home-aligngrid">
          <HomeMini iconOnly label="左对齐" icon="alignLeft" disabled={inactive || !canFormat} onClick={() => props.onAlignHorizontal("left")} active={props.styleState.horizontal === "left"} />
          <HomeMini iconOnly label="居中" icon="alignCenter" disabled={inactive || !canFormat} onClick={() => props.onAlignHorizontal("center")} active={props.styleState.horizontal === "center"} />
          <HomeMini iconOnly label="右对齐" icon="alignRight" disabled={inactive || !canFormat} onClick={() => props.onAlignHorizontal("right")} active={props.styleState.horizontal === "right"} />
          <HomeMini iconOnly label="顶端对齐" icon="alignTop" disabled={inactive || !canFormat} onClick={() => props.onAlignVertical("top")} active={props.styleState.vertical === "top"} />
          <HomeMini iconOnly label="垂直居中" icon="alignMiddle" disabled={inactive || !canFormat} onClick={() => props.onAlignVertical("middle")} active={props.styleState.vertical === "middle"} />
          <HomeMini iconOnly label="底端对齐" icon="alignBottom" disabled={inactive || !canFormat} onClick={() => props.onAlignVertical("bottom")} active={props.styleState.vertical === "bottom"} />
        </div>
        <div className="ssr__home-aligncommands">
          <HomeMini label="自动换行" icon="wrap" disabled={inactive || !canFormat} onClick={props.onWrap} active={props.styleState.wrap} />
          <div className="ssr__merge-split">
            <HomeMini label="合并" icon="merge" disabled={props.disabled || !props.canMergeToggle || !canMerge} onClick={props.onMergeToggle} active={props.mergeActive} />
            <ActionMenu
              label="合并选项"
              icon="more"
              disabled={props.disabled || (!props.canMergeToggle && !props.selectionActive) || !canMerge}
              actions={[
                { label: props.mergeActive ? "取消合并" : "合并单元格", icon: "merge", disabled: !props.canMergeToggle, onClick: props.onMergeToggle },
                { label: "合并相同单元格", icon: "merge", disabled: inactive, onClick: props.onMergeIdentical },
                { label: "合并并居中", icon: "merge", disabled: props.mergeActive || !props.canMergeToggle || !canMerge, onClick: props.onMergeCenter },
              ]}
            />
          </div>
        </div>
      </div>

      <div className="ssr__home-number">
        <StyleSelect
          label="数字格式"
          current={formatLabel}
          value={props.styleState.numberFormat ?? "General"}
          wide
          disabled={inactive || !canFormat}
          options={[
            ...NUMBER_FORMAT_PRESETS.map((preset) => ({ value: preset.key, label: `${preset.label}（${preset.sample}）` })),
            ...(props.onOpenCellFormat ? [{value:"more", label:"更多数字格式…"}] : []),
          ]}
          onPick={value => value === "more" ? props.onOpenCellFormat?.() : props.onNumberFormat(value)}
        />
        <div className="ssr__home-numberrow">
          <HomeMini iconOnly label="货币" icon="currency" disabled={inactive || !canFormat} onClick={() => props.onNumberFormat("¥#,##0.00")} />
          <HomeMini iconOnly label="百分比" icon="percent" disabled={inactive || !canFormat} onClick={() => props.onNumberFormat("0.00%")} />
          <HomeMini iconOnly label="千分位" icon="thousands" disabled={inactive || !canFormat} onClick={() => props.onNumberFormat("#,##0")} />
        </div>
      </div>

      <div className="ssr__home-pairgrid ssr__home-data-grid">
        <HomeMini label="筛选" icon="filter" disabled={!props.personalFilter && (props.disabled || props.canShareFilter === false || !can("spreadsheet.setAutoFilter"))} onClick={props.onFilterToggle} active={props.filterActive} />
        <ActionMenu
          label="排序"
          icon="sort"
          disabled={props.personalFilter ? props.disabled || !props.onPersonalSortColumn : inactive || !can("spreadsheet.sortRange")}
          actions={props.personalFilter ? [
            { label: "个人升序", icon: "sort", onClick: () => props.onPersonalSortColumn?.("ascending") },
            { label: "个人降序", icon: "sort", onClick: () => props.onPersonalSortColumn?.("descending") },
            { label: "个人多级排序…", icon: "sort", disabled: !props.onOpenPersonalSortDialog, onClick: props.onOpenPersonalSortDialog },
          ] : [
            { label: "升序", icon: "sort", onClick: () => props.onSort("ascending") },
            { label: "降序", icon: "sort", onClick: () => props.onSort("descending") },
            { label: "自定义排序", icon: "sort", disabled: !props.onCustomSort, onClick: () => props.onCustomSort?.() },
          ]}
        />
        <ActionMenu
          label="冻结"
          icon="freeze"
          disabled={props.disabled || !can("spreadsheet.setFreezePane")}
          active={props.frozen}
          actions={freezeMenuActions(props)}
        />
        <HomeMini label="模板" icon="magic" disabled={props.disabled} onClick={props.onOpenTemplates} />
        <AutoSumButton props={props}/>
        <HomeMini label="查找" icon="search" disabled={props.disabled} onClick={props.onFindReplace} />
      </div>

      <div className="ssr__home-tiles">
        <ActionMenu label="插入" icon="more" tile disabled={props.disabled} actions={gateActions(rowColumnActions(props), props.availableCapabilities)} />
        <span className="ssr__wide-tools">
          <ActionMenu label="图表" icon="chart" tile disabled={props.disabled || !props.availableCapabilities.has("spreadsheet.upsertChart")} actions={chartMenuActions(props)} />
          <HomeTile label="透视表" icon="table" disabled={props.disabled || !props.onOpenPivot} onClick={props.onOpenPivot} />
        </span>
        <ActionMenu
          label="快捷工具"
          icon="magic"
          tile
          disabled={props.disabled}
          actions={[
            { label: "插入图表", icon: "chart", disabled: !props.availableCapabilities.has("spreadsheet.upsertChart"), onClick: () => props.onOpenChart?.("column") },
            { label: "数据透视表", icon: "table", disabled: !props.onOpenPivot, onClick: props.onOpenPivot },
            { label: "删除重复项", icon: "copy", disabled: inactive || !props.onOpenRemoveDuplicates, onClick: props.onOpenRemoveDuplicates },
            { label: "分列", icon: "columns", disabled: inactive || !props.onOpenSplitColumn, onClick: props.onOpenSplitColumn },
            { label: "插入复选框", icon: "check", disabled: inactive, onClick: props.onToggleCheckboxCells },
            { label: "免费表格模板", icon: "magic", onClick: props.onOpenTemplates },
          ]}
        />
        <HomeTile label="打印" icon="print" disabled={props.disabled} onClick={props.onPrint} />
      </div>
    </div>
  );
}

function FormulaCategoryMenu({
  category,
  label,
  icon,
  disabled,
  onPick,
}: {
  category: FormulaCategoryId;
  label: string;
  icon: Icon;
  disabled: boolean;
  onPick: (entry: FormulaEntry) => void;
}) {
  const [open, setOpen] = useState(false);
  const items = functionsByCategory(category);
  return (
    <Popover
      open={open}
      onOpenChange={setOpen}
      placement="bottom-start"
      role="menu"
      content={
        <div className="ssr__fn-menu" aria-label={label}>
          {items.map((entry) => (
            <button
              key={entry.name}
              type="button"
              role="menuitem"
              className="ssr__fn-option"
              onClick={() => {
                onPick(entry);
                setOpen(false);
              }}
            >
              <strong>{entry.name}</strong>
              <span>{entry.summary}</span>
            </button>
          ))}
        </div>
      }
    >
      <button type="button" className="ssr__home-mini" title={label} aria-label={label} disabled={disabled}>
        <Glyph name={icon} />
        <span>{label}</span>
        <i className="ssr__mini-chevron" />
      </button>
    </Popover>
  );
}

function FormulaRibbon({ props }: { props: SpreadsheetToolbarProps }) {
  const canCalcMode = props.availableCapabilities.has("spreadsheet.setCalculationMode");
  const upperCats: Array<[FormulaCategoryId, string, Icon]> = [
    ["common", "求和与常用", "sum"],
    ["math", "数学与三角", "formula"],
    ["stats", "统计", "formula"],
    ["text", "文本", "formula"],
    ["logic", "逻辑", "formula"],
  ];
  const lowerCats: Array<[FormulaCategoryId, string, Icon]> = [
    ["lookup", "查找与引用", "search"],
    ["datetime", "日期与时间", "formula"],
    ["financial", "财务", "currency"],
    ["info", "信息", "formula"],
  ];
  return (
    <div className="ssr__formula-bar" role="toolbar" aria-label="公式">
      <div className="ssr__formula-tiles">
        <HomeTile label="插入函数" icon="formula" disabled={props.disabled || props.readOnlyCell} onClick={props.onOpenFunctionDialog} />
        <AutoSumButton props={props} tile/>
      </div>
      <div className="ssr__formula-matrix">
        <div>
          {upperCats.map(([cat, label, icon]) => (
            <FormulaCategoryMenu
              key={cat}
              category={cat}
              label={label}
              icon={icon}
              disabled={props.disabled}
              onPick={(entry) => props.onInsertFunction?.(entry)}
            />
          ))}
        </div>
        <div>
          {lowerCats.map(([cat, label, icon]) => (
            <FormulaCategoryMenu
              key={cat}
              category={cat}
              label={label}
              icon={icon}
              disabled={props.disabled}
              onPick={(entry) => props.onInsertFunction?.(entry)}
            />
          ))}
        </div>
      </div>
      <div className="ssr__formula-tiles">
        <ActionMenu
          label="计算选项"
          icon="cell"
          tile
          disabled={props.disabled}
          active={props.calculationMode === "manual"}
          actions={[
            {
              label: "自动计算",
              disabled: !canCalcMode,
              icon: "check",
              pressed: (props.calculationMode ?? "automatic") === "automatic",
              onClick: () => props.onSetCalculationMode?.("automatic"),
            },
            {
              label: "手动计算",
              disabled: !canCalcMode,
              icon: "cell",
              pressed: props.calculationMode === "manual",
              onClick: () => props.onSetCalculationMode?.("manual"),
            },
            { label: "立即计算", icon: "formula", onClick: props.onRecalculate },
          ]}
        />
        <HomeTile label="名称管理器" icon="cell" disabled={props.disabled || !props.onOpenNames} onClick={props.onOpenNames} />
        <HomeTile label="显示公式" icon="eye" active={props.showFormulas} onClick={props.onToggleFormulas} />
      </div>
      <div className="ssr__formula-tiles">
        <HomeTile label="追踪引用" icon="traceIn" disabled={!props.onTrace} onClick={()=>props.onTrace?.(false)} />
        <HomeTile label="追踪从属" icon="traceOut" disabled={!props.onTrace} onClick={()=>props.onTrace?.(true)} />
        <HomeTile label="移去箭头" icon="eraser" disabled={!props.onRemoveTrace} onClick={props.onRemoveTrace} />
      </div>
    </div>
  );
}

function InsertRibbon({ props, inactive }: { props: SpreadsheetToolbarProps; inactive: boolean }) {
  return (
    <div className="ssr__bar" role="toolbar" aria-label="插入">
      <div className="ssr__group">
        <HomeTile label="透视表" icon="table" disabled={props.disabled || !props.onOpenPivot} onClick={props.onOpenPivot} />
        <ActionMenu label="图表" icon="chart" tile disabled={props.disabled || !props.availableCapabilities.has("spreadsheet.upsertChart")} actions={chartMenuActions(props)} />
      </div>
      <div className="ssr__group">
        <ActionMenu label="行列" icon="columns" tile disabled={props.disabled} actions={gateActions(rowColumnActions(props), props.availableCapabilities)} />
      </div>
      <div className="ssr__group">
        <ActionMenu label="图片" icon="image" tile disabled={!props.onMedia} actions={[
          { label: "单元格图片", icon: "cell", onClick: () => props.onMedia?.("cellImage") },
          { label: "浮动图片", icon: "image", onClick: () => props.onMedia?.("floatingImage") },
        ]} />
        <HomeTile label="本地文件" icon="attachment" disabled={!props.onMedia} onClick={() => props.onMedia?.("attachment")} />
        <HomeTile label="链接" icon="link" disabled={!props.onLink} onClick={() => props.onLink?.(false)} />
        <HomeTile label="在线文档" icon="cell" disabled={!props.onLink} onClick={() => props.onLink?.(true)} />
        <HomeTile label="批注" icon="comment" disabled={!props.onAddReview} onClick={props.onAddReview} />
        <HomeTile label="复选框" icon="check" disabled={inactive} onClick={props.onToggleCheckboxCells} />
        <HomeTile label="下拉选项" icon="dropdown" disabled={inactive || !props.onOpenDropdownValidation} onClick={props.onOpenDropdownValidation} />
        <HomeTile label="函数公式" icon="formula" disabled={inactive} onClick={props.onOpenFunctionDialog} />
        <HomeTile label="免费模板" icon="magic" disabled={props.disabled} onClick={props.onOpenTemplates} />
      </div>
    </div>
  );
}

function DataRibbon({ props, inactive }: { props: SpreadsheetToolbarProps; inactive: boolean }) {
  const can = (typeId: string) => props.availableCapabilities.has(typeId);
  const canToggleSharedFilter = !props.disabled && props.canShareFilter !== false && can("spreadsheet.setAutoFilter");
  const canClearFilter = props.personalFilter ? !props.disabled : !props.disabled && props.canShareFilter !== false && can("spreadsheet.clearFilter");
  const filterMenuActions: MenuEntry[] = [
    {
      label: props.filterActive && !props.personalFilter ? "关闭筛选" : "启用筛选",
      icon: "filter",
      disabled: !!props.personalFilter || !canToggleSharedFilter,
      onClick: props.onFilterToggle,
    },
    {
      label: "按条件筛选当前列…",
      icon: "filter",
      disabled: props.disabled || !props.onOpenConditionFilter,
      onClick: props.onOpenConditionFilter,
    },
    {
      label: "清除当前列筛选",
      icon: "eraser",
      disabled: !props.filterRule || !canClearFilter,
      onClick: props.onClearFilterRule,
    },
    {
      label: "清除全部筛选",
      icon: "eraser",
      disabled: !props.hasAnyColumnFilter || !canClearFilter || !props.onClearAllFilters,
      onClick: props.onClearAllFilters,
    },
    { divider: true, key: "filter-personal-sep" },
    {
      label: props.personalFilter ? "退出个人筛选" : "开启个人筛选",
      icon: "filterView",
      pressed: !!props.personalFilter,
      disabled: props.disabled || !props.onPersonalFilter,
      onClick: props.onPersonalFilter,
    },
    {
      label: "我的筛选视图…",
      icon: "eye",
      disabled: props.disabled || !props.onOpenSavedFilterViews,
      onClick: props.onOpenSavedFilterViews,
    },
  ];
  const filterViewActions: MenuEntry[] = [
    {
      label: props.personalFilter ? "退出个人筛选" : "开启个人筛选",
      icon: "filterView",
      pressed: !!props.personalFilter,
      disabled: !props.onPersonalFilter,
      onClick: props.onPersonalFilter,
    },
    {
      label: "我的筛选视图…",
      icon: "eye",
      disabled: !props.onOpenSavedFilterViews,
      onClick: props.onOpenSavedFilterViews,
    },
  ];
  const sortActions: MenuEntry[] = props.personalFilter
    ? [
        { label: "个人升序", icon: "sort", disabled: !props.onPersonalSortColumn, onClick: () => props.onPersonalSortColumn?.("ascending") },
        { label: "个人降序", icon: "sort", disabled: !props.onPersonalSortColumn, onClick: () => props.onPersonalSortColumn?.("descending") },
        { label: "个人多级排序…", icon: "sort", disabled: !props.onOpenPersonalSortDialog, onClick: props.onOpenPersonalSortDialog },
      ]
    : [
        { label: "升序排列 (A → Z)", icon: "sort", onClick: () => props.onSort("ascending") },
        { label: "降序排列 (Z → A)", icon: "sort", onClick: () => props.onSort("descending") },
        { label: "自定义排序…", icon: "sort", disabled: !props.onCustomSort, onClick: props.onCustomSort },
      ];
  const duplicateActions: MenuEntry[] = [
    { label: "高亮重复项", icon: "magic", disabled: !can("spreadsheet.upsertConditionalFormat") || !props.onHighlightDuplicates, onClick: () => props.onHighlightDuplicates?.("data") },
    { label: "取消高亮重复项", icon: "eraser", disabled: !props.hasDuplicateHighlight || !can("spreadsheet.deleteConditionalFormat") || !props.onClearDuplicateHighlight, onClick: props.onClearDuplicateHighlight },
    { divider: true, key: "dup-remove-sep" },
    { label: "删除重复项…", icon: "duplicates", disabled: !props.onOpenRemoveDuplicates, onClick: props.onOpenRemoveDuplicates },
    { divider: true, key: "dup-reject-sep" },
    { label: "拒绝录入重复项", icon: "shield", disabled: !can("spreadsheet.upsertDataValidation") || !props.onRejectDuplicates, onClick: props.onRejectDuplicates },
    { label: "取消拒绝录入重复项", icon: "eraser", disabled: !props.hasRejectDuplicates || !can("spreadsheet.deleteDataValidation") || !props.onClearRejectDuplicates, onClick: props.onClearRejectDuplicates },
  ];
  const validationActions: MenuEntry[] = [
    { label: "新建 / 编辑数据验证…", icon: "validate", disabled: inactive || !props.onEditDataValidation, onClick: () => props.onEditDataValidation?.() },
    { label: "管理验证规则…", icon: "table", disabled: !props.onOpenValidationRules, onClick: props.onOpenValidationRules },
    { label: "圈释无效数据", icon: "eye", pressed: !!props.circleInvalidData, disabled: !props.onToggleCircleInvalidData, onClick: props.onToggleCircleInvalidData },
    { label: "清除选区验证", icon: "eraser", disabled: inactive || !props.hasSelectionValidation || !can("spreadsheet.deleteDataValidation") || !props.onClearSelectionValidation, onClick: props.onClearSelectionValidation },
  ];
  const groupActions: MenuEntry[] = [
    { label: "创建行分组", icon: "outline", disabled: inactive || !can("spreadsheet.groupAxis") || !props.onGroupRows, onClick: props.onGroupRows },
    { label: "创建列分组", icon: "outline", disabled: inactive || !can("spreadsheet.groupAxis") || !props.onGroupColumns, onClick: props.onGroupColumns },
    { divider: true, key: "group-ungroup-sep" },
    { label: "取消行分组", icon: "eraser", disabled: inactive || !props.canUngroupRows || !can("spreadsheet.ungroupAxis") || !props.onUngroupRows, onClick: props.onUngroupRows },
    { label: "取消列分组", icon: "eraser", disabled: inactive || !props.canUngroupColumns || !can("spreadsheet.ungroupAxis") || !props.onUngroupColumns, onClick: props.onUngroupColumns },
    { divider: true, key: "group-expand-sep" },
    { label: "全部展开", icon: "outline", disabled: !props.hasOutlineGroups || !can("spreadsheet.setOutlineLevel") || !props.onExpandAllGroups, onClick: props.onExpandAllGroups },
    { label: "全部折叠", icon: "outline", disabled: !props.hasOutlineGroups || !can("spreadsheet.setOutlineLevel") || !props.onCollapseAllGroups, onClick: props.onCollapseAllGroups },
  ];
  const dataToolsActions: MenuEntry[] = [
    { label: "分类汇总…", icon: "sum", disabled: inactive || !props.onOpenSubtotal, onClick: props.onOpenSubtotal },
    { label: "导入数据 (CSV/TSV)…", icon: "import", disabled: inactive || !props.onOpenImportData, onClick: props.onOpenImportData },
    { label: "跨文件引用 (IMPORTRANGE)…", icon: "link", disabled: inactive || !props.onOpenImportRange, onClick: props.onOpenImportRange },
  ];

  return (
    <div className="ssr__bar" role="toolbar" aria-label="数据">
      <div className="ssr__group">
        <SplitTile
          label="筛选"
          menuLabel="筛选选项"
          icon="filter"
          primaryTitle={props.filterActive ? (props.personalFilter ? "退出个人筛选" : "关闭筛选") : "启用筛选"}
          active={props.filterActive}
          primaryDisabled={!props.personalFilter && !canToggleSharedFilter}
          menuDisabled={props.disabled}
          onPrimaryClick={props.onFilterToggle}
          actions={filterMenuActions}
        />
        <ActionMenu
          label="筛选视图"
          icon="filterView"
          tile
          active={!!props.personalFilter}
          disabled={props.disabled || (!props.onPersonalFilter && !props.onOpenSavedFilterViews)}
          actions={filterViewActions}
        />
        <ActionMenu
          label="排序"
          icon="sort"
          tile
          disabled={props.personalFilter ? props.disabled || !props.onPersonalSortColumn : inactive || !can("spreadsheet.sortRange")}
          actions={sortActions}
        />
      </div>

      <div className="ssr__group">
        <HomeTile label="分列" icon="columns" disabled={inactive || !props.onOpenSplitColumn} onClick={props.onOpenSplitColumn} />
        <ActionMenu label="重复项" icon="duplicates" tile disabled={inactive} actions={duplicateActions} />
      </div>

      <div className="ssr__group">
        <ActionMenu
          label="数据验证"
          icon="validate"
          tile
          active={!!props.circleInvalidData}
          disabled={props.disabled}
          actions={validationActions}
        />
        <HomeTile label="下拉选项" icon="dropdown" disabled={inactive || !props.onOpenDropdownValidation} onClick={props.onOpenDropdownValidation} />
        <HomeTile label="复选框" icon="check" disabled={inactive || !props.onToggleCheckboxCells} onClick={props.onToggleCheckboxCells} />
      </div>

      <div className="ssr__group">
        <ActionMenu
          label="分组"
          icon="outline"
          tile
          disabled={props.disabled || (!can("spreadsheet.groupAxis") && !can("spreadsheet.setOutlineLevel"))}
          actions={groupActions}
        />
        <HomeTile label="透视表" icon="table" disabled={props.disabled || !props.onOpenPivot} onClick={props.onOpenPivot} />
        <Popover
          placement="bottom-start"
          popupClassName="ssr__wide-popup"
          content={<ConditionalFormatPanel props={props} inactive={inactive} />}
        >
          <button
            type="button"
            className="ssr__home-tile"
            title="条件格式"
            aria-label="条件格式"
            disabled={props.disabled || !can("spreadsheet.upsertConditionalFormat")}
          >
            <span className="ssr__tile-icon">
              <Glyph name="magic" />
              <i className="ssr__chevron" />
            </span>
            <span>条件格式</span>
          </button>
        </Popover>
      </div>

      <div className="ssr__group">
        <ActionMenu label="数据工具" icon="import" tile disabled={props.disabled} actions={dataToolsActions} />
      </div>
    </div>
  );
}

function ViewRibbon({ props }: { props: SpreadsheetToolbarProps }) {
  const canFreeze = props.availableCapabilities.has("spreadsheet.setFreezePane");
  return (
    <div className="ssr__bar" role="toolbar" aria-label="视图">
      <div className="ssr__group">
        <ActionButton label="高亮所在行列" icon="grid" pressed={props.spotlight} onClick={props.onToggleSpotlight} />
        <ActionMenu label="冻结窗格" icon="freeze" tile disabled={props.disabled || !canFreeze} active={props.frozen} actions={freezeMenuActions(props)} />
      </div>
      <div className="ssr__group">
        <ActionButton
          label={`主题：${props.themeLabel ?? (props.darkTheme ? "深邃黑" : "纯净白")}`}
          icon="moon"
          pressed={props.themeName ? props.themeName !== "office-light" : props.darkTheme}
          onClick={props.onToggleTheme}
        />
        <ActionButton label="显示浮动图片" icon="image" pressed={props.showFloatingImages} onClick={props.onToggleFloatingImages} />
        <ActionButton label="显示图表" icon="chart" pressed={props.showCharts} onClick={props.onToggleCharts} />
        <ActionButton label="显示网格线" icon="grid" pressed={props.showGridlines} onClick={props.onToggleGridlines} />
        <ActionButton label="显示公式" icon="formula" pressed={props.showFormulas} onClick={props.onToggleFormulas} />
        <ActionButton label="显示零值" icon="eye" pressed={props.showZeroValues} onClick={props.onToggleZeroValues} />
      </div>
      <div className="ssr__group">
        <ActionMenu
          label={`比例 ${props.zoom ?? 100}%`}
          icon="eye"
          tile
          actions={[75, 90, 100, 125, 150].map((pct) => ({
            label: `${pct}%`,
            icon: "eye",
            pressed: (props.zoom ?? 100) === pct,
            onClick: () => props.onZoomChange?.(pct),
          }))}
        />
      </div>
    </div>
  );
}

function EfficiencyRibbon({ props, inactive }: { props: SpreadsheetToolbarProps; inactive: boolean }) {
  return (
    <div className="ssr__bar" role="toolbar" aria-label="效率工具">
      <div className="ssr__group">
        <ActionButton label="删除重复项" icon="copy" disabled={inactive || !props.onOpenRemoveDuplicates} onClick={props.onOpenRemoveDuplicates} />
        <ActionButton label="分列" icon="columns" disabled={inactive || !props.onOpenSplitColumn} onClick={props.onOpenSplitColumn} />
        <ActionMenu
          label="填充"
          icon="cell"
          tile
          disabled={props.disabled || !props.onDirectionalFill}
          actions={[
            { label: "向下填充", icon: "cell", onClick: () => props.onDirectionalFill?.("down") },
            { label: "向右填充", icon: "cell", onClick: () => props.onDirectionalFill?.("right") },
            { label: "向上填充", icon: "cell", onClick: () => props.onDirectionalFill?.("up") },
            { label: "向左填充", icon: "cell", onClick: () => props.onDirectionalFill?.("left") },
          ]}
        />
        <ActionMenu
          label="批量清洗"
          icon="eraser"
          tile
          disabled={inactive}
          actions={[
            { label: "清除首尾及多余空格", icon: "eraser", onClick: () => props.onCleanRange?.("trim") },
            { label: "英文全部转大写", icon: "tool", onClick: () => props.onCleanRange?.("upper") },
            { label: "英文全部转小写", icon: "tool", onClick: () => props.onCleanRange?.("lower") },
            { label: "空白单元格填充 0", icon: "cell", onClick: () => props.onCleanRange?.("fillZero") },
          ]}
        />
      </div>
      <div className="ssr__group">
        <ActionButton label="合并相同项" icon="merge" disabled={inactive} onClick={props.onMergeIdentical} />
        <ActionButton label="转置粘贴" icon="table" disabled={inactive} onClick={props.onTransposePaste} />
        <ActionButton label="免费模板" icon="magic" disabled={props.disabled} onClick={props.onOpenTemplates} />
      </div>
      <div className="ssr__group">
        <ActionMenu
          label="导出表格"
          icon="pdf"
          tile
          disabled={props.disabled}
          actions={[
            { label: "导出 Excel (.xlsx)", icon: "table", onClick: () => props.onExport?.("xlsx") },
            { label: valuesExportLabel, icon: "table", onClick: () => props.onExport?.("xlsxValues") },
            { label: "导出 CSV (.csv)", icon: "cell", onClick: () => props.onExport?.("csv") },
            { label: "导出 TSV (.tsv)", icon: "cell", onClick: () => props.onExport?.("tsv") },
            { label: "导出网页 (.html)", icon: "pdf", onClick: () => props.onExport?.("html") },
            { label: "打印 / 另存 PDF", icon: "print", onClick: props.onPrint },
          ]}
        />
      </div>
    </div>
  );
}

function CollaborateRibbon({ props }: { props: SpreadsheetToolbarProps }) {
  return (
    <div className="ssr__bar" role="toolbar" aria-label="协作">
      <div className="ssr__group">
        <ActionButton label="分享" icon="group" onClick={props.onShare} />
        <ActionButton label="插入批注" icon="comment" disabled={!props.onAddReview} onClick={props.onAddReview} />
        <ActionButton label="批注列表" icon="comment" onClick={props.onListReviews} />
        <ActionButton label="收集表" icon="cell" disabled={!props.onCollection} onClick={props.onCollection} />
        <ActionButton label="表格保护" icon="shield" onClick={props.onProtect} />
        <ActionButton label="隐私填写" icon="shield" disabled={!props.onPrivacy} onClick={props.onPrivacy} />
        <ActionButton label="历史版本" icon="history" disabled={!props.onOpenHistory} onClick={props.onOpenHistory} />
        <ActionButton label="工作簿信息" icon="cell" onClick={props.onOpenInfo} />
        <ActionButton label="生成副本" icon="copy" disabled={!props.onDuplicateWorkbook} onClick={props.onDuplicateWorkbook} />
        <ActionButton label="复制链接" icon="link" onClick={props.onCopyShareLink} />
        <ActionButton label="导出 Excel" icon="import" onClick={() => props.onExport?.("xlsx")} />
        <ActionButton label="快捷键" icon="tool" onClick={props.onOpenShortcuts} />
      </div>
    </div>
  );
}

export function SpreadsheetToolbar(props: SpreadsheetToolbarProps) {
  const inactive = props.disabled || props.readOnlyCell === true || !props.selectionActive;
  const tabs = [...RIBBON_TABS, ...(props.tableStyleContext ? [{ id: "tableStyle" as const, label: "表格样式" }] : [])];
  return (
    <section className={props.simple ? "ssr ssr--simple" : "ssr"} aria-label="电子表格功能区">
      {props.simple ? (
        <StyleSelect
          label="功能区分类"
          current={tabs.find((entry) => entry.id === props.tab)?.label ?? "开始"}
          value={props.tab}
          options={tabs.map(({ id, label }) => ({ value: id, label }))}
          disabled={false}
          onPick={(value) => {
            const tab = tabs.find((entry) => entry.id === value);
            if (tab) props.onTabChange(tab.id);
          }}
        />
      ) : (
        <div className="ssr__tabs" role="tablist" aria-label="功能区标签页">
          {tabs.map((entry) => (
            <button
              key={entry.id}
              type="button"
              role="tab"
              aria-selected={props.tab === entry.id}
              className={`ssr__tab${props.tab === entry.id ? " is-active" : ""}`}
              onClick={() => props.onTabChange(entry.id)}
            >
              {entry.label}
            </button>
          ))}
        </div>
      )}

      {props.tab === "tableStyle" && props.tableStyleContext ? (
        <div className="ssr__bar" role="toolbar" aria-label="表格样式">
          <SpreadsheetTableStyles
            allowFilter={!props.multiAreaOrigin}
            ribbon
            currentOptions={props.tableStyleContext.options}
            currentPreset={props.tableStyleContext.preset}
            disabled={props.disabled}
            onPick={props.onContextTableStyle}
            onClear={props.onClearTableStyle}
          />
        </div>
      ) : props.tab === "home" ? (
        <HomeRibbon props={props} inactive={inactive} />
      ) : props.tab === "insert" ? (
        <InsertRibbon props={props} inactive={inactive} />
      ) : props.tab === "formula" ? (
        <FormulaRibbon props={props} />
      ) : props.tab === "data" ? (
        <DataRibbon props={props} inactive={inactive} />
      ) : props.tab === "view" ? (
        <ViewRibbon props={props} />
      ) : props.tab === "efficiency" ? (
        <EfficiencyRibbon props={props} inactive={inactive} />
      ) : props.tab === "collaborate" ? (
        <CollaborateRibbon props={props} />
      ) : (
        <div className="ssr__bar ssr__quick-actions" role="toolbar" aria-label="常用工具">
          <ActionButton label="免费模板" icon="magic" disabled={props.disabled} onClick={props.onOpenTemplates} />
          <ActionButton label="数据透视表" icon="table" disabled={props.disabled || !props.onOpenPivot} onClick={props.onOpenPivot} />
          <ActionButton label="插入图表" icon="chart" disabled={props.disabled || !props.availableCapabilities.has("spreadsheet.upsertChart")} onClick={() => props.onOpenChart?.("column")} />
          <ActionButton label="导出 Excel" icon="import" disabled={props.disabled} onClick={() => props.onExport?.("xlsx")} />
        </div>
      )}
    </section>
  );
}
