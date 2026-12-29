import { documentSizeOptions, sizeLabel, sizePoints } from "../typography/documentSizes.js";
import {lineHeightLabel} from "../blocks/paragraphLayout.js";
import type {LineHeight} from "@open-office/schema/artifact";
import { videoAccept } from "../blocks/videoAttachment.js";
import { lazy, Suspense } from "react";
import { ids as pluginIds, plugins, readHidden, type PluginView } from "../plugins/catalog.js";
import type { PluginHost } from "../plugins/PluginStudio.js";
import "../plugins/plugins.css";
import { FullDocumentMenu } from "./FullDocumentMenu.js";
import { UnderlineMenu } from "./UnderlineMenu.js";
import { spacingLabel, spacingPixels, spacingPoints } from "../blocks/characterStyles.js";
import {formatNames, type OfficeFormat} from "../pdf/officeLayout.js";
import { imageActions, type ImageMode } from "./batchImages.js";
import { CustomColumnsDialog } from "./CustomColumnsDialog.js";
import type { PageColumns, ColumnPreset } from "@open-office/schema/artifact";
import { breaks } from "../runtime/sectionLayout.js";
import { COLUMN_OPTIONS } from "../runtime/pageAppearance.js";
import type { ReviewMode } from "../interaction/reviewProjection.js";
import { useEffect, useRef, useState } from "react";
import { Icon, MenuItem, MenuPanel, MenuSectionTitle, MenuSeparator, Popover, THEME_LABELS, THEME_OPTIONS, ToolbarSelect, type ThemeName } from "@open-office/ui";
import type { ArtifactPageSetup, DocumentBlockKind, ListPresentation } from "@open-office/schema/artifact";

import { ListGallery, ListSettings } from "./ListGallery.js";
import { action, actionRegistry, shortcutLabels, type EditorActionContext } from "../actions/registry.js";
import { CONTENT_TEMPLATES, type ContentTemplateDescriptor } from "../toolbar/contentTemplates.js";
import {
  BUILTIN_FORMULAS,
  GB9704_PAGE_SETUP,
  OFFICIAL_AGENCIES,
  OFFICIAL_COLOPHONS,
  OFFICIAL_DIVIDERS,
  OFFICIAL_DOC_TEMPLATES,
  OFFICIAL_LETTERHEADS,
  type FullDocAdjustOp,
  type OfficialAgencyId,
  type OfficialColophonId,
  type OfficialDividerId,
  type OfficialDocTemplateId,
  type OfficialLetterheadId,
  type TextCaseMode,
} from "../toolbar/documentBulkOps.js";
import { ShapeGallery } from "../blocks/shapes/ShapeGallery.js";
import { WordArtPicker } from "../blocks/shapes/WordArtPicker.js";
import type { BoxMode } from "../blocks/shapes/shapeView.js";
import { QuickInsert, boxes, controls } from "./QuickInsert.js";
import type { ToolbarSelectionState } from "../toolbar/selectionState.js";
import { FontPicker } from "../typography/FontPicker.js";
import { ColorPalette } from "./ColorPalette.js";
import { useDocumentColor, type DocumentColor, type DocumentColorProps } from "./documentColors.js";
import { ZOOM_PRESETS } from "../runtime/documentZoom.js";
import { detectPaperId, marginCm, MARGIN_PRESETS, PAPER_SIZES } from "./PageSetupPanel.js";
import type { ParagraphFormatIntent } from "../toolbar/paragraphCommands.js";
import { LINE_HEIGHT_PRESETS, type ParagraphSettingsValue } from "./ParagraphSettingsDialog.js";
import { QuickBackgrounds, type Decoration } from "./DocumentDecoration.js";
import { SymbolPickerPopover } from "./SymbolPickerPopover.js";
import { ToolbarModeMenu, type ToolbarMode } from "./ToolbarModeMenu.js";
import { STYLE_GALLERY_ITEMS, paragraphStyleKey } from "../toolbar/documentStyles.js";
import { DocumentPageShadingPicker } from "./DocumentRibbonPanels.js";
import { RibbonIcon, type RibbonIconName } from "./TencentRibbonIcons.js";

export type RibbonTab = "home" | "insert" | "page" | "references" | "review" | "view" | "tools" | "official" | "convert";

const PluginStudio = lazy(() => import("../plugins/PluginStudio.js"));

export interface DocumentRibbonProps {
  pluginHost: PluginHost;
  onSuggestFormat?: import("../interaction/reviewFormat.js").FormatReviewActions["suggest"];
  activeKind: DocumentBlockKind;
  actionContext: EditorActionContext;
  formatPainterActive: boolean;
  insertEnabled: boolean;
  toolbarSelection: ToolbarSelectionState;
  activePresentation: {
    namedStyle?: string;
    align: "left" | "center" | "right" | "justify";
    list: "bullet" | "ordered" | null;
  };
  lineHeight?: LineHeight;
  paragraphSettings: ParagraphSettingsValue;
  pageSetup: ArtifactPageSetup;
  pageSetupPanel: React.ReactNode;
  onPageSetupChange: (patch: Partial<ArtifactPageSetup>) => void;
  colors: DocumentColorProps["colors"];
  onInlineAttrs: (attrs: Record<string, unknown | null>) => void;
  onCaptureInlineAttrs?: () => (attrs: Record<string, unknown | null>) => void;
  onOpenFontSettings: () => void;
  onPhonetic: (action: import("../toolbar/phonetic.js").PhoneticAction) => void;
  onTransformCase: (mode: TextCaseMode) => void;
  onCaptureAdjustment: () => void;
  onFullDocAdjust: (op: FullDocAdjustOp) => void;
  currentList: ListPresentation | null;
  previousNumbering: () => ListPresentation | null;
  captureParagraphAction: () => (intent: ParagraphFormatIntent | "settings" | "restore") => void;
  stylesPaneOpen: boolean;
  onToggleStylesPane: () => void;
  translateOpen: boolean;
  onToggleTranslate: () => void;
  onGenerateLongImage: () => void;
  onInsertCode: () => void;
  onInsertQuote: () => void;
  onInsertCallout: () => void;
  onInsertTodo: () => void;
  onInsertDivider: (style?: "default" | "dashed" | "double" | "wavy" | "red" | "star") => void;
  onInsertPageBreak: () => void;
  onInsertSectionBreak: (type: keyof typeof breaks) => void;
  onInsertFormula: (latex?: string) => void;
  onInsertToc: () => void;
  onUpdateToc: () => void;
  onConfigureToc: () => void;
  onInsertCountdown: () => void;
  onInsertSignature: () => void;
  onInsertDocControl: (kind: "status" | "date" | "prompt") => void;
  onInsertShape: (kind: string) => void;
  onInsertTextbox: (mode: BoxMode) => void;
  onInsertOnlineDocument: () => void;
  onInsertCloudFile: () => void;
  onInsertWebEmbed: (presetName?: string, presetUrl?: string) => void;
  onOpenLinkedDiagram: (kind: "mindmap" | "whiteboard") => void;
  onInsertTemplate: (templateId: ContentTemplateDescriptor["id"]) => void;
  onInsertSymbol: (text: string) => void;
  onOpenSymbolPicker: () => void;
  onInsertImage: (file: File) => Promise<void> | void;
  onInsertAttachment: (file: File, kind?: "video") => Promise<void> | void;
  onOpenInlineLink: () => void;
  onInsertQuickNote: (kind: "footnote" | "endnote") => void;
  onNavigateNote: (kind: "footnote" | "endnote", direction: -1 | 1) => void;
  hasToc: boolean;
  onWatchReviews: (watch: boolean) => void;
  canNavigateReview: boolean;
  paginated: boolean;
  onToggleToc: () => void;
  tocOpen: boolean;
  onToggleReferences: (focus?: "bookmark" | "caption") => void;
  referencesOpen: boolean;
  onTogglePageSemantics: (tab?: "headerFooter" | "notes", field?: "header" | "footer" | "number") => void;
  pageSemanticsOpen: boolean;
  onToggleReview: () => void;
  onOpenReview: () => void;
  onNavigateReview: (direction: -1 | 1) => void;
  onNewComment: () => void;
  reviewOpen: boolean;
  trackChangesMode: boolean;
  onToggleTrackChanges: () => void;
  markupViewMode: ReviewMode | null;
  onMarkupViewModeChange: (mode: ReviewMode) => void;
  proofreadOpen: boolean;
  proofreadIssueCount: number;
  onToggleProofread: () => void;
  onOpenProofread: () => void;
  readOnlyGuard: boolean;
  protectionLabel?: string;
  onToggleReadOnlyGuard: () => void;
  rulerVisible: boolean;
  onToggleRuler: () => void;
  sheetColumns: PageColumns;
  onSpanColumns?: () => void;
  onSheetColumnsChange: (cols: PageColumns) => void;
  watermarkEnabled: boolean;
  onOpenWatermark: () => void;
  pageShading: string;
  onPageShadingChange: (color: string) => void;
  onOpenOcr: () => void;
  batchImagesPending: boolean;
  onExportOfd: () => void;
  onPdfToOffice: (format:OfficeFormat) => void;
  onBatchImages: (mode: ImageMode) => void;
  decoration: Decoration;
  decorationOpen: boolean;
  onToggleDecoration: () => void;
  onOpenPreferences: () => void;
  onOpenShortcuts: () => void;
  onOpenInfo: () => void;
  onInsertOfficialTemplate: (id: OfficialDocTemplateId) => void;
  onInsertOfficialLetterhead: (id: OfficialLetterheadId) => void;
  onInsertOfficialDivider: (id: OfficialDividerId) => void;
  onInsertOfficialAgency: (id: OfficialAgencyId) => void;
  onInsertOfficialColophon: (id: OfficialColophonId) => void;
  onApplyGb9704: () => void;
  onToggleFind: () => void;
  onToggleHistory: () => void;
  onOpenHistory: () => void;
  onOpenPreview: () => void;
  onPrintPdf: () => void;
  onExportFormat: (format: "docx" | "md" | "html" | "txt") => void;
  onOpenWordStats: () => void;
  layoutMode: "page" | "wide";
  onLayoutModeChange: (mode: "page" | "wide" | "paged") => void;
  zoom: number;
  onZoomChange: (zoom: number) => void;
  markdownEnabled: boolean;
  onToggleMarkdown: () => void;
  theme?: ThemeName;
  onSelectTheme?: (theme: ThemeName) => void;
  onToggleTheme: () => void;
  isDarkTheme?: boolean;
  onStartPresentation: () => void;
  focusMode: boolean;
  onToggleFocusMode: () => void;
  toolbarMode: ToolbarMode;
  onToolbarModeChange: (mode: ToolbarMode) => void;
  findOpen?: boolean;
  onSave: () => void;
  saveDisabled: boolean;
}

const TABS: ReadonlyArray<{ id: RibbonTab; label: string }> = [
  { id: "home", label: "开始" },
  { id: "insert", label: "插入" },
  { id: "page", label: "页面" },
  { id: "references", label: "引用" },
  { id: "review", label: "审阅" },
  { id: "view", label: "视图" },
  { id: "tools", label: "效率工具" },
  { id: "official", label: "公文助手" },
  { id: "convert", label: "转换与图片" },
];

/** Keep native text selection alive when clicking ribbon icon buttons. */
const keepSelection = (event: React.MouseEvent<HTMLButtonElement>) => {
  if (event.button === 0) event.preventDefault();
};

/** Tencent Docs compact 24x24 icon button. */
function RibbonIconBtn({
  icon,
  label,
  title,
  shortcuts,
  active,
  disabled = false,
  colorBar,
  hasChevron = false,
  onClick,
}: {
  icon: RibbonIconName;
  label: string;
  title?: string;
  shortcuts?: string;
  active?: boolean;
  disabled?: boolean;
  colorBar?: string;
  hasChevron?: boolean;
  onClick?: React.MouseEventHandler<HTMLButtonElement>;
}) {
  return (
    <button
      type="button"
      className={`doc-ribbon__icon-btn${active ? " is-active" : ""}${hasChevron ? " has-chevron" : ""}`}
      aria-label={label}
      aria-pressed={active}
      aria-keyshortcuts={shortcuts}
      title={title ?? label}
      disabled={disabled}
      onMouseDown={keepSelection}
      onClick={onClick}
    >
      <RibbonIcon name={icon} size={15} colorBar={colorBar} />
      {hasChevron && <RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />}
    </button>
  );
}

/** Tencent Docs 48px vertical button: icon + optional chevron on TOP row, crisp label underneath. */
function RibbonBigBtn({
  icon,
  label,
  ariaLabel,
  title,
  active,
  disabled = false,
  badge,
  hasChevron = false,
  onClick,
}: {
  icon: RibbonIconName;
  label: string;
  ariaLabel?: string;
  title?: string;
  active?: boolean;
  disabled?: boolean;
  badge?: number;
  hasChevron?: boolean;
  onClick?: () => void;
}) {
  return (
    <button
      type="button"
      className={`doc-ribbon__big-btn${active ? " is-active" : ""}`}
      aria-label={ariaLabel ?? label}
      aria-pressed={active}
      disabled={disabled}
      title={title ?? label}
      onMouseDown={keepSelection}
      onClick={onClick}
    >
      <span className="doc-ribbon__big-top">
        <RibbonIcon name={icon} size={19} />
        {hasChevron && <RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />}
        {typeof badge === "number" && badge > 0 && <span className="doc-ribbon__badge">{badge}</span>}
      </span>
      <span className="doc-ribbon__big-label">{label}</span>
    </button>
  );
}

function CharacterMetric({ metric, ribbon, enabled }: {
  metric: "charScale" | "letterSpacing";
  ribbon: DocumentRibbonProps;
  enabled: boolean;
}) {
  const isWidth = metric === "charScale";
  const normal = isWidth ? 100 : 0;
  const label = isWidth ? "字符缩放" : "字符间距";
  const value = ribbon.toolbarSelection[metric] ?? normal;
  const [draft, setDraft] = useState<number | null>(null);
  const [typed, setTyped] = useState<string | null>(null);
  const [applied, setApplied] = useState<number | null>(null);
  const captured = useRef<DocumentRibbonProps["onInlineAttrs"] | null>(null);
  const toggle = (open: boolean) => {
    captured.current = open ? ribbon.onCaptureInlineAttrs?.() ?? ribbon.onInlineAttrs : null;
    setDraft(open ? value : null);
    setTyped(null);
    setApplied(null);
  };
  const stage = (next: number) => { setTyped(null); setDraft(next); };
  const apply = (next: number, quick = false) => {
    stage(next);
    if (quick && ribbon.trackChangesMode) return;
    if (!ribbon.readOnlyGuard && (!ribbon.trackChangesMode || ribbon.onSuggestFormat) && next !== applied) {
      captured.current?.({ [metric]: next === normal ? null : next });
      setApplied(next);
    }
    if (!quick) toggle(false);
  };
  const preview = draft ?? value;
  const format = (n: number) => isWidth ? n + "%" : spacingLabel(n);
  const min = isWidth ? 1 : -50;
  const max = isWidth ? 200 : 50;
  const step = isWidth ? 1 : 0.1;
  const fromSlider = (n: number) => isWidth ? n : spacingPixels(n);
  const slider = Math.max(min, Math.min(max, isWidth ? preview : spacingPoints(preview)));
  const invalid = typed !== null && (typed === "" || !Number.isFinite(Number(typed))
    || (isWidth ? !Number.isInteger(Number(typed)) || +typed < 1 || +typed > 600 : Math.abs(+typed) > 128));
  const settled = applied !== null && applied === preview && typed === null;
  return <Popover open={draft !== null} onOpenChange={toggle} returnFocus={false} role="presentation"
    placement="bottom-start"
    content={<div className="doc-slider-popover" role="dialog" aria-label={label}
      onKeyDown={event => {
        if (event.key === "Enter" && event.target instanceof HTMLInputElement) { event.preventDefault(); if (!invalid) apply(preview); }
        if (event.key !== "Escape") event.stopPropagation();
      }}>
      <div className="doc-slider-popover__head">
        <span aria-live="polite">{label} · {format(preview)}</span>
        <button type="button" className="doc-slider-popover__reset" onClick={() => apply(normal)}>重置</button>
      </div>
      <div className="doc-slider-popover__sample" aria-hidden="true">
        <span style={isWidth ? { transform: "scaleX(" + preview / 100 + ")" } : { letterSpacing: preview }}>文档 Aa 123</span>
      </div>
      <div className="doc-slider-popover__range">
        <button type="button" onMouseDown={keepSelection} aria-label={"减少" + label} disabled={slider <= min}
          onClick={() => apply(fromSlider(slider - step), true)}>−</button>
        <input type="range" min={min} max={max} step={step} value={slider}
          aria-label={label + "滑块"} aria-valuetext={format(fromSlider(slider))}
          onChange={event => stage(fromSlider(event.target.valueAsNumber))}
          onPointerUp={event => apply(fromSlider(event.currentTarget.valueAsNumber), true)} />
        <button type="button" onMouseDown={keepSelection} aria-label={"增加" + label} disabled={slider >= max}
          onClick={() => apply(fromSlider(slider + step), true)}>+</button>
      </div>
      <label className="doc-slider-popover__exact">精确设置
        <input type="number" aria-label={label + "精确值"} aria-invalid={invalid}
          min={isWidth ? 1 : -128} max={isWidth ? 600 : 128} step={isWidth ? 1 : "any"}
          value={typed ?? Number(preview.toFixed(6))}
          onChange={event => {
            setTyped(event.target.value);
            if (event.target.validity.valid && event.target.value) setDraft(event.target.valueAsNumber);
          }} />
        {isWidth ? "%" : "px"}
      </label>
      <small>{invalid ? (isWidth ? "请输入 1 到 600 的整数" : "请输入 −128 到 128 之间的数值")
        : ribbon.trackChangesMode ? "点击应用提交修订建议" : "拖动或点按 − / + 即时生效，输入后点应用"}</small>
      <div className="doc-slider-popover__actions">
        <button type="button" onClick={() => toggle(false)}>{settled ? "关闭" : "取消"}</button>
        <button type="button" disabled={invalid || settled} onClick={() => apply(preview)}>应用</button>
      </div>
    </div>}>
    <button type="button" className={`doc-ribbon__icon-btn${value !== normal ? " is-active" : ""}`}
      disabled={!enabled && draft === null} aria-label={label} title={label + "（" + format(value) + "）"} onMouseDown={keepSelection}>
      <RibbonIcon name={isWidth ? "char-scale" : "char-spacing"} size={15} />
    </button>
  </Popover>;
}

function useRibbonColor(props: DocumentRibbonProps, field: DocumentColor) {
  const disabled = props.readOnlyGuard || (props.trackChangesMode ? !props.onSuggestFormat : !(props.actionContext.hasTextSelection || props.actionContext.hasTextCaret));
  const { label, role, selected, recent, active, colorBar, open, changeOpen, select, applyPrimary } =
    useDocumentColor(field, props, disabled, props.readOnlyGuard ? "locked" : props.trackChangesMode ? "review" : "direct");
  const icon = ({ shading: "text-shading", color: "font-color", highlight: "highlight" } as const)[field];
  const menu = field === "highlight" ? "高亮文本更多选项" : label + "更多选项";
  return <div className="doc-ribbon__split">
    <RibbonIconBtn icon={icon} label={label} colorBar={colorBar} disabled={disabled}
      active={active} onClick={applyPrimary} />
    <Popover open={open} onOpenChange={changeOpen} placement="bottom-start" role="presentation"
      popupClassName="oo-overlay--toolbar-color"
      content={<ColorPalette role={role}
        selectedColor={selected} recentColors={recent} onSelect={select} />}>
      <button type="button" className="doc-ribbon__split-arrow" disabled={disabled} aria-label={menu}>
        <RibbonIcon name="chevron-down" size={9} />
      </button>
    </Popover>
  </div>;
}

export function DocumentRibbon(props: DocumentRibbonProps) {
  const [tab, setTab] = useState<RibbonTab>("home");
  const { onWatchReviews } = props;
  useEffect(() => {
    if (tab !== "review") return;
    onWatchReviews(true);
    return () => onWatchReviews(false);
  }, [tab, onWatchReviews]);
  const paragraphAction = useRef<ReturnType<DocumentRibbonProps["captureParagraphAction"]> | null>(null);
  const paragraphMenu = (setOpen: (open: boolean) => void) => (open: boolean) => {
    if (open) paragraphAction.current = props.captureParagraphAction();
    setOpen(open);
  };
  const [pageSetupOpen, setPageSetupOpen] = useState(false);
  const [symbolOpen, setSymbolOpen] = useState(false);
  const shadingControl = useRibbonColor(props, "shading");
  const colorControl = useRibbonColor(props, "color");
  const highlightControl = useRibbonColor(props, "highlight");
  const [insertDropOpen, setInsertDropOpen] = useState(false);
  const [circledOpen, setCircledOpen] = useState(false);
  const [supSubOpen, setSupSubOpen] = useState(false);
  const [customList, setCustomList] = useState<"ordered" | "bullet" | null>(null);
  const [bulletDropOpen, setBulletDropOpen] = useState(false);
  const [orderedDropOpen, setOrderedDropOpen] = useState(false);
  const [lineHeightOpen, setLineHeightOpen] = useState(false);
  const [styleMoreOpen, setStyleMoreOpen] = useState(false);
  const [fullAdjustHomeOpen, setFullAdjustHomeOpen] = useState(false);
  const [fullAdjustToolsOpen, setFullAdjustToolsOpen] = useState(false);
  const [pdfHomeOpen, setPdfHomeOpen] = useState(false);
  const [pdfConvertTabOpen, setPdfConvertTabOpen] = useState(false);
  const [pdfToolsOpen, setPdfToolsOpen] = useState(false);
  const [quickToolsHomeOpen, setQuickToolsHomeOpen] = useState(false);
  const [quickToolsTabOpen, setQuickToolsTabOpen] = useState(false);
  const [hiddenPlugins, setHiddenPlugins] = useState(readHidden);
  const [plugin, setPlugin] = useState<{view: PluginView; artifactId: string} | null>(null);
  useEffect(() => {
    setPlugin(current => current?.artifactId === props.pluginHost.artifactId ? current : null);
  }, [props.pluginHost.artifactId]);
  const [pluginsHomeOpen, setPluginsHomeOpen] = useState(false);
  const [pluginsToolsOpen, setPluginsToolsOpen] = useState(false);
  const [imageDropOpen, setImageDropOpen] = useState(false);
  const [tableInsertOpen, setTableInsertOpen] = useState(false);
  const [tableHover, setTableHover] = useState<{ r: number; c: number }>({ r: 3, c: 3 });
  const [shapeDropOpen, setShapeDropOpen] = useState(false);
  const [textboxDropOpen, setTextboxDropOpen] = useState(false);
  const [formulaOpen, setFormulaOpen] = useState(false);
  const [dividerInsertOpen, setDividerInsertOpen] = useState(false);
  const [breakInsertOpen, setBreakInsertOpen] = useState(false);
  const [pageNumInsertOpen, setPageNumInsertOpen] = useState(false);
  const [footnoteInsertOpen, setFootnoteInsertOpen] = useState(false);
  const [webEmbedOpen, setWebEmbedOpen] = useState(false);
  const [templateOpen, setTemplateOpen] = useState(false);
  const [controlOpen, setControlOpen] = useState(false);
  const [moreInsertOpen, setMoreInsertOpen] = useState(false);
  const [marginOpen, setMarginOpen] = useState(false);
  const [paperSizeOpen, setPaperSizeOpen] = useState(false);
  const [orientationOpen, setOrientationOpen] = useState(false);
  const [pageNumPageOpen, setPageNumPageOpen] = useState(false);
  const [headerFooterOpen, setHeaderFooterOpen] = useState(false);
  const [breakPageOpen, setBreakPageOpen] = useState(false);
  const [outlinePageOpen, setOutlinePageOpen] = useState(false);
  const [customColumns, setCustomColumns] = useState(false);
  const [columnsOpen, setColumnsOpen] = useState(false);
  const [shadingOpen, setShadingOpen] = useState(false);
  const [dividerRefOpen, setDividerRefOpen] = useState(false);
  const [showMarkupOpen, setShowMarkupOpen] = useState(false);
  const [markupOptOpen, setMarkupOptOpen] = useState(false);
  const [acceptOpen, setAcceptOpen] = useState(false);
  const [rejectOpen, setRejectOpen] = useState(false);
  const [outlineViewOpen, setOutlineViewOpen] = useState(false);
  const [zoomOpen, setZoomOpen] = useState(false);
  const [themeOpen, setThemeOpen] = useState(false);
  const currentTheme: ThemeName = props.theme ?? (props.isDarkTheme ? "office-dark" : "office-light");
  const [officialGalleryMoreOpen, setOfficialGalleryMoreOpen] = useState(false);
  const [letterheadOpen, setLetterheadOpen] = useState(false);
  const [officialDividerOpen, setOfficialDividerOpen] = useState(false);
  const [agencySingleOpen, setAgencySingleOpen] = useState(false);
  const [agencyJointOpen, setAgencyJointOpen] = useState(false);
  const [colophonSingleOpen, setColophonSingleOpen] = useState(false);
  const [colophonMultiOpen, setColophonMultiOpen] = useState(false);

  const imageInputRef = useRef<HTMLInputElement>(null);
  const videoInputRef = useRef<HTMLInputElement>(null);
  const attachmentInputRef = useRef<HTMLInputElement>(null);

  const kindKey = paragraphStyleKey(props.activeKind, props.activePresentation.namedStyle);
  const canEdit = !props.readOnlyGuard && !props.trackChangesMode;
  const textEditable = canEdit && Boolean(props.actionContext.hasTextSelection || props.actionContext.hasTextCaret);
  const insertAllowed = props.insertEnabled && canEdit;
  const landscape = props.pageSetup.width > props.pageSetup.height;
  const paperId = detectPaperId(props.pageSetup.width, props.pageSetup.height);

  const runAction = (id: Parameters<typeof action>[0]) => {
    if (!canEdit && id !== "selectAll") return;
    action(id).run(props.actionContext);
  };

  const inlineEnabled = textEditable || (!props.readOnlyGuard && props.trackChangesMode && !!props.onSuggestFormat);
  const paragraphDisabled = props.trackChangesMode
    ? !inlineEnabled || props.toolbarSelection.reviewAlignment === undefined
    : !props.actionContext.hasActiveBlock || !canEdit;
  const alignmentAction = (id: "alignLeft" | "alignCenter" | "alignRight" | "alignJustify" | "alignDistribute") => {
    const { alignment } = actionRegistry[id];
    const { align, wordBreak } = alignment;
    const current = props.trackChangesMode ? props.toolbarSelection.reviewAlignment
      : { align: props.activePresentation.align, wordBreak: !!props.paragraphSettings.wordBreak };
    const active = current?.align === align && (align !== "justify" || wordBreak === current.wordBreak);
    return {
      active,
      ...shortcutLabels(actionRegistry[id]),
      disabled: props.trackChangesMode ? !inlineEnabled || current === undefined || active : !canEdit,
      onClick: () => {
        if (props.trackChangesMode) props.onSuggestFormat?.(alignment);
        else runAction(id);
      },
    };
  };
  const stepSize = (step: -1 | 1) => props.trackChangesMode ? props.onInlineAttrs({ fontSizeStep: step }) : props.actionContext.onFontSizeAdjust(step);
  const alignScript = (value: "superscript" | "subscript") => {
    setSupSubOpen(false);
    if (props.trackChangesMode) props.onInlineAttrs({ verticalAlign: props.toolbarSelection.verticalAlign === value ? null : value });
    else runAction(value);
  };
  const formatAction = (attribute: "bold" | "italic" | "underline" | "strikethrough") => props.trackChangesMode
    ? { disabled: props.readOnlyGuard || !props.onSuggestFormat, onClick: () => props.onSuggestFormat?.(attribute) }
    : { disabled: !textEditable, onClick: () => runAction(attribute === "strikethrough" ? "strike" : attribute) };

  // Capture before the trigger receives focus. Let the popover restore focus
  // to that button, so a closing menu cannot re-enter the editable paragraph.
  const adjustmentTrigger = {
    onMouseDown: (event: React.MouseEvent<HTMLButtonElement>) => {
      if (event.button === 0) props.onCaptureAdjustment();
    },
    onClick: (event: React.MouseEvent<HTMLButtonElement>) => {
      if (event.detail === 0) props.onCaptureAdjustment();
    },
  };

  const renderFullDocAdjustMenu = (close: () => void) => (
    <FullDocumentMenu paginated={props.paginated} run={op => {
      close();
      if (canEdit) props.onFullDocAdjust(op);
    }} />
  );

  const renderPdfConvertMenu = (close: () => void) => (
    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="PDF转换">
      <MenuSectionTitle>文档格式转换</MenuSectionTitle>
      <MenuItem icon={<RibbonIcon name="pdf-convert" size={14} />} onClick={() => { close(); props.onPrintPdf(); }}>文档转 PDF（打印另存）</MenuItem>
      <MenuItem icon={<RibbonIcon name="pdf-convert" size={14} />} onClick={() => { close(); props.onExportOfd(); }}>文档转 OFD (.ofd)</MenuItem>
      {(Object.keys(formatNames) as OfficeFormat[]).map(format=>
        <MenuItem key={format} icon={<RibbonIcon name="pdf-convert" size={14} />} onClick={()=>{close();props.onPdfToOffice(format);}}>
          PDF 转 {formatNames[format]} (.{format})
        </MenuItem>)}
      <MenuSeparator />
      <MenuSectionTitle>导出当前文档</MenuSectionTitle>
      <MenuItem icon={<Icon name="download" />} onClick={() => { close(); props.onExportFormat("docx"); }}>导出 Word (.docx)</MenuItem>
      <MenuItem icon={<Icon name="download" />} onClick={() => { close(); props.onExportFormat("md"); }}>导出 Markdown (.md)</MenuItem>
      <MenuItem icon={<Icon name="download" />} onClick={() => { close(); props.onExportFormat("html"); }}>导出网页 (.html)</MenuItem>
      <MenuItem icon={<Icon name="download" />} onClick={() => { close(); props.onExportFormat("txt"); }}>导出纯文本 (.txt)</MenuItem>
      <MenuSeparator />
      <MenuItem icon={<RibbonIcon name="gen-image" size={14} />} onClick={() => { close(); props.onGenerateLongImage(); }}>生成高清长图 (.png)</MenuItem>
    </MenuPanel>
  );

  const renderDividerMenu = (close: () => void) => (
    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="分隔线样式">
      <MenuSectionTitle>选择分隔线样式</MenuSectionTitle>
      <MenuItem onClick={() => { close(); props.onInsertDivider("default"); }}>标准细实线 ──────────</MenuItem>
      <MenuItem onClick={() => { close(); props.onInsertDivider("dashed"); }}>虚线分隔线 - - - - - -</MenuItem>
      <MenuItem onClick={() => { close(); props.onInsertDivider("double"); }}>双横线 ══════════</MenuItem>
      <MenuItem onClick={() => { close(); props.onInsertDivider("wavy"); }}>波浪装饰线 ～～～～～</MenuItem>
      <MenuSeparator />
      <MenuItem onClick={() => { close(); props.onInsertDivider("red"); }}>公文红色通栏线</MenuItem>
      <MenuItem onClick={() => { close(); props.onInsertDivider("star"); }}>公文五角星分隔线 ★</MenuItem>
    </MenuPanel>
  );

  const modes = Object.keys(imageActions) as ImageMode[];
  const imageIcons: Record<ImageMode, RibbonIconName> = { all:"gen-image", rename:"caption", watermark:"watermark", compress:"paper-size" };
  const renderQuickToolsMenu = (close: () => void) => (
    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="快捷工具">
      <MenuSectionTitle>批量处理图片</MenuSectionTitle>
      {modes.map(mode => <MenuItem key={mode} disabled={props.batchImagesPending} icon={<RibbonIcon name={imageIcons[mode]} size={14} />}
        onClick={() => { close(); props.onBatchImages(mode); }}>{imageActions[mode]}</MenuItem>)}
      <MenuSeparator />
      <MenuItem icon={<RibbonIcon name="word-count" size={14} />} onClick={() => { close(); props.onOpenWordStats(); }}>字数统计</MenuItem>
      <MenuItem icon={<RibbonIcon name="search" size={14} />} onClick={() => { close(); props.onToggleFind(); }}>查找和替换 (⌘F)</MenuItem>
      <MenuItem icon={<Icon name="history" />} onClick={() => { close(); props.onToggleHistory(); }}>历史版本</MenuItem>
      <MenuSeparator />
      <MenuItem icon={<RibbonIcon name="preferences" size={14} />} onClick={() => { close(); props.onOpenShortcuts(); }}>快捷键指南 (⌘/)</MenuItem>
      <MenuItem icon={<RibbonIcon name="toc" size={14} />} onClick={() => { close(); props.onOpenInfo(); }}>文档信息</MenuItem>
    </MenuPanel>
  );

  const openPlugin = (view: PluginView, close: () => void) => {
    close();
    setPlugin({view, artifactId: props.pluginHost.artifactId});
  };
  const renderPluginsMenu = (close: () => void) => (
    <MenuPanel className="oo-menu-panel--feature" role="menu" aria-label="插件">
      <MenuSectionTitle>扩展插件</MenuSectionTitle>
      <MenuItem icon={<RibbonIcon name="proofread" size={14} />} onClick={() => { close(); props.onToggleProofread(); }}>智能纠错（{props.proofreadIssueCount} 处建议）</MenuItem>
      <MenuItem icon={<RibbonIcon name="translate" size={14} />} onClick={() => { close(); props.onToggleTranslate(); }}>智能翻译</MenuItem>
      <MenuItem icon={<RibbonIcon name="markdown" size={14} />} onClick={() => { close(); props.onToggleMarkdown(); }}>Markdown（{props.markdownEnabled ? "已启用" : "已关闭"}）</MenuItem>
      <MenuItem icon={<RibbonIcon name="resume" size={14} />} onClick={() => { close(); props.onInsertTemplate("resume"); }}>简历助手</MenuItem>
      <MenuSeparator />
      {pluginIds.filter(id => !hiddenPlugins.includes(id)).map(id =>
        <MenuItem key={id} aria-label={plugins[id][0]} title={plugins[id][1]}
          icon={<span aria-hidden="true" className="plugin-mark">{plugins[id][2]}</span>}
          onClick={() => openPlugin(id, close)}>{plugins[id][0]}</MenuItem>
      )}
      <MenuItem icon={<RibbonIcon name="preferences" size={14} />} onClick={() => openPlugin("manage", close)}>管理插件</MenuItem>
      <MenuItem icon={<RibbonIcon name="plugins" size={14} />} onClick={() => openPlugin("browse", close)}>获取更多</MenuItem>
      <MenuSeparator />
      <MenuSectionTitle>文档智能组件</MenuSectionTitle>
      <MenuItem icon={<RibbonIcon name="signature" size={14} />} onClick={() => { close(); props.onInsertSignature(); }}>电子签名</MenuItem>
      <MenuItem icon={<RibbonIcon name="countdown" size={14} />} onClick={() => { close(); props.onInsertCountdown(); }}>里程碑倒计时</MenuItem>
      <MenuItem icon={<RibbonIcon name="formula-pi" size={14} />} onClick={() => { close(); props.onInsertFormula(); }}>LaTeX 数学公式</MenuItem>
      <MenuItem icon={<RibbonIcon name="image-to-doc" size={14} />} onClick={() => { close(); props.onOpenOcr(); }}>图片转文档 (OCR)</MenuItem>
    </MenuPanel>
  );

  return (
    <section className="doc-ribbon" aria-label="专业工具栏">
      {customColumns && canEdit && <CustomColumnsDialog scope="全文" initial={props.sheetColumns} apply={props.onSheetColumnsChange} close={()=>setCustomColumns(false)}/>}
      <div className="doc-ribbon__tabs" role="tablist" aria-label="专业功能区标签">
        {TABS.map((item) => (
          <button
            key={item.id}
            type="button"
            role="tab"
            aria-selected={tab === item.id}
            className={`doc-ribbon__tab${tab === item.id ? " is-active" : ""}`}
            onMouseDown={event => { if (!window.getSelection()?.isCollapsed) keepSelection(event); }}
            onClick={() => setTab(item.id)}
          >
            {item.label}
          </button>
        ))}
        <span className="doc-ribbon__tabs-spacer" />
        {props.trackChangesMode && !props.protectionLabel && (
          <button
            type="button"
            className="doc-ribbon__mode-pill"
            onClick={props.onToggleTrackChanges}
            title="点击关闭修订模式"
          >
            <RibbonIcon name="track-changes" size={13} /> 修订模式中
          </button>
        )}
        {(props.readOnlyGuard || props.protectionLabel) && (
          <button
            type="button"
            className="doc-ribbon__readonly-pill"
            onClick={props.onToggleReadOnlyGuard}
            title={props.protectionLabel ? "查看文档保护" : "点击解除只读保护"}
          >
            <RibbonIcon name="restrict-edit" size={13} /> {props.protectionLabel ?? "本窗口只读 · 解除"}
          </button>
        )}
      </div>

      <div className="doc-ribbon__card">
        <div className="doc-ribbon__panel" role="tabpanel" aria-label={TABS.find((t) => t.id === tab)?.label}>
          {/* ── TAB 1: 开始 ──────────────────────────────────────────────────── */}
          {tab === "home" && (
            <div className="doc-ribbon__strip">
              {/* Group 1: 撤销/重做 + 格式刷/清除格式 */}
              <div className="doc-ribbon__group doc-ribbon__rows" role="group" aria-label="撤销与格式">
                <div className="doc-ribbon__row">
                  <RibbonIconBtn icon="undo" label="撤销" title="撤销 (⌘Z)" disabled={!props.actionContext.canUndo || !canEdit} onClick={() => runAction("undo")} />
                  <RibbonIconBtn icon="redo" label="重做" title="重做 (⌘⇧Z)" disabled={!props.actionContext.canRedo || !canEdit} onClick={() => runAction("redo")} />
                </div>
                <div className="doc-ribbon__row">
                  <RibbonIconBtn icon="format-painter" label="格式刷" title={props.actionContext.formatPainterHint} active={props.formatPainterActive} disabled={!canEdit} onClick={event => event.detail === 2 ? props.actionContext.onFormatPainter(true) : runAction("formatPainter")} />
                  <RibbonIconBtn icon="clear-format" label="清除格式" title={props.trackChangesMode ? "建议清除字符格式，保留链接" : "清除格式"}
                    disabled={props.trackChangesMode ? !inlineEnabled || !props.toolbarSelection.canSuggestClear : !textEditable}
                    onClick={() => props.trackChangesMode ? props.onSuggestFormat?.("clearFormat") : runAction("clearFormat")} />
                </div>
              </div>

              {/* Group 2: 插入 (Large 48px, chevron beside top + icon) */}
              <div className="doc-ribbon__group" role="group" aria-label="快捷插入">
                <Popover
                  open={insertDropOpen}
                  onOpenChange={setInsertDropOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <QuickInsert ribbon={props} close={() => setInsertDropOpen(false)}
                      image={() => imageInputRef.current?.click()} video={() => videoInputRef.current?.click()}
                      file={() => attachmentInputRef.current?.click()} />
                  )}
                >
                  <button
                    type="button"
                    className="doc-ribbon__big-btn"
                    disabled={!insertAllowed}
                    aria-label="插入菜单"
                    aria-haspopup="menu"
                    aria-expanded={insertDropOpen}
                  >
                    <span className="doc-ribbon__big-top">
                      <RibbonIcon name="insert-circle" size={19} />
                      <RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </span>
                    <span className="doc-ribbon__big-label">插入</span>
                  </button>
                </Popover>
              </div>

              {/* Group 3: Font & Inline Formatting (exact 2 rows matching Tencent Docs) */}
              <div className="doc-ribbon__group doc-ribbon__rows" role="group" aria-label="字体与文本格式">
                <div className="doc-ribbon__row">
                  <FontPicker
                    className="doc-ribbon__select-font"
                    value={props.toolbarSelection.fontFamily ?? ""}
                    disabled={!inlineEnabled}
                    onChange={(nextValue) => props.onInlineAttrs({ fontFamily: nextValue || null, ...(props.trackChangesMode ? {} : { westernFontFamily: null }) })}
                    captureChange={props.onCaptureInlineAttrs ? () => {
                      const apply = props.onCaptureInlineAttrs!();
                      return (nextValue) => apply({ fontFamily: nextValue || null, ...(props.trackChangesMode ? {} : { westernFontFamily: null }) });
                    } : undefined}
                  />
                  <ToolbarSelect
                    className="doc-ribbon__select-size"
                    value={sizeLabel(props.toolbarSelection.fontSize)}
                    disabled={!inlineEnabled}
                    onValueChange={(nextValue) => {
                      props.onInlineAttrs({ fontSize: sizePoints(nextValue) });
                    }}
                    aria-label="字号"
                    placeholder={String(props.toolbarSelection.fontSize ?? "字号")}
                    options={documentSizeOptions}
                  />
                  <RibbonIconBtn icon="font-inc" label="增大字号" title="增大字号 (Alt / ⌥ + .)" disabled={!inlineEnabled} onClick={() => stepSize(1)} />
                  <RibbonIconBtn icon="font-dec" label="减小字号" title="减小字号 (Alt / ⌥ + ,)" disabled={!inlineEnabled} onClick={() => stepSize(-1)} />
                  <Popover
                    open={circledOpen}
                    onOpenChange={setCircledOpen}
                    placement="bottom-start"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={(
                      <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="带圈字符与拼音">
                        <MenuSectionTitle>中文字符增强</MenuSectionTitle>
                        <MenuItem onClick={() => { setCircledOpen(false); props.onPhonetic("enclose"); }}>带圈字符</MenuItem>
                        <MenuItem onClick={() => { setCircledOpen(false); props.onPhonetic("edit"); }}>拼音指南</MenuItem>
                        <MenuSeparator />
                        <MenuSectionTitle>快捷转换</MenuSectionTitle>
                        <MenuItem onClick={() => { setCircledOpen(false); props.onTransformCase("circled"); }}>带圈字符（1→① / A→Ⓐ）</MenuItem>
                        <MenuItem onClick={() => { setCircledOpen(false); props.onPhonetic("remove"); }}>移除上方注音</MenuItem>
                        <MenuItem onClick={() => { setCircledOpen(false); props.onPhonetic("brackets"); }}>括号注音（写入正文）</MenuItem>
                        <MenuSeparator />
                        <MenuSectionTitle>大小写与全半角</MenuSectionTitle>
                        <MenuItem onClick={() => { setCircledOpen(false); props.onTransformCase("upper"); }}>全部大写 (ABC)</MenuItem>
                        <MenuItem onClick={() => { setCircledOpen(false); props.onTransformCase("lower"); }}>全部小写 (abc)</MenuItem>
                        <MenuItem onClick={() => { setCircledOpen(false); props.onTransformCase("title"); }}>首字母大写 (Abc)</MenuItem>
                        <MenuItem onClick={() => { setCircledOpen(false); props.onTransformCase("fullToHalf"); }}>全角转半角</MenuItem>
                        <MenuItem onClick={() => { setCircledOpen(false); props.onTransformCase("halfToFull"); }}>半角转全角</MenuItem>
                      </MenuPanel>
                    )}
                  >
                    <button type="button" className="doc-ribbon__icon-btn has-chevron" disabled={!canEdit} onMouseDown={keepSelection} aria-label="拼音指南" title="带圈字符 / 拼音指南 / 大小写">
                      <RibbonIcon name="circled-a" size={15} />
                      <RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </button>
                  </Popover>
                  <RibbonIconBtn icon="font-settings" label="字体设置" title="字体设置对话框" disabled={!canEdit} onClick={props.onOpenFontSettings} />
                </div>

                <div className="doc-ribbon__row">
                  <RibbonIconBtn icon="bold" label="加粗" title="加粗 (⌘B)" active={props.toolbarSelection.marks.bold} {...formatAction("bold")} />
                  <RibbonIconBtn icon="italic" label="斜体" title="倾斜 (⌘I)" active={props.toolbarSelection.marks.italic} {...formatAction("italic")} />

                  {/* U ▾ Split button */}
                  <div className="doc-ribbon__split">
                    <RibbonIconBtn icon="underline" label="下划线" title="下划线 (⌘U)" active={props.toolbarSelection.marks.underline} {...formatAction("underline")} />
                    <UnderlineMenu selection={props.toolbarSelection} enabled={inlineEnabled} suggesting={props.trackChangesMode}
                      capture={props.onCaptureInlineAttrs ?? (() => props.onInlineAttrs)}>
                      <button type="button" className="doc-ribbon__split-arrow" disabled={!inlineEnabled} onMouseDown={keepSelection} aria-label="下划线更多选项">
                        <RibbonIcon name="chevron-down" size={9} />
                      </button>
                    </UnderlineMenu>
                  </div>

                  <RibbonIconBtn icon="strikethrough" label="删除线" title="删除线 (⌘ / Ctrl + Shift + X)" active={props.toolbarSelection.marks.strikethrough} {...formatAction("strikethrough")} />

                  {/* X² ▾ Sup/Sub dropdown */}
                  <Popover
                    open={supSubOpen}
                    onOpenChange={setSupSubOpen}
                    placement="bottom-start"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={(
                      <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="上标下标">
                        <MenuItem
                          aria-label="上标 (X²)" icon={props.toolbarSelection.verticalAlign === "superscript" ? <Icon name="check" /> : undefined}
                          onClick={() => { alignScript("superscript"); }}
                        >
                          上标 (X²)<span aria-hidden="true" className="script-shortcut">⇧⌘.</span>
                        </MenuItem>
                        <MenuItem
                          aria-label="下标 (X₂)" icon={props.toolbarSelection.verticalAlign === "subscript" ? <Icon name="check" /> : undefined}
                          onClick={() => { alignScript("subscript"); }}
                        >
                          下标 (X₂)<span aria-hidden="true" className="script-shortcut">⇧⌘,</span>
                        </MenuItem>
                      </MenuPanel>
                    )}
                  >
                    <button
                      type="button"
                      className={`doc-ribbon__icon-btn has-chevron${props.toolbarSelection.verticalAlign && props.toolbarSelection.verticalAlign !== "baseline" ? " is-active" : ""}`}
                      disabled={!inlineEnabled}
                      aria-label="上标下标"
                      title="上标 / 下标 (⌘ / Ctrl + Shift + . / ,)"
                    >
                      <RibbonIcon name="sup-sub" size={15} />
                      <RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </button>
                  </Popover>

                  <CharacterMetric ribbon={props} enabled={inlineEnabled} metric="letterSpacing" />

                  {shadingControl}
                  {colorControl}
                  {highlightControl}
                </div>
              </div>

              {/* Group 4: Lists & Paragraph (exact 2 rows matching Tencent Docs) */}
              <div className="doc-ribbon__group doc-ribbon__rows" role="group" aria-label="段落与列表">
                <div className="doc-ribbon__row">
                  {customList && canEdit && <ListSettings kind={customList} current={props.currentList} close={()=>{
                    setCustomList(null);
                    const restore=paragraphAction.current;
                    requestAnimationFrame(()=>restore?.("restore"));
                  }} apply={intent=>{setCustomList(null); paragraphAction.current?.(intent)}} />}
                  {/* 项目符号 ▾ */}
                  <div className="doc-ribbon__split">
                    <RibbonIconBtn icon="bullet-list" label="项目符号" {...shortcutLabels(actionRegistry.bulletList)} active={props.activePresentation.list === "bullet"} disabled={!canEdit} onClick={() => runAction("bulletList")} />
                    <Popover
                      open={bulletDropOpen}
                      popupClassName="oo-overlay--lists"
                      onOpenChange={paragraphMenu(setBulletDropOpen)}
                      placement="bottom-start"
                      role="presentation"
                      returnFocus={false}
                      content={<ListGallery kind="bullet" current={props.currentList}
                        apply={intent=>{ setBulletDropOpen(false); if(canEdit) paragraphAction.current?.(intent); }}
                        custom={()=>{ setBulletDropOpen(false); setCustomList("bullet"); }} />}
                    >
                      <button type="button" className="doc-ribbon__split-arrow" disabled={!canEdit} onMouseDown={keepSelection} aria-label="项目符号更多选项">
                        <RibbonIcon name="chevron-down" size={9} />
                      </button>
                    </Popover>
                  </div>

                  {/* 数字编号 ▾ */}
                  <div className="doc-ribbon__split">
                    <RibbonIconBtn icon="ordered-list" label="编号列表" {...shortcutLabels(actionRegistry.orderedList)} active={props.activePresentation.list === "ordered"} disabled={!canEdit} onClick={() => runAction("orderedList")} />
                    <Popover
                      open={orderedDropOpen}
                      popupClassName="oo-overlay--lists"
                      onOpenChange={paragraphMenu(setOrderedDropOpen)}
                      placement="bottom-start"
                      role="presentation"
                      returnFocus={false}
                      content={<ListGallery kind="ordered" current={props.currentList} previous={orderedDropOpen ? props.previousNumbering() : null}
                        apply={intent=>{ setOrderedDropOpen(false); if(canEdit) paragraphAction.current?.(intent); }}
                        custom={()=>{ setOrderedDropOpen(false); setCustomList("ordered"); }} />}
                    >
                      <button type="button" className="doc-ribbon__split-arrow" disabled={!canEdit} onMouseDown={keepSelection} aria-label="数字编号更多选项">
                        <RibbonIcon name="chevron-down" size={9} />
                      </button>
                    </Popover>
                  </div>

                  <RibbonIconBtn icon="todo" label="待办事项" {...shortcutLabels(actionRegistry.todo)} active={props.activeKind.type === "todo"} disabled={!canEdit} onClick={() => runAction("todo")} />
                  <RibbonIconBtn icon="indent-dec" label="减少缩进" {...shortcutLabels(actionRegistry.indentDecrease)} disabled={paragraphDisabled} onClick={() => props.trackChangesMode ? props.onSuggestFormat?.({ field:"indentStart",amount:-1 }) : runAction("indentDecrease")} />
                  <RibbonIconBtn icon="indent-inc" label="增加缩进" {...shortcutLabels(actionRegistry.indentIncrease)} disabled={paragraphDisabled} onClick={() => props.trackChangesMode ? props.onSuggestFormat?.({ field:"indentStart",amount:1 }) : runAction("indentIncrease")} />

                  {/* 调整行距 compact ↕≡ ▾ icon dropdown */}
                  <Popover
                    open={lineHeightOpen}
                    onOpenChange={paragraphMenu(setLineHeightOpen)}
                    placement="bottom-start"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={(
                      <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="行距">
                        <MenuSectionTitle>行距倍数（当前 {lineHeightLabel(props.lineHeight ?? 1)}）</MenuSectionTitle>
                        {LINE_HEIGHT_PRESETS.map((v) => (
                          <MenuItem
                            key={v}
                            icon={typeof props.lineHeight === "number" && Math.abs(props.lineHeight - v) < 0.0001 ? <Icon name="check" /> : undefined}
                            onClick={() => {
                              setLineHeightOpen(false);
                              if (props.trackChangesMode) props.onSuggestFormat?.({field:"lineHeight",amount:v});
                              else paragraphAction.current?.({ type: "presentation", patch: { lineHeight: v } });
                            }}
                          >
                            {v} 倍行距
                          </MenuItem>
                        ))}
                        <MenuSeparator />
                        <MenuItem onClick={() => { setLineHeightOpen(false); if (props.trackChangesMode) props.onSuggestFormat?.({ field: "spacingBefore", amount: 6 }); else paragraphAction.current?.({ type: "addSpacing", field: "spacingBefore" }); }}>段前增加间距</MenuItem>
                        <MenuItem onClick={() => { setLineHeightOpen(false); if (props.trackChangesMode) props.onSuggestFormat?.({ field: "spacingAfter", amount: 6 }); else paragraphAction.current?.({ type: "addSpacing", field: "spacingAfter" }); }}>段后增加间距</MenuItem>
                        <MenuItem disabled={props.trackChangesMode} onClick={() => { setLineHeightOpen(false); paragraphAction.current?.("settings"); }}>其他行距设置…</MenuItem>
                      </MenuPanel>
                    )}
                  >
                    <button
                      type="button"
                      className="doc-ribbon__icon-btn has-chevron"
                      disabled={paragraphDisabled}
                      onMouseDown={keepSelection}
                      aria-label="调整行距"
                      title={`调整行距（当前 ${lineHeightLabel(props.lineHeight ?? 1)}）`}
                    >
                      <RibbonIcon name="line-height" size={15} />
                      <RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </button>
                  </Popover>

                  <CharacterMetric ribbon={props} enabled={inlineEnabled} metric="charScale" />
                </div>

                <div className="doc-ribbon__row">
                  <RibbonIconBtn icon="align-left" label="左对齐" {...alignmentAction("alignLeft")} />
                  <RibbonIconBtn icon="align-center" label="居中对齐" {...alignmentAction("alignCenter")} />
                  <RibbonIconBtn icon="align-right" label="右对齐" {...alignmentAction("alignRight")} />
                  <RibbonIconBtn icon="align-justify" label="两端对齐" {...alignmentAction("alignJustify")} />
                  <RibbonIconBtn icon="align-distribute" label="分散对齐" {...alignmentAction("alignDistribute")} />
                  <RibbonIconBtn icon="quote" label="引用块" title="切换引用" active={props.activeKind.type === "quote"} disabled={!canEdit} onClick={() => props.captureParagraphAction()({ type: "style", kind: { type: "quote" }, toggle: true })} />
                  <RibbonIconBtn icon="callout" label="高亮块" title="切换高亮块" active={props.activeKind.type === "callout"} disabled={!canEdit} onClick={() => props.captureParagraphAction()({ type: "style", kind: { type: "callout" }, toggle: true })} />
                  <RibbonIconBtn icon="para-settings" label="段落设置" title="段落缩进和间距设置" disabled={!props.actionContext.hasActiveBlock || !canEdit} onClick={() => props.captureParagraphAction()("settings")} />
                </div>
              </div>

              {/* Group 5: Inline Style Gallery + 样式窗格 / 全文调整 (NO internal divider!) */}
              <div className="doc-ribbon__group" role="group" aria-label="正文与标题样式">
                <div className="doc-ribbon__style-gallery" role="listbox" aria-label="快速样式">
                  {STYLE_GALLERY_ITEMS.slice(0, 6).map((item) => {
                    const active = kindKey === item.key;
                    return (
                      <button
                        key={item.key}
                        type="button"
                        role="option"
                        aria-selected={active}
                        disabled={!props.actionContext.hasActiveBlock || !canEdit}
                        className={`doc-ribbon__style-card${active ? " is-active" : ""}`}
                        onMouseDown={keepSelection}
                        onClick={() => props.actionContext.onKind(item.kind)}
                      >
                        <span style={{ fontSize: `${Math.min(14.5, item.fontSize)}px`, fontWeight: item.fontWeight }}>
                          {item.label}
                        </span>
                      </button>
                    );
                  })}
                  <Popover
                    open={styleMoreOpen}
                    onOpenChange={paragraphMenu(setStyleMoreOpen)}
                    placement="bottom-end"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={(
                      <MenuPanel className="oo-menu-panel--feature doc-style-options" role="menu" aria-label="更多段落样式">
                        <MenuSectionTitle>全部内置样式</MenuSectionTitle>
                        {STYLE_GALLERY_ITEMS.map((item) => (
                          <MenuItem
                            key={item.key}
                            aria-label={item.label}
                            title={item.character ? "应用到选中文字，未选中时用于后续输入" : undefined}
                            icon={kindKey === item.key ? <Icon name="check" /> : undefined}
                            onClick={() => {
                              setStyleMoreOpen(false);
                              paragraphAction.current?.({ type: "style", kind: item.kind, namedStyle: item.namedStyle });
                            }}
                          >
                            {item.label}
                          </MenuItem>
                        ))}
                      </MenuPanel>
                    )}
                  >
                    <button type="button" className="doc-ribbon__style-more" onMouseDown={keepSelection} aria-label="更多样式" title="展开全部样式" disabled={!canEdit || !props.actionContext.hasActiveBlock}>
                      <RibbonIcon name="chevron-down" size={10} />
                    </button>
                  </Popover>
                </div>

                <div className="doc-ribbon__rows doc-ribbon__rows--text">
                  <button
                    type="button"
                    className={`doc-ribbon__text-row-btn${props.stylesPaneOpen ? " is-active" : ""}`}
                    onMouseDown={keepSelection}
                    onClick={props.onToggleStylesPane}
                  >
                    <RibbonIcon name="styles-pane" size={14} /><span>样式窗格</span>
                  </button>
                  <Popover
                    open={fullAdjustHomeOpen}
                    onOpenChange={setFullAdjustHomeOpen}
                    placement="bottom-start"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={renderFullDocAdjustMenu(() => setFullAdjustHomeOpen(false))}
                  >
                    <button type="button" className="doc-ribbon__text-row-btn" disabled={!canEdit} aria-haspopup="menu" {...adjustmentTrigger} aria-expanded={fullAdjustHomeOpen}>
                      <RibbonIcon name="full-adjust" size={14} /><span>全文调整</span><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </button>
                  </Popover>
                </div>
              </div>

              {/* Group 6: 生成图片/PDF转换 + 快捷工具/插件 (unified single group just like Tencent Docs!) */}
              <div className="doc-ribbon__group doc-ribbon__group--paired" role="group" aria-label="转换与快捷工具">
                <div className="doc-ribbon__rows doc-ribbon__rows--text">
                  <button type="button" className="doc-ribbon__text-row-btn" onClick={props.onGenerateLongImage}>
                    <RibbonIcon name="gen-image" size={14} /><span>生成图片</span>
                  </button>
                  <Popover
                    open={pdfHomeOpen}
                    onOpenChange={setPdfHomeOpen}
                    placement="bottom-start"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={renderPdfConvertMenu(() => setPdfHomeOpen(false))}
                  >
                    <button type="button" className="doc-ribbon__text-row-btn" aria-haspopup="menu" aria-expanded={pdfHomeOpen}>
                      <RibbonIcon name="pdf-convert" size={14} /><span>PDF转换</span><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </button>
                  </Popover>
                </div>

                <div className="doc-ribbon__rows doc-ribbon__rows--text">
                  <Popover
                    open={quickToolsHomeOpen}
                    onOpenChange={setQuickToolsHomeOpen}
                    placement="bottom-start"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={renderQuickToolsMenu(() => setQuickToolsHomeOpen(false))}
                  >
                    <button type="button" className="doc-ribbon__text-row-btn" aria-haspopup="menu" aria-expanded={quickToolsHomeOpen}>
                      <RibbonIcon name="quick-tools" size={14} /><span>快捷工具</span><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </button>
                  </Popover>
                  <Popover
                    open={pluginsHomeOpen}
                    onOpenChange={setPluginsHomeOpen}
                    placement="bottom-start"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={renderPluginsMenu(() => setPluginsHomeOpen(false))}
                  >
                    <button type="button" className="doc-ribbon__text-row-btn" aria-haspopup="menu" aria-expanded={pluginsHomeOpen}>
                      <RibbonIcon name="plugins" size={14} /><span>插件</span><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </button>
                  </Popover>
                </div>
              </div>

              {/* Group 7: 打印 (REAL Printer Icon!) */}
              <div className="doc-ribbon__group" role="group" aria-label="打印">
                <RibbonBigBtn icon="printer" label="打印" title="打印 / 另存为 PDF" onClick={props.onPrintPdf} />
              </div>
            </div>
          )}

          {/* ── TAB 2: 插入 (1:1 with Tencent Docs Tab 2) ────────────────────── */}
          {tab === "insert" && (
            <div className="doc-ribbon__strip doc-ribbon__strip--dense">
              <div className="doc-ribbon__group" role="group" aria-label="媒体">
                <Popover
                  open={imageDropOpen}
                  onOpenChange={setImageDropOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="插入图片">
                      <MenuItem icon={<RibbonIcon name="gen-image" size={14} />} onClick={() => { setImageDropOpen(false); imageInputRef.current?.click(); }}>从本地上传图片</MenuItem>
                      <MenuItem icon={<RibbonIcon name="image-to-doc" size={14} />} onClick={() => { setImageDropOpen(false); props.onOpenOcr(); }}>图片转文字 (OCR)</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="图片" aria-haspopup="menu" aria-expanded={imageDropOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="gen-image" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">图片</span>
                  </button>
                </Popover>
                <RibbonBigBtn icon="video" label="视频" title="从本地插入视频（最大 32 MiB）" disabled={!insertAllowed} onClick={() => videoInputRef.current?.click()} />
                <RibbonBigBtn icon="web-embed" label="在线视频" title="粘贴视频网址" disabled={!insertAllowed} onClick={() => props.onInsertWebEmbed("在线视频", "")} />
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="对象与组件">
                <Popover
                  open={shapeDropOpen}
                  onOpenChange={setShapeDropOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <ShapeGallery name="插入形状" choose={kind => { setShapeDropOpen(false); props.onInsertShape(kind); }} />
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="形状" aria-haspopup="menu" aria-expanded={shapeDropOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="shapes" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">形状</span>
                  </button>
                </Popover>

                <RibbonBigBtn icon="link" label="链接" title="文字链接 (⌘K)" disabled={!insertAllowed} onClick={props.onOpenInlineLink} />
                <Popover
                  open={tableInsertOpen}
                  onOpenChange={setTableInsertOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <div className="doc-table-grid-pop" role="menu" aria-label="插入表格网格">
                      <div className="doc-table-grid-pop__head">插入表格：{tableHover.r} × {tableHover.c}</div>
                      <div className="doc-table-grid-pop__grid">
                        {Array.from({ length: 6 * 8 }, (_, idx) => {
                          const r = Math.floor(idx / 8) + 1;
                          const c = (idx % 8) + 1;
                          const active = r <= tableHover.r && c <= tableHover.c;
                          return (
                            <button
                              key={`${r}-${c}`}
                              type="button"
                              aria-label={`${r} 行 ${c} 列`}
                              className={`doc-table-grid-pop__cell${active ? " is-active" : ""}`}
                              onMouseEnter={() => setTableHover({ r, c })}
                              onClick={() => {
                                setTableInsertOpen(false);
                                props.actionContext.onInsertTable(r, c);
                              }}
                            />
                          );
                        })}
                      </div>
                    </div>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="表格" aria-haspopup="menu" aria-expanded={tableInsertOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="table" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">表格</span>
                  </button>
                </Popover>

                <Popover
                  open={textboxDropOpen}
                  onOpenChange={setTextboxDropOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="插入文本框">
                      <WordArtPicker area="插入文本框" choose={textWarp=>{setTextboxDropOpen(false);props.onInsertTextbox({textWarp});}} />
                      {boxes.map(([label, value]) => (
                          <MenuItem key={label} onClick={() => { setTextboxDropOpen(false); props.onInsertTextbox(value); }}>{label}</MenuItem>
                        ))}
                      </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="文本框" aria-haspopup="menu" aria-expanded={textboxDropOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="textbox" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">文本框</span>
                  </button>
                </Popover>

                <RibbonBigBtn icon="code" label="代码块" disabled={!insertAllowed} onClick={props.onInsertCode} />
                <RibbonBigBtn icon="toc" label="目录" disabled={!insertAllowed} onClick={props.onInsertToc} />
                <RibbonBigBtn icon="bookmark" label="书签" onClick={() => props.onToggleReferences("bookmark")} />

                <Popover
                  open={formulaOpen}
                  onOpenChange={setFormulaOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--feature" role="menu" aria-label="插入公式">
                      <MenuItem icon={<Icon name="plus" />} onClick={() => { setFormulaOpen(false); props.onInsertFormula(); }}>插入新公式（LaTeX）</MenuItem>
                      <MenuSeparator />
                      <MenuSectionTitle>常用内置公式</MenuSectionTitle>
                      {BUILTIN_FORMULAS.map((f) => (
                        <MenuItem key={f.id} onClick={() => { setFormulaOpen(false); props.onInsertFormula(f.latex); }}>{f.label}</MenuItem>
                      ))}
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="公式" aria-haspopup="menu" aria-expanded={formulaOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="formula-pi" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">公式</span>
                  </button>
                </Popover>

                <Popover
                  open={symbolOpen}
                  onOpenChange={setSymbolOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--symbol-picker"
                  content={<SymbolPickerPopover onSelect={props.onInsertSymbol} onClose={() => setSymbolOpen(false)} />}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="符号">
                    <span className="doc-ribbon__big-top"><RibbonIcon name="symbol-omega" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">符号</span>
                  </button>
                </Popover>

                <RibbonBigBtn icon="signature" label="电子签名" disabled={!insertAllowed} onClick={props.onInsertSignature} />
                <RibbonBigBtn icon="countdown" label="倒计时" disabled={!insertAllowed} onClick={props.onInsertCountdown} />
              </div>

              {/* Group 3: 2x2 stack 分隔线/分隔符 + 页码/脚注 */}
              <div className="doc-ribbon__group doc-ribbon__group--paired" role="group" aria-label="分隔与页码脚注">
                <div className="doc-ribbon__rows doc-ribbon__rows--text">
                  <Popover
                    open={dividerInsertOpen}
                    onOpenChange={setDividerInsertOpen}
                    placement="bottom-start"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={renderDividerMenu(() => setDividerInsertOpen(false))}
                  >
                    <button type="button" className="doc-ribbon__text-row-btn" disabled={!insertAllowed} aria-haspopup="menu" aria-expanded={dividerInsertOpen}>
                      <RibbonIcon name="divider-lines" size={14} /><span>分隔线</span><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </button>
                  </Popover>
                  <Popover
                    open={breakInsertOpen}
                    onOpenChange={setBreakInsertOpen}
                    placement="bottom-start"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={(
                      <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="分隔符">
                        <MenuItem onClick={() => { setBreakInsertOpen(false); props.onInsertPageBreak(); }}>分页符 (⌘↵)</MenuItem>
                        <MenuItem onClick={() => { setBreakInsertOpen(false); props.onInsertDivider("default"); }}>水平分隔线</MenuItem>
                      {(Object.keys(breaks) as (keyof typeof breaks)[]).map(kind => (
                        <MenuItem key={kind} onClick={() => { setBreakInsertOpen(false); props.onInsertSectionBreak(kind); }}>{breaks[kind]}</MenuItem>
                      ))}
                      </MenuPanel>
                    )}
                  >
                    <button type="button" className="doc-ribbon__text-row-btn" disabled={!insertAllowed} aria-haspopup="menu" aria-expanded={breakInsertOpen}>
                      <RibbonIcon name="page-break" size={14} /><span>分隔符</span><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </button>
                  </Popover>
                </div>
                <div className="doc-ribbon__rows doc-ribbon__rows--text">
                  <Popover
                    open={pageNumInsertOpen}
                    onOpenChange={setPageNumInsertOpen}
                    placement="bottom-start"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={(
                      <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="页码设置">
                        <MenuItem onClick={() => { setPageNumInsertOpen(false); props.onTogglePageSemantics(); }}>页眉页脚与页码设置</MenuItem>
                      </MenuPanel>
                    )}
                  >
                    <button type="button" className="doc-ribbon__text-row-btn" aria-haspopup="menu" aria-expanded={pageNumInsertOpen}>
                      <RibbonIcon name="page-number" size={14} /><span>页码</span><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </button>
                  </Popover>
                  <Popover
                    open={footnoteInsertOpen}
                    onOpenChange={setFootnoteInsertOpen}
                    placement="bottom-start"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={(
                      <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="脚注尾注">
                        <MenuItem onClick={() => { setFootnoteInsertOpen(false); props.onInsertQuickNote("footnote"); }}>插入脚注</MenuItem>
                        <MenuItem onClick={() => { setFootnoteInsertOpen(false); props.onInsertQuickNote("endnote"); }}>插入尾注</MenuItem>
                        <MenuItem onClick={() => { setFootnoteInsertOpen(false); props.onTogglePageSemantics("notes"); }}>管理脚注与尾注</MenuItem>
                      </MenuPanel>
                    )}
                  >
                    <button type="button" className="doc-ribbon__text-row-btn" disabled={!canEdit} aria-label="脚注" aria-haspopup="menu" aria-expanded={footnoteInsertOpen}>
                      <RibbonIcon name="footnote" size={14} /><span>脚注</span><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </button>
                  </Popover>
                </div>
              </div>

              {/* Group 4: Diagrams */}
              <div className="doc-ribbon__group" role="group" aria-label="图示">
                <RibbonBigBtn icon="mindmap" label="思维导图" title="插入新建或已有的思维导图" disabled={!insertAllowed} onClick={() => props.onOpenLinkedDiagram("mindmap")} />
                <RibbonBigBtn icon="flowchart" label="流程图" title="插入新建流程图或已有白板" disabled={!insertAllowed} onClick={() => props.onOpenLinkedDiagram("whiteboard")} />
              </div>

              {/* Group 5: Files */}
              <div className="doc-ribbon__group" role="group" aria-label="文件">
                <RibbonBigBtn icon="cloud-doc" label="在线文档" disabled={!insertAllowed} onClick={props.onInsertOnlineDocument} />
                <RibbonBigBtn icon="cloud-file" label="云文件" title="插入云文件或微云分享链接" disabled={!insertAllowed} onClick={props.onInsertCloudFile} />
                <RibbonBigBtn icon="link" label="链接卡片" disabled={!insertAllowed} onClick={props.actionContext.onLink} />
                <RibbonBigBtn icon="local-file" label="本地文件" disabled={!insertAllowed} onClick={() => attachmentInputRef.current?.click()} />
              </div>

              {/* Group 6: Web Embed */}
              <div className="doc-ribbon__group" role="group" aria-label="嵌入网页">
                <Popover
                  open={webEmbedOpen}
                  onOpenChange={setWebEmbedOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="嵌入网页">
                      <MenuSectionTitle>嵌入外部网页卡片</MenuSectionTitle>
                      <MenuItem onClick={() => { setWebEmbedOpen(false); props.onInsertWebEmbed("哔哩哔哩", "https://www.bilibili.com"); }}>哔哩哔哩</MenuItem>
                      <MenuItem onClick={() => { setWebEmbedOpen(false); props.onInsertWebEmbed("Figma 设计稿", "https://www.figma.com"); }}>Figma 设计稿</MenuItem>
                      <MenuItem onClick={() => { setWebEmbedOpen(false); props.onInsertWebEmbed("GitHub 仓库", "https://github.com"); }}>GitHub 仓库</MenuItem>
                      <MenuItem onClick={() => { setWebEmbedOpen(false); props.actionContext.onLink(); }}>自定义网页地址…</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="嵌入网页" aria-haspopup="menu" aria-expanded={webEmbedOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="web-embed" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">嵌入网页</span>
                  </button>
                </Popover>
              </div>

              {/* Group 7: 内容块 / 文档控件 / 更多 */}
              <div className="doc-ribbon__group" role="group" aria-label="智能内容块">
                <Popover
                  open={templateOpen}
                  onOpenChange={setTemplateOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--feature" role="menu" aria-label="内容块模板">
                      <MenuSectionTitle>常用场景内容块</MenuSectionTitle>
                      {CONTENT_TEMPLATES.map((tpl) => (
                        <MenuItem key={tpl.id} icon={<RibbonIcon name="content-block" size={14} />} onClick={() => { setTemplateOpen(false); props.onInsertTemplate(tpl.id); }}>
                          {tpl.title}
                        </MenuItem>
                      ))}
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="内容块模板" aria-haspopup="menu" aria-expanded={templateOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="content-block" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">内容块</span>
                  </button>
                </Popover>

                <Popover
                  open={controlOpen}
                  onOpenChange={setControlOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="文档控件">
                      <MenuSectionTitle>交互式文档控件</MenuSectionTitle>
                      {controls.map(([label, value]) => (
                          <MenuItem key={label} onClick={() => { setControlOpen(false); props.onInsertDocControl(value); }}>{label}</MenuItem>
                        ))}
                      </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="文档控件" aria-haspopup="menu" aria-expanded={controlOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="doc-control" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">文档控件</span>
                  </button>
                </Popover>

                <RibbonBigBtn icon="new-comment" label="批注" onClick={props.onNewComment} />
                <Popover
                  open={moreInsertOpen}
                  onOpenChange={setMoreInsertOpen}
                  placement="bottom-end"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="更多插入项">
                      <MenuItem icon={<RibbonIcon name="quote" size={14} />} onClick={() => { setMoreInsertOpen(false); props.onInsertQuote(); }}>引用块</MenuItem>
                      <MenuItem icon={<RibbonIcon name="callout" size={14} />} onClick={() => { setMoreInsertOpen(false); props.onInsertCallout(); }}>高亮块</MenuItem>
                      <MenuItem icon={<RibbonIcon name="todo" size={14} />} onClick={() => { setMoreInsertOpen(false); props.onInsertTodo(); }}>待办事项</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="更多插入" aria-haspopup="menu" aria-expanded={moreInsertOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="more-dots" size={19} /></span>
                    <span className="doc-ribbon__big-label">更多</span>
                  </button>
                </Popover>
              </div>
            </div>
          )}

          {/* ── TAB 3: 页面 (1:1 with Tencent Docs Tab 3) ────────────────────── */}
          {tab === "page" && (
            <div className="doc-ribbon__strip">
              <div className="doc-ribbon__group" role="group" aria-label="页边距与纸张">
                <Popover
                  open={marginOpen}
                  onOpenChange={setMarginOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="页边距">
                      <MenuSectionTitle>页边距预设</MenuSectionTitle>
                      {MARGIN_PRESETS.map((preset) => (
                        <MenuItem
                          key={preset.id}
                          onClick={() => {
                            setMarginOpen(false);
                            props.onPageSetupChange({
                              marginTop: preset.top,
                              marginRight: preset.right,
                              marginBottom: preset.bottom,
                              marginLeft: preset.left,
                            });
                          }}
                        >
                          {preset.label}（上下 {marginCm(preset.top)}、左右 {marginCm(preset.left)} 厘米）
                        </MenuItem>
                      ))}
                      <MenuItem
                        onClick={() => {
                          setMarginOpen(false);
                          props.onPageSetupChange({
                            marginTop: GB9704_PAGE_SETUP.marginTop,
                            marginRight: GB9704_PAGE_SETUP.marginRight,
                            marginBottom: GB9704_PAGE_SETUP.marginBottom,
                            marginLeft: GB9704_PAGE_SETUP.marginLeft,
                          });
                        }}
                      >
                        公文国标（上37/下35/左28/右26mm）
                      </MenuItem>
                      <MenuItem onClick={() => { setMarginOpen(false); setPageSetupOpen(true); }}>自定义页边距</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" aria-label="页边距" aria-haspopup="menu" aria-expanded={marginOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="margins" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">页边距</span>
                  </button>
                </Popover>

                <Popover
                  open={paperSizeOpen}
                  onOpenChange={setPaperSizeOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--feature" role="menu" aria-label="页面大小">
                      <MenuSectionTitle>纸张规格</MenuSectionTitle>
                      {PAPER_SIZES.map((paper) => {
                        const active = paperId === paper.id;
                        return (
                          <MenuItem
                            key={paper.id}
                            icon={active ? <Icon name="check" /> : undefined}
                            onClick={() => {
                              setPaperSizeOpen(false);
                              props.onPageSetupChange(landscape
                                ? { width: paper.height, height: paper.width }
                                : { width: paper.width, height: paper.height });
                            }}
                          >
                            {paper.label}
                          </MenuItem>
                        );
                      })}
                      <MenuItem onClick={() => { setPaperSizeOpen(false); setPageSetupOpen(true); }}>自定义页面大小</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" aria-label="页面大小" aria-haspopup="menu" aria-expanded={paperSizeOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="paper-size" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">页面大小</span>
                  </button>
                </Popover>

                <Popover
                  open={orientationOpen}
                  onOpenChange={setOrientationOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="页面方向">
                      <MenuItem icon={!landscape ? <Icon name="check" /> : undefined} onClick={() => { setOrientationOpen(false); if (landscape) props.onPageSetupChange({ width: props.pageSetup.height, height: props.pageSetup.width }); }}>纵向</MenuItem>
                      <MenuItem icon={landscape ? <Icon name="check" /> : undefined} onClick={() => { setOrientationOpen(false); if (!landscape) props.onPageSetupChange({ width: props.pageSetup.height, height: props.pageSetup.width }); }}>横向</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button
                    type="button"
                    className={`doc-ribbon__big-btn${landscape ? " is-active" : ""}`}
                    aria-label="页面方向"
                    title={landscape ? "当前为横向页面，点击可切换纵向" : "当前为纵向页面，点击可切换横向"}
                    aria-haspopup="menu"
                    aria-expanded={orientationOpen}
                  >
                    <span className="doc-ribbon__big-top"><RibbonIcon name="orientation" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">{landscape ? "横向" : "页面方向"}</span>
                  </button>
                </Popover>
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="页码页眉与分隔符">
                <Popover
                  open={pageNumPageOpen}
                  onOpenChange={setPageNumPageOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="页码">
                      <MenuItem onClick={() => { setPageNumPageOpen(false); props.onTogglePageSemantics("headerFooter", "number"); }}>设置页脚页码</MenuItem>
                      <MenuItem onClick={() => { setPageNumPageOpen(false); props.onOpenPreview(); }}>预览分页页码</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className={`doc-ribbon__big-btn${props.pageSemanticsOpen ? " is-active" : ""}`} aria-label="页码" aria-haspopup="menu" aria-expanded={pageNumPageOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="page-number" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">页码</span>
                  </button>
                </Popover>

                <Popover
                  open={headerFooterOpen}
                  onOpenChange={setHeaderFooterOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="页眉页脚">
                      <MenuItem onClick={() => { setHeaderFooterOpen(false); props.onTogglePageSemantics("headerFooter", "header"); }}>插入 / 编辑页眉</MenuItem>
                      <MenuItem onClick={() => { setHeaderFooterOpen(false); props.onTogglePageSemantics("headerFooter", "footer"); }}>插入 / 编辑页脚</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className={`doc-ribbon__big-btn${props.pageSemanticsOpen ? " is-active" : ""}`} aria-label="页眉页脚" aria-haspopup="menu" aria-expanded={headerFooterOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="header-footer" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">页眉页脚</span>
                  </button>
                </Popover>

                <Popover
                  open={breakPageOpen}
                  onOpenChange={setBreakPageOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="分隔符">
                      <MenuItem onClick={() => { setBreakPageOpen(false); props.onInsertPageBreak(); }}>分页符 (⌘↵)</MenuItem>
                      <MenuItem onClick={() => { setBreakPageOpen(false); props.onInsertDivider("default"); }}>水平分隔线</MenuItem>
                      {(Object.keys(breaks) as (keyof typeof breaks)[]).map(kind => (
                        <MenuItem key={kind} onClick={() => { setBreakPageOpen(false); props.onInsertSectionBreak(kind); }}>{breaks[kind]}</MenuItem>
                      ))}
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="分隔符" aria-haspopup="menu" aria-expanded={breakPageOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="page-break" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">分隔符</span>
                  </button>
                </Popover>
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="大纲书签标尺">
                <Popover
                  open={outlinePageOpen}
                  onOpenChange={setOutlinePageOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="大纲">
                      <MenuItem icon={props.tocOpen ? <Icon name="check" /> : undefined} onClick={() => { setOutlinePageOpen(false); props.onToggleToc(); }}>显示侧边大纲</MenuItem>
                      <MenuItem onClick={() => { setOutlinePageOpen(false); props.onInsertToc(); }}>正文插入目录块</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className={`doc-ribbon__big-btn${props.tocOpen ? " is-active" : ""}`} aria-label="大纲" aria-haspopup="menu" aria-expanded={outlinePageOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="outline" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">大纲</span>
                  </button>
                </Popover>
                <RibbonBigBtn icon="bookmark" label="书签" active={props.referencesOpen} onClick={() => props.onToggleReferences("bookmark")} />
                <RibbonBigBtn icon="ruler" label="标尺" title={props.paginated ? "标尺" : "请先在视图中选择分页视图"} disabled={!props.paginated} active={props.paginated && props.rulerVisible} onClick={props.onToggleRuler} />
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="分栏">
                <Popover
                  open={columnsOpen}
                  onOpenChange={setColumnsOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="分栏">
                      <MenuItem onClick={() => { setColumnsOpen(false); props.onTogglePageSemantics("headerFooter"); }}>本节分栏设置</MenuItem>
                      {canEdit && props.onSpanColumns && <MenuItem onClick={() => { setColumnsOpen(false); props.onSpanColumns?.(); }}>所选图表跨栏显示</MenuItem>}
                      <MenuSectionTitle>全文分栏排版</MenuSectionTitle>
                      {(Object.keys(COLUMN_OPTIONS) as ColumnPreset[]).map((cols) => (
                        <MenuItem
                          key={cols}
                          icon={props.sheetColumns === cols ? <Icon name="check" /> : undefined}
                          onClick={() => { setColumnsOpen(false); props.onSheetColumnsChange(cols); }}
                        >
                          {COLUMN_OPTIONS[cols]}
                        </MenuItem>
                      ))}
                      <MenuItem disabled={!canEdit} icon={typeof props.sheetColumns === "object" ? <Icon name="check"/> : undefined}
                        onClick={()=>{setColumnsOpen(false);setCustomColumns(true);}}>自定义分栏</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className={`doc-ribbon__big-btn${props.sheetColumns !== "single" ? " is-active" : ""}`} aria-label="分栏" aria-haspopup="menu" aria-expanded={columnsOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="columns" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">分栏</span>
                  </button>
                </Popover>
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="水印底纹与页面设置">
                <RibbonBigBtn icon="watermark" label="水印" active={props.watermarkEnabled} onClick={props.onOpenWatermark} />

                <Popover
                  open={shadingOpen}
                  onOpenChange={setShadingOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--toolbar-color"
                  content={(
                    <DocumentPageShadingPicker
                      value={props.pageShading}
                      onSelect={(color) => {
                        props.onPageShadingChange(color);
                        setShadingOpen(false);
                      }}
                    />
                  )}
                >
                  <button type="button" className={`doc-ribbon__big-btn${props.pageShading.toUpperCase() !== "#FFFFFF" ? " is-active" : ""}`} aria-label="页面底纹">
                    <span className="doc-ribbon__big-top"><RibbonIcon name="page-shading" size={19} /></span>
                    <span className="doc-ribbon__big-label">底纹</span>
                  </button>
                </Popover>

                <Popover
                  open={pageSetupOpen}
                  onOpenChange={setPageSetupOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--page-setup"
                  content={props.pageSetupPanel}
                >
                  <button type="button" className="doc-ribbon__big-btn" aria-label="页面设置">
                    <span className="doc-ribbon__big-top"><RibbonIcon name="page-settings" size={19} /></span>
                    <span className="doc-ribbon__big-label">页面设置</span>
                  </button>
                </Popover>
              </div>
            </div>
          )}

          {/* ── TAB 4: 引用 (1:1 with Tencent Docs Tab 4) ────────────────────── */}
          {tab === "references" && (
            <div className="doc-ribbon__strip">
              <div className="doc-ribbon__group" role="group" aria-label="目录">
                <RibbonBigBtn icon="toc" label="目录" disabled={!insertAllowed} onClick={props.onInsertToc} />
                {!props.hasToc && <RibbonBigBtn icon="toc-settings" label="自定义目录" disabled={!insertAllowed} onClick={props.onConfigureToc} />}
                <RibbonBigBtn icon="toc-update" label="更新目录" disabled={!insertAllowed || !props.hasToc} onClick={props.onUpdateToc} />
                <RibbonBigBtn icon="toc-settings" label="设置目录" disabled={!insertAllowed || !props.hasToc} onClick={props.onConfigureToc} />
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="脚注">
                <RibbonBigBtn icon="footnote" label="插入脚注" disabled={!canEdit} onClick={() => props.onInsertQuickNote("footnote")} />
                <div className="doc-ribbon__rows doc-ribbon__rows--text">
                  <button type="button" className="doc-ribbon__text-row-btn" onClick={() => props.onNavigateNote("footnote", -1)}>
                    <RibbonIcon name="prev-note" size={14} /><span>上一条脚注</span>
                  </button>
                  <button type="button" className="doc-ribbon__text-row-btn" onClick={() => props.onNavigateNote("footnote", 1)}>
                    <RibbonIcon name="next-note" size={14} /><span>下一条脚注</span>
                  </button>
                </div>
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="尾注">
                <RibbonBigBtn icon="endnote" label="插入尾注" disabled={!canEdit} onClick={() => props.onInsertQuickNote("endnote")} />
                <div className="doc-ribbon__rows doc-ribbon__rows--text">
                  <button type="button" className="doc-ribbon__text-row-btn" onClick={() => props.onNavigateNote("endnote", -1)}>
                    <RibbonIcon name="prev-note" size={14} /><span>上一条尾注</span>
                  </button>
                  <button type="button" className="doc-ribbon__text-row-btn" onClick={() => props.onNavigateNote("endnote", 1)}>
                    <RibbonIcon name="next-note" size={14} /><span>下一条尾注</span>
                  </button>
                </div>
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="分隔线">
                <Popover
                  open={dividerRefOpen}
                  onOpenChange={setDividerRefOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={renderDividerMenu(() => setDividerRefOpen(false))}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="分隔线" aria-haspopup="menu" aria-expanded={dividerRefOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="divider-lines" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">分隔线</span>
                  </button>
                </Popover>
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="题注与交叉引用">
                <RibbonBigBtn icon="caption" label="题注" active={props.referencesOpen} onClick={() => props.onToggleReferences("caption")} />
                <RibbonBigBtn icon="bookmark" label="书签引用" active={props.referencesOpen} onClick={() => props.onToggleReferences("bookmark")} />
              </div>
            </div>
          )}

          {/* ── TAB 5: 审阅 (1:1 with Tencent Docs Tab 5) ────────────────────── */}
          {tab === "review" && (
            <div className="doc-ribbon__strip">
              <div className="doc-ribbon__group" role="group" aria-label="统计与批注">
                <RibbonBigBtn icon="word-count" label="字数统计" onClick={props.onOpenWordStats} />
                <RibbonBigBtn icon="new-comment" label="新建批注" onClick={props.onNewComment} />
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="标记显示">
                <Popover
                  open={showMarkupOpen}
                  onOpenChange={setShowMarkupOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="显示标记">
                      <MenuItem icon={props.reviewOpen ? <Icon name="check" /> : undefined} onClick={() => { setShowMarkupOpen(false); props.onToggleReview(); }}>显示批注与修订面板</MenuItem>
                      <MenuItem aria-label="显示智能纠错建议" aria-description={props.proofreadIssueCount + " 条建议"} icon={props.proofreadOpen ? <Icon name="check" /> : undefined} onClick={() => { setShowMarkupOpen(false); props.onToggleProofread(); }}>显示智能纠错建议 ({props.proofreadIssueCount})</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className={`doc-ribbon__big-btn${props.reviewOpen ? " is-active" : ""}`} aria-label="显示标记" aria-haspopup="menu" aria-expanded={showMarkupOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="show-markup" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">显示标记</span>
                  </button>
                </Popover>
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="修订控制">
                <RibbonBigBtn icon="track-changes" label="修订模式" disabled={props.readOnlyGuard || !!props.protectionLabel} active={props.trackChangesMode} onClick={props.onToggleTrackChanges} />
                <Popover
                  open={markupOptOpen}
                  onOpenChange={setMarkupOptOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="标记选项">
                      <MenuItem icon={props.markupViewMode === "all" ? <Icon name="check" /> : undefined} onClick={() => { setMarkupOptOpen(false); props.onMarkupViewModeChange("all"); }}>显示标记的最终状态</MenuItem>
                      <MenuItem icon={props.markupViewMode === "final" ? <Icon name="check" /> : undefined} onClick={() => { setMarkupOptOpen(false); props.onMarkupViewModeChange("final"); }}>最终状态（隐藏批注）</MenuItem>
                      <MenuItem icon={props.markupViewMode === "original" ? <Icon name="check" /> : undefined} onClick={() => { setMarkupOptOpen(false); props.onMarkupViewModeChange("original"); }}>原始状态</MenuItem>
                      <MenuItem onClick={() => { setMarkupOptOpen(false); props.onMarkupViewModeChange("compare"); }}>并排对照</MenuItem>
                      <MenuItem onClick={() => { setMarkupOptOpen(false); props.onOpenHistory(); }}>显示原始历史版本</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" aria-label="标记选项" aria-haspopup="menu" aria-expanded={markupOptOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="markup-options" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">标记选项</span>
                  </button>
                </Popover>

                <Popover
                  open={acceptOpen}
                  onOpenChange={setAcceptOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="接受修订">
                      <MenuItem onClick={() => { setAcceptOpen(false); props.onOpenReview(); }}>在审阅面板中接受修订</MenuItem>
                      <MenuItem onClick={() => { setAcceptOpen(false); props.onOpenProofread(); }}>打开智能纠错一键修复</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" aria-label="接受" aria-haspopup="menu" aria-expanded={acceptOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="accept-change" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">接受</span>
                  </button>
                </Popover>

                <Popover
                  open={rejectOpen}
                  onOpenChange={setRejectOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="拒绝修订">
                      <MenuItem onClick={() => { setRejectOpen(false); props.onOpenReview(); }}>在审阅面板中拒绝修订</MenuItem>
                      <MenuItem onClick={() => { setRejectOpen(false); props.onOpenHistory(); }}>查看历史快照回退</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" aria-label="拒绝" aria-haspopup="menu" aria-expanded={rejectOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="reject-change" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">拒绝</span>
                  </button>
                </Popover>

                <RibbonBigBtn icon="prev-change" label="上一条" disabled={!props.canNavigateReview} onClick={() => props.onNavigateReview(-1)} />
                <RibbonBigBtn icon="next-change" label="下一条" disabled={!props.canNavigateReview} onClick={() => props.onNavigateReview(1)} />
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="纠错与保护">
                <RibbonBigBtn icon="proofread" label="智能纠错" active={props.proofreadOpen} badge={props.proofreadIssueCount} onClick={props.onToggleProofread} />
                <RibbonBigBtn icon="restrict-edit" label={props.protectionLabel ? "查看保护" : props.readOnlyGuard ? "解除保护" : "限制编辑"} title="设置文档保护或切换本窗口只读" active={props.readOnlyGuard} onClick={props.onToggleReadOnlyGuard} />
              </div>
            </div>
          )}

          {/* ── TAB 6: 视图 (1:1 with Tencent Docs Tab 6) ────────────────────── */}
          {tab === "view" && (
            <div className="doc-ribbon__strip">
              <div className="doc-ribbon__group" role="group" aria-label="页面视图">
                <RibbonBigBtn icon="fullscreen" label="全屏模式" active={props.focusMode} onClick={props.onToggleFocusMode} />
                <RibbonBigBtn icon="web-layout" label="Web版式" active={props.layoutMode === "wide"} onClick={() => props.onLayoutModeChange("wide")} />
                <RibbonBigBtn icon="continuous-view" label="连页视图" active={!props.paginated && props.layoutMode === "page"} onClick={() => props.onLayoutModeChange("page")} />
                <RibbonBigBtn icon="paginated-view" label="分页视图" active={props.paginated} onClick={() => props.onLayoutModeChange("paged")} />
                <RibbonBigBtn icon="printer" label="分页预览" onClick={props.onOpenPreview} />
                <Popover
                  open={outlineViewOpen}
                  onOpenChange={setOutlineViewOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="大纲与辅助线">
                      <MenuItem icon={props.tocOpen ? <Icon name="check" /> : undefined} onClick={() => { setOutlineViewOpen(false); props.onToggleToc(); }}>显示文档大纲</MenuItem>
                      <MenuItem disabled={!props.paginated} icon={props.paginated && props.rulerVisible ? <Icon name="check" /> : undefined} onClick={() => { setOutlineViewOpen(false); props.onToggleRuler(); }}>显示水平和垂直标尺</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className={`doc-ribbon__big-btn${props.tocOpen ? " is-active" : ""}`} aria-label="大纲" aria-haspopup="menu" aria-expanded={outlineViewOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="outline" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">大纲</span>
                  </button>
                </Popover>
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="缩放">
                <Popover
                  open={zoomOpen}
                  onOpenChange={setZoomOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="显示比例">
                      {ZOOM_PRESETS.map((z) => (
                        <MenuItem key={z} icon={props.zoom === z ? <Icon name="check" /> : undefined} onClick={() => { setZoomOpen(false); props.onZoomChange(z); }}>
                          {z}%
                        </MenuItem>
                      ))}
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" aria-label="显示比例" aria-haspopup="menu" aria-expanded={zoomOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="zoom-pct" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">显示比例</span>
                  </button>
                </Popover>
                <RibbonBigBtn icon="zoom-100" label="显示100%" active={props.zoom === 100} onClick={() => props.onZoomChange(100)} />
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="演示">
                <RibbonBigBtn icon="present" label="开始演示" onClick={props.onStartPresentation} />
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="偏好设置">
                <RibbonBigBtn icon="preferences" label="偏好设置" onClick={props.onOpenPreferences} />
                <RibbonBigBtn icon="smart-invert" label="智能反色" active={props.decoration.inverted} title="切换深色纸张，保留图片原色" onClick={props.decoration.toggle} />
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="主题外观">
                <Popover
                  open={themeOpen}
                  onOpenChange={setThemeOpen}
                  placement="bottom-end"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel role="menu" aria-label="主题外观">
                      <MenuSectionTitle>主题外观</MenuSectionTitle>
                      {THEME_OPTIONS.map((option) => (
                        <MenuItem
                          key={option.id}
                          selected={currentTheme === option.id}
                          icon={(
                            <span
                              className="doc-theme-swatch"
                              style={{ background: option.swatch, borderColor: option.swatchBorder }}
                            />
                          )}
                          trailing={currentTheme === option.id ? <Icon name="check" /> : undefined}
                          onClick={() => {
                            if (props.onSelectTheme) props.onSelectTheme(option.id);
                            else props.onToggleTheme();
                            setThemeOpen(false);
                          }}
                        >
                          {option.label}
                        </MenuItem>
                      ))}
                    </MenuPanel>
                  )}
                >
                  <button
                    type="button"
                    className={`doc-ribbon__big-btn${currentTheme !== "office-light" ? " is-active" : ""}`}
                    aria-label={`主题外观：${THEME_LABELS[currentTheme]}`}
                    aria-haspopup="menu"
                    aria-expanded={themeOpen}
                    title={`选择配色（当前为${THEME_LABELS[currentTheme]}）`}
                  >
                    <span className="doc-ribbon__big-top">
                      <RibbonIcon name="theme" size={19} />
                      <RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                    </span>
                    <span className="doc-ribbon__big-label">{THEME_LABELS[currentTheme]}</span>
                  </button>
                </Popover>
              </div>
            </div>
          )}

          {/* ── TAB 7: 效率工具 (1:1 with Tencent Docs Tab 7) ────────────────── */}
          {tab === "tools" && (
            <div className="doc-ribbon__strip">
              <div className="doc-ribbon__group" role="group" aria-label="智能助手">
                <RibbonBigBtn icon="proofread" label="智能纠错" active={props.proofreadOpen} badge={props.proofreadIssueCount} onClick={props.onToggleProofread} />
                <RibbonBigBtn icon="translate" label="智能翻译" active={props.translateOpen} onClick={props.onToggleTranslate} />
                <RibbonBigBtn icon="markdown" label="Markdown" active={props.markdownEnabled} onClick={props.onToggleMarkdown} />
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="转换导出">
                <RibbonBigBtn icon="gen-image" label="生成图片" onClick={props.onGenerateLongImage} />
                <Popover
                  open={pdfToolsOpen}
                  onOpenChange={setPdfToolsOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={renderPdfConvertMenu(() => setPdfToolsOpen(false))}
                >
                  <button type="button" className="doc-ribbon__big-btn" aria-label="PDF转换" aria-haspopup="menu" aria-expanded={pdfToolsOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="pdf-convert" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">PDF转换</span>
                  </button>
                </Popover>
                <RibbonBigBtn icon="image-to-doc" label="图片转文档" disabled={!insertAllowed} onClick={props.onOpenOcr} />
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="简历助手">
                <RibbonBigBtn icon="resume" label="简历助手" disabled={!insertAllowed} onClick={() => props.onInsertTemplate("resume")} />
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="全文调整">
                <Popover
                  open={fullAdjustToolsOpen}
                  onOpenChange={setFullAdjustToolsOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={renderFullDocAdjustMenu(() => setFullAdjustToolsOpen(false))}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!canEdit} aria-label="全文调整" aria-haspopup="menu" {...adjustmentTrigger} aria-expanded={fullAdjustToolsOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="full-adjust" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">全文调整</span>
                  </button>
                </Popover>
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="快捷工具与插件">
                <Popover
                  open={quickToolsTabOpen}
                  onOpenChange={setQuickToolsTabOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={renderQuickToolsMenu(() => setQuickToolsTabOpen(false))}
                >
                  <button type="button" className="doc-ribbon__big-btn" aria-label="快捷工具" aria-haspopup="menu" aria-expanded={quickToolsTabOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="quick-tools" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">快捷工具</span>
                  </button>
                </Popover>

                <Popover
                  open={pluginsToolsOpen}
                  onOpenChange={setPluginsToolsOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={renderPluginsMenu(() => setPluginsToolsOpen(false))}
                >
                  <button type="button" className="doc-ribbon__big-btn" aria-label="插件" aria-haspopup="menu" aria-expanded={pluginsToolsOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="plugins" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">插件</span>
                  </button>
                </Popover>
              </div>
            </div>
          )}

          {tab === "convert" && (
            <div className="doc-ribbon__strip">
              <div className="doc-ribbon__group" role="group" aria-label="文档转换">
                <RibbonBigBtn icon="gen-image" label="生成图片" onClick={props.onGenerateLongImage} />
                <Popover open={pdfConvertTabOpen} onOpenChange={setPdfConvertTabOpen}
                  placement="bottom-start" role="presentation" popupClassName="oo-overlay--menu"
                  content={renderPdfConvertMenu(() => setPdfConvertTabOpen(false))}>
                  <button type="button" className="doc-ribbon__big-btn" aria-label="PDF转换" aria-haspopup="menu" aria-expanded={pdfConvertTabOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="pdf-convert" size={19} /><RibbonIcon name="chevron-down" size={9} /></span>
                    <span className="doc-ribbon__big-label">PDF转换</span>
                  </button>
                </Popover>
                <RibbonBigBtn icon="printer" label="导出为PDF" title="通过打印另存为 PDF" onClick={props.onPrintPdf} />
                <RibbonBigBtn icon="image-to-doc" label="图片转文档" disabled={!insertAllowed} onClick={props.onOpenOcr} />
              </div>
              <div className="doc-ribbon__group doc-ribbon__group--paired" role="group" aria-label="批量处理图片">
                {modes.map(mode => <button key={mode} type="button" className="doc-ribbon__text-row-btn"
                  disabled={props.batchImagesPending} onClick={() => props.onBatchImages(mode)}>
                  <RibbonIcon name={imageIcons[mode]} size={14} /><span>{imageActions[mode]}</span>
                </button>)}
              </div>
              <div className="doc-ribbon__group" role="group" aria-label="模板与外观">
                <RibbonBigBtn icon="resume" label="简历助手" disabled={!insertAllowed} onClick={() => props.onInsertTemplate("resume")} />
                <QuickBackgrounds value={props.decoration} />
                <RibbonBigBtn icon="decoration" label="个性装扮" active={props.decorationOpen} onClick={props.onToggleDecoration} />
              </div>
            </div>
          )}

          {/* ── TAB 8: 公文助手 (1:1 with Tencent Docs Tab 8) ────────────────── */}
          {tab === "official" && (
            <div className="doc-ribbon__strip">
              <div className="doc-ribbon__group" role="group" aria-label="公文红头模板">
                <div className="doc-ribbon__official-gallery">
                  {OFFICIAL_DOC_TEMPLATES.map((tpl) => (
                    <button
                      key={tpl.id}
                      type="button"
                      className="doc-ribbon__official-card"
                      disabled={!insertAllowed}
                      title={`${tpl.title}：${tpl.subtitle}`}
                      onClick={() => props.onInsertOfficialTemplate(tpl.id)}
                    >
                      <span className="doc-ribbon__official-mini-head" />
                      <span className="doc-ribbon__official-mini-rule" />
                      <span className="doc-ribbon__official-title">{tpl.title}</span>
                    </button>
                  ))}
                  <Popover
                    open={officialGalleryMoreOpen}
                    onOpenChange={setOfficialGalleryMoreOpen}
                    placement="bottom-end"
                    role="presentation"
                    popupClassName="oo-overlay--menu"
                    content={(
                      <MenuPanel className="oo-menu-panel--feature" role="menu" aria-label="全部公文模板">
                        <MenuSectionTitle>GB/T 9704 标准公文套打</MenuSectionTitle>
                        {OFFICIAL_DOC_TEMPLATES.map((tpl) => (
                          <MenuItem key={tpl.id} onClick={() => { setOfficialGalleryMoreOpen(false); props.onInsertOfficialTemplate(tpl.id); }}>
                            {tpl.title} — {tpl.subtitle.split(" · ")[0]}
                          </MenuItem>
                        ))}
                      </MenuPanel>
                    )}
                  >
                    <button type="button" className="doc-ribbon__style-more" aria-label="展开公文模板" disabled={!insertAllowed}>
                      <RibbonIcon name="chevron-down" size={10} />
                    </button>
                  </Popover>
                </div>
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="版头与分隔线">
                <Popover
                  open={letterheadOpen}
                  onOpenChange={setLetterheadOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--feature" role="menu" aria-label="公文版头预设">
                      <MenuSectionTitle>插入红头版头（GB/T 9704）</MenuSectionTitle>
                      {OFFICIAL_LETTERHEADS.map((lh) => (
                        <MenuItem key={lh.id} onClick={() => { setLetterheadOpen(false); props.onInsertOfficialLetterhead(lh.id); }}>{lh.title}</MenuItem>
                      ))}
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="版头" aria-haspopup="menu" aria-expanded={letterheadOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="letterhead" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">版头</span>
                  </button>
                </Popover>

                <Popover
                  open={officialDividerOpen}
                  onOpenChange={setOfficialDividerOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--feature" role="menu" aria-label="公文分隔线">
                      <MenuSectionTitle>公文标准分隔线</MenuSectionTitle>
                      {OFFICIAL_DIVIDERS.map((div) => (
                        <MenuItem key={div.id} onClick={() => { setOfficialDividerOpen(false); props.onInsertOfficialDivider(div.id); }}>{div.title}</MenuItem>
                      ))}
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__big-btn" disabled={!insertAllowed} aria-label="分隔线" aria-haspopup="menu" aria-expanded={officialDividerOpen}>
                    <span className="doc-ribbon__big-top"><RibbonIcon name="divider-lines" size={19} /><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" /></span>
                    <span className="doc-ribbon__big-label">分隔线</span>
                  </button>
                </Popover>
              </div>

              <div className="doc-ribbon__group doc-ribbon__rows doc-ribbon__rows--text" role="group" aria-label="发文机关">
                <Popover
                  open={agencySingleOpen}
                  onOpenChange={setAgencySingleOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="单个发文机关">
                      <MenuItem onClick={() => { setAgencySingleOpen(false); props.onInsertOfficialAgency("single"); }}>插入单个发文机关与成文日期</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__text-row-btn" disabled={!insertAllowed} aria-haspopup="menu" aria-expanded={agencySingleOpen}>
                    <RibbonIcon name="agency-single" size={14} /><span>{OFFICIAL_AGENCIES[0].title}</span><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                  </button>
                </Popover>
                <Popover
                  open={agencyJointOpen}
                  onOpenChange={setAgencyJointOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="联合发文机关">
                      <MenuItem onClick={() => { setAgencyJointOpen(false); props.onInsertOfficialAgency("joint"); }}>插入联合发文机关与成文日期</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__text-row-btn" disabled={!insertAllowed} aria-haspopup="menu" aria-expanded={agencyJointOpen}>
                    <RibbonIcon name="agency-joint" size={14} /><span>{OFFICIAL_AGENCIES[1].title}</span><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                  </button>
                </Popover>
              </div>

              <div className="doc-ribbon__group doc-ribbon__rows doc-ribbon__rows--text" role="group" aria-label="版记">
                <Popover
                  open={colophonSingleOpen}
                  onOpenChange={setColophonSingleOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="单行版记">
                      <MenuItem onClick={() => { setColophonSingleOpen(false); props.onInsertOfficialColophon("single"); }}>插入单行版记（印发机关与日期）</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__text-row-btn" disabled={!insertAllowed} aria-haspopup="menu" aria-expanded={colophonSingleOpen}>
                    <RibbonIcon name="colophon-single" size={14} /><span>{OFFICIAL_COLOPHONS[0].title}</span><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                  </button>
                </Popover>
                <Popover
                  open={colophonMultiOpen}
                  onOpenChange={setColophonMultiOpen}
                  placement="bottom-start"
                  role="presentation"
                  popupClassName="oo-overlay--menu"
                  content={(
                    <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="多行版记">
                      <MenuItem onClick={() => { setColophonMultiOpen(false); props.onInsertOfficialColophon("multi"); }}>插入多行版记（含抄送机关）</MenuItem>
                    </MenuPanel>
                  )}
                >
                  <button type="button" className="doc-ribbon__text-row-btn" disabled={!insertAllowed} title={OFFICIAL_COLOPHONS[1].subtitle} aria-haspopup="menu" aria-expanded={colophonMultiOpen}>
                    <RibbonIcon name="colophon-multi" size={14} /><span>多行版记</span><RibbonIcon name="chevron-down" size={9} className="doc-ribbon__tri" />
                  </button>
                </Popover>
              </div>

              <div className="doc-ribbon__group" role="group" aria-label="国标公文排版">
                <RibbonBigBtn
                  icon="gb-format"
                  label="一键国标排版"
                  title="套用 GB/T 9704 A4 版式（37/35/28/26mm 页边距 + 仿宋三号 + 首行缩进两字符）"
                  disabled={!canEdit}
                  onClick={props.onApplyGb9704}
                />
              </div>
            </div>
          )}
        </div>

        {/* Pure far-right Search + Toolbar Mode Switcher — 1:1 matching Tencent Docs */}
        <div className="doc-ribbon__right-utilities">
          <button
            type="button"
            className={`toolbar__utility-button${props.findOpen ? " is-active" : ""}`}
            onClick={props.onToggleFind}
            aria-label="查找"
            aria-pressed={props.findOpen}
            title="查找和替换 (⌘F)"
          >
            <RibbonIcon name="search" size={15} />
          </button>
          <ToolbarModeMenu mode={props.toolbarMode} onChange={props.onToolbarModeChange} />
        </div>
      </div>

      <input
        ref={imageInputRef}
        className="sr-only"
        type="file"
        accept="image/*"
        aria-label="上传图片"
        tabIndex={-1}
        onChange={(event) => {
          const file = event.currentTarget.files?.[0];
          event.currentTarget.value = "";
          if (file) void props.onInsertImage(file);
        }}
      />
      <input ref={videoInputRef} type="file" accept={videoAccept} className="sr-only" aria-label="上传视频" tabIndex={-1}
        onChange={(event) => {
          const file = event.currentTarget.files?.[0];
          event.currentTarget.value = "";
          if (file) void props.onInsertAttachment(file, "video");
        }}
      />
      <input
        ref={attachmentInputRef}
        className="sr-only"
        type="file"
        aria-label="上传附件"
        tabIndex={-1}
        onChange={(event) => {
          const file = event.currentTarget.files?.[0];
          event.currentTarget.value = "";
          if (file) void props.onInsertAttachment(file);
        }}
      />
      {plugin?.artifactId === props.pluginHost.artifactId && (
        <Suspense fallback={null}>
          <PluginStudio initial={plugin.view} host={props.pluginHost} enabled={insertAllowed}
            hidden={hiddenPlugins} setHidden={setHiddenPlugins} close={() => setPlugin(null)} />
        </Suspense>
      )}
    </section>
  );
}
