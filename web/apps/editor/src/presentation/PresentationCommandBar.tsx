import { FontPicker } from "../typography/FontPicker.js";
import { type ReactNode, useEffect, useState } from "react";
import { Popover, Select } from "@open-office/ui";
import type { PresentationV5SlideTransition } from "@open-office/schema";
import {
  PRESENTATION_THEMES,
  SLIDE_LAYOUT_TEMPLATES,
  type PresentationThemePreset,
  type SlideLayoutTemplateId,
} from "./presentationTemplates.js";

export interface PresentationCommandBarProps {
  readonly fontFamily?: string;
  readonly fontSize?: number | null;
  readonly textBold?: boolean;
  readonly textItalic?: boolean;
  readonly textUnderline?: boolean;
  readonly textStrikethrough?: boolean;
  readonly textColor?: string | null;
  readonly textAlign?: "left" | "center" | "right" | "justify" | null;
  readonly textVerticalAlign?: "top" | "middle" | "bottom" | null;
  readonly textList?: "bullet" | "ordered" | null;
  readonly canSetFont?: boolean;
  readonly canStyleShape?: boolean;
  readonly fillColor?: string | null;
  readonly strokeColor?: string | null;
  readonly editingText?: boolean;
  readonly onLeaveFormat?: () => void;
  readonly canAlignText?: boolean;
  readonly canAlignFrame?: boolean;
  readonly canStroke?: boolean;
  readonly canArrange?: boolean;
  readonly canUngroup?: boolean;
  readonly canBringForward?: boolean;
  readonly canSendBackward?: boolean;
  readonly canDistribute?: boolean;
  readonly hasSelection?: boolean;
  readonly hasMultiSelection?: boolean;
  readonly activeSlideId?: string | null;
  readonly currentTransition?: PresentationV5SlideTransition | null;
  readonly viewMode?: "normal" | "sorter";
  readonly showRulers?: boolean;
  readonly showGridlines?: boolean;
  readonly showNotes?: boolean;
  readonly themeName?: string;
  readonly themeLabel?: string;
  readonly darkTheme?: boolean;
  readonly zoom?: number | "fit";
  readonly onFontFamily?: (value: string) => void;
  readonly onFontSize?: (size: number) => void;
  readonly onStepFontSize?: (delta: number) => void;
  readonly onToggleTextStyle?: (field: "bold" | "italic" | "underline" | "strikethrough") => void;
  readonly onTextColor?: (hex: string) => void;
  readonly onTextAlign?: (align: "left" | "center" | "right" | "justify") => void;
  readonly onTextList?: (list: "bullet" | "ordered" | null) => void;
  readonly onTextVerticalAlign?: (valign: "top" | "middle" | "bottom") => void;
  readonly onFillColor?: (hex: string) => void;
  readonly onStrokeColor?: (hex: string) => void;
  readonly onArrange?: (action: "bringToFront" | "bringForward" | "sendBackward" | "sendToBack" | "group" | "ungroup" | "alignLeft" | "alignCenter" | "alignRight" | "alignTop" | "alignMiddle" | "alignBottom" | "distributeH" | "distributeV") => void;
  readonly slideLocked?: boolean;
  readonly hasSlide: boolean;
  readonly saving: boolean;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly availableCapabilities: ReadonlySet<string>;
  readonly onUndo: () => void;
  readonly onRedo: () => void;
  readonly onCreateSlide: () => void;
  readonly onCreateLayoutSlide?: (layoutId: SlideLayoutTemplateId) => void;
  readonly onDuplicateSlide: () => void;
  readonly onInsertText: () => void;
  readonly onInsertShape: (geometry: "rectangle" | "ellipse" | "line" | "arrow") => void;
  readonly onInsertConnector: () => void;
  readonly onInsertChart: (chartType?: "column" | "bar" | "line" | "pie") => void;
  readonly onInsertTable?: (rows: number, columns: number) => void;
  readonly onInsertLink?: (type: "web" | "document" | "attachment") => void;
  readonly onInsertImage: () => void;
  readonly onInsertFooter?: () => void;
  readonly onPlay: () => void;
  readonly onPlayFromCurrent?: () => void;
  readonly onPresenter: () => void;
  readonly onOpenDeckInspector: () => void;
  readonly onOpenSlideInspector?: () => void;
  readonly onApplyTheme?: (theme: PresentationThemePreset, scope: "current" | "all") => void;
  readonly onApplyPageRatio?: (ratio: "wide" | "standard") => void;
  readonly onUnifyFont?: (fontFamily: string) => void;
  readonly onApplyTransition?: (transition: PresentationV5SlideTransition | null, allSlides?: boolean) => void;
  readonly onQuickAnimation?: (preset: "appear" | "fade" | "flyIn" | "wipe") => void;
  readonly onOpenTemplates?: () => void;
  readonly onAddReview?: () => void;
  readonly onListReviews?: () => void;
  readonly onOpenFindReplace?: () => void;
  readonly onOpenHistory?: () => void;
  readonly onOpenInfo?: () => void;
  readonly onOpenShortcuts?: () => void;
  readonly onExportPptx?: () => void;
  readonly onExportHtml?: () => void;
  readonly onExportMarkdown?: () => void;
  readonly onExportPng?: () => void;
  readonly onPrint?: () => void;
  readonly onViewModeChange?: (mode: "normal" | "sorter") => void;
  readonly onToggleRulers?: () => void;
  readonly onToggleGridlines?: () => void;
  readonly onToggleNotes?: () => void;
  readonly onToggleTheme?: () => void;
  readonly onZoomChange?: (zoom: number | "fit") => void;
  readonly exportHref?: string;
  readonly onMoveSlideBackward: () => void;
  readonly onMoveSlideForward: () => void;
  readonly onDeleteSlide: () => void;
  readonly canMoveSlideBackward: boolean;
  readonly canMoveSlideForward: boolean;
}

export function resolvePresentationCommandBarAvailability(hasSlide: boolean, availableCapabilities: ReadonlySet<string>) {
  const has = (typeId: string) => availableCapabilities.has(typeId);
  const canInsert = hasSlide && has("presentation.insertNode");
  return {
    history: has("presentation.history"),
    createSlide: has("presentation.createSlide"),
    duplicateSlide: hasSlide && has("presentation.duplicateSlide"),
    moveSlide: hasSlide && has("presentation.moveSlide"),
    deleteSlide: hasSlide && has("presentation.deleteSlide"),
    insert: canInsert,
    insertChart: canInsert && has("presentation.setChartSpec"),
    insertImage: canInsert && has("presentation.registerAsset"),
    deckSettings: has("presentation.setPageSpec") || has("presentation.setTheme"),
    play: hasSlide,
  } as const;
}

type GlyphName =
  | "undo" | "redo" | "plus" | "copy" | "text" | "shape" | "image" | "audio" | "video"
  | "table" | "link" | "formula" | "chart" | "page" | "folder" | "cloud" | "comment"
  | "arrange" | "effect" | "animation" | "beauty" | "settings" | "pdf" | "plugin"
  | "print" | "download" | "search" | "trash" | "play" | "review" | "view";

function Glyph({ name }: { name: GlyphName }) {
  const line = { fill: "none", stroke: "currentColor", strokeWidth: 1.5, strokeLinecap: "round" as const, strokeLinejoin: "round" as const };
  const shapes: Record<GlyphName, ReactNode> = {
    undo: <path {...line} d="M7 4 3.5 7.5 7 11M4 7.5h6a4 4 0 1 1 0 8H8" />,
    redo: <path {...line} d="m11 4 3.5 3.5L11 11m3-3.5H8a4 4 0 1 0 0 8h2" />,
    plus: <><circle {...line} cx="9" cy="9" r="6" /><path {...line} d="M9 6v6M6 9h6" /></>,
    copy: <><rect {...line} x="6" y="5" width="8" height="9" rx="1" /><path {...line} d="M4 12V4h8" /></>,
    text: <><rect {...line} x="3" y="4" width="12" height="10" rx="1" /><path {...line} d="M6 7h6M9 7v5" /></>,
    shape: <><circle {...line} cx="7" cy="7" r="3" /><rect {...line} x="9" y="9" width="6" height="6" rx="1" /></>,
    image: <><rect {...line} x="2.5" y="3" width="13" height="12" rx="1" /><circle {...line} cx="6" cy="7" r="1" /><path {...line} d="m3 13 3.5-3.5 2.5 2 2-1.8 4 3.3" /></>,
    audio: <><path {...line} d="M7 13V5l7-2v8" /><circle {...line} cx="5" cy="13" r="2" /><circle {...line} cx="12" cy="11" r="2" /></>,
    video: <><rect {...line} x="2.5" y="4" width="13" height="10" rx="1" /><path {...line} d="m7 7 4 2-4 2z" /></>,
    table: <><rect {...line} x="2.5" y="3" width="13" height="12" rx="1" /><path {...line} d="M2.5 7h13M2.5 11h13M7 3v12M11 3v12" /></>,
    link: <><path {...line} d="m7.5 11.5-1 1a2.5 2.5 0 0 1-3.5-3.5l2.5-2.5A2.5 2.5 0 0 1 9 6" /><path {...line} d="m10.5 6.5 1-1A2.5 2.5 0 1 1 15 9l-2.5 2.5A2.5 2.5 0 0 1 9 12" /></>,
    formula: <path {...line} d="M4 4h10M5 14l5-10M7 9h5" />,
    chart: <path {...line} d="M3 15V3m0 12h12M6 12V9m3 3V5m3 7V7" />,
    page: <><rect {...line} x="4" y="2.5" width="10" height="13" rx="1" /><path {...line} d="M6.5 6h5M6.5 9h5M6.5 12h3" /></>,
    folder: <path {...line} d="M2.5 5h5l1.5 2h6.5v7.5h-13z" />,
    cloud: <path {...line} d="M5 14h8a3 3 0 0 0 .3-6A4.5 4.5 0 0 0 5 7a3.5 3.5 0 0 0 0 7Z" />,
    comment: <path {...line} d="M3 3.5h12v8H8l-3.5 3v-3H3z" />,
    arrange: <><rect {...line} x="3" y="3" width="6" height="6" /><rect {...line} x="9" y="9" width="6" height="6" /></>,
    effect: <><path {...line} d="m9 2.5 1.6 4 4 .5-3 2.7.9 4.1L9 11.7l-3.5 2.1.9-4.1L3.4 7l4-.5z" /></>,
    animation: <><path {...line} d="M9 2.5v13M2.5 9h13" /><path {...line} d="m5 5 8 8M13 5l-8 8" /></>,
    beauty: <><path {...line} d="m4 14 8-8" /><path {...line} d="m10.5 3.5.7-1.5.7 1.5 1.5.7-1.5.7-.7 1.5-.7-1.5-1.5-.7Z" /></>,
    settings: <><circle {...line} cx="9" cy="9" r="2.5" /><path {...line} d="M9 2.5v2M9 13.5v2M2.5 9h2M13.5 9h2M4.4 4.4l1.4 1.4m6.4 6.4 1.4 1.4m0-9.2-1.4 1.4m-6.4 6.4-1.4 1.4" /></>,
    pdf: <><path {...line} d="M5 2.5h5l3 3V15H5zM10 2.5v3h3" /><path {...line} d="M6.5 11h5" /></>,
    plugin: <path {...line} d="M7 2.5h4v3h3v4h-3v3H7v-3H4v-4h3z" />,
    print: <path {...line} d="M5 6V3h8v3m-8 6H3V7h12v5h-2m-8-2h8v5H5z" />,
    download: <path {...line} d="M9 2.5v9M5.5 8 9 11.5 12.5 8M3 15h12" />,
    search: <><circle {...line} cx="7.5" cy="7.5" r="4" /><path {...line} d="m10.5 10.5 4 4" /></>,
    trash: <path {...line} d="M4.5 5h9l-.7 10H5.2zM3 5h12M7 2.8h4" />,
    play: <><circle {...line} cx="9" cy="9" r="6" /><path {...line} d="m7.5 6.5 4 2.5-4 2.5z" /></>,
    review: <><path {...line} d="M4 3h10v12H4z" /><path {...line} d="m6 9 2 2 4-5" /></>,
    view: <><path {...line} d="M2.5 9s2.3-4 6.5-4 6.5 4 6.5 4-2.3 4-6.5 4-6.5-4-6.5-4Z" /><circle {...line} cx="9" cy="9" r="1.5" /></>,
  };
  return <svg viewBox="0 0 18 18" aria-hidden="true">{shapes[name]}</svg>;
}

type ToolProps = {
  label: string;
  ariaLabel?: string;
  icon: GlyphName;
  menu?: boolean;
  disabled?: boolean;
  active?: boolean;
  onClick?: () => void;
  compact?: boolean;
  href?: string;
  download?: boolean;
  keepSelection?: boolean;
};

function Tool({ label, ariaLabel, icon, menu, disabled, active, onClick, compact, href, download, keepSelection }: ToolProps) {
  const accessibleName = ariaLabel ?? label;
  if (href && !disabled) {
    return (
      <a className={`pptr__tool${compact ? " is-compact" : ""}`} title={accessibleName} aria-label={accessibleName} href={href} download={download}
        onClick={onClick ? event => { event.preventDefault(); onClick(); } : undefined}>
        <Glyph name={icon} />
        <span>{label}</span>
        {menu && <i />}
      </a>
    );
  }
  return (
    <button
      type="button"
      className={`pptr__tool${compact ? " is-compact" : ""}${active ? " is-active" : ""}`}
      title={accessibleName}
      aria-label={accessibleName}
      onPointerDown={keepSelection ? e => e.preventDefault() : undefined}
      aria-haspopup={menu ? "menu" : undefined}
      aria-pressed={active}
      disabled={disabled}
      onClick={onClick}
    >
      <Glyph name={icon} />
      <span className={accessibleName === "插入" ? "presentation-command-bar__insert-label" : undefined}>{label}</span>
      {menu && <i />}
    </button>
  );
}

function Divider() {
  return <span className="pptr__divider" aria-hidden="true" />;
}

const FONT_SIZES = [12, 14, 16, 18, 20, 24, 28, 32, 36, 42, 48, 56, 72] as const;
const COLOR_SWATCHES = ["#0f172a", "#334155", "#64748b", "#ffffff", "#2458d3", "#17a88b", "#e8590c", "#f59f00", "#e64980", "#6d28d9", "#ef4444", "#2f9e44"] as const;
const UNIFY_FONTS = ["PingFang SC", "Microsoft YaHei", "Noto Sans SC", "Inter", "Georgia", "JetBrains Mono"] as const;

function ColorMenuButton({
  ariaLabel,
  title,
  disabled,
  currentColor,
  onPick,
  children,
  className,
}: {
  ariaLabel: string;
  title: string;
  disabled?: boolean;
  currentColor?: string | null;
  onPick: (hex: string) => void;
  children: ReactNode;
  className?: string;
}) {
  const [open, setOpen] = useState(false);
  return (
    <Popover
      open={open}
      onOpenChange={setOpen}
      popupClassName="pptr__format-popup"
      placement="bottom-start"
      content={
        <div className="pptr__swatch-grid" role="listbox" aria-label={ariaLabel}>
          {COLOR_SWATCHES.map((hex) => (
            <button
              key={hex}
              type="button"
              role="option"
              aria-label={hex}
              aria-selected={currentColor === hex}
              className="pptr__swatch-cell"
              style={{ background: hex }}
              onClick={() => {
                onPick(hex);
                setOpen(false);
              }}
            />
          ))}
        </div>
      }
    >
      <button type="button" className={className} title={title} aria-label={ariaLabel} disabled={disabled}>
        {children}
      </button>
    </Popover>
  );
}

function TableGridMenu({ disabled, onPick }: { disabled?: boolean; onPick?: (rows: number, cols: number) => void }) {
  const [open, setOpen] = useState(false);
  const [hover, setHover] = useState({ rows: 3, cols: 3 });
  return (
    <Popover
      open={open}
      onOpenChange={setOpen}
      placement="bottom-start"
      content={
        <div className="pptr__table-picker" aria-label="选择表格行列">
          <div className="pptr__table-picker-title">插入 {hover.rows} × {hover.cols} 表格</div>
          <div className="pptr__table-picker-grid">
            {Array.from({ length: 6 }, (_, r) =>
              Array.from({ length: 6 }, (_, c) => (
                <button
                  key={`${r}:${c}`}
                  type="button"
                  aria-label={`${r + 1} 行 ${c + 1} 列`}
                  className={r < hover.rows && c < hover.cols ? "is-hot" : ""}
                  onMouseEnter={() => setHover({ rows: r + 1, cols: c + 1 })}
                  onClick={() => {
                    onPick?.(r + 1, c + 1);
                    setOpen(false);
                  }}
                />
              )),
            )}
          </div>
        </div>
      }
    >
      <button type="button" className="pptr__tool" title="表格" aria-label="表格" aria-haspopup="menu" disabled={disabled}>
        <Glyph name="table" />
        <span>表格</span>
        <i />
      </button>
    </Popover>
  );
}

function StartPanel({
  onOpenAnimation,
  props,
  enabled,
}: {
  onOpenAnimation: () => void;
  props: PresentationCommandBarProps;
  enabled: ReturnType<typeof resolvePresentationCommandBarAvailability>;
}) {
  const [insertOpen, setInsertOpen] = useState(false);
  const [sizeOpen, setSizeOpen] = useState(false);
  const [arrangeOpen, setArrangeOpen] = useState(false);
  const canText = Boolean(props.canSetFont) && !props.saving;
  const canShape = Boolean(props.canStyleShape) && !props.saving;
  const canAlignText = (props.canAlignText ?? canText) && !props.saving;
  const canAlignFrame = (props.canAlignFrame ?? canText) && !props.saving;
  const formatEvents = props.editingText ? {
    onPointerDownCapture(event: React.PointerEvent) {
      // React portal events bubble through the ribbon too. Leave the font
      // search field focusable but keep the textarea selection for buttons.
      if (event.target instanceof Element && event.target.closest("button")) event.preventDefault();
    },
    onBlurCapture(event: React.FocusEvent) {
      if (event.relatedTarget instanceof Element && event.relatedTarget.closest(".pptr__type, .pptr__paragraph, .pptr__format-popup, .presentation-studio__text-editor")) return;
      const leave = props.onLeaveFormat;
      requestAnimationFrame(() => {
        if (!document.activeElement?.closest(".pptr__type, .pptr__paragraph, .pptr__format-popup, .presentation-studio__text-editor")) leave?.();
      });
    },
  } : {};

  return (
    <div className="pptr__panel pptr__panel--start" role="toolbar" aria-label="开始工具栏">
      {enabled.history && (
        <>
          <div className="pptr__history">
            <Tool label="撤销" icon="undo" compact disabled={!props.canUndo || props.saving} onClick={props.onUndo} />
            <Tool label="重做" icon="redo" compact disabled={!props.canRedo || props.saving} onClick={props.onRedo} />
          </div>
          <Divider />
        </>
      )}

      <div className="pptr__slide-actions" aria-label="幻灯片操作">
        {enabled.createSlide && (
          <Tool
            label={props.hasSlide ? "新建幻灯片" : "创建首张幻灯片"}
            ariaLabel={props.hasSlide ? "新建幻灯片" : "创建首张幻灯片"}
            icon="plus"
            compact
            disabled={props.saving}
            onClick={props.onCreateSlide}
          />
        )}
        {enabled.duplicateSlide && (
          <Tool label="复制" ariaLabel="复制当前幻灯片" icon="copy" compact disabled={props.saving} onClick={props.onDuplicateSlide} />
        )}
        {enabled.moveSlide && (
          <>
            <Divider />
            <Tool label="上移" ariaLabel="上移幻灯片" icon="arrange" compact disabled={!props.canMoveSlideBackward || props.saving || props.slideLocked} onClick={props.onMoveSlideBackward} />
            <Tool label="下移" ariaLabel="下移幻灯片" icon="arrange" compact disabled={!props.canMoveSlideForward || props.saving || props.slideLocked} onClick={props.onMoveSlideForward} />
          </>
        )}
        {enabled.deleteSlide && (
          <>
            <span className="presentation-command-bar__group-separator" />
            <Tool label="删除" ariaLabel="删除当前幻灯片" icon="trash" compact disabled={props.saving || props.slideLocked} onClick={props.onDeleteSlide} />
          </>
        )}
      </div>

      {enabled.insert && (
        <>
          <Divider />
          <Popover
            open={insertOpen}
            onOpenChange={setInsertOpen}
            placement="bottom-start"
            role="menu"
            content={
              <div className="pptr__menu" aria-label="插入菜单">
                <button type="button" role="menuitem" onClick={() => { props.onInsertText(); setInsertOpen(false); }}>文本框</button>
                <button type="button" role="menuitem" onClick={() => { props.onInsertTable?.(3, 3); setInsertOpen(false); }}>表格 (3×3)</button>
                <button type="button" role="menuitem" onClick={() => { props.onInsertShape("rectangle"); setInsertOpen(false); }}>矩形</button>
                <button type="button" role="menuitem" onClick={() => { props.onInsertShape("ellipse"); setInsertOpen(false); }}>圆形</button>
                <button type="button" role="menuitem" onClick={() => { props.onInsertShape("line"); setInsertOpen(false); }}>直线</button>
                <button type="button" role="menuitem" onClick={() => { props.onInsertShape("arrow"); setInsertOpen(false); }}>箭头</button>
                <button type="button" role="menuitem" onClick={() => { props.onInsertConnector(); setInsertOpen(false); }}>连接线</button>
                {enabled.insertChart && (
                  <>
                    <hr />
                    <button type="button" role="menuitem" onClick={() => { props.onInsertChart("column"); setInsertOpen(false); }}>柱状图</button>
                    <button type="button" role="menuitem" onClick={() => { props.onInsertChart("line"); setInsertOpen(false); }}>折线图</button>
                    <button type="button" role="menuitem" onClick={() => { props.onInsertChart("pie"); setInsertOpen(false); }}>饼图</button>
                  </>
                )}
                {enabled.insertImage && (
                  <>
                    <hr />
                    <button type="button" role="menuitem" onClick={() => { props.onInsertImage(); setInsertOpen(false); }}>本地图片…</button>
                  </>
                )}
                <hr />
                <button type="button" role="menuitem" onClick={() => { props.onOpenTemplates?.(); setInsertOpen(false); }}>免费模板页面…</button>
              </div>
            }
          >
            <button type="button" className="pptr__tool" title="插入" aria-label="插入" aria-haspopup="menu" disabled={props.saving || props.slideLocked}>
              <Glyph name="plus" />
              <span className="presentation-command-bar__insert-label">插入</span>
              <i />
            </button>
          </Popover>
          <Tool label="文本框" icon="text" disabled={props.saving || props.slideLocked} onClick={props.onInsertText} />
          <Tool label="形状" icon="shape" disabled={props.saving || props.slideLocked} onClick={() => props.onInsertShape("rectangle")} />
        </>
      )}

      <Divider />
      <div className="pptr__type" {...formatEvents}>
        <div>
          <FontPicker popupClassName="pptr__format-popup" value={props.fontFamily ?? ""} disabled={!canText} onChange={(value) => props.onFontFamily?.(value)} />
          <Popover
            open={sizeOpen}
            onOpenChange={setSizeOpen}
            popupClassName="pptr__format-popup"
            placement="bottom-start"
            content={
              <div className="pptr__menu pptr__menu--compact" role="listbox" aria-label="字号列表">
                {FONT_SIZES.map((sz) => (
                  <button
                    key={sz}
                    type="button"
                    role="option"
                    aria-selected={props.fontSize === sz}
                    onClick={() => {
                      props.onFontSize?.(sz);
                      setSizeOpen(false);
                    }}
                  >
                    {sz} pt
                  </button>
                ))}
              </div>
            }
          >
            <button type="button" className="pptr__select" title="字号" aria-label="字号" disabled={!canText}>
              {props.fontSize ?? "字号"}
              <i />
            </button>
          </Popover>
          <button type="button" title="增大字号" aria-label="增大字号" disabled={!canText} onClick={() => props.onStepFontSize?.(2)}>A⁺</button>
          <button type="button" title="减小字号" aria-label="减小字号" disabled={!canText} onClick={() => props.onStepFontSize?.(-2)}>A⁻</button>
        </div>
        <div>
          <button type="button" title="加粗" aria-label="加粗" aria-pressed={props.textBold} className={props.textBold ? "is-active" : ""} disabled={!canText} onClick={() => props.onToggleTextStyle?.("bold")}><b>B</b></button>
          <button type="button" title="斜体" aria-label="斜体" aria-pressed={props.textItalic} className={props.textItalic ? "is-active" : ""} disabled={!canText} onClick={() => props.onToggleTextStyle?.("italic")}><i>I</i></button>
          <button type="button" title="下划线" aria-label="下划线" aria-pressed={props.textUnderline} className={props.textUnderline ? "is-active" : ""} disabled={!canText} onClick={() => props.onToggleTextStyle?.("underline")}><u>U</u></button>
          <button type="button" title="删除线" aria-label="删除线" aria-pressed={props.textStrikethrough} className={props.textStrikethrough ? "is-active" : ""} disabled={!canText} onClick={() => props.onToggleTextStyle?.("strikethrough")}><s>S</s></button>
          <ColorMenuButton
            ariaLabel="文字颜色"
            title="文字颜色"
            disabled={!canText}
            currentColor={props.textColor}
            className="pptr__font-color"
            onPick={(hex) => props.onTextColor?.(hex)}
          >
            <span style={{ borderBottom: `2.5px solid ${props.textColor ?? "var(--oo-color-accent)"}` }}>A</span>
          </ColorMenuButton>
        </div>
      </div>

      <Divider />
      <div className="pptr__paragraph" {...formatEvents}>
        <div>
          <button type="button" title="项目符号" aria-label="项目符号" aria-pressed={props.textList === "bullet"} className={props.textList === "bullet" ? "is-active" : ""} disabled={!canText} onClick={() => props.onTextList?.(props.textList === "bullet" ? null : "bullet")}>•≡</button>
          <button type="button" title="编号列表" aria-label="编号列表" aria-pressed={props.textList === "ordered"} className={props.textList === "ordered" ? "is-active" : ""} disabled={!canText} onClick={() => props.onTextList?.(props.textList === "ordered" ? null : "ordered")}>1.</button>
          <button type="button" title="居左" aria-label="居左" aria-pressed={props.textAlign === "left"} className={props.textAlign === "left" ? "is-active" : ""} disabled={!canAlignText} onClick={() => props.onTextAlign?.("left")}>≡</button>
          <button type="button" title="居中" aria-label="居中" aria-pressed={props.textAlign === "center"} className={props.textAlign === "center" ? "is-active" : ""} disabled={!canAlignText} onClick={() => props.onTextAlign?.("center")}>≣</button>
          <button type="button" title="居右" aria-label="居右" aria-pressed={props.textAlign === "right"} className={props.textAlign === "right" ? "is-active" : ""} disabled={!canAlignText} onClick={() => props.onTextAlign?.("right")}>☰</button>
        </div>
        <div>
          <button type="button" title="顶端" aria-label="顶端" aria-pressed={props.textVerticalAlign === "top"} className={props.textVerticalAlign === "top" ? "is-active" : ""} disabled={!canAlignFrame} onClick={() => props.onTextVerticalAlign?.("top")}>⊤</button>
          <button type="button" title="垂直居中" aria-label="垂直居中" aria-pressed={props.textVerticalAlign === "middle"} className={props.textVerticalAlign === "middle" ? "is-active" : ""} disabled={!canAlignFrame} onClick={() => props.onTextVerticalAlign?.("middle")}>⊟</button>
          <button type="button" title="底端" aria-label="底端" aria-pressed={props.textVerticalAlign === "bottom"} className={props.textVerticalAlign === "bottom" ? "is-active" : ""} disabled={!canAlignFrame} onClick={() => props.onTextVerticalAlign?.("bottom")}>⊥</button>
        </div>
      </div>

      <Divider />
      <Popover
        open={arrangeOpen}
        onOpenChange={setArrangeOpen}
        placement="bottom-start"
        role="menu"
        content={
          <div className="pptr__menu" role="group" aria-label="排列菜单">
            <button type="button" role="menuitem" disabled={!props.canBringForward} onClick={() => { props.onArrange?.("bringToFront"); setArrangeOpen(false); }}>置于顶层</button>
            <button type="button" role="menuitem" disabled={!props.canBringForward} onClick={() => { props.onArrange?.("bringForward"); setArrangeOpen(false); }}>上移一层</button>
            <button type="button" role="menuitem" disabled={!props.canSendBackward} onClick={() => { props.onArrange?.("sendBackward"); setArrangeOpen(false); }}>下移一层</button>
            <button type="button" role="menuitem" disabled={!props.canSendBackward} onClick={() => { props.onArrange?.("sendToBack"); setArrangeOpen(false); }}>置于底层</button>
            <hr />
            <button type="button" role="menuitem" disabled={!props.hasMultiSelection} onClick={() => { props.onArrange?.("group"); setArrangeOpen(false); }}>组合对象</button>
            <button type="button" role="menuitem" disabled={!props.canUngroup} onClick={() => { props.onArrange?.("ungroup"); setArrangeOpen(false); }}>取消组合</button>
            <hr />
            <button type="button" role="menuitem" disabled={!props.hasMultiSelection} onClick={() => { props.onArrange?.("alignLeft"); setArrangeOpen(false); }}>左对齐</button>
            <button type="button" role="menuitem" disabled={!props.hasMultiSelection} onClick={() => { props.onArrange?.("alignCenter"); setArrangeOpen(false); }}>水平居中</button>
            <button type="button" role="menuitem" disabled={!props.hasMultiSelection} onClick={() => { props.onArrange?.("alignRight"); setArrangeOpen(false); }}>右对齐</button>
            <button type="button" role="menuitem" disabled={!props.hasMultiSelection} onClick={() => { props.onArrange?.("alignTop"); setArrangeOpen(false); }}>顶端对齐</button>
            <button type="button" role="menuitem" disabled={!props.hasMultiSelection} onClick={() => { props.onArrange?.("alignMiddle"); setArrangeOpen(false); }}>垂直居中</button>
            <button type="button" role="menuitem" disabled={!props.hasMultiSelection} onClick={() => { props.onArrange?.("alignBottom"); setArrangeOpen(false); }}>底端对齐</button>
            <button type="button" role="menuitem" disabled={!props.canDistribute} onClick={() => { props.onArrange?.("distributeH"); setArrangeOpen(false); }}>水平分布</button>
            <button type="button" role="menuitem" disabled={!props.canDistribute} onClick={() => { props.onArrange?.("distributeV"); setArrangeOpen(false); }}>垂直分布</button>
          </div>
        }
      >
        <button type="button" className="pptr__tool" title="排列" aria-label="排列" aria-haspopup="menu" disabled={props.saving || !(props.canArrange ?? props.hasSelection)}>
          <Glyph name="arrange" />
          <span>排列</span>
          <i />
        </button>
      </Popover>

      <ColorMenuButton
        ariaLabel="填充颜色"
        title="填充颜色"
        currentColor={props.fillColor}
        disabled={!canShape}
        className="pptr__tool"
        onPick={(hex) => props.onFillColor?.(hex)}
      >
        <Glyph name="beauty" />
        <span>填充颜色</span>
        <i />
      </ColorMenuButton>

      <ColorMenuButton
        ariaLabel="边框颜色"
        title="边框颜色"
        currentColor={props.strokeColor}
        disabled={!canShape || props.canStroke === false}
        className="pptr__tool"
        onPick={(hex) => props.onStrokeColor?.(hex)}
      >
        <Glyph name="effect" />
        <span>边框颜色</span>
        <i />
      </ColorMenuButton>

      <Divider />
      <Tool label="动画" icon="animation" disabled={!props.hasSlide || props.saving} onClick={onOpenAnimation} />
      <Tool label="快捷美化" icon="beauty" disabled={props.saving} onClick={props.onOpenTemplates} />
      {enabled.deckSettings && (
        <>
          <Tool label="页面设置" ariaLabel="设计：页面比例与主题" icon="settings" menu disabled={props.saving} onClick={props.onOpenDeckInspector} />
          <Divider />
        </>
      )}
      <Tool label="导出HTML" icon="pdf" disabled={!props.hasSlide || props.saving} onClick={props.onExportHtml} />
      <Tool label="生成图片" icon="image" disabled={!props.hasSlide || props.saving} onClick={props.onExportPng} />
      <Tool label="打印" icon="print" disabled={!props.hasSlide || props.saving} onClick={props.onPrint} />
      <Tool label="下载 PPTX" icon="download" href={props.exportHref} onClick={props.onExportPptx} download disabled={!props.hasSlide || props.saving} />
      {enabled.play && <Tool label="播放" ariaLabel="播放演示" icon="play" compact disabled={props.saving} onClick={props.onPlay} />}
      <span className="pptr__spacer" />
      <Tool label="搜索" icon="search" compact disabled={!props.hasSlide} onClick={props.onOpenFindReplace} />
    </div>
  );
}

function InsertPanel({
  props,
  enabled,
}: {
  props: PresentationCommandBarProps;
  enabled: ReturnType<typeof resolvePresentationCommandBarAvailability>;
}) {
  const [layoutOpen, setLayoutOpen] = useState(false);
  const [shapeOpen, setShapeOpen] = useState(false);
  const [chartOpen, setChartOpen] = useState(false);

  return (
    <div className="pptr__panel" role="toolbar" aria-label="插入工具栏">
      <Tool label="空白页面" icon="page" onClick={props.onCreateSlide} disabled={!enabled.createSlide || props.saving} />
      <Popover
        open={layoutOpen}
        onOpenChange={setLayoutOpen}
        placement="bottom-start"
        role="menu"
        content={
          <div className="pptr__menu" aria-label="版式模板菜单">
            {SLIDE_LAYOUT_TEMPLATES.map((tpl) => (
              <button
                key={tpl.id}
                aria-label={tpl.label}
                type="button"
                role="menuitem"
                onClick={() => {
                  props.onCreateLayoutSlide?.(tpl.id);
                  setLayoutOpen(false);
                }}
              >
                <strong>{tpl.label}</strong>
                <span>{tpl.description}</span>
              </button>
            ))}
          </div>
        }
      >
        <button type="button" className="pptr__tool" title="模板页面" aria-label="模板页面" aria-haspopup="menu" disabled={!enabled.createSlide || props.saving}>
          <Glyph name="table" />
          <span>模板页面</span>
          <i />
        </button>
      </Popover>
      <Tool label="整套模板" icon="beauty" onClick={props.onOpenTemplates} disabled={!enabled.createSlide || props.saving} />
      <Divider />

      <Tool label="文本框" icon="text" onClick={props.onInsertText} disabled={!enabled.insert || props.saving} />
      <Popover
        open={shapeOpen}
        onOpenChange={setShapeOpen}
        placement="bottom-start"
        role="menu"
        content={
          <div className="pptr__menu" aria-label="形状列表">
            <button type="button" role="menuitem" onClick={() => { props.onInsertShape("rectangle"); setShapeOpen(false); }}>矩形</button>
            <button type="button" role="menuitem" onClick={() => { props.onInsertShape("ellipse"); setShapeOpen(false); }}>圆形 / 椭圆</button>
            <button type="button" role="menuitem" onClick={() => { props.onInsertShape("line"); setShapeOpen(false); }}>直线</button>
            <button type="button" role="menuitem" onClick={() => { props.onInsertShape("arrow"); setShapeOpen(false); }}>箭头</button>
            <button type="button" role="menuitem" onClick={() => { props.onInsertConnector(); setShapeOpen(false); }}>连接线</button>
          </div>
        }
      >
        <button type="button" className="pptr__tool" title="形状" aria-label="形状" aria-haspopup="menu" disabled={!enabled.insert || props.saving}>
          <Glyph name="shape" />
          <span>形状</span>
          <i />
        </button>
      </Popover>

      <Tool label="图片" icon="image" onClick={props.onInsertImage} disabled={!enabled.insertImage || props.saving} />
      <TableGridMenu disabled={!enabled.insert || props.saving} onPick={(r, c) => props.onInsertTable?.(r, c)} />

      <Popover
        open={chartOpen}
        onOpenChange={setChartOpen}
        placement="bottom-start"
        role="menu"
        content={
          <div className="pptr__menu" aria-label="图表类型">
            <button type="button" role="menuitem" onClick={() => { props.onInsertChart("column"); setChartOpen(false); }}>柱状图</button>
            <button type="button" role="menuitem" onClick={() => { props.onInsertChart("bar"); setChartOpen(false); }}>条形图</button>
            <button type="button" role="menuitem" onClick={() => { props.onInsertChart("line"); setChartOpen(false); }}>折线图</button>
            <button type="button" role="menuitem" onClick={() => { props.onInsertChart("pie"); setChartOpen(false); }}>饼图</button>
          </div>
        }
      >
        <button type="button" className="pptr__tool" title="图表" aria-label="图表" aria-haspopup="menu" disabled={!enabled.insertChart || props.saving}>
          <Glyph name="chart" />
          <span>图表</span>
          <i />
        </button>
      </Popover>

      <Tool label="连接线" icon="link" onClick={props.onInsertConnector} disabled={!enabled.insert || props.saving} />
      <Tool label="链接" keepSelection={props.editingText} icon="link" onClick={() => props.onInsertLink?.("web")} disabled={!enabled.insert || !props.onInsertLink || props.saving} />
      <Tool label="在线文档" icon="page" onClick={() => props.onInsertLink?.("document")} disabled={!enabled.insert || !props.onInsertLink || props.saving} />
      <Tool label="本地文件" icon="folder" onClick={() => props.onInsertLink?.("attachment")} disabled={!enabled.insertImage || !props.onInsertLink || props.saving} />
      <Tool label="页脚页码" icon="page" onClick={props.onInsertFooter} disabled={!enabled.insert || props.saving} />
    </div>
  );
}

function BeautyPanel({ props }: { props: PresentationCommandBarProps }) {
  const [fontOpen, setFontOpen] = useState(false);
  const [ratioOpen, setRatioOpen] = useState(false);

  return (
    <div className="pptr__panel pptr__panel--beauty" role="toolbar" aria-label="美化工具栏">
      <div className="pptr__templates">
        {PRESENTATION_THEMES.map((theme) => (
          <button
            key={theme.id}
            type="button"
            style={{ background: theme.previewGradient }}
            title={`应用主题：${theme.name}（全部页面）`}
            aria-label={`主题 ${theme.name}`}
            disabled={props.saving || props.slideLocked}
            onClick={() => props.onApplyTheme?.(theme, "all")}
          />
        ))}
      </div>
      <Tool label="免费模板库" icon="page" disabled={props.saving || props.slideLocked} onClick={props.onOpenTemplates} />
      <Divider />
      <div className="pptr__palettes">
        {PRESENTATION_THEMES.slice(0, 3).map((theme) => (
          <button
            key={theme.id}
            type="button"
            className="pptr__palette"
            title={`应用配色：${theme.name}`}
            aria-label={`应用配色：${theme.name}`}
            disabled={!props.hasSlide || props.saving || props.slideLocked}
            onClick={() => props.onApplyTheme?.(theme, "current")}
          >
            {theme.palette.map((color) => (
              <i key={color} style={{ backgroundColor: color }} />
            ))}
          </button>
        ))}
      </div>
      <Divider />
      <Popover
        open={fontOpen}
        onOpenChange={setFontOpen}
        placement="bottom-start"
        role="menu"
        content={
          <div className="pptr__menu" aria-label="统一全文字体">
            {UNIFY_FONTS.map((font) => (
              <button
                key={font}
                type="button"
                role="menuitem"
                style={{ fontFamily: font }}
                onClick={() => {
                  props.onUnifyFont?.(font);
                  setFontOpen(false);
                }}
              >
                {font}
              </button>
            ))}
          </div>
        }
      >
        <button type="button" className="pptr__tool" title="统一字体" aria-label="统一字体" aria-haspopup="menu" disabled={!props.hasSlide || props.saving || props.slideLocked}>
          <Glyph name="text" />
          <span>统一字体</span>
          <i />
        </button>
      </Popover>

      <Popover
        open={ratioOpen}
        onOpenChange={setRatioOpen}
        placement="bottom-start"
        role="menu"
        content={
          <div className="pptr__menu" aria-label="幻灯片比例">
            <button type="button" role="menuitem" onClick={() => { props.onApplyPageRatio?.("wide"); setRatioOpen(false); }}>宽屏 16:9（推荐）</button>
            <button type="button" role="menuitem" onClick={() => { props.onApplyPageRatio?.("standard"); setRatioOpen(false); }}>标准 4:3</button>
          </div>
        }
      >
        <button type="button" className="pptr__tool" title="幻灯片比例" aria-label="幻灯片比例" aria-haspopup="menu" disabled={props.saving || props.slideLocked}>
          <Glyph name="page" />
          <span>幻灯片比例</span>
          <i />
        </button>
      </Popover>

      <Tool label="设置背景" icon="effect" disabled={!props.hasSlide || props.saving || props.slideLocked} onClick={props.onOpenSlideInspector} />
      <Tool label="母版与版式" icon="page" disabled={props.saving || props.slideLocked} onClick={props.onOpenDeckInspector} />
    </div>
  );
}

function TransitionPanel({ props }: { props: PresentationCommandBarProps }) {
  const [durationMs, setDurationMs] = useState(props.currentTransition?.durationMs ?? 500);
  const currentKind = props.currentTransition?.kind ?? "none";
  useEffect(() => {
    setDurationMs(props.currentTransition?.durationMs ?? 500);
  }, [props.activeSlideId, props.currentTransition?.durationMs]);
  const apply = (kind: "none" | "fade" | "push" | "wipe", all = false, nextDuration = durationMs) => {
    props.onApplyTransition?.(kind === "none" ? null : { kind, durationMs: nextDuration }, all);
  };
  return (
    <div className="pptr__panel" role="toolbar" aria-label="切换工具栏">
      <Tool label="无切换" icon="page" active={currentKind === "none"} disabled={!props.hasSlide || props.saving || props.slideLocked} onClick={() => apply("none")} />
      <Tool label="淡化" icon="effect" active={currentKind === "fade"} disabled={!props.hasSlide || props.saving || props.slideLocked} onClick={() => apply("fade")} />
      <Tool label="推进" icon="animation" active={currentKind === "push"} disabled={!props.hasSlide || props.saving || props.slideLocked} onClick={() => apply("push")} />
      <Tool label="擦除" icon="beauty" active={currentKind === "wipe"} disabled={!props.hasSlide || props.saving || props.slideLocked} onClick={() => apply("wipe")} />
      <Divider />
      <label className="pptr__inline-field">
        <span>时长</span>
        <Select
          inline
          size="sm"
          aria-label="切换时长"
          disabled={!props.hasSlide || props.saving || props.slideLocked}
          value={durationMs}
          onChange={(e) => {
            const nextMs = Number(e.target.value);
            setDurationMs(nextMs);
            if (currentKind !== "none") apply(currentKind, false, nextMs);
          }}
        >
          {![300, 500, 800, 1200].includes(durationMs) && <option value={durationMs}>{durationMs / 1000} 秒</option>}
          <option value={300}>0.3 秒</option>
          <option value={500}>0.5 秒</option>
          <option value={800}>0.8 秒</option>
          <option value={1200}>1.2 秒</option>
        </Select>
      </label>
      <Tool
        label="应用到全部"
        icon="copy"
        disabled={!props.hasSlide || props.saving || props.slideLocked}
        onClick={() => apply(currentKind, true)}
      />
    </div>
  );
}

function AnimationPanel({ props }: { props: PresentationCommandBarProps }) {
  const disabled = !props.hasSlide || !props.hasSelection || props.saving;
  return (
    <div className="pptr__panel" role="toolbar" aria-label="动画工具栏">
      <Tool label="出现" icon="animation" disabled={disabled} onClick={() => props.onQuickAnimation?.("appear")} />
      <Tool label="淡入" icon="effect" disabled={disabled} onClick={() => props.onQuickAnimation?.("fade")} />
      <Tool label="飞入" icon="beauty" disabled={disabled} onClick={() => props.onQuickAnimation?.("flyIn")} />
      <Tool label="擦除" icon="arrange" disabled={disabled} onClick={() => props.onQuickAnimation?.("wipe")} />
      <Divider />
      <Tool label="动画窗格" icon="page" disabled={!props.hasSlide || props.saving} onClick={props.onOpenSlideInspector} />
      <Tool label="播放预览" icon="play" disabled={!props.hasSlide || props.saving} onClick={props.onPlayFromCurrent ?? props.onPlay} />
    </div>
  );
}

function SimplePanel({ tab, props }: { tab: string; props: PresentationCommandBarProps }) {
  if (tab === "切换") return <TransitionPanel props={props} />;
  if (tab === "动画") return <AnimationPanel props={props} />;
  if (tab === "模板与导出") {
    return (
      <div className="pptr__panel pptr__template-exports" role="toolbar" aria-label="模板与导出工具栏">
        <Tool label="免费模板库" icon="beauty" onClick={props.onOpenTemplates} />
        <Tool label="下载 PPTX" icon="download" href={props.exportHref} onClick={props.onExportPptx} download disabled={!props.hasSlide} />
        <Tool label="导出 HTML" icon="pdf" disabled={!props.hasSlide} onClick={props.onExportHtml} />
        <Tool label="导出 Markdown" icon="page" disabled={!props.hasSlide} onClick={props.onExportMarkdown} />
        <Tool label="生成图片" icon="image" disabled={!props.hasSlide} onClick={props.onExportPng} />
      </div>
    );
  }
  const tools: Record<string, ToolProps[]> = {
    放映: [
      { label: "从头播放", icon: "play", disabled: !props.hasSlide, onClick: props.onPlay },
      { label: "从当前页播放", icon: "play", disabled: !props.hasSlide, onClick: props.onPlayFromCurrent ?? props.onPlay },
      { label: "演讲者视图", icon: "view", disabled: !props.hasSlide, onClick: props.onPresenter },
      { label: "导出讲义 HTML", icon: "pdf", disabled: !props.hasSlide, onClick: props.onExportHtml },
      { label: "打印讲义", icon: "print", disabled: !props.hasSlide, onClick: props.onPrint },
    ],
    审阅: [
      { label: "添加评论", icon: "comment", disabled: !props.hasSlide, onClick: props.onAddReview },
      { label: "评论列表", icon: "review", onClick: props.onListReviews },
      { label: "查找替换", icon: "search", disabled: !props.hasSlide, onClick: props.onOpenFindReplace },
      { label: "历史版本", icon: "review", onClick: props.onOpenHistory },
      { label: "文稿信息", icon: "page", onClick: props.onOpenInfo },
      { label: "快捷键", icon: "settings", onClick: props.onOpenShortcuts },
    ],
    视图: [
      { label: "普通视图", icon: "view", active: (props.viewMode ?? "normal") === "normal", onClick: () => props.onViewModeChange?.("normal") },
      { label: "幻灯片浏览", icon: "table", active: props.viewMode === "sorter", onClick: () => props.onViewModeChange?.("sorter") },
      { label: "显示标尺", icon: "page", active: props.showRulers, onClick: props.onToggleRulers },
      { label: "网格辅助线", icon: "arrange", active: props.showGridlines, onClick: props.onToggleGridlines },
      { label: "演讲者备注栏", icon: "comment", active: props.showNotes, onClick: props.onToggleNotes },
      { label: `主题：${props.themeLabel ?? (props.darkTheme ? "深邃黑" : "纯净白")}`, icon: "effect", active: props.themeName ? props.themeName !== "office-light" : props.darkTheme, onClick: props.onToggleTheme },
      { label: "适应窗口", icon: "view", active: props.zoom === "fit", onClick: () => props.onZoomChange?.("fit") },
    ],
    效率工具: [
      { label: "免费模板库", icon: "beauty", onClick: props.onOpenTemplates },
      { label: "查找替换", icon: "search", disabled: !props.hasSlide, onClick: props.onOpenFindReplace },
      { label: "导出单页 PNG", icon: "image", disabled: !props.hasSlide, onClick: props.onExportPng },
      { label: "导出 HTML", icon: "pdf", disabled: !props.hasSlide, onClick: props.onExportHtml },
      { label: "导出 Markdown", icon: "page", disabled: !props.hasSlide, onClick: props.onExportMarkdown },
      { label: "下载 PPTX", icon: "download", href: props.exportHref, onClick: props.onExportPptx, download: true, disabled: !props.hasSlide || props.saving },
      { label: "打印 / PDF", icon: "print", disabled: !props.hasSlide, onClick: props.onPrint },
    ],
  };
  return (
    <div className="pptr__panel" role="toolbar" aria-label={`${tab}工具栏`}>
      {(tools[tab] ?? []).map((tool) => (
        <Tool key={tool.label} {...tool} />
      ))}
    </div>
  );
}

const TABS = ["开始", "插入", "美化", "切换", "动画", "放映", "审阅", "视图", "效率工具", "模板与导出"] as const;

export function PresentationCommandBar(props: PresentationCommandBarProps) {
  const [tab, setTab] = useState<(typeof TABS)[number]>("开始");
  const enabled = resolvePresentationCommandBarAvailability(props.hasSlide, props.availableCapabilities);
  if (props.slideLocked) props = { ...props, hasSelection: false, canSetFont: false,
    canAlignText: false, canAlignFrame: false, canStyleShape: false, canStroke: false,
    canArrange: false, canBringForward: false, canSendBackward: false, canUngroup: false, canDistribute: false };
  return (
    <section className="pptr" aria-label="演示文稿功能区">
      <div className="pptr__tabs" role="tablist" aria-label="演示文稿标签页">
        {TABS.map((label) => (
          <button
            key={label}
            type="button"
            role="tab"
            aria-selected={tab === label}
            className={tab === label ? "is-active" : ""}
            onPointerDown={props.editingText && label === "插入" ? e => e.preventDefault() : undefined}
            onClick={() => setTab(label)}
          >
            {label}
          </button>
        ))}
      </div>
      {tab === "开始" ? (
        <StartPanel props={props} onOpenAnimation={() => setTab("动画")} enabled={enabled} />
      ) : tab === "插入" ? (
        <InsertPanel props={props} enabled={props.slideLocked ? { ...enabled, insert: false, insertImage: false, insertChart: false } : enabled} />
      ) : tab === "美化" ? (
        <BeautyPanel props={props} />
      ) : (
        <SimplePanel tab={tab} props={props} />
      )}
    </section>
  );
}
