import { documentSizeOptions, sizeLabel, sizePoints } from "../typography/documentSizes.js";
import {lineHeightLabel} from "../blocks/paragraphLayout.js";
import type {LineHeight} from "@open-office/schema/artifact";
import { STYLE_GALLERY_ITEMS, paragraphStyleKey } from "../toolbar/documentStyles.js";
import { Icon, Popover, Toolbar, ToolbarButton, ToolbarField, ToolbarGroup, ToolbarSelect, ToolbarSplitGroup } from "@open-office/ui";
import { useLayoutEffect, useRef, useState, type CSSProperties, type ReactNode } from "react";
import type { DocumentBlockKind, DocumentCommand } from "@open-office/schema/artifact";
import { action, shortcutLabels } from "../actions/registry.js";
import type { ActionId, EditorActionContext } from "../actions/registry.js";
import { blockToolbarSections } from "../toolbar/items.js";
import type { ToolbarItem } from "../toolbar/items.js";
import { InsertMenu } from "../toolbar/InsertMenu.js";
import { ColorPalette } from "./ColorPalette.js";
import { useDocumentColor, type DocumentColor, type DocumentColorProps } from "./documentColors.js";
import { LINE_HEIGHT_PRESETS } from "./ParagraphSettingsDialog.js";
import type { ContentTemplateDescriptor } from "../toolbar/contentTemplates.js";
import type { ToolbarSelectionState } from "../toolbar/selectionState.js";
import { FontPicker } from "../typography/FontPicker.js";
import { BookmarkIcon, HeaderFooterIcon, SaveIcon } from "../icons/index.js";

type ActionToolbarItem = ToolbarItem & { kind: "button" | "toggle" };

export function BlockToolbar({
  activeKind,
  actionContext,
  formatPainterActive,
  insertEnabled,
  onInsertCode,
  onInsertQuote,
  onInsertCallout,
  onInsertTodo,
  onInsertDivider,
  onInsertImage,
  onInsertAttachment,
  onInsertPageBreak,
  onInsertFormula,
  onInsertToc,
  onInsertCountdown,
  onInsertTemplate,
  onOpenSymbolPicker,
  onInlineAttrs,
  onCaptureInlineAttrs,
  onBlockPresentation,
  onHistory,
  historyOpen,
  onExport,
  exportDisabled,
  onPageSetupOpenChange,
  pageSetupOpen,
  pageSetupPanel,
  onSave,
  saveDisabled,
  lineHeight,
  colors,
  onParagraphSettings,
  editingLocked, suggesting, onSuggestFormat,
  toolbarSelection,
  activePresentation,
  leftSlot,
  rightSlot,
  onOpenInlineLink,
  onToggleReferences,
  referencesOpen = false,
  onTogglePageSemantics,
  pageSemanticsOpen = false,
  onToggleFind,
  findOpen = false,
}: {
  activeKind: DocumentBlockKind;
  actionContext: EditorActionContext;
  formatPainterActive: boolean;
  insertEnabled: boolean;
  onInsertCode: () => void;
  onInsertQuote: () => void;
  onInsertCallout: () => void;
  onInsertTodo: () => void;
  onInsertDivider: () => void;
  onInsertImage: (file: File) => Promise<void> | void;
  onInsertAttachment: (file: File, kind?: "video") => Promise<void> | void;
  onInsertPageBreak?: () => void;
  onInsertFormula?: () => void;
  onInsertToc?: () => void;
  onInsertCountdown?: () => void;
  onInsertTemplate?: (templateId: ContentTemplateDescriptor["id"]) => void;
  onOpenSymbolPicker?: () => void;
  onInlineAttrs: (attrs: Record<string, unknown | null>) => void;
  onCaptureInlineAttrs?: () => (attrs: Record<string, unknown | null>) => void;
  onBlockPresentation: (patch: Extract<DocumentCommand, { type: "setBlockPresentation" }>["patch"]) => void;
  onHistory?: () => void;
  historyOpen: boolean;
  onExport?: () => void;
  exportDisabled: boolean;
  onPageSetupOpenChange: (open: boolean) => void;
  pageSetupOpen: boolean;
  pageSetupPanel: React.ReactNode;
  onSave: () => void;
  saveDisabled: boolean;
  lineHeight?: LineHeight;
  colors: DocumentColorProps["colors"];
  onParagraphSettings: () => void;
  editingLocked: boolean;
  suggesting?: boolean;
  onSuggestFormat?: import("../interaction/reviewFormat.js").FormatReviewActions["suggest"];
  toolbarSelection: ToolbarSelectionState;
  activePresentation: {
    namedStyle?: string;
    align: "left" | "center" | "right" | "justify";
    wordBreak: boolean;
    list: "bullet" | "ordered" | null;
  };
  leftSlot?: ReactNode;
  rightSlot?: ReactNode;
  onOpenInlineLink?: () => void;
  onToggleReferences?: () => void;
  referencesOpen?: boolean;
  onTogglePageSemantics?: () => void;
  pageSemanticsOpen?: boolean;
  onToggleFind?: () => void;
  findOpen?: boolean;
}) {
  const bar = useRef<HTMLDivElement>(null);
  const pager = useRef<HTMLDivElement>(null);
  const [edges, setEdges] = useState({ left: false, right: false });
  useLayoutEffect(() => {
    const row = bar.current?.querySelector<HTMLElement>(".oo-toolbar__row");
    if (!row) return;
    const measure = () => {
      // Include the space we can reclaim when the pager disappears.
      const end = row.scrollWidth - row.clientWidth;
      const overflow = end > (pager.current?.offsetWidth ?? 0);
      const left = overflow && row.scrollLeft > 1;
      const right = overflow && row.scrollLeft < end - 1;
      setEdges(prev => prev.left === left && prev.right === right ? prev : { left, right });
    };
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(row);
    for (const child of row.children) observer.observe(child);
    row.addEventListener("scroll", measure);
    return () => {
      row.removeEventListener("scroll", measure);
      observer.disconnect();
    };
  }, []);
  const scrollToolbar = (direction: number) => {
    const row = bar.current?.querySelector<HTMLElement>(".oo-toolbar__row");
    if (row) row.scrollBy({ left: direction * Math.max(1, row.clientWidth - 48) });
  };
  const kind = paragraphStyleKey(activeKind, activePresentation.namedStyle);
  const formatEnabled = suggesting ? !!onSuggestFormat : actionContext.hasTextSelection || actionContext.hasTextCaret;
  const proposedAction = (id: string) => {
    switch (id) {
      case "clearFormat": return () => onSuggestFormat?.("clearFormat");
      case "increaseFontSize": return () => onInlineAttrs({ fontSizeStep: 1 });
      case "decreaseFontSize": return () => onInlineAttrs({ fontSizeStep: -1 });
      case "bold": case "italic": case "underline": return () => onSuggestFormat?.(id);
      case "strike": return () => onSuggestFormat?.("strikethrough");
      case "superscript": case "subscript": return () => onInlineAttrs({ verticalAlign: toolbarSelection.verticalAlign === id ? null : id });
      default: return null;
    }
  };
  const renderAction = (item: ActionToolbarItem) => {
    const actionId = item.action;
    if (!actionId || actionId === "insert-menu" || actionId === "kind-select") return null;
    const registered = action(actionId as ActionId);
    const { title, shortcuts } = shortcutLabels(registered);
    const alignment = registered.alignment;
    if (alignment) {
      const current = suggesting ? toolbarSelection.reviewAlignment : activePresentation;
      const active = current?.align === alignment.align && (alignment.align !== "justify" || current.wordBreak === alignment.wordBreak);
      return (
        <ToolbarButton key={item.id} active={active} aria-label={registered.title} title={title} aria-keyshortcuts={shortcuts}
          disabled={suggesting ? !formatEnabled || current === undefined || active : !registered.isEnabled(actionContext)}
          onClick={() => suggesting ? onSuggestFormat?.(alignment) : registered.run(actionContext)}>
          {item.icon && <Icon name={item.icon} />}
        </ToolbarButton>
      );
    }
    const propose = suggesting ? proposedAction(actionId) : null;
    const active = item.action === "formatPainter"
      ? formatPainterActive
      : item.action === "bold"
        ? toolbarSelection.marks.bold
        : item.action === "italic"
          ? toolbarSelection.marks.italic
          : item.action === "underline"
            ? toolbarSelection.marks.underline
            : item.action === "strike"
              ? toolbarSelection.marks.strikethrough
              : item.action === "superscript"
                ? toolbarSelection.verticalAlign === "superscript"
                : item.action === "subscript"
                  ? toolbarSelection.verticalAlign === "subscript"
                  : item.action === "bulletList"
                    ? activeKind.type !== "heading" && activePresentation.list === "bullet"
                    : item.action === "orderedList"
                      ? activeKind.type !== "heading" && activePresentation.list === "ordered"
                      : item.action === "todo" && activeKind.type === "todo";
    return (
      <ToolbarButton
        key={item.id}
        tone={item.action === "delete" ? "danger" : "default"}
        active={active}
        aria-label={registered.title}
        aria-keyshortcuts={shortcuts}
        onClick={propose ?? ((event) => {
          if (actionId === "formatPainter" && event.detail === 2) actionContext.onFormatPainter(true);
          else registered.run(actionContext);
        })}
        disabled={propose ? !formatEnabled || (actionId === "clearFormat" && !toolbarSelection.canSuggestClear) : !registered.isEnabled(actionContext)}
        title={actionId === "formatPainter" ? actionContext.formatPainterHint : title}
      >
        {item.icon && <Icon name={item.icon} />}
      </ToolbarButton>
    );
  };

  const renderToolbarItem = (item: ToolbarItem) => {
    if (item.kind === "button" || item.kind === "toggle") return renderAction(item as ActionToolbarItem);
    if (item.kind === "menu" && item.action === "insert-menu") {
      return <InsertMenu
        key={item.id}
        disabled={!insertEnabled}
        onInsert={actionContext.onInsert}
        onInsertCode={onInsertCode}
        onInsertQuote={onInsertQuote}
        onInsertCallout={onInsertCallout}
        onInsertTodo={onInsertTodo}
        onInsertDivider={onInsertDivider}
        onInsertLink={actionContext.onLink}
        onInsertImage={onInsertImage}
        onInsertAttachment={onInsertAttachment}
        onInsertTable={actionContext.onInsertTable}
        onInsertPageBreak={onInsertPageBreak}
        onInsertFormula={onInsertFormula}
        onInsertToc={onInsertToc}
        onInsertCountdown={onInsertCountdown}
        onInsertTemplate={onInsertTemplate}
        onOpenSymbolPicker={onOpenSymbolPicker}
      />;
    }
    if (item.kind === "select" && item.action === "kind-select") return <span key={item.id}>{renderKindSelect()}</span>;
    return null;
  };

  const renderKindSelect = () => (
    <ToolbarSelect
      className="toolbar-select--kind"
      value={kind}
      disabled={!actionContext.hasActiveBlock}
      onValueChange={(nextValue) => {
        const style = STYLE_GALLERY_ITEMS.find(item => item.key === nextValue);
        if (style) actionContext.onKind(style.kind, style.namedStyle);
      }}
      aria-label="块样式"
      options={STYLE_GALLERY_ITEMS.map(item => ({ value: item.key, label: item.label }))}
    />
  );

  const renderFontControls = () => (
    <>
      <FontPicker
        className="toolbar-select--font"
        value={toolbarSelection.fontFamily ?? ""}
        disabled={!formatEnabled}
        onChange={nextValue => onInlineAttrs({ fontFamily: nextValue || null, ...(suggesting ? {} : { westernFontFamily: null }) })}
        captureChange={onCaptureInlineAttrs ? () => {
          const apply = onCaptureInlineAttrs();
          return nextValue => apply({ fontFamily: nextValue || null, ...(suggesting ? {} : { westernFontFamily: null }) });
        } : undefined}
      />
      <ToolbarSelect
        className="toolbar-select--size"
        value={sizeLabel(toolbarSelection.fontSize)}
        disabled={!formatEnabled}
        onValueChange={(nextValue) => {
          onInlineAttrs({ fontSize: sizePoints(nextValue) });
        }}
        aria-label="字号"
        placeholder={String(toolbarSelection.fontSize ?? "字号")}
        options={documentSizeOptions}
      />
    </>
  );

  const renderColorControls = () => (["shading", "color", "highlight"] as const).map(field => (
    <ToolbarColorSplit key={field} field={field} colors={colors}
      toolbarSelection={toolbarSelection} onInlineAttrs={onInlineAttrs} onCaptureInlineAttrs={onCaptureInlineAttrs}
      disabled={!formatEnabled} mode={suggesting ? "review" : editingLocked ? "locked" : "direct"} />
  ));

  const renderLineHeight = () => (
    <ToolbarField className="toolbar-field--line-height">
      <Icon name="line-height" />
      <ToolbarSelect
        className="toolbar-select--line-height"
        popupClassName="oo-toolbar-select__popover--line-height"
        value={typeof lineHeight==="object" ? lineHeightLabel(lineHeight) : String(lineHeight ?? 1)}
        disabled={!actionContext.hasActiveBlock}
        onValueChange={(nextValue) => {
          const lineHeight = Number(nextValue);
          if (Number.isFinite(lineHeight)) onBlockPresentation({ lineHeight });
        }}
        aria-label="行距"
        options={[
          ...(lineHeight!==undefined && !LINE_HEIGHT_PRESETS.some(v=>v===lineHeight) ? [{value:typeof lineHeight==="number"?String(lineHeight):lineHeightLabel(lineHeight),label:lineHeightLabel(lineHeight)}] : []),
          ...LINE_HEIGHT_PRESETS.map(value => ({ value: String(value), label: String(value) })),
        ]}
      />
    </ToolbarField>
  );

  return (
    <div className="editor__toolbar-shell">
      <div className="editor__toolbar-bar" ref={bar}>
        <Toolbar className="toolbar--blocks" density="compact" role="toolbar" aria-label="文档工具栏">
          {leftSlot && (
            <ToolbarGroup className="toolbar__group--feature-menu" role="group" aria-label="功能菜单">
              {leftSlot}
            </ToolbarGroup>
          )}
          {blockToolbarSections.map((section) => (
            <ToolbarGroup className={`toolbar__group--${section.id}`} role="group" aria-label={section.label} key={section.id}>
              {section.id === "text" ? (
                <>
                  {renderKindSelect()}
                  {renderFontControls()}
                  {section.items.filter((item): item is ActionToolbarItem => item.kind === "button" || item.kind === "toggle").map(renderAction)}
                  {renderColorControls()}
                </>
              ) : section.id === "more" ? (
                <>
                  <ToolbarButton aria-label="插入引用" title="插入引用" onClick={onInsertQuote} disabled={!insertEnabled}><Icon name="quote" /></ToolbarButton>
                  <ToolbarButton aria-label="插入高亮块" title="插入高亮块" onClick={onInsertCallout} disabled={!insertEnabled}><Icon name="highlight" /></ToolbarButton>
                  <ToolbarButton aria-label="段落设置" title="段落设置" onClick={onParagraphSettings} disabled={!actionContext.hasActiveBlock}><Icon name="settings" /></ToolbarButton>
                </>
              ) : section.items.map(renderToolbarItem)}
              {section.id === "paragraph" && renderLineHeight()}
            </ToolbarGroup>
          ))}
          <span className="toolbar__utility" role="group" aria-label="文档工具">
            {onOpenInlineLink && (
              <ToolbarButton
                className="toolbar__utility-button"
                onMouseDown={(event) => event.preventDefault()}
                disabled={editingLocked}
                onClick={onOpenInlineLink}
                aria-label="文字链接"
                title="文字链接 (⌘K)"
              >
                <Icon name="link" />
              </ToolbarButton>
            )}
            {onToggleReferences && (
              <ToolbarButton
                className="toolbar__utility-button"
                active={referencesOpen}
                onClick={onToggleReferences}
                aria-label="书签与引用"
                aria-pressed={referencesOpen}
                title="书签、题注与交叉引用"
              >
                <BookmarkIcon />
              </ToolbarButton>
            )}
            {onTogglePageSemantics && (
              <ToolbarButton
                className="toolbar__utility-button"
                active={pageSemanticsOpen}
                onClick={onTogglePageSemantics}
                aria-label="页眉与注释"
                aria-pressed={pageSemanticsOpen}
                title="页眉页脚与注释"
              >
                <HeaderFooterIcon />
              </ToolbarButton>
            )}
            {(onOpenInlineLink || onToggleReferences || onTogglePageSemantics) && (
              <span className="toolbar__utility-sep" aria-hidden="true" />
            )}
            {onHistory && <ToolbarButton className="toolbar__utility-button" active={historyOpen} onClick={onHistory} aria-label="历史版本" title="历史版本" aria-expanded={historyOpen}>
              <Icon name="history" /><span className="toolbar__utility-button-label">历史版本</span>
            </ToolbarButton>}
            {onExport && (
              <button type="button" className="toolbar__utility-button" onClick={onExport} disabled={exportDisabled} aria-label="导出 DOCX" title="导出 DOCX">
                <Icon name="download" /><span className="toolbar__utility-button-label">导出 DOCX</span>
              </button>
            )}
            <Popover
              open={pageSetupOpen}
              onOpenChange={onPageSetupOpenChange}
              placement="bottom-end"
              role="presentation"
              popupClassName="oo-overlay--page-setup"
              content={pageSetupPanel}
            >
              <ToolbarButton className="toolbar__utility-button" active={pageSetupOpen} disabled={editingLocked} aria-label="页面设置" title="页面设置" aria-expanded={pageSetupOpen}>
                <Icon name="settings" /><span className="toolbar__utility-button-label">页面设置</span>
              </ToolbarButton>
            </Popover>
            <ToolbarButton
              className={`toolbar__utility-button toolbar__utility-button--save${!saveDisabled ? " is-dirty" : ""}`}
              onClick={onSave}
              aria-label="保存"
              title={saveDisabled ? "所有更改已保存" : "立即保存 (⌘S)"}
              disabled={saveDisabled}
            >
              <SaveIcon /><span className="toolbar__utility-button-label">保存</span>
            </ToolbarButton>
          </span>
        </Toolbar>
        {(edges.left || edges.right) && (
          <div ref={pager} className="editor__toolbar-pager" role="group" aria-label="浏览工具栏">
            <ToolbarButton aria-label="向左滚动工具栏" title="向左滚动工具栏" disabled={!edges.left} onClick={() => scrollToolbar(-1)}>
              <Icon name="arrow-left" />
            </ToolbarButton>
            <ToolbarButton aria-label="向右滚动工具栏" title="向右滚动工具栏" disabled={!edges.right} onClick={() => scrollToolbar(1)}>
              <Icon name="arrow-right" />
            </ToolbarButton>
          </div>
        )}
        {(onToggleFind || rightSlot) && (
          <div className="editor__toolbar-pinned-right" role="group" aria-label="快捷操作">
            {onToggleFind && (
              <ToolbarButton
                className="toolbar__utility-button"
                active={findOpen}
                onClick={onToggleFind}
                aria-label="查找"
                aria-pressed={findOpen}
                title="查找和替换 (⌘F)"
              >
                <Icon name="search" />
              </ToolbarButton>
            )}
            {rightSlot}
          </div>
        )}
      </div>
    </div>
  );
}

function ToolbarColorSplit(props: DocumentColorProps & { field: DocumentColor; disabled: boolean; mode: import("./documentColors.js").ColorEditMode }) {
  const { field, disabled } = props;
  const { label, role, selected, recent, active, colorBar, open, changeOpen, select, applyPrimary } =
    useDocumentColor(field, props, disabled, props.mode);
  const icon = ({ shading: "bg-colors", color: "font-colors", highlight: "highlight" } as const)[field];
  return (
    <ToolbarSplitGroup className={`toolbar-color-split--${role}`} aria-label={label}>
      <ToolbarButton className={field === "color" ? "toolbar-button--text-accent" : "toolbar-button--highlight"}
        aria-label={label} title={label} active={active} disabled={disabled} onClick={applyPrimary}>
        <span className="toolbar-color-trigger-icon" style={{ "--oo-toolbar-color-value": colorBar } as CSSProperties}>
          <Icon name={icon} />
        </span>
      </ToolbarButton>
      <Popover
        open={open}
        onOpenChange={changeOpen}
        placement="bottom-start"
        role="presentation"
        popupClassName="oo-overlay--toolbar-color"
        content={(
          <ColorPalette role={role} selectedColor={selected} recentColors={recent} onSelect={select} />
        )}
      >
        <ToolbarButton className="oo-toolbar__item--split-arrow" aria-label={`${label}更多选项`} aria-haspopup="menu" disabled={disabled}>
          <Icon name="arrow-down" />
        </ToolbarButton>
      </Popover>
    </ToolbarSplitGroup>
  );
}
