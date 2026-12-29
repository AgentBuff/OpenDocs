import { useState } from "react";
import { Icon, MenuItem, MenuPanel, MenuSectionTitle, MenuSeparator, Popover } from "@open-office/ui";
import { MenuIcon } from "../icons/index.js";

import type { ToolbarMode as DocumentToolbarMode } from "./ToolbarModeMenu.js";

export interface DocumentFeatureMenuProps {
  disabled?: boolean;
  editingLocked?: boolean;
  tocOpen: boolean;
  reviewOpen: boolean;
  referencesOpen: boolean;
  pageSemanticsOpen: boolean;
  layoutMode: "page" | "wide";
  markdownEnabled: boolean;
  toolbarMode: DocumentToolbarMode;
  onToggleToc: () => void;
  onToggleReview: () => void;
  onToggleReferences: () => void;
  onTogglePageSemantics: () => void;
  onOpenInlineLink: () => void;
  onOpenPageSetup: () => void;
  onToggleFind: () => void;
  onOpenWordStats: () => void;
  onOpenPrintPreview: () => void;
  onPrintPdf: () => void;
  onExportFormat: (format: "docx" | "md" | "html" | "txt") => void;
  onLayoutModeChange: (mode: "page" | "wide") => void;
  onToggleMarkdown: () => void;
  onStartPresentation: () => void;
  onToggleFocusMode: () => void;
  onToolbarModeChange: (mode: DocumentToolbarMode) => void;
  onShowShortcuts: () => void;
}

/**
 * Tencent Docs Row-2 left `菜单 ▾` — mirrors the in-editor Ribbon categories
 * (页面 / 引用 / 审阅 / 视图 / 导出与效率工具) so Simple Toolbar mode stays
 * clean without losing a single capability.
 */
export function DocumentFeatureMenu({
  disabled = false,
  editingLocked = false,
  tocOpen,
  reviewOpen,
  referencesOpen,
  pageSemanticsOpen,
  layoutMode,
  markdownEnabled,
  toolbarMode,
  onToggleToc,
  onToggleReview,
  onToggleReferences,
  onTogglePageSemantics,
  onOpenInlineLink,
  onOpenPageSetup,
  onToggleFind,
  onOpenWordStats,
  onOpenPrintPreview,
  onPrintPdf,
  onExportFormat,
  onLayoutModeChange,
  onToggleMarkdown,
  onStartPresentation,
  onToggleFocusMode,
  onToolbarModeChange,
  onShowShortcuts,
}: DocumentFeatureMenuProps) {
  const [open, setOpen] = useState(false);

  const run = (fn: () => void) => {
    setOpen(false);
    fn();
  };

  return (
    <Popover
      open={open}
      onOpenChange={setOpen}
      placement="bottom-start"
      role="presentation"
      popupClassName="oo-overlay--menu"
      content={(
        <MenuPanel className="oo-menu-panel--feature" role="menu" aria-label="功能菜单">
          <MenuSectionTitle>页面与引用</MenuSectionTitle>
          <MenuItem icon={<Icon name="settings" />} disabled={editingLocked} onClick={() => run(onOpenPageSetup)}>页面设置</MenuItem>
          <MenuItem icon={<Icon name="text" />} onClick={() => run(onTogglePageSemantics)}>
            {pageSemanticsOpen ? "✓ 页眉页脚与注释" : "页眉页脚与注释"}
          </MenuItem>
          <MenuItem icon={<Icon name="link" />} disabled={editingLocked} onClick={() => run(onOpenInlineLink)}>文字链接 (⌘K)</MenuItem>
          <MenuItem icon={<Icon name="ordered-list" />} onClick={() => run(onToggleReferences)}>
            {referencesOpen ? "✓ 书签、题注与引用" : "书签、题注与引用"}
          </MenuItem>
          <MenuSeparator />
          <MenuSectionTitle>审阅与查找</MenuSectionTitle>
          <MenuItem icon={<Icon name="search" />} onClick={() => run(onToggleFind)}>查找和替换 (⌘F)</MenuItem>
          <MenuItem icon={<Icon name="text" />} onClick={() => run(onToggleReview)}>
            {reviewOpen ? "✓ 批注与审阅面板" : "批注与审阅面板"}
          </MenuItem>
          <MenuItem icon={<Icon name="ordered-list" />} onClick={() => run(onOpenWordStats)}>字数统计</MenuItem>
          <MenuSeparator />
          <MenuSectionTitle>视图与工具栏</MenuSectionTitle>
          <MenuItem icon={<Icon name="ordered-list" />} onClick={() => run(onToggleToc)}>
            {tocOpen ? "✓ 显示左侧大纲" : "显示左侧大纲"}
          </MenuItem>
          <MenuItem icon={<Icon name="text" />} onClick={() => run(() => onLayoutModeChange(layoutMode === "page" ? "wide" : "page"))}>
            {layoutMode === "page" ? "切换 Web 宽屏版式" : "切换连页纸张版式"}
          </MenuItem>
          <MenuItem icon={<Icon name="text" />} onClick={() => run(onOpenPrintPreview)}>分页预览</MenuItem>
          <MenuItem icon={<Icon name="text" />} onClick={() => run(onStartPresentation)}>本地演示</MenuItem>
          <MenuItem icon={<Icon name="text" />} onClick={() => run(onToggleFocusMode)}>专注全屏模式</MenuItem>
          <MenuItem icon={<Icon name="settings" />} onClick={() => run(() => onToolbarModeChange(toolbarMode === "pro" ? "simple" : "pro"))}>
            {toolbarMode === "pro" ? "切换到简约工具栏" : "切换到专业工具栏"}
          </MenuItem>
          <MenuSeparator />
          <MenuSectionTitle>导出与效率工具</MenuSectionTitle>
          <MenuItem icon={<Icon name="download" />} onClick={() => run(() => onExportFormat("docx"))}>导出 Word (.docx)</MenuItem>
          <MenuItem icon={<Icon name="download" />} onClick={() => run(() => onExportFormat("md"))}>导出 Markdown (.md)</MenuItem>
          <MenuItem icon={<Icon name="download" />} onClick={() => run(onPrintPdf)}>打印 / 另存 PDF</MenuItem>
          <MenuItem icon={<Icon name="code" />} onClick={() => run(onToggleMarkdown)}>
            Markdown 快捷输入：{markdownEnabled ? "已开启" : "已关闭"}
          </MenuItem>
          <MenuItem icon={<Icon name="search" />} onClick={() => run(onShowShortcuts)}>快捷键指南 (⌘/)</MenuItem>
        </MenuPanel>
      )}
    >
      <button
        type="button"
        className="toolbar__feature-menu-btn"
        disabled={disabled}
        aria-label="菜单"
        aria-haspopup="menu"
        aria-expanded={open}
        title="文档功能菜单"
      >
        <MenuIcon className="toolbar__feature-menu-icon" />
        <span>菜单</span>
        <Icon name="arrow-down" className="toolbar__insert-chevron" />
      </button>
    </Popover>
  );
}
