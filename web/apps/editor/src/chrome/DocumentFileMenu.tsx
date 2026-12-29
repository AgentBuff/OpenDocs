import { useState } from "react";
import { Icon, MenuItem, MenuPanel, MenuSectionTitle, MenuSeparator, Popover, THEME_OPTIONS, type ThemeName } from "@open-office/ui";
import { HamburgerIcon } from "../icons/index.js";

export interface DocumentFileMenuProps {
  disabled?: boolean;
  canDuplicate?: boolean;
  saveLocked?: boolean;
  theme?: ThemeName;
  isDarkTheme?: boolean;
  variant?: "hamburger" | "text";
  onNewDocument: () => void;
  onDuplicateDocument: () => void;
  onSave: () => void;
  onNameVersion: () => void;
  onHistory: () => void;
  onExport: (format: "docx" | "md" | "html" | "txt") => void;
  onPrintPreview: () => void;
  onPrintPdf: () => void;
  onShowInfo: () => void;
  onShowShortcuts: () => void;
  onStartPresentation: () => void;
  onSelectTheme?: (theme: ThemeName) => void;
  onToggleTheme: () => void;
}

export function DocumentFileMenu({
  disabled = false,
  canDuplicate = true,
  saveLocked,
  theme,
  isDarkTheme = false,
  variant = "hamburger",
  onNewDocument,
  onDuplicateDocument,
  onSave,
  onNameVersion,
  onHistory,
  onExport,
  onPrintPreview,
  onPrintPdf,
  onShowInfo,
  onShowShortcuts,
  onStartPresentation,
  onSelectTheme,
  onToggleTheme,
}: DocumentFileMenuProps) {
  const [open, setOpen] = useState(false);
  const currentTheme: ThemeName = theme ?? (isDarkTheme ? "office-dark" : "office-light");

  const run = (fn: () => void) => {
    setOpen(false);
    fn();
  };

  return (
    <Popover
      open={open}
      onOpenChange={setOpen}
      placement={variant === "hamburger" ? "bottom-end" : "bottom-start"}
      role="presentation"
      popupClassName="oo-overlay--menu"
      content={(
        <MenuPanel className="oo-menu-panel--file" role="menu" aria-label="文件菜单">
          <MenuSectionTitle>文档</MenuSectionTitle>
          <MenuItem icon={<Icon name="plus" />} onClick={() => run(onNewDocument)}>新建空白文档</MenuItem>
          {canDuplicate && <MenuItem icon={<Icon name="copy" />} onClick={() => run(onDuplicateDocument)}>生成副本</MenuItem>}
          <MenuItem icon={<Icon name="check" />} onClick={() => run(onSave)}>保存 (⌘S)</MenuItem>
          <MenuItem disabled={saveLocked} icon={<Icon name="history" />} onClick={() => run(onNameVersion)}>保存版本</MenuItem>
          <MenuItem icon={<Icon name="history" />} onClick={() => run(onHistory)}>历史版本</MenuItem>
          <MenuSeparator />
          <MenuSectionTitle>导出与打印</MenuSectionTitle>
          <MenuItem icon={<Icon name="download" />} onClick={() => run(() => onExport("docx"))}>导出 Word (.docx)</MenuItem>
          <MenuItem icon={<Icon name="download" />} onClick={() => run(() => onExport("md"))}>导出 Markdown (.md)</MenuItem>
          <MenuItem icon={<Icon name="download" />} onClick={() => run(() => onExport("html"))}>导出网页 (.html)</MenuItem>
          <MenuItem icon={<Icon name="download" />} onClick={() => run(() => onExport("txt"))}>导出纯文本 (.txt)</MenuItem>
          <MenuItem icon={<Icon name="text" />} onClick={() => run(onPrintPreview)}>分页预览</MenuItem>
          <MenuItem icon={<Icon name="download" />} onClick={() => run(onPrintPdf)}>打印 / 另存 PDF</MenuItem>
          <MenuSeparator />
          <MenuItem icon={<Icon name="settings" />} onClick={() => run(onShowInfo)}>文档信息</MenuItem>
          <MenuItem icon={<Icon name="search" />} onClick={() => run(onShowShortcuts)}>快捷键与 Markdown 指南 (⌘/)</MenuItem>
          <MenuItem icon={<Icon name="text" />} onClick={() => run(onStartPresentation)}>本地演示</MenuItem>
          <MenuSeparator />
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
              onClick={() => run(() => (onSelectTheme ? onSelectTheme(option.id) : onToggleTheme()))}
            >
              {option.label}
            </MenuItem>
          ))}
        </MenuPanel>
      )}
    >
      {variant === "hamburger" ? (
        <button
          type="button"
          className="editor__topbar-icon-btn"
          disabled={disabled}
          aria-label="文件菜单"
          aria-haspopup="menu"
          aria-expanded={open}
          title="文件与文档设置"
        >
          <HamburgerIcon />
        </button>
      ) : (
        <button
          type="button"
          className="btn btn--ghost btn--sm editor__file-menu-btn"
          disabled={disabled}
          aria-label="文件菜单"
          aria-haspopup="menu"
          aria-expanded={open}
        >
          <span>文件</span>
          <Icon name="arrow-down" />
        </button>
      )}
    </Popover>
  );
}
