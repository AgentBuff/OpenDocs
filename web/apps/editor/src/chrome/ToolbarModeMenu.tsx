import { useCallback, useState } from "react";
import { Icon, MenuItem, MenuPanel, MenuSeparator, Popover } from "@open-office/ui";

export type ToolbarMode = "simple" | "pro" | "hidden";

export function useToolbarMode(storageKey: string) {
  const [mode, setMode] = useState<ToolbarMode>(() => {
    try {
      const stored = window.localStorage.getItem(storageKey);
      if (stored === "simple" || stored === "hidden") return stored;
    } catch { /* Storage may be unavailable in private browsing. */ }
    return "pro";
  });
  const changeMode = useCallback((next: ToolbarMode) => {
    setMode(next);
    try { window.localStorage.setItem(storageKey, next); } catch { /* Session only. */ }
  }, [storageKey]);
  return [mode, changeMode] as const;
}

export function ToolbarModeMenu({
  mode,
  expandedLabel = "专业工具栏",
  onChange,
}: {
  mode: ToolbarMode;
  expandedLabel?: string;
  onChange: (mode: ToolbarMode) => void;
}) {
  const [open, setOpen] = useState(false);

  const pick = (next: ToolbarMode) => {
    setOpen(false);
    onChange(next);
  };

  return (
    <Popover
      open={open}
      onOpenChange={setOpen}
      placement="bottom-end"
      role="presentation"
      popupClassName="oo-overlay--menu"
      content={(
        <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="工具栏切换">
          <MenuItem icon={mode === "simple" ? <Icon name="check" /> : undefined} onClick={() => pick("simple")}>
            简约工具栏
          </MenuItem>
          <MenuItem icon={mode === "pro" ? <Icon name="check" /> : undefined} onClick={() => pick("pro")}>
            {expandedLabel}
          </MenuItem>
          <MenuSeparator />
          <MenuItem icon={mode === "hidden" ? <Icon name="check" /> : undefined} onClick={() => pick("hidden")}>
            隐藏工具栏
          </MenuItem>
        </MenuPanel>
      )}
    >
      <button
        type="button"
        className="toolbar__utility-button toolbar__mode-chevron"
        aria-label="工具栏切换"
        aria-haspopup="menu"
        aria-expanded={open}
        title={`切换工具栏（当前为${mode === "pro" ? expandedLabel : mode === "simple" ? "简约工具栏" : "隐藏工具栏"}）`}
      >
        <Icon name="arrow-down" />
      </button>
    </Popover>
  );
}
