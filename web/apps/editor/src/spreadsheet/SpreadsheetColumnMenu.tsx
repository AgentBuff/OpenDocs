import { useLayoutEffect, useRef, useState } from "react";
import { columnToLetters } from "@open-office/spreadsheet-ui";

export type ColumnMenuAction =
  | "privacy"
  | "cut"
  | "copy"
  | "paste"
  | "pasteValues"
  | "pasteFormats"
  | "insertLeft"
  | "insertRight"
  | "delete"
  | "width"
  | "autoWidth"
  | "sortAsc"
  | "sortDesc"
  | "clearContents"
  | "clearFormats";

export function SpreadsheetColumnMenu({
  x,
  y,
  column,
  busy,
  canPaste, canManage, protectedWorkbook, privacyEnabled,
  onAction,
  onClose,
}: {
  x: number;
  y: number;
  column: number;
  busy: boolean;
  canPaste: boolean; canManage: boolean; protectedWorkbook: boolean; privacyEnabled: boolean;
  onAction: (action: ColumnMenuAction, count?: number) => void;
  onClose: () => void;
}) {
  const ref = useRef<HTMLDivElement>(null);
  const [count, setCount] = useState("1");
  const [position, setPosition] = useState({ left: x, top: y });
  const valid = /^\d+$/.test(count) && Number(count) >= 1 && Number(count) <= 100;

  useLayoutEffect(() => {
    const menu = ref.current;
    if (!menu) return;
    const place = () => {
      const rect = menu.getBoundingClientRect();
      setPosition({
        left: Math.max(8, Math.min(x, window.innerWidth - rect.width - 8)),
        top: Math.max(8, Math.min(y, window.innerHeight - rect.height - 8)),
      });
    };
    place();
    menu.querySelector<HTMLButtonElement>("button:not(:disabled)")?.focus();
    const observer = new ResizeObserver(place);
    observer.observe(menu);
    window.addEventListener("resize", place);
    return () => {
      observer.disconnect();
      window.removeEventListener("resize", place);
    };
  }, [x, y]);

  const colLabel = columnToLetters(column);
  const item = (action: ColumnMenuAction, label: string, shortcut?: string, disabled = false) => (
    <button
      type="button"
      role="menuitem"
      aria-label={label}
      disabled={busy || disabled || (protectedWorkbook && ["insertLeft", "insertRight", "delete"].includes(action))
        || (privacyEnabled && ["sortAsc", "sortDesc"].includes(action))}
      onClick={() => onAction(action, Number(count))}
    >
      <span>{label}</span>
      {shortcut && <kbd>{shortcut}</kbd>}
    </button>
  );

  return (
    <>
      <div
        className="ss__ctxmenu-overlay"
        onPointerDown={onClose}
        onContextMenu={(event) => {
          event.preventDefault();
          onClose();
        }}
      />
      <div
        ref={ref}
        className="ss__ctxmenu ss__rowmenu"
        role="menu"
        aria-label="列操作"
        style={position}
        onContextMenu={(event) => event.preventDefault()}
        onKeyDown={(event) => {
          event.stopPropagation();
          if (event.key === "Escape") {
            event.preventDefault();
            onClose();
          }
        }}
      >
        <div className="ss__rowmenu-caption">第 {colLabel} 列</div>
        {item("privacy", "隐私填写", undefined, !canManage)}
        {item("cut", "剪切", "⌘/Ctrl X")}
        {item("copy", "复制", "⌘/Ctrl C")}
        {item("paste", "粘贴", "⌘/Ctrl V", !canPaste)}
        <details>
          <summary>选择性粘贴</summary>
          {item("pasteValues", "仅粘贴值", undefined, !canPaste)}
          {item("pasteFormats", "仅粘贴格式", undefined, !canPaste)}
        </details>
        <hr />
        <label className="ss__rowmenu-count">
          插入列数
          <input
            aria-label="插入列数"
            type="number"
            min="1"
            max="100"
            value={count}
            onChange={(event) => setCount(event.target.value)}
          />
          <span>列</span>
        </label>
        {item("insertLeft", "在左侧插入列", undefined, !valid)}
        {item("insertRight", "在右侧插入列", undefined, !valid)}
        {item("delete", "删除所在列")}
        <hr />
        {item("width", "设置列宽…")}
        {item("autoWidth", "自适应列宽")}
        <hr />
        {item("sortAsc", "按此列升序排序")}
        {item("sortDesc", "按此列降序排序")}
        <hr />
        {item("clearContents", "清除列内容")}
        {item("clearFormats", "清除列格式")}
      </div>
    </>
  );
}
