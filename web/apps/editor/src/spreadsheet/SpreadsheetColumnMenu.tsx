import { useLayoutEffect, useRef, useState } from "react";
import { columnToLetters } from "@open-office/spreadsheet-ui";

export type ColumnMenuAction =
  | "validation"
  | "privacy"
  | "cut"
  | "copy"
  | "paste"
  | "pasteValues"
  | "pasteFormats"
  | "insertLeft"
  | "insertRight"
  | "delete"
  | "groupColumns"
  | "ungroupColumns"
  | "hide"
  | "unhide"
  | "resetWidth"
  | "width"
  | "autoWidth"
  | "sortAsc"
  | "sortDesc"
  | "clearContents"
  | "clearFormats";

export function SpreadsheetColumnMenu({
  x,
  y,
  spans, canLayout, canUnhide,
  busy,
  canValidate, canPaste, canManage, protectedWorkbook, canSort, canGroupColumns, canUngroupColumns,
  onAction,
  onClose,
}: {
  x: number;
  y: number;
  column: number;
  spans: {start:number;end:number}[];
  canLayout: boolean;
  canUnhide: boolean;
  busy: boolean;
  canValidate?: boolean; canPaste: boolean; canManage: boolean; protectedWorkbook: boolean; canSort: boolean;
  canGroupColumns?: boolean; canUngroupColumns?: boolean;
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

  const colLabel = spans.map(span => span.start === span.end ? columnToLetters(span.start)
    : columnToLetters(span.start)+"–"+columnToLetters(span.end)).join("、");
  const item = (action: ColumnMenuAction, label: string, shortcut?: string, disabled = false) => (
    <button
      type="button"
      role="menuitem"
      aria-label={label}
      disabled={busy || disabled || (protectedWorkbook && ["insertLeft", "insertRight", "delete", "groupColumns", "ungroupColumns"].includes(action))
        || (!canSort && ["sortAsc", "sortDesc"].includes(action))}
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
        className="ss__ctxmenu ss__rowmenu ss__columnmenu"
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
        <div className="ss__rowmenu-caption" style={{overflowWrap:"anywhere"}}>第 {colLabel} 列</div>
        {canValidate && item("validation", "单选 / 多选")}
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
        {canGroupColumns !== undefined && (
          <>
            <hr />
            {item("groupColumns", "创建列分组", undefined, !canGroupColumns)}
            {item("ungroupColumns", "取消列分组", undefined, !canUngroupColumns)}
          </>
        )}
        <hr />
        <div className="ss__rowmenu-caption">限制他人查看请用「隐私填写」</div>
        {item("hide", "隐藏列", undefined, !canLayout)}
        {item("unhide", "取消隐藏列", undefined, !canLayout || !canUnhide)}
        {item("width", "设置列宽…", undefined, !canLayout)}
        {item("autoWidth", "自适应列宽", undefined, !canLayout)}
        {item("resetWidth", "恢复默认列宽", undefined, !canLayout)}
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
