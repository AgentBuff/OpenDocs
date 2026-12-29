import { CLEAR_INLINE_FORMAT } from "../inlineFormat.js";
import { useContextMenuPosition } from "../../chrome/useContextMenuPosition.js";
import { useLayoutEffect, useRef, useState } from "react";
import { MenuItem, MenuPanel, MenuSeparator, Portal } from "@open-office/ui";
import type { TableBorder, TableBorderPreset } from "@open-office/schema/artifact";
import type { TableSelection } from "./model.js";
import { TableBorderMenu } from "./TableBorderMenu.js";
import { useManagedOverlay } from "../../interaction/OverlayCoordinator.js";

type Submenu = "insert" | "delete" | "border" | "align";

interface TableContextMenuProps {
  target: { x: number; y: number; selection: TableSelection };
  onDismiss: () => void;
  onCut: () => void;
  onCopy: () => void;
  onPaste: () => void;
  onFormat: (patch: { textAttrs?: Record<string, unknown>; horizontalAlign?: "left" | "center" | "right"; verticalAlign?: "top" | "middle" | "bottom" }) => void;
  onInsert: (direction: "before" | "after", axis: "row" | "column") => void;
  onDelete: (axis: "row" | "column") => void;
  canDelete: (axis: "row" | "column") => boolean;
  onFont: () => void;
  onReferences: (kind: "bookmark" | "caption") => void;
  onReview: (() => void) | null;
  onMerge: () => void;
  onSplit: () => void;
  onProperties: () => void;
  innerEdges?: { horizontal: boolean; vertical: boolean };
  onApplyBorderPreset: (preset: TableBorderPreset, border: TableBorder) => void;
  canMerge: boolean;
  canSplit: boolean;
  clipboardError?: string | null;
}

export function TableContextMenu({ target, onDismiss, onCut, onCopy, onPaste, onFormat, onInsert, onDelete, canDelete, onFont, onReferences, onReview, onMerge, onSplit, onProperties, innerEdges, onApplyBorderPreset, canMerge, canSplit, clipboardError }: TableContextMenuProps) {
  const [submenu, setSubmenu] = useState<Submenu | null>(null);
  const anchor = useRef<HTMLButtonElement | null>(null);
  const keyboard = useRef(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  const back = () => {
    setSubmenu(null);
    anchor.current?.focus({ preventScroll: true });
  };
  useManagedOverlay({
    id: `table-context-menu:${target.x}:${target.y}`,
    kind: "contextMenu",
    priority: 80,
    rootRef,
    excludedRefs: [submenuRef],
    onDismiss: reason => reason === "escape" && submenu ? back() : onDismiss(),
  });

  useContextMenuPosition(rootRef, target, submenu, anchor, submenuRef);
  useLayoutEffect(() => {
    if (submenu && keyboard.current) submenuRef.current?.querySelector<HTMLButtonElement>('[role="menuitem"]:not(:disabled)')?.focus();
  }, [submenu]);

  const { selection } = target;
  const isRow = selection.kind === "row";
  const isColumn = selection.kind === "column";
  const label = selection.kind === "cell" ? "单元格操作菜单" : isRow ? "行操作菜单" : isColumn ? "列操作菜单" : "表格操作菜单";
  const branch = (kind: Submenu, caption: string) => {
    const open = (button: HTMLButtonElement, byKey: boolean) => {
      anchor.current = button;
      keyboard.current = byKey;
      if (byKey && submenu === kind) {
        submenuRef.current?.querySelector<HTMLButtonElement>('[role="menuitem"]:not(:disabled)')?.focus();
      }
      setSubmenu(kind);
    };
    return (
      <MenuItem trailing="›" aria-haspopup="menu" aria-expanded={submenu === kind}
        onMouseEnter={event => open(event.currentTarget, false)}
        onClick={event => open(event.currentTarget, event.detail === 0)}
        onKeyDown={event => {
          if (event.key !== "ArrowRight") return;
          event.preventDefault();
          open(event.currentTarget, true);
        }}>
        {caption}
      </MenuItem>
    );
  };

  return (
    <>
      <Portal>
      <MenuPanel ref={rootRef}
        className="block-table__context-menu"
        role="menu"
        aria-label={label}
        data-table-menu="context"
        onMouseOver={event => {
          const button = (event.target as HTMLElement).closest('[role="menuitem"]');
          if (button && !button.hasAttribute("aria-haspopup")) setSubmenu(null);
        }}
        onPointerDown={(event) => event.stopPropagation()}
        onMouseDown={(event) => event.preventDefault()}
        onContextMenu={(event) => event.preventDefault()}
      >
      {clipboardError && <div role="alert">{clipboardError}</div>}
      <MenuItem onClick={onCut} trailing="⌘X">剪切</MenuItem>
      <MenuItem onClick={onCopy} trailing="⌘C">复制</MenuItem>
      <MenuItem onClick={onPaste} trailing="⌘V">粘贴</MenuItem>
      <MenuItem onClick={onFont}>字体设置</MenuItem>
      <MenuSeparator />
      {branch("insert", "插入行列")}
      {branch("delete", "删除行列")}
      <MenuSeparator />
      <MenuItem disabled={!canMerge} onClick={onMerge}>合并单元格</MenuItem>
      <MenuItem disabled={!canSplit} onClick={onSplit}>拆分单元格</MenuItem>
      {branch("border", "边框")}
      {branch("align", "单元格对齐方式")}
      <MenuItem onClick={onProperties}>表格属性</MenuItem>
      <MenuSeparator />
      <MenuItem disabled={!onReview} onClick={() => onReview?.()}>批注</MenuItem>
      <MenuItem onClick={() => onReferences("caption")}>题注</MenuItem>
      <MenuItem onClick={() => onReferences("bookmark")}>书签</MenuItem>
      <MenuItem onClick={() => onFormat({ textAttrs: CLEAR_INLINE_FORMAT })}>清除格式</MenuItem>
      </MenuPanel>
      </Portal>
      {submenu && (
        <Portal>
          <MenuPanel ref={submenuRef}
            className="block-table__context-submenu"
            role="menu"
            aria-label={submenu === "insert" ? "插入行列" : submenu === "delete" ? "删除行列" : submenu === "align" ? "单元格对齐方式" : "边框"}
            data-table-menu="submenu"
            onKeyDown={event => {
              if (event.key !== "ArrowLeft" || (event.target as HTMLElement).closest("input, [role=combobox]")) return;
              event.preventDefault();
              back();
            }}
            onPointerDown={(event) => event.stopPropagation()}
        onMouseDown={(event) => event.preventDefault()}
          >
            {submenu === "insert" ? <>
              {!isColumn && <><MenuItem onClick={() => onInsert("before", "row")}>在上方插入行</MenuItem>
                <MenuItem onClick={() => onInsert("after", "row")}>在下方插入行</MenuItem></>}
              {!isRow && <><MenuItem onClick={() => onInsert("before", "column")}>在左侧插入列</MenuItem>
                <MenuItem onClick={() => onInsert("after", "column")}>在右侧插入列</MenuItem></>}
            </> : submenu === "delete" ? <>
              {!isColumn && <MenuItem disabled={!canDelete("row")} onClick={() => onDelete("row")} danger>删除当前行</MenuItem>}
              {!isRow && <MenuItem disabled={!canDelete("column")} onClick={() => onDelete("column")} danger>删除当前列</MenuItem>}
            </> : submenu === "align" ? <>
              <MenuItem onClick={() => onFormat({ horizontalAlign: "left" })}>左对齐</MenuItem>
              <MenuItem onClick={() => onFormat({ horizontalAlign: "center" })}>居中对齐</MenuItem>
              <MenuItem onClick={() => onFormat({ horizontalAlign: "right" })}>右对齐</MenuItem>
              <MenuSeparator />
              <MenuItem onClick={() => onFormat({ verticalAlign: "top" })}>顶端对齐</MenuItem>
              <MenuItem onClick={() => onFormat({ verticalAlign: "middle" })}>垂直居中</MenuItem>
              <MenuItem onClick={() => onFormat({ verticalAlign: "bottom" })}>底端对齐</MenuItem>
            </> : <>
              <TableBorderMenu innerEdges={innerEdges} onApply={onApplyBorderPreset} />
            </>}
          </MenuPanel>
        </Portal>
      )}
    </>
  );
}
