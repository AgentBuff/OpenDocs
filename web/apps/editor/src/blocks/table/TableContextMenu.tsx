import { useRef, useState, type MouseEvent as ReactMouseEvent } from "react";
import { MenuItem, MenuPanel, MenuSeparator, Portal } from "@open-office/ui";
import type { TableBorder, TableBorderPreset } from "@open-office/schema/artifact";
import type { TableSelection } from "./model.js";
import { TableBorderMenu } from "./TableBorderMenu.js";
import { useManagedOverlay } from "../../interaction/OverlayCoordinator.js";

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
  onApplyBorderPreset: (preset: TableBorderPreset, border: TableBorder) => void;
  canMerge: boolean;
  canSplit: boolean;
  clipboardError?: string | null;
}

export function TableContextMenu({ target, onDismiss, onCut, onCopy, onPaste, onFormat, onInsert, onDelete, canDelete, onFont, onReferences, onReview, onMerge, onSplit, onProperties, onApplyBorderPreset, canMerge, canSplit, clipboardError }: TableContextMenuProps) {
  const [submenu, setSubmenu] = useState<"insert" | "delete" | "border" | "align" | null>(null);
  const [submenuPosition, setSubmenuPosition] = useState<{ left: number; top: number } | null>(null);
  const rootRef = useRef<HTMLDivElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  useManagedOverlay({
    id: `table-context-menu:${target.x}:${target.y}`,
    kind: "contextMenu",
    priority: 80,
    rootRef,
    excludedRefs: [submenuRef],
    onDismiss: () => onDismiss(),
  });
  const { selection } = target;
  const isRow = selection.kind === "row";
  const isColumn = selection.kind === "column";
  const label = selection.kind === "cell" ? "单元格操作菜单" : isRow ? "行操作菜单" : isColumn ? "列操作菜单" : "表格操作菜单";
  const openSubmenu = (kind: "insert" | "delete" | "border" | "align", event: ReactMouseEvent<HTMLDivElement>) => {
    const rect = event.currentTarget.getBoundingClientRect();
    const width = 180;
    const gap = 4;
    const fitsRight = rect.right + gap + width <= window.innerWidth - 8;
    setSubmenu(kind);
    setSubmenuPosition({
      left: fitsRight ? rect.right + gap : Math.max(8, rect.left - width - gap),
      top: Math.max(8, Math.min(rect.top, window.innerHeight - 112)),
    });
  };

  return (
    <>
      <Portal>
      <div ref={rootRef}><MenuPanel
        className="block-table__context-menu"
        role="menu"
        aria-label={label}
        data-table-menu="context"
        style={{ left: `${target.x}px`, top: `${target.y}px` }}
        onPointerDown={(event) => event.stopPropagation()}
        onContextMenu={(event) => event.preventDefault()}
      >
      {clipboardError && <div role="alert">{clipboardError}</div>}
      <MenuItem onClick={onCut} trailing="⌘X">剪切</MenuItem>
      <MenuItem onClick={onCopy} trailing="⌘C">复制</MenuItem>
      <MenuItem onClick={onPaste} trailing="⌘V">粘贴</MenuItem>
      <MenuItem onClick={onFont}>字体设置</MenuItem>
      <MenuSeparator />
      <div className="block-table__context-submenu-anchor" onMouseEnter={(event) => openSubmenu("insert", event)} onClick={(event) => openSubmenu("insert", event)}>
        <MenuItem trailing="›">插入行列</MenuItem>
      </div>
      <div className="block-table__context-submenu-anchor" onMouseEnter={(event) => openSubmenu("delete", event)} onClick={(event) => openSubmenu("delete", event)}>
        <MenuItem trailing="›">删除行列</MenuItem>
      </div>
      <MenuSeparator />
      <MenuItem disabled={!canMerge} onClick={onMerge}>合并单元格</MenuItem>
      <MenuItem disabled={!canSplit} onClick={onSplit}>拆分单元格</MenuItem>
      <div className="block-table__context-submenu-anchor" onMouseEnter={(event) => openSubmenu("border", event)}>
        <MenuItem trailing="›">边框</MenuItem>
      </div>
      <div className="block-table__context-submenu-anchor" onMouseEnter={(event) => openSubmenu("align", event)}>
        <MenuItem trailing="›">单元格对齐方式</MenuItem>
      </div>
      <MenuItem onClick={onProperties}>表格属性</MenuItem>
      <MenuSeparator />
      <MenuItem disabled={!onReview} onClick={() => onReview?.()}>批注</MenuItem>
      <MenuItem onClick={() => onReferences("caption")}>题注</MenuItem>
      <MenuItem onClick={() => onReferences("bookmark")}>书签</MenuItem>
      <MenuItem onClick={() => onFormat({ textAttrs: { bold: null, italic: null, underline: null, strikethrough: null, fontFamily: null, fontSize: null, color: null, highlight: null, verticalAlign: null } })}>清除格式</MenuItem>
      </MenuPanel></div>
      </Portal>
      {submenu && submenuPosition && (
        <Portal>
          <div ref={submenuRef}><MenuPanel
            className="block-table__context-submenu"
            role="menu"
            aria-label={submenu === "insert" ? "插入行列" : submenu === "delete" ? "删除行列" : submenu === "align" ? "单元格对齐方式" : "边框"}
            data-table-menu="submenu"
            style={submenuPosition}
            onPointerDown={(event) => event.stopPropagation()}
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
              <TableBorderMenu onApply={onApplyBorderPreset} />
            </>}
          </MenuPanel></div>
        </Portal>
      )}
    </>
  );
}
