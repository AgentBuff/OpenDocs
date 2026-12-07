import { useEffect, useRef, type CSSProperties, type KeyboardEvent, type MouseEvent, type PointerEvent } from "react";

import type { RichText, TableCellStyle } from "@open-office/schema/artifact";

import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import { richTextEquals, richTextFromHtml, richTextToDom } from "../richText.js";
import { replaceChildrenPreservingSelection } from "../../utils/blockSelection.js";

export interface TableCellViewProps {
  blockId: string;
  rowId: string;
  columnId: string;
  rowSpan?: number;
  colSpan?: number;
  cellId: string;
  rowIndex: number;
  columnIndex: number;
  content: RichText;
  style?: TableCellStyle;
  session: BlockSessionApi;
  selected?: boolean;
  onFocus?: () => void;
  onPointerDown?: (event: PointerEvent<HTMLTableCellElement>) => void;
  onPointerEnter?: (event: PointerEvent<HTMLTableCellElement>) => void;
  onContextMenu?: (event: MouseEvent<HTMLTableCellElement>) => void;
  onKeyDown?: (event: KeyboardEvent<HTMLTableCellElement>) => void;
}

/**
 * A DOM-first cell editor. The table controller owns selection and commands;
 * this view owns only the browser editable surface for one stable cell ID.
 */
export function TableCellView({
  blockId,
  rowId,
  columnId,
  rowSpan,
  colSpan,
  cellId,
  rowIndex,
  columnIndex,
  content,
  style,
  session,
  selected = false,
  onFocus,
  onPointerDown,
  onPointerEnter,
  onContextMenu,
  onKeyDown,
}: TableCellViewProps) {
  const ref = useRef<HTMLTableCellElement>(null);
  const composingRef = useRef(false);
  const compositionTextRef = useRef<string | null>(null);
  useEffect(() => {
    const element = ref.current;
    if (!element || composingRef.current || richTextEquals(richTextFromHtml(element), content)) return;
    replaceChildrenPreservingSelection(element, () => element.replaceChildren(richTextToDom(content)));
  }, [content]);
  const readInput = (): RichText => {
    const input = richTextFromHtml(ref.current!);
    // Plain browser text has explicit default runs. Preserve rich input, but let the canonical
    // engine inherit a persisted empty-cell preset before the session applies caret overrides.
    return !content.text && richTextEquals(input, { text: input.text, runs: [] }) ? { ...input, runs: [] } : input;
  };
  const defaults = !content.text ? style?.defaultTextStyle : null;
  const borderStyle = (edge: "top" | "right" | "bottom" | "left"): string | undefined => {
    const border = style?.borders?.[edge];
    return border ? `${border.width}px ${border.style} ${border.color}` : undefined;
  };
  const diagonal = (edge: "diagonalDown" | "diagonalUp") => {
    const border = style?.borders?.[edge];
    if (!border) return undefined;
    const direction = edge === "diagonalDown" ? "to bottom right" : "to top right";
    const half = Math.max(0.5, border.width / 2);
    return `linear-gradient(${direction}, transparent calc(50% - ${half}px), ${border.color} 50%, transparent calc(50% + ${half}px))`;
  };
  return (
    <td
      ref={ref}
      className={`block-table__cell${selected ? " block-table__cell--selected" : ""}`}
      contentEditable={!session.state.editingLocked}
      aria-readonly={session.state.editingLocked || undefined}
      suppressContentEditableWarning
      data-table-cell-id={cellId}
      data-table-column-id={columnId}
      rowSpan={rowSpan}
      colSpan={colSpan}
      data-table-row-id={rowId}
      aria-label={`第 ${rowIndex + 1} 行第 ${columnIndex + 1} 列`}
      style={{
        fontWeight: defaults?.bold ? 700 : undefined,
        fontStyle: defaults?.italic ? "italic" : undefined,
        textDecoration: defaults ? [defaults.underline && "underline", defaults.strikethrough && "line-through"].filter(Boolean).join(" ") || undefined : undefined,
        fontFamily: defaults?.fontFamily ?? undefined,
        fontSize: defaults?.fontSize ? `${defaults.fontSize}px` : undefined,
        color: defaults?.color ?? undefined,
        backgroundColor: style?.fillColor,
        textAlign: style?.horizontalAlign,
        verticalAlign: style?.verticalAlign,
        borderTop: borderStyle("top"),
        borderRight: borderStyle("right"),
        borderBottom: borderStyle("bottom"),
        borderLeft: borderStyle("left"),
        "--oo-table-diagonal-down": diagonal("diagonalDown") ?? "none",
        "--oo-table-diagonal-up": diagonal("diagonalUp") ?? "none",
      } as CSSProperties}
      onPointerDown={(event) => onPointerDown?.(event)}
      onPointerEnter={(event) => onPointerEnter?.(event)}
      onFocus={() => { session.setActiveBlock(blockId); onFocus?.(); }}
      onContextMenu={onContextMenu}
      onCompositionStart={() => { composingRef.current = true; }}
      onCompositionEnd={() => {
        composingRef.current = false;
        if (ref.current) {
          const input = readInput(); compositionTextRef.current = input.text;
          session.updateTableCell(blockId, rowId, cellId, input);
        }
      }}
      onInput={() => {
        if (!composingRef.current && ref.current) {
          const input = readInput();
          const duplicateComposition = compositionTextRef.current !== null && compositionTextRef.current === input.text;
          compositionTextRef.current = null;
          if (!duplicateComposition) session.updateTableCell(blockId, rowId, cellId, input);
        }
      }}
      onKeyDown={(event) => {
        if (composingRef.current || event.nativeEvent.isComposing || event.keyCode === 229) return;
        onKeyDown?.(event);
        if (event.defaultPrevented || event.key !== "Enter") return;
        event.preventDefault();
        const selection = window.getSelection();
        const range = selection?.rangeCount ? selection.getRangeAt(0) : null;
        if (!range || !ref.current?.contains(range.commonAncestorContainer)) return;
        range.deleteContents();
        const newline = document.createTextNode("\n");
        range.insertNode(newline);
        range.setStartAfter(newline);
        range.collapse(true);
        selection?.removeAllRanges();
        selection?.addRange(range);
        session.updateTableCell(blockId, rowId, cellId, readInput(), false);
      }}
      onBlur={() => void session.save()}
    />
  );
}
