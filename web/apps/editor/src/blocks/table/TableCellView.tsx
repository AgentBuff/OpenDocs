import { useRef, type CSSProperties, type KeyboardEvent, type MouseEvent, type PointerEvent } from "react";

import { retainedCellImages } from "./cellImages.js";
import type { RichText, TableCellImage, TableCellStyle } from "@open-office/schema/artifact";

import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import { richTextEquals, richTextFromHtml } from "../richText.js";
import { useTextSurface } from "../useTextSurface.js";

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
  images?: TableCellImage[];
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
  images,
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
  useTextSurface(ref, composingRef, content, blockId, rowId, cellId, null, undefined, images, session.assetUrl);
  const commit = (input: RichText, coalesce = true) =>
    session.updateTableCell(blockId, rowId, cellId, input, coalesce, retainedCellImages(ref.current!, images));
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
    // The visible line is perpendicular to the gradient axis.
    const direction = edge === "diagonalDown" ? "to top right" : "to bottom right";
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
        fontSize: defaults?.fontSize ? `${defaults.fontSize}pt` : undefined,
        color: defaults?.color ?? undefined,
        backgroundColor: style?.fillColor,
        "--doc-fill": style?.fillColor,
        "--doc-ink": defaults?.color ?? undefined,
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
          commit(input);
        }
      }}
      onInput={() => {
        if (!composingRef.current && ref.current) {
          const input = readInput();
          const duplicateComposition = compositionTextRef.current !== null && compositionTextRef.current === input.text;
          compositionTextRef.current = null;
          if (!duplicateComposition) commit(input);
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
        // Keep a real line break plus the same trailing caret placeholder
        // used by richTextToDom. A lone final newline in a text node leaves
        // the browser's insertion point on the previous visual line.
        const newline = document.createElement("br");
        range.insertNode(newline);
        range.setStartAfter(newline);
        range.collapse(true);
        const tail = range.cloneRange();
        tail.setEnd(ref.current, ref.current.childNodes.length);
        if (!tail.toString() && !tail.cloneContents().querySelector("br,img[data-cell-picture]")) {
          ref.current.append(document.createElement("br"));
        }
        selection?.removeAllRanges();
        selection?.addRange(range);
        commit(readInput(), false);
      }}
      onBlur={() => void session.save("blur")}
    />
  );
}
