import { GridContext, gridStyle } from "../documentGrid.js";
import {lineHeightCss, paragraphLayout} from "../paragraphLayout.js";
import { headingCss, namedStyleCss } from "../../toolbar/documentStyles.js";
import { useContext, useRef, useState, type CSSProperties } from "react";

import { Icon } from "@open-office/ui";

import type { BlockRendererProps } from "../registry.js";

/** DOM-first text/todo surface; all persistence stays in the supplied session. */
export function ContentBlockRenderer({
  block,
  session,
  contentRef,
  empty,
  align,
  lineHeight,
  placeholder,
  onInput,
  onKeyDown: onContentKeyDown,
  onFocus,
}: BlockRendererProps) {
  const exception = session.editableBlocks?.includes(block.id);
  const isTodo = block.kind.type === "todo";
  const checked = block.data.type === "todo" && block.data.data.checked;
  const composingRef = useRef(false);
  const [pastingImage, setPastingImage] = useState(false);
  // A default line occupies 22px plus the document’s own 4px gaps on both sides.
  const isBaselineCenteredTextRow = block.kind.type === "paragraph" || isTodo;
  const effectiveLineHeight = lineHeight ?? 1.75;
  const grid = useContext(GridContext);
  const snapped = gridStyle(grid, effectiveLineHeight, block.presentation.snapToGrid);
  const baselinePadding = !snapped.lineHeight && isBaselineCenteredTextRow && typeof effectiveLineHeight === "number"
    ? "max(2px, (22px - 1lh) / 2)"
    : undefined;
  const contentStyle: CSSProperties = {
    ...(block.kind.type === "paragraph" ? namedStyleCss(block.presentation.namedStyle?.name) : {}),
    ...(block.kind.type === "heading" ? headingCss(Number(block.kind.level)) : {}),
    textAlign: align,
    ...paragraphLayout(block.presentation),
    lineHeight: lineHeightCss(effectiveLineHeight),
    ...snapped,
    paddingBlock: baselinePadding,
  };
  const onKeyDown: BlockRendererProps["onKeyDown"] = (event) => {
    if (composingRef.current || event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
    if (exception) {
      if (event.key === "Enter") event.preventDefault();
      return;
    }
    onContentKeyDown?.(event);
  };

  return (
    <div className={isTodo ? `block-row__todo${checked ? " is-checked" : ""}` : undefined}>
      {isTodo && (
        <button
          className="block-row__todo-check"
          type="button"
          role="checkbox"
          disabled={session.state.editingLocked}
          aria-checked={checked}
          aria-label={checked ? "标记为未完成" : "标记为已完成"}
          onMouseDown={(event) => event.preventDefault()}
          onClick={() => session.setTodoChecked(block.id, !checked)}
        >
          {checked && <Icon name="check" />}
        </button>
      )}
      <div
        ref={contentRef}
        className="block-row__content"
        contentEditable={!!exception || !session.state.editingLocked}
        data-edit-grant={exception || undefined}
        title={exception ? "已授权修改此段文字" : undefined}
        aria-readonly={(!exception && session.state.editingLocked) || undefined}
        suppressContentEditableWarning
        role="textbox"
        tabIndex={0}
        style={contentStyle}
        data-character-grid={grid?.charSpace !== undefined || undefined}
        data-placeholder={empty ? placeholder : undefined}
        aria-busy={pastingImage || undefined}
        aria-label={placeholder}
        onFocus={onFocus ?? (() => session.setActiveBlock(block.id))}
        onCompositionStart={() => { composingRef.current = true; }}
        onCompositionEnd={() => {
          composingRef.current = false;
          onInput(false);
        }}
        onInput={event => {
          if (!composingRef.current) onInput((event.nativeEvent as InputEvent).inputType === "insertText");
        }}
        onPaste={(event) => {
          const itemFile = Array.from(event.clipboardData.items)
            .find((item) => item.kind === "file" && item.type.startsWith("image/"))
            ?.getAsFile();
          const file = itemFile ?? Array.from(event.clipboardData.files).find((candidate) => candidate.type.startsWith("image/"));
          if (!file) return;
          event.preventDefault();
          setPastingImage(true);
          void session.insertPastedImage(block.id, file)
            .then((imageBlockId) => {
              if (imageBlockId) session.setActiveBlock(imageBlockId);
            })
            .finally(() => setPastingImage(false));
        }}
        onKeyDown={onKeyDown}
        onBlur={() => void session.save("blur")}
      />
      {pastingImage && <span className="block-row__paste-status" role="status">正在插入图片…</span>}
    </div>
  );
}
