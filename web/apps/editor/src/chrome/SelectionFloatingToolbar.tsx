import { UnderlineMenu, type CaptureUnderline } from "./UnderlineMenu.js";
import { RibbonIcon } from "./TencentRibbonIcons.js";
import { Icon } from "@open-office/ui";
import type { ToolbarSelectionState } from "../toolbar/selectionState.js";

export interface FloatingToolbarPosition {
  top: number;
  left: number;
}

interface SelectionFloatingToolbarProps {
  position: FloatingToolbarPosition | null;
  selection: ToolbarSelectionState;
  onBold: () => void;
  onItalic: () => void;
  onUnderline: () => void;
  captureUnderline: CaptureUnderline;
  onFontSizeAdjust: (delta: -1 | 1) => void;
  onStrike: () => void;
  onTextColor: (color: string | null) => void;
  onHighlight: (color: string | null) => void;
  onLink: () => void;
  onComment: () => void;
  onClearFormat: () => void;
}

const QUICK_COLORS = ["#e03131", "#1971c2", "#2f9e44", "#f08c00"];

export function SelectionFloatingToolbar({
  position,
  selection,
  onBold,
  onItalic,
  onUnderline,
  captureUnderline,
  onFontSizeAdjust,
  onStrike,
  onTextColor,
  onHighlight,
  onLink,
  onComment,
  onClearFormat,
}: SelectionFloatingToolbarProps) {
  if (!position) return null;

  const preventFocusLoss = (event: React.MouseEvent) => {
    event.preventDefault();
  };

  return (
    <div
      className="selection-floating-toolbar"
      role="toolbar"
      aria-label="划词快捷工具栏"
      style={{ top: `${position.top}px`, left: `${position.left}px` }}
      onMouseDown={preventFocusLoss}
    >
      <button
        type="button"
        className="sft__btn"
        aria-label="增大字号"
        title="增大字号 (Alt / ⌥ + .)"
        onClick={() => onFontSizeAdjust(1)}
      >
        <Icon name="font-increase" />
      </button>
      <button
        type="button"
        className="sft__btn"
        aria-label="减小字号"
        title="减小字号 (Alt / ⌥ + ,)"
        onClick={() => onFontSizeAdjust(-1)}
      >
        <Icon name="font-decrease" />
      </button>
      <span className="sft__sep" />
      <button
        type="button"
        className={`sft__btn${selection.marks.bold ? " is-active" : ""}`}
        aria-label="加粗"
        aria-pressed={selection.marks.bold}
        title="加粗 (⌘B)"
        onClick={onBold}
      >
        <Icon name="bold" />
      </button>
      <button
        type="button"
        className={`sft__btn${selection.marks.italic ? " is-active" : ""}`}
        aria-label="斜体"
        aria-pressed={selection.marks.italic}
        title="斜体 (⌘I)"
        onClick={onItalic}
      >
        <Icon name="italic" />
      </button>
      <button
        type="button"
        className={`sft__btn${selection.marks.underline ? " is-active" : ""}`}
        aria-label="下划线"
        aria-pressed={selection.marks.underline}
        title="下划线 (⌘U)"
        onClick={onUnderline}
      >
        <Icon name="underline" />
      </button>
      <UnderlineMenu selection={selection} enabled capture={captureUnderline}>
        <button type="button" className="sft__btn sft__arrow" aria-label="下划线更多选项" title="下划线样式">
          <RibbonIcon name="chevron-down" size={10} />
        </button>
      </UnderlineMenu>
      <button
        type="button"
        className={`sft__btn${selection.marks.strikethrough ? " is-active" : ""}`}
        aria-label="删除线"
        aria-pressed={selection.marks.strikethrough}
        title="删除线 (⌘ / Ctrl + Shift + X)"
        onClick={onStrike}
      >
        <Icon name="strikethrough" />
      </button>

      <span className="sft__sep" />

      <div className="sft__colors" role="group" aria-label="快捷文字颜色">
        {QUICK_COLORS.map((color) => (
          <button
            key={color}
            type="button"
            className={`sft__dot${selection.color === color ? " is-active" : ""}`}
            style={{ backgroundColor: color }}
            aria-label={`文字颜色 ${color}`}
            title={`文字颜色 ${color}`}
            onClick={() => onTextColor(selection.color === color ? null : color)}
          />
        ))}
        <button
          type="button"
          className={`sft__btn${selection.highlight ? " is-active" : ""}`}
          aria-label="高亮底色"
          title="黄色高亮"
          onClick={() => onHighlight(selection.highlight ? null : "#fff2ac")}
        >
          <Icon name="highlight" />
        </button>
      </div>

      <span className="sft__sep" />

      <button type="button" className="sft__btn" aria-label="添加文字链接" title="文字链接 (⌘K)" onClick={onLink}>
        <Icon name="link" />
      </button>
      <button
        type="button"
        className="sft__btn sft__btn--text"
        aria-label="添加批注"
        title="添加批注 (⌘⌥M)"
        onClick={onComment}
      >
        批注
      </button>
      <button type="button" className="sft__btn" aria-label="清除格式" title="清除格式" onClick={onClearFormat}>
        <Icon name="eraser" />
      </button>
    </div>
  );
}
