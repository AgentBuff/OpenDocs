import { useRef, useState } from "react";
import type { ToolbarSelectionState } from "../toolbar/selectionState.js";

const palette = {
  shading: { label: "底纹颜色", role: "shading", initial: "#ffff00" },
  color: { label: "字体颜色", role: "text", initial: "#ff0000" },
  highlight: { label: "文字高亮", role: "highlight", initial: "#ffff00" },
} as const;
export type DocumentColor = keyof typeof palette;
type Recent = Record<DocumentColor | "underlineColor", string[]>;
const empty: Recent = {
  shading: [],
  color: [],
  highlight: [],
  underlineColor: [],
};

/** Per-document UI preferences shared by the two toolbar modes. */
export function useDocumentColors(id: string) {
  const [history, setHistory] = useState({ id, colors: empty });
  return {
    recent: history.id === id ? history.colors : empty,
    remember(field: keyof Recent, value: string) {
      setHistory((previous) => {
        const colors = previous.id === id ? previous.colors : empty;
        const rest = colors[field].filter(
          (c) => c.toLowerCase() !== value.toLowerCase(),
        );
        return {
          id,
          colors: { ...colors, [field]: [value, ...rest].slice(0, 10) },
        };
      });
    },
  };
}

type Apply = (attrs: Record<string, unknown | null>) => void;
export interface DocumentColorProps {
  colors: ReturnType<typeof useDocumentColors>;
  toolbarSelection: ToolbarSelectionState;
  onInlineAttrs: Apply;
  onCaptureInlineAttrs?: () => Apply;
}

// Keep both endpoints so dismissing a text input can restore even a backward
// selection. A re-render or document switch invalidates detached endpoints.
function captureSelection() {
  const current = window.getSelection();
  if (!current?.anchorNode || !current.focusNode) return;
  const { anchorNode, anchorOffset, focusNode, focusOffset } = current;
  const editable = (
    anchorNode instanceof Element ? anchorNode : anchorNode.parentElement
  )?.closest<HTMLElement>('[contenteditable="true"]');
  if (!editable) return;
  const valid = (node: Node, offset: number) =>
    node.isConnected &&
    offset <=
      (node.nodeType === Node.TEXT_NODE
        ? (node.textContent?.length ?? 0)
        : node.childNodes.length);
  return () => {
    if (
      !editable.isContentEditable ||
      !valid(anchorNode, anchorOffset) ||
      !valid(focusNode, focusOffset)
    )
      return;
    editable.focus({ preventScroll: true });
    window
      .getSelection()
      ?.setBaseAndExtent(anchorNode, anchorOffset, focusNode, focusOffset);
  };
}

export type ColorEditMode = "direct" | "review" | "locked";
export function useDocumentColor(
  field: DocumentColor,
  props: DocumentColorProps,
  disabled: boolean,
  mode: ColorEditMode,
) {
  const [open, setOpen] = useState(false);
  const captured = useRef<{
    apply: Apply;
    mode: ColorEditMode;
    restore: ReturnType<typeof captureSelection>;
  } | null>(null);
  const { label, role, initial } = palette[field];
  const selected = props.toolbarSelection[field] ?? null;
  const recent = props.colors.recent[field];
  const last = recent[0] ?? initial;
  const active = field === "color" ? undefined : Boolean(selected);
  const changeOpen = (next: boolean) => {
    if (next && (disabled || mode === "locked")) return;
    if (
      !next &&
      mode === "direct" &&
      captured.current?.mode === mode &&
      document.activeElement?.closest(".toolbar-color-panel")
    ) {
      captured.current.restore?.();
    }
    captured.current = next
      ? {
          apply: props.onCaptureInlineAttrs?.() ?? props.onInlineAttrs,
          mode,
          restore: captureSelection(),
        }
      : null;
    setOpen(next);
  };
  const select = (value: string | null) => {
    const target = captured.current;
    captured.current = null;
    setOpen(false);
    // Focusing a channel input hides the native selection. The captured
    // command still owns the original range and checks for a changed model.
    if (
      !target ||
      mode === "locked" ||
      target.mode !== mode ||
      (disabled && !props.onCaptureInlineAttrs)
    )
      return;
    if (value) props.colors.remember(field, value);
    target.apply({ [field]: value });
  };
  const applyPrimary = () => {
    if (!disabled) props.onInlineAttrs({ [field]: active ? null : last });
  };
  return {
    label,
    role,
    selected,
    recent,
    active,
    colorBar: selected ?? last,
    open,
    changeOpen,
    select,
    applyPrimary,
  };
}
