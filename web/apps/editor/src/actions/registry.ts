import type { DocumentBlockKind } from "@open-office/schema/artifact";

/** 工具栏、快捷键和块菜单共享的能力注册表。能力只声明一次，渲染器不创建业务命令。 */
export interface EditorActionContext {
  hasActiveBlock: boolean;
  /** Existing text ranges are formatted through canonical range commands. */
  hasTextSelection: boolean;
  /** A collapsed editable caret can set ephemeral attributes for subsequent input. */
  hasTextCaret?: boolean;
  canUndo: boolean;
  canRedo: boolean;
  onBold: () => void;
  onItalic: () => void;
  onUnderline: () => void;
  onStrike: () => void;
  /**
   * Tri-state, unlike the boolean marks: applying the align the selection already
   * carries clears it, so the same button toggles and switches between the two.
   */
  onVerticalAlign: (value: "superscript" | "subscript") => void;
  formatPainterHint?: string;
  onFormatPainter: (repeat?: boolean) => void;
  onClearFormat: () => void;
  onFontSizeAdjust: (delta: -1 | 1) => void;
  onKind: (kind: DocumentBlockKind, namedStyle?: string) => void;
  onAlignment: (align: "left" | "center" | "right" | "justify", wordBreak?: boolean) => void;
  onList: (type: "bullet" | "ordered") => void;
  onTodo: () => void;
  onIndent: (delta: -1 | 1) => void;
  onLink: () => void;
  onInsertTable: (rows?: number, columns?: number) => void;
  onInsert: () => void;
  onDelete: () => void;
  onSelectAll: () => void;
  onDeleteSelection: () => void;
  onUndo: () => void;
  onRedo: () => void;
}

interface EditorAction {
  id: string;
  title: string;
  shortcut?: string;
  macShortcut?: string;
  alternate?: string;
  alignment?: { align: Parameters<EditorActionContext["onAlignment"]>[0]; wordBreak: boolean };
  isEnabled: (context: EditorActionContext) => boolean;
  run: (context: EditorActionContext) => void;
}

const activeBlock = (context: EditorActionContext) => context.hasActiveBlock;
const textTarget = (context: EditorActionContext) => context.hasActiveBlock && (context.hasTextSelection || context.hasTextCaret === true);

function alignmentAction(id: string, title: string, shortcut: string, alternate: string,
  align: Parameters<EditorActionContext["onAlignment"]>[0], wordBreak = false) {
  return {
    id, title, shortcut, alternate, alignment: { align, wordBreak }, isEnabled: activeBlock,
    run: (context: EditorActionContext) => context.onAlignment(align, wordBreak),
  };
}

export const actionRegistry = {
  undo: {
    id: "undo",
    title: "撤销",
    shortcut: "Mod+Z",
    isEnabled: (context) => context.canUndo,
    run: (context) => context.onUndo(),
  },
  redo: {
    id: "redo",
    title: "重做",
    shortcut: "Mod+Shift+Z",
    isEnabled: (context) => context.canRedo,
    run: (context) => context.onRedo(),
  },
  bold: {
    id: "bold",
    title: "加粗",
    shortcut: "Mod+B",
    isEnabled: textTarget,
    run: (context) => context.onBold(),
  },
  italic: {
    id: "italic",
    title: "斜体",
    shortcut: "Mod+I",
    isEnabled: textTarget,
    run: (context) => context.onItalic(),
  },
  underline: {
    id: "underline",
    title: "下划线",
    shortcut: "Mod+U",
    isEnabled: textTarget,
    run: (context) => context.onUnderline(),
  },
  strike: {
    id: "strike",
    title: "删除线",
    shortcut: "Mod+Shift+X",
    isEnabled: textTarget,
    run: (context) => context.onStrike(),
  },
  superscript: {
    id: "superscript",
    title: "上标",
    shortcut: "Mod+Shift+.",
    isEnabled: textTarget,
    run: (context) => context.onVerticalAlign("superscript"),
  },
  subscript: {
    id: "subscript",
    title: "下标",
    shortcut: "Mod+Shift+,",
    isEnabled: textTarget,
    run: (context) => context.onVerticalAlign("subscript"),
  },
  clearFormat: {
    id: "clearFormat",
    title: "清除格式",
    isEnabled: textTarget,
    run: (context) => context.onClearFormat(),
  },
  formatPainter: {
    id: "formatPainter",
    title: "格式刷（再次点击应用）",
    isEnabled: textTarget,
    run: (context) => context.onFormatPainter(),
  },
  increaseFontSize: {
    id: "increaseFontSize",
    title: "增大字号",
    shortcut: "Alt+.",
    isEnabled: textTarget,
    run: (context) => context.onFontSizeAdjust(1),
  },
  decreaseFontSize: {
    id: "decreaseFontSize",
    title: "减小字号",
    shortcut: "Alt+,",
    isEnabled: textTarget,
    run: (context) => context.onFontSizeAdjust(-1),
  },
  selectAll: {
    id: "selectAll",
    title: "全选",
    shortcut: "Mod+A",
    isEnabled: activeBlock,
    run: (context) => context.onSelectAll(),
  },
  deleteSelection: {
    id: "deleteSelection",
    title: "删除选中内容",
    isEnabled: activeBlock,
    run: (context) => context.onDeleteSelection(),
  },
  insert: {
    id: "insert",
    title: "在下方插入块",
    isEnabled: activeBlock,
    run: (context) => context.onInsert(),
  },
  divider: {
    id: "divider",
    title: "插入分割线",
    isEnabled: activeBlock,
    run: (context) => context.onKind({ type: "divider" }),
  },
  alignLeft: alignmentAction("alignLeft", "左对齐", "Mod+Shift+L", "Alt+Shift+L", "left"),
  alignCenter: alignmentAction("alignCenter", "居中对齐", "Mod+E", "Alt+Shift+E", "center"),
  alignRight: alignmentAction("alignRight", "右对齐", "Mod+Shift+R", "Alt+Shift+R", "right"),
  alignJustify: alignmentAction("alignJustify", "两端对齐", "Mod+J", "Alt+Shift+J", "justify"),
  alignDistribute: alignmentAction("alignDistribute", "分散对齐", "Mod+Shift+J", "Alt+Shift+D", "justify", true),
  bulletList: {
    id: "bulletList",
    title: "项目符号",
    shortcut: "Mod+Shift+I",
    alternate: "Alt+Shift+I",
    isEnabled: activeBlock,
    run: (context) => context.onList("bullet"),
  },
  orderedList: {
    id: "orderedList",
    title: "编号列表",
    shortcut: "Mod+Shift+U",
    alternate: "Alt+Shift+U",
    isEnabled: activeBlock,
    run: (context) => context.onList("ordered"),
  },
  todo: {
    id: "todo",
    title: "待办事项",
    shortcut: "Mod+Shift+Y",
    alternate: "Alt+Shift+Y",
    isEnabled: activeBlock,
    run: (context) => context.onTodo(),
  },
  indentDecrease: {
    id: "indentDecrease",
    title: "减少缩进",
    shortcut: "Mod+Shift+M",
    isEnabled: activeBlock,
    run: (context) => context.onIndent(-1),
  },
  indentIncrease: {
    id: "indentIncrease",
    title: "增加缩进",
    shortcut: "Mod+M",
    // Physical Control, not Command+M (minimize).
    macShortcut: "Ctrl+Shift+M",
    isEnabled: activeBlock,
    run: (context) => context.onIndent(1),
  },
  link: {
    id: "link",
    title: "插入链接块",
    isEnabled: activeBlock,
    run: (context) => context.onLink(),
  },
  insertTable: {
    id: "insertTable",
    title: "插入表格块",
    isEnabled: activeBlock,
    run: (context) => context.onInsertTable(2, 2),
  },
  delete: {
    id: "delete",
    title: "删除当前块",
    isEnabled: activeBlock,
    run: (context) => context.onDelete(),
  },
} satisfies Record<string, EditorAction>;

export type ActionId = keyof typeof actionRegistry;

export function action(id: ActionId) {
  return actionRegistry[id] as EditorAction;
}

const usesCommand = () => /Mac|iPhone|iPad/.test(globalThis.navigator?.platform ?? "");

function primaryShortcut(registered: EditorAction, mac: boolean) {
  return mac ? registered.macShortcut ?? registered.shortcut : registered.shortcut;
}

export function shortcutLabels(registered: EditorAction, mac = usesCommand()) {
  const keys = [primaryShortcut(registered, mac), registered.alternate]
    .filter((key): key is string => !!key)
    .map(key => key.replace("Mod+", mac ? "Meta+" : "Control+").replace("Ctrl+", "Control+"));
  const hint = keys.map(key => key.replace("Meta+", "⌘+").replace("Control+", "Ctrl+")).join("，备用 ");
  return { title: hint ? registered.title + " (" + hint + ")" : registered.title,
    shortcuts: keys.join(" ") || undefined };
}

/** 将平台修饰键统一解析成注册表里的 Mod 字符串，业务层不再判断 meta/ctrl。 */
type ShortcutEvent = Pick<KeyboardEvent, "key"> & Partial<Pick<KeyboardEvent,
  "code" | "keyCode" | "isComposing" | "ctrlKey" | "metaKey" | "shiftKey" | "altKey"
>>;

export function resolveShortcut(event: ShortcutEvent, usesMeta = usesCommand()): ActionId | null {
  if (event.isComposing || event.keyCode === 229 || (event.ctrlKey && event.metaKey)) return null;
  // Shift produces < or >, and Option can produce ≤ or ≥ on macOS.
  const key = event.code === "Comma" ? "," : event.code === "Period" ? "."
    : event.altKey && event.shiftKey && event.code?.startsWith("Key") ? event.code.slice(3)
    : event.key.toUpperCase();
  // macOS users commonly press Control+A out of habit. Treat it as the same document
  // selection intent as Command+A; text inputs are handled by the native control path.
  if (key === "A" && (event.metaKey || event.ctrlKey) && !event.altKey && !event.shiftKey) {
    return "selectAll";
  }
  if (event.altKey && (event.ctrlKey || event.metaKey)) return null;
  const mod = usesMeta ? event.metaKey : event.ctrlKey;
  const prefix = event.altKey ? "Alt" : mod ? "Mod" : usesMeta && event.ctrlKey ? "Ctrl" : null;
  if (!prefix) return null;
  const shortcut = prefix + (event.shiftKey ? "+Shift" : "") + "+" + key;
  return (Object.keys(actionRegistry) as ActionId[]).find(id => {
    const registered = action(id);
    const primary = primaryShortcut(registered, usesMeta);
    return primary === shortcut || registered.alternate === shortcut;
  }) ?? null;
}
