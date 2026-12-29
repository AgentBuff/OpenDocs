interface ShortcutsDialogProps {
  open: boolean;
  onClose: () => void;
}

const KEYBOARD_SHORTCUTS = [
  { keys: "⌘ / Ctrl + S", desc: "立即保存文档" },
  { keys: "⌘ / Ctrl + Z / ⇧Z", desc: "撤销 / 重做" },
  { keys: "⌘ / Ctrl + B / I / U", desc: "加粗 / 斜体 / 下划线，修订模式下提出格式建议" },
  { keys: "⌘ / Ctrl + Shift + X", desc: "切换删除线" },
  { keys: "⌘ / Ctrl + Shift + . / ,", desc: "切换上标 / 下标" },
  { keys: "⌥ / Alt + . / ,", desc: "增大 / 减小字号 1 磅" },
  { keys: "⌘ / Ctrl + Shift + L / R / J", desc: "左对齐 / 右对齐 / 分散对齐" },
  { keys: "⌘ / Ctrl + E / J", desc: "居中对齐 / 两端对齐" },
  { keys: "⌥ / Alt + Shift + L / E / R / J / D", desc: "备用对齐键，依次为左、居中、右、两端、分散" },
  { keys: "⌘ / Ctrl + Shift + I / U / Y", desc: "项目符号 / 编号列表 / 待办事项" },
  { keys: "⌥ / Alt + Shift + I / U / Y", desc: "浏览器占用时，使用这组备用列表键" },
  { keys: "Mac 用 Control + Shift + M，其他用 Ctrl + M", desc: "增加缩进（正文两字符，列表一级）" },
  { keys: "⌘ / Ctrl + Shift + M", desc: "减少缩进" },
  { keys: "⌘ / Ctrl + K", desc: "添加或编辑文字链接" },
  { keys: "⌘ / Ctrl + F", desc: "查找和替换" },
  { keys: "⌘ / Ctrl + Enter", desc: "正文插入分页符，代码块和表格中在下方继续正文" },
  { keys: "↓", desc: "在代码末尾、表格底行、引用块或高亮块末尾继续正文" },
  { keys: "⌘ / Ctrl + ⌥ + M", desc: "在选中内容上添加批注" },
  { keys: "Enter / Esc", desc: "修订模式中提交 / 取消当前文字建议" },
  { keys: "Shift + Enter", desc: "在修订输入框中换行" },
  { keys: "⌘ / Ctrl + /", desc: "打开快捷键与 Markdown 指南" },
  { keys: "Shift + 点击多级编号样式", desc: "更换编号格式时保留原有层级" },
  { keys: "Tab / Shift + Tab", desc: "增加 / 减少列表缩进层级" },
];

const MARKDOWN_SHORTCUTS = [
  { trigger: "# 空格 ~ ###### 空格", desc: "一级至六级标题 (H1–H6)" },
  { trigger: "- 空格 / * 空格", desc: "项目符号列表（无序列表）" },
  { trigger: "1. 空格", desc: "编号列表（有序列表）" },
  { trigger: "[] 空格 / [x] 空格", desc: "未完成 / 已完成待办事项" },
  { trigger: "> 空格", desc: "引用块" },
  { trigger: "!! 空格", desc: "高亮内容块 (Callout)" },
  { trigger: "--- 或 *** + 回车", desc: "分隔线" },
  { trigger: "```ts + 空格或回车", desc: "代码块（支持指定语言）" },
  { trigger: "**粗体** / *斜体* / ~~删除线~~", desc: "行内富文本格式" },
];

export function ShortcutsDialog({ open, onClose }: ShortcutsDialogProps) {
  if (!open) return null;

  return (
    <div className="oo-modal-backdrop" role="presentation" onClick={onClose}>
      <div
        className="oo-info-dialog oo-info-dialog--wide"
        role="dialog"
        aria-modal="true"
        aria-label="快捷键与 Markdown 指南"
        onClick={(event) => event.stopPropagation()}
      >
        <header className="oo-info-dialog__head">
          <h2>快捷键与 Markdown 快捷输入指南</h2>
          <button type="button" className="btn btn--ghost btn--sm" onClick={onClose}>关闭</button>
        </header>
        <div className="oo-shortcuts-grid">
          <section>
            <h3>常用快捷键</h3>
            <ul className="oo-shortcuts-list">
              {KEYBOARD_SHORTCUTS.map((item) => (
                <li key={item.keys}>
                  <span>{item.desc}</span>
                  <kbd>{item.keys}</kbd>
                </li>
              ))}
            </ul>
          </section>
          <section>
            <h3>Markdown 快捷输入</h3>
            <ul className="oo-shortcuts-list">
              {MARKDOWN_SHORTCUTS.map((item) => (
                <li key={item.trigger}>
                  <span>{item.desc}</span>
                  <code>{item.trigger}</code>
                </li>
              ))}
            </ul>
          </section>
        </div>
      </div>
    </div>
  );
}
