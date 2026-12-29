import type { ArtifactPageSetup } from "@open-office/schema/artifact";
import type { DocumentStats } from "../runtime/documentStats.js";

interface DocumentInfoDialogProps {
  open: boolean;
  id: string;
  title: string;
  revision: number;
  pageSetup: ArtifactPageSetup;
  stats: DocumentStats;
  onClose: () => void;
}

export function DocumentInfoDialog({
  open,
  id,
  title,
  revision,
  pageSetup,
  stats,
  onClose,
}: DocumentInfoDialogProps) {
  if (!open) return null;

  const orientation = pageSetup.width > pageSetup.height ? "横向" : "纵向";

  return (
    <div className="oo-modal-backdrop" role="presentation" onClick={onClose}>
      <div
        className="oo-info-dialog"
        role="dialog"
        aria-modal="true"
        aria-label="文档信息"
        onClick={(event) => event.stopPropagation()}
      >
        <header className="oo-info-dialog__head">
          <h2>文档信息</h2>
          <button type="button" className="btn btn--ghost btn--sm" onClick={onClose}>关闭</button>
        </header>
        <dl className="oo-info-dialog__list">
          <div><dt>文档标题</dt><dd>{title || "未命名文档"}</dd></div>
          <div><dt>文档标识</dt><dd><code>{id}</code></dd></div>
          <div><dt>当前修订号</dt><dd>Revision {revision}</dd></div>
          <div><dt>纸张与方向</dt><dd>{Math.round(pageSetup.width)} × {Math.round(pageSetup.height)} pt ({orientation})</dd></div>
          <div><dt>字数</dt><dd>{stats.words}</dd></div>
          <div><dt>字数（不计标点）</dt><dd>{stats.wordsWithoutPunctuation}</dd></div>
          <div><dt>字符数（计空格 / 不计空格）</dt><dd>{stats.charsWithSpaces} / {stats.charsWithoutSpaces}</dd></div>
          <div><dt>不含标点字符数</dt><dd>{stats.charsWithoutPunctuation}</dd></div>
          <div><dt>预计阅读时间</dt><dd>{stats.readingMinutes} 分钟</dd></div>
          <div><dt>内容块统计</dt><dd>共 {stats.totalBlocks} 块（标题 {stats.headings} · 段落 {stats.paragraphs} · 表格 {stats.tables} · 图片 {stats.images} · 代码 {stats.codeBlocks} · 公式 {stats.formulas} · 待办 {stats.todosCompleted}/{stats.todosTotal}）</dd></div>
        </dl>
      </div>
    </div>
  );
}
