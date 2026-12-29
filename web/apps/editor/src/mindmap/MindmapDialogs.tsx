import { useEffect, useMemo, useState } from "react";
import type { MindmapModel, MindmapNode } from "@open-office/schema/artifact";
import { RevisionList, type RevisionListProps } from "../chrome/RevisionList.js";
import {
  MINDMAP_TEMPLATES,
  type MindmapTemplateCategory,
  type MindmapTemplateDescriptor,
} from "./mindmapTemplates.js";

const DEFAULT_MARKDOWN = `# 2026 年度研发规划
## 核心引擎
- Rust 规范数据模型
- WASM 增量布局投影
## 产品体验
- 思维导图大纲模式
- 多格式无损导入导出
## 质量保障
- 自动化单测全覆盖
- 真机浏览器端到端验收`;

/* ======================== Templates & Markdown-to-Mindmap Modal ======================== */

export function MindmapTemplatesDialog({
  busy,
  initialTab = "all",
  onApplyTemplate,
  onImportMarkdown,
  onClose,
}: {
  busy: boolean;
  initialTab?: MindmapTemplateCategory | "markdown";
  onApplyTemplate: (id: MindmapTemplateDescriptor["id"]) => void;
  onImportMarkdown: (markdown: string) => void;
  onClose: () => void;
}) {
  const [tab, setTab] = useState<MindmapTemplateCategory | "markdown">(initialTab);
  const [mdText, setMdText] = useState(DEFAULT_MARKDOWN);

  const filtered = useMemo(() => {
    if (tab === "all") return MINDMAP_TEMPLATES;
    if (tab === "markdown") return [];
    return MINDMAP_TEMPLATES.filter((t) => t.category === tab);
  }, [tab]);

  return (
    <div className="mm-modal-backdrop" role="presentation" onClick={onClose}>
      <section className="mm-modal mm-modal--wide" role="dialog" aria-modal="true" aria-label="思维导图免费模板与 Markdown 转换" onClick={(e) => e.stopPropagation()}>
        <header className="mm-modal__head">
          <div>
            <h2>思维导图模板与 Markdown 转换</h2>
            <p>免费使用全部专业脑图结构模板，或将 Markdown 标题/列表一键转为思维导图</p>
          </div>
          <button type="button" aria-label="关闭模板库" onClick={onClose}>×</button>
        </header>

        <div className="mm-modal__tabs" role="tablist">
          {(
            [
              ["all", "全部免费模板"],
              ["planning", "产品与规划"],
              ["work", "日常办公"],
              ["study", "学习笔记"],
              ["analysis", "分析复盘"],
              ["markdown", "Markdown 转思维导图"],
            ] as Array<[MindmapTemplateCategory | "markdown", string]>
          ).map(([key, label]) => (
            <button
              key={key}
              type="button"
              role="tab"
              aria-selected={tab === key}
              className={tab === key ? "is-active" : ""}
              onClick={() => setTab(key)}
            >
              {label}
            </button>
          ))}
        </div>

        {tab === "markdown" ? (
          <div className="mm-md-pane">
            <label>
              <span>{"输入或粘贴 Markdown 大纲（支持 # / ## 标题与 - 缩进列表），将替换当前导图内容"}</span>
              <textarea
                aria-label="Markdown 导图文本"
                rows={10}
                value={mdText}
                onChange={(e) => setMdText(e.target.value)}
              />
            </label>
            <div className="mm-modal__footer">
              <button type="button" onClick={onClose}>取消</button>
              <button
                type="button"
                className="mm-btn--primary"
                disabled={busy || !mdText.trim()}
                onClick={() => {
                  onImportMarkdown(mdText);
                  onClose();
                }}
              >
                生成思维导图
              </button>
            </div>
          </div>
        ) : (
          <div className="mm-tpl-grid">
            {filtered.map((tpl) => (
              <button
                key={tpl.id}
                type="button"
                className="mm-tpl-card"
                disabled={busy}
                onClick={() => {
                  onApplyTemplate(tpl.id);
                  onClose();
                }}
              >
                <span className="mm-tpl-card__badge">{tpl.badge}</span>
                <strong>{tpl.title}</strong>
                <p>{tpl.subtitle}</p>
                <em>点击应用模板 →</em>
              </button>
            ))}
          </div>
        )}
      </section>
    </div>
  );
}

/* ======================== Floating Find & Replace Popover (⌘F / ⌘H) ======================== */

export function MindmapFindReplacePanel({
  query,
  onQueryChange,
  matchCount,
  currentIndex,
  busy,
  onStep,
  onReplaceOne,
  onReplaceAll,
  onClose,
}: {
  query: string;
  onQueryChange: (value: string) => void;
  matchCount: number;
  currentIndex: number;
  busy: boolean;
  onStep: (delta: 1 | -1) => void;
  onReplaceOne: (replacement: string) => void;
  onReplaceAll: (replacement: string) => void;
  onClose: () => void;
}) {
  const [replaceOpen, setReplaceOpen] = useState(false);
  const [replacement, setReplacement] = useState("");

  return (
    <section className="mm-find-popover" role="search" aria-label="查找与替换主题" onPointerDown={(e) => e.stopPropagation()}>
      <div className="mm-find-popover__row">
        <input
          autoFocus
          type="search"
          aria-label="搜索主题"
          placeholder="查找主题内容…"
          value={query}
          onChange={(e) => onQueryChange(e.target.value)}
          onKeyDown={(e) => {
            if (e.nativeEvent.isComposing) return;
            if (e.key === "Enter") { e.preventDefault(); onStep(e.shiftKey ? -1 : 1); }
            if (e.key === "Escape") onClose();
          }}
        />
        <output aria-live="polite">
          {!query.trim() ? "0/0" : matchCount > 0 ? `${Math.max(0, currentIndex + 1)}/${matchCount}` : "0/0"}
        </output>
        <button type="button" aria-label="上一个结果" disabled={matchCount === 0 || busy} onClick={() => onStep(-1)}>↑</button>
        <button type="button" aria-label="下一个结果" disabled={matchCount === 0 || busy} onClick={() => onStep(1)}>↓</button>
        <button type="button" aria-label="展开替换" className={replaceOpen ? "is-active" : ""} onClick={() => setReplaceOpen((v) => !v)}>替换</button>
        <button type="button" aria-label="关闭查找" onClick={onClose}>×</button>
      </div>
      {replaceOpen && (
        <div className="mm-find-popover__row">
          <input
            type="text"
            aria-label="替换为"
            placeholder="替换为…"
            value={replacement}
            onChange={(e) => setReplacement(e.target.value)}
          />
          <button type="button" disabled={matchCount === 0 || busy} onClick={() => onReplaceOne(replacement)}>替换</button>
          <button type="button" disabled={matchCount === 0 || busy} onClick={() => onReplaceAll(replacement)}>全部替换</button>
        </div>
      )}
    </section>
  );
}

/* ======================== Full-Screen Presentation Mode (演说模式) ======================== */

export function MindmapPresentationBar({
  nodes,
  currentIndex,
  onStep,
  onExit,
}: {
  nodes: readonly MindmapNode[];
  currentIndex: number;
  onStep: (nextIndex: number) => void;
  onExit: () => void;
}) {
  const [autoPlay, setAutoPlay] = useState(false);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") { e.preventDefault(); onExit(); }
      else if (e.key === "ArrowRight" || e.key === " " || e.key === "PageDown") {
        e.preventDefault();
        if (currentIndex + 1 < nodes.length) onStep(currentIndex + 1);
      } else if (e.key === "ArrowLeft" || e.key === "PageUp") {
        e.preventDefault();
        if (currentIndex > 0) onStep(currentIndex - 1);
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [currentIndex, nodes.length, onExit, onStep]);

  useEffect(() => {
    if (!autoPlay || nodes.length <= 1) return;
    const timer = window.setInterval(() => {
      onStep((currentIndex + 1) % nodes.length);
    }, 3000);
    return () => window.clearInterval(timer);
  }, [autoPlay, currentIndex, nodes.length, onStep]);

  const current = nodes[currentIndex];

  return (
    <div className="mm-present-bar" role="region" aria-label="思维导图演示控制栏" onPointerDown={(e) => e.stopPropagation()}>
      <button type="button" disabled={currentIndex <= 0} onClick={() => onStep(currentIndex - 1)}>← 上一主题</button>
      <strong>
        {currentIndex + 1} / {nodes.length} · {current?.content?.text || "未命名主题"}
      </strong>
      <button type="button" disabled={currentIndex >= nodes.length - 1} onClick={() => onStep(currentIndex + 1)}>下一主题 →</button>
      <button type="button" className={autoPlay ? "is-active" : ""} onClick={() => setAutoPlay((v) => !v)}>
        {autoPlay ? "⏸ 停止轮播" : "▶ 自动演示"}
      </button>
      <button type="button" className="mm-present-bar__exit" onClick={onExit}>退出演示 (Esc)</button>
    </div>
  );
}

/* ======================== History, Info & Shortcuts Dialogs ======================== */

export function MindmapHistoryDrawer({ onClose, ...props }: RevisionListProps & { onClose: () => void }) {
  return (
    <aside className="mm-right-drawer" role="dialog" aria-label="历史版本">
      <header className="mm-drawer__head">
        <strong>历史版本</strong>
        <button type="button" aria-label="关闭历史版本" onClick={onClose}>×</button>
      </header>
      <div className="mm-history-list">
        <RevisionList {...props} />
      </div>
    </aside>
  );
}

export function MindmapInfoDialog({
  title,
  id,
  revision,
  model,
  onClose,
}: {
  title: string;
  id: string;
  revision: number;
  model: MindmapModel;
  onClose: () => void;
}) {
  const charCount = model.nodes.reduce((sum, n) => sum + [...(n.content?.text ?? "")].length, 0);
  const noteCount = model.nodes.filter((n) => n.supplement.note?.text).length;

  return (
    <div className="mm-modal-backdrop" role="presentation" onClick={onClose}>
      <section className="mm-modal mm-modal--sm" role="dialog" aria-modal="true" aria-label="文档信息" onClick={(e) => e.stopPropagation()}>
        <header className="mm-modal__head">
          <h2>导图文档信息</h2>
          <button type="button" aria-label="关闭文档信息" onClick={onClose}>×</button>
        </header>
        <dl className="mm-info-list">
          <div><dt>导图标题</dt><dd>{title}</dd></div>
          <div><dt>Artifact ID</dt><dd><code>{id}</code></dd></div>
          <div><dt>当前版本</dt><dd>revision {revision}</dd></div>
          <div><dt>主题总数</dt><dd>{model.nodes.length} 个（无上限）</dd></div>
          <div><dt>总字符数</dt><dd>{charCount} 字</dd></div>
          <div><dt>关联线 / 概要 / 外框 / 公式</dt><dd>{model.edges.length} / {model.summaries.length} / {model.boundaries.length} / {model.formulas.length}</dd></div>
          <div><dt>备注节点</dt><dd>{noteCount} 个</dd></div>
          <div><dt>导图结构</dt><dd>{model.settings.layout}</dd></div>
        </dl>
        <div className="mm-modal__footer">
          <button type="button" className="mm-btn--primary" onClick={onClose}>知道了</button>
        </div>
      </section>
    </div>
  );
}

const SHORTCUTS: readonly [string, string][] = [
  ["Tab", "添加子主题"],
  ["Enter", "添加同级主题"],
  ["Shift + Tab", "插入上级主题 / 升级"],
  ["Space / F2 / 双击", "编辑主题文字"],
  ["↑ / ↓ / ← / →", "方向键切换选中主题"],
  ["⌥ + ↑ / ↓", "上移 / 下移同级主题顺序"],
  ["⌘ / Ctrl + /", "折叠或展开当前分支"],
  ["⌘ / Ctrl + R", "居中定位中心主题"],
  ["⌘ / Ctrl + F", "查找与替换主题"],
  ["⌘ / Ctrl + D", "快速复制主题副本"],
  ["⌘ / Ctrl + B / I / U", "加粗 / 斜体 / 下划线"],
  ["⌘ + ⌥ + 1 ~ 5", "快速标记优先级 P1–P5"],
  ["⌘ / Ctrl + Z / Y", "撤销 / 重做"],
  ["⌘ / Ctrl + + / - / 0", "画布放大 / 缩小 / 100%"],
  ["Delete / Backspace", "删除选中主题或关系"],
];

export function MindmapShortcutsDialog({ onClose }: { onClose: () => void }) {
  return (
    <div className="mm-modal-backdrop" role="presentation" onClick={onClose}>
      <section className="mm-modal mm-modal--sm" role="dialog" aria-modal="true" aria-label="快捷键指南" onClick={(e) => e.stopPropagation()}>
        <header className="mm-modal__head">
          <h2>键盘快捷键</h2>
          <button type="button" aria-label="关闭快捷键指南" onClick={onClose}>×</button>
        </header>
        <div className="mm-shortcuts-list">
          {SHORTCUTS.map(([keys, desc]) => (
            <div key={keys} className="mm-shortcuts-row">
              <span>{desc}</span>
              <kbd>{keys}</kbd>
            </div>
          ))}
        </div>
        <div className="mm-modal__footer">
          <button type="button" className="mm-btn--primary" onClick={onClose}>关闭</button>
        </div>
      </section>
    </div>
  );
}
