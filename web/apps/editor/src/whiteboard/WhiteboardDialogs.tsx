import { useCardTargets } from "./WhiteboardCards.js";
import { useEffect, useMemo, useRef, useState } from "react";
import type { SceneElement, WhiteboardModel } from "@open-office/schema/artifact";
import { RevisionList, type RevisionListProps } from "../chrome/RevisionList.js";
import {
  isLocked,
  extractElementSearchText,
  strAttr,
} from "./whiteboardTypes.js";
import {
  WHITEBOARD_TEMPLATES,
  type WhiteboardTemplateCategory,
  type WhiteboardTemplateDescriptor,
} from "./whiteboardTemplates.js";

const DEFAULT_MERMAID = `flowchart LR
  A[用户提交需求] --> B{产品评审}
  B -->|通过| C[研发实现]
  B -->|退回| D[补充文档]
  C --> E((上线发布))`;

/* ======================== Content Blocks & Mermaid Modal (内容块 M) ======================== */

export function WhiteboardTemplatesDialog({
  busy,
  initialTab = "all",
  onInsertTemplate,
  onImportMermaid,
  onClose,
}: {
  busy: boolean;
  initialTab?: WhiteboardTemplateCategory | "mermaid";
  onInsertTemplate: (id: WhiteboardTemplateDescriptor["id"]) => void;
  onImportMermaid: (source: string) => Promise<void>;
  onClose: () => void;
}) {
  const [tab, setTab] = useState<WhiteboardTemplateCategory | "mermaid">(initialTab);
  const [mermaidSource, setMermaidSource] = useState(DEFAULT_MERMAID);

  const [importError, setImportError] = useState("");
  const [importing, setImporting] = useState(false);
  const filtered = useMemo(() => {
    if (tab === "all") return WHITEBOARD_TEMPLATES;
    if (tab === "mermaid") return [];
    return WHITEBOARD_TEMPLATES.filter((t) => t.category === tab);
  }, [tab]);

  return (
    <div className="wb-modal__backdrop" onPointerDown={(e) => { if (!importing && e.target === e.currentTarget) onClose(); }}>
      <div
        className="wb-modal wb-modal--wide"
        role="dialog"
        aria-modal="true"
        aria-label="内容块与免费模板库"
        onKeyDown={(e) => {
          e.stopPropagation();
          if (!importing && e.key === "Escape") onClose();
        }}
      >
        <header className="wb-modal__head">
          <div>
            <h2>内容块与免费模板</h2>
            <p>一键插入结构化白板框架，或将 Mermaid 文本即时转为可编辑矢量图形</p>
          </div>
          <button type="button" className="wb-modal__close" disabled={importing} aria-label="关闭模板库" onClick={onClose}>×</button>
        </header>

        <div className="wb-modal__tabs" role="tablist" aria-label="模板分类">
          {([
            ["all", "全部"],
            ["diagram", "绘图图表"],
            ["research", "调研分析"],
            ["brainstorm", "头脑风暴"],
            ["planning", "产品规划"],
            ["mermaid", "Mermaid 导入"],
          ] as const).map(([id, label]) => (
            <button
              key={id}
              type="button"
              role="tab"
              disabled={importing}
              aria-selected={tab === id}
              className={tab === id ? "is-active" : ""}
              onClick={() => setTab(id)}
            >
              {label}
            </button>
          ))}
        </div>

        {tab === "mermaid" ? (
          <div className="wb-mermaid-pane">
            <label>
              <span>{"输入 Mermaid 流程图代码（支持 flowchart LR/TD、[矩形]、{菱形}、((圆形))、-->|标签|）"}</span>
              <textarea
                aria-label="Mermaid 代码"
                rows={8}
                value={mermaidSource}
                disabled={importing}
                aria-invalid={Boolean(importError)}
                onChange={(e) => { setMermaidSource(e.target.value); setImportError(""); }}
              />
            </label>
            {importError && <p role="alert">{importError}</p>}
            <div className="wb-modal__footer">
              <button type="button" disabled={importing} onClick={onClose}>取消</button>
              <button
                type="button"
                className="wb-btn--primary"
                disabled={busy || importing || !mermaidSource.trim()}
                onClick={async () => {
                  setImporting(true);
                  try {
                    await onImportMermaid(mermaidSource);
                    onClose();
                  } catch (error) {
                    setImportError(error instanceof Error ? error.message : "导入失败，请检查流程图");
                  } finally { setImporting(false); }
                }}
              >
                生成白板图形
              </button>
            </div>
          </div>
        ) : (
          <div className="wb-tpl-grid">
            {filtered.map((tpl) => (
              <button
                key={tpl.id}
                type="button"
                className="wb-tpl-card"
                disabled={busy}
                onClick={() => {
                  onInsertTemplate(tpl.id);
                  onClose();
                }}
              >
                <span className="wb-tpl-card__badge">{tpl.badge}</span>
                <strong>{tpl.title}</strong>
                <p>{tpl.subtitle}</p>
                <em>点击插入画布 →</em>
              </button>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

/* ======================== Find Panel (查找 ⌘F) ======================== */

export function WhiteboardFindPanel({
  elements,
  onLocate,
  onClose,
}: {
  elements: readonly SceneElement[];
  onLocate: (elementId: string) => void;
  onClose: () => void;
}) {
  const [query, setQuery] = useState("");
  const [idx, setIdx] = useState(0);

  const targets = useCardTargets();
  const matches = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return [];
    return elements
      .map((el) => ({ el, text: el.typeId === "whiteboard.artifact" ? targets?.get(String(el.attrs.targetId))?.title ?? "" : extractElementSearchText(el) }))
      .filter(({ text }) => text.toLowerCase().includes(q));
  }, [elements, query, targets]);

  const jump = (next: number) => {
    if (matches.length === 0) return;
    const clamped = ((next % matches.length) + matches.length) % matches.length;
    setIdx(clamped);
    onLocate(matches[clamped]!.el.id);
  };

  return (
    <section
      className="wb-find-bar"
      role="dialog"
      aria-label="画布查找"
      onKeyDown={(e) => {
        e.stopPropagation();
        if (e.key === "Escape") onClose();
        if (e.key === "Enter") { e.preventDefault(); jump(e.shiftKey ? idx - 1 : idx + 1); }
      }}
    >
      <input
        autoFocus
        type="search"
        aria-label="查找画布文字"
        placeholder="查找文字、链接、文档或附件…"
        value={query}
        onChange={(e) => { setQuery(e.target.value); setIdx(0); }}
      />
      <output aria-live="polite">
        {!query.trim() ? "0/0" : matches.length > 0 ? `${Math.min(idx + 1, matches.length)}/${matches.length}` : "无匹配"}
      </output>
      <button type="button" aria-label="上一个匹配" disabled={matches.length === 0} onClick={() => jump(idx - 1)}>↑</button>
      <button type="button" aria-label="下一个匹配" disabled={matches.length === 0} onClick={() => jump(idx + 1)}>↓</button>
      <button type="button" aria-label="关闭查找" onClick={onClose}>×</button>
    </section>
  );
}

/* ======================== Frames Drawer (分区管理) ======================== */

export function WhiteboardFramesDrawer({
  frames,
  activeFrameId,
  busy,
  onSelectFrame,
  onCreateFrame,
  onReorder,
  canReorder,
  onStartPresent,
  onClose,
}: {
  frames: readonly SceneElement[];
  activeFrameId: string | null;
  busy: boolean;
  onSelectFrame: (frameId: string) => void;
  onCreateFrame: () => void;
  onReorder: (frame: SceneElement, index: number) => void;
  canReorder: boolean;
  onStartPresent: (startIndex: number) => void;
  onClose: () => void;
}) {
  return (
    <aside className="wb-frames-drawer" aria-label="分区管理">
      <header className="wb-drawer__head">
        <strong>分区管理 ({frames.length})</strong>
        <button type="button" aria-label="关闭分区管理" onClick={onClose}>×</button>
      </header>
      <div className="wb-frames-drawer__actions">
        <button type="button" disabled={busy} onClick={onCreateFrame}>＋ 新建分区</button>
        <button
          type="button"
          className="wb-btn--primary"
          disabled={frames.length === 0}
          onClick={() => onStartPresent(0)}
        >
          ▶ 分区演示
        </button>
      </div>
      <div className="wb-frames-drawer__list">
        {frames.length === 0 ? (
          <p className="wb-drawer__empty">暂无分区。使用左侧「分区 (F)」或点击上方按钮创建画布演示分区。</p>
        ) : (
          frames.map((frame, index) => (
            <div key={frame.id} className={`wb-frame-item${frame.id === activeFrameId ? " is-active" : ""}`}>
              <button type="button" className="wb-frame-item__focus"
                aria-label={`定位第 ${index + 1} 个分区「${strAttr(frame, "title", "未命名分区")}」`} onClick={() => onSelectFrame(frame.id)}>
                <span className="wb-frame-item__num">{index + 1}</span>
                <span className="wb-frame-item__name">{strAttr(frame, "title", `分区 ${index + 1}`)}</span>
                <span className="wb-frame-item__dim">{Math.round(frame.transform.width)}×{Math.round(frame.transform.height)}</span>
              </button>
              <button type="button" aria-label={`上移第 ${index + 1} 个分区`} title="提前演示"
                disabled={busy || !canReorder || isLocked(frame) || index === 0} onClick={() => onReorder(frame, index - 1)}>↑</button>
              <button type="button" aria-label={`下移第 ${index + 1} 个分区`} title="推后演示"
                disabled={busy || !canReorder || isLocked(frame) || index === frames.length - 1} onClick={() => onReorder(frame, index + 1)}>↓</button>
            </div>
          ))
        )}
      </div>
    </aside>
  );
}

/* ======================== Full-Screen Frame Presentation Mode (分区演示) ======================== */

export function WhiteboardFramePresentBar({
  frames,
  currentIndex,
  onStep,
  onExit,
}: {
  frames: readonly SceneElement[];
  currentIndex: number;
  onStep: (nextIndex: number) => void;
  onExit: () => void;
}) {
  const [autoPlay, setAutoPlay] = useState(false);

  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.defaultPrevented || event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return;
      if (event.key === " " && event.target instanceof HTMLButtonElement) return;
      if (event.key === "Escape") { event.preventDefault(); onExit(); }
      else if (event.key === "Home") { event.preventDefault(); onStep(0); }
      else if (event.key === "End") { event.preventDefault(); onStep(frames.length - 1); }
      else if (event.key === "ArrowRight" || event.code === "Space" || event.key === " " || event.key === "PageDown") {
        event.preventDefault();
        if (currentIndex + 1 < frames.length) onStep(currentIndex + 1);
      } else if (event.key === "ArrowLeft" || event.key === "PageUp") {
        event.preventDefault();
        if (currentIndex > 0) onStep(currentIndex - 1);
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [currentIndex, frames.length, onExit, onStep]);

  const stepRef = useRef(onStep);
  stepRef.current = onStep;
  useEffect(() => {
    if (!autoPlay || frames.length <= 1) return;
    const timer = window.setInterval(() => {
      stepRef.current((currentIndex + 1) % frames.length);
    }, 3500);
    return () => window.clearInterval(timer);
  }, [autoPlay, currentIndex, frames.length]);

  const currentFrame = frames[currentIndex];

  return (
    <div
      className="wb-present-bar"
      role="region"
      aria-label="分区演示控制栏"
      onPointerDown={(e) => e.stopPropagation()}
    >
      <button type="button" disabled={currentIndex <= 0} onClick={() => onStep(currentIndex - 1)}>← 上一分区</button>
      <strong aria-live="polite">
        {currentIndex + 1} / {frames.length} · {currentFrame ? strAttr(currentFrame, "title", `分区 ${currentIndex + 1}`) : "白板"}
      </strong>
      <button type="button" disabled={currentIndex >= frames.length - 1} onClick={() => onStep(currentIndex + 1)}>下一分区 →</button>
      <button type="button" disabled={frames.length <= 1} aria-pressed={autoPlay} className={autoPlay ? "is-active" : ""} onClick={() => setAutoPlay((v) => !v)}>
        {autoPlay ? "⏸ 停止轮播" : "▶ 自动轮播"}
      </button>
      <button type="button" className="wb-present-bar__exit" onClick={onExit}>退出演示 (Esc)</button>
    </div>
  );
}

/* ======================== History, Info, Shortcuts & Share ======================== */

export function WhiteboardHistoryDrawer({ onClose, ...props }: RevisionListProps & { onClose: () => void }) {
  return (
    <aside className="wb-right-drawer" role="dialog" aria-label="历史版本">
      <header className="wb-drawer__head">
        <strong>历史版本</strong>
        <button type="button" aria-label="关闭历史版本" onClick={onClose}>×</button>
      </header>
      <div className="wb-history-list">
        <RevisionList {...props} />
      </div>
    </aside>
  );
}

export function WhiteboardInfoDialog({
  title,
  id,
  revision,
  model,
  commentCount,
  onClose,
}: {
  title: string;
  id: string;
  revision: number;
  model: WhiteboardModel;
  commentCount?: number;
  onClose: () => void;
}) {
  const counts = useMemo(() => {
    const map: Record<string, number> = {};
    for (const el of model.elements) map[el.typeId] = (map[el.typeId] ?? 0) + 1;
    return map;
  }, [model.elements]);

  return (
    <div className="wb-modal__backdrop" onPointerDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="wb-modal" role="dialog" aria-modal="true" aria-label="白板文档信息" onKeyDown={(e) => { e.stopPropagation(); if (e.key === "Escape") onClose(); }}>
        <header className="wb-modal__head">
          <h2>白板文档信息</h2>
          <button type="button" className="wb-modal__close" aria-label="关闭文档信息" onClick={onClose}>×</button>
        </header>
        <dl className="wb-info-list">
          <div><dt>白板名称</dt><dd>{title || "未命名白板"}</dd></div>
          <div><dt>文档标识</dt><dd><code>{id}</code></dd></div>
          <div><dt>当前修订</dt><dd>revision {revision}</dd></div>
          <div><dt>画布元素总数</dt><dd>{model.elements.length} 个</dd></div>
          <div><dt>分区 / 便签 / 图形</dt><dd>{counts["whiteboard.frame"] ?? 0} 分区 · {counts["whiteboard.sticky"] ?? 0} 便签 · {counts["whiteboard.shape"] ?? 0} 图形</dd></div>
          <div><dt>连线 / 手绘 / 评论</dt><dd>{counts["whiteboard.connector"] ?? 0} 连线 · {counts["whiteboard.path"] ?? 0} 手绘 · {commentCount ?? "—"} 条讨论</dd></div>
        </dl>
        <div className="wb-modal__footer">
          <button type="button" className="wb-btn--primary" onClick={onClose}>知道了</button>
        </div>
      </div>
    </div>
  );
}

export function WhiteboardShortcutsDialog({ onClose }: { onClose: () => void }) {
  const rows: ReadonlyArray<[string, string]> = [
    ["V / H", "指针选择 / 抓手拖动画布"],
    ["⌘ / Ctrl + K", "插入链接卡片或编辑选中的链接"],
    ["F / T / N / S", "分区 / 文本 / 便签 / 图形"],
    ["R / O / L / P", "矩形 / 圆形 / 连线 / 马克笔"],
    ["E / C / M", "橡皮擦 / 添加评论 / 内容块模板库"],
    ["Space + 拖动", "任意工具下临时拖动画布"],
    ["滚轮 / ⌘ + 滚轮", "滚动或缩放无限画布"],
    ["⌘ + 0 / ⌘ + ±", "重置 100% / 放大缩小画布"],
    ["⌘ + Z / ⌘ + Y", "撤销 / 重做"],
    ["⌘ + C / X / V / D", "复制 / 剪切 / 粘贴 / 快速副本"],
    ["脑图 · Tab / Enter", "新建子节点 / 同级节点"],
    ["脑图 · 双击 / F2", "编辑节点文字，Ctrl 或 ⌘ + Enter 保存"],
    ["⌘ / Ctrl + V", "粘贴剪贴板图片或复制的白板对象"],
    ["绘制图形 / 拖入贴纸", "选好图形后在画布按住拖绘，或从面板直接拖入"],
    ["Shift + 绘制", "绘制正方形或正圆"],
    ["Shift + 拖动缩放手柄", "保持对象宽高比，按 Esc 取消拖动"],
    ["⌘ + A / Shift + 点击", "全选对象 / 多选对象"],
    ["⌘ + ⇧ + L", "锁定 / 解锁选中对象"],
    ["⌘ + F / Delete", "画布查找 / 删除选中对象"],
  ];
  return (
    <div className="wb-modal__backdrop" onPointerDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="wb-modal" role="dialog" aria-modal="true" aria-label="白板快捷键指南" onKeyDown={(e) => { e.stopPropagation(); if (e.key === "Escape") onClose(); }}>
        <header className="wb-modal__head">
          <h2>智能白板快捷键</h2>
          <button type="button" className="wb-modal__close" aria-label="关闭快捷键指南" onClick={onClose}>×</button>
        </header>
        <div className="wb-shortcuts-list">
          {rows.map(([k, desc]) => (
            <div key={k} className="wb-shortcuts-row">
              <span>{desc}</span>
              <kbd>{k}</kbd>
            </div>
          ))}
        </div>
        <div className="wb-modal__footer">
          <button type="button" className="wb-btn--primary" onClick={onClose}>关闭</button>
        </div>
      </div>
    </div>
  );
}
