import { useMemo, useState } from "react";
import type { PresentationV5Deck } from "@open-office/schema";
import type { PresentationDeckProjection, PresentationSlideOutlineItem, PresentationSlideProjection } from "@open-office/schema/api";
import { RevisionList, type RevisionListProps } from "../chrome/RevisionList.js";
import {
  DECK_TEMPLATES,
  PRESENTATION_THEMES,
  SLIDE_LAYOUT_TEMPLATES,
  findPresentationMatches,
  type DeckTemplateDescriptor,
  type PresentationSearchMatch,
  type SlideLayoutTemplateId,
} from "./presentationTemplates.js";
import { ThumbnailSurface } from "./PresentationThumbnails.js";

/* ======================== Templates Gallery Dialog ======================== */

export function PresentationTemplatesDialog({
  busy,
  onApplyDeckTemplate,
  onApplySlideLayout,
  onClose,
}: {
  busy: boolean;
  onApplyDeckTemplate: (templateId: DeckTemplateDescriptor["id"]) => void;
  onApplySlideLayout: (layoutId: SlideLayoutTemplateId) => void;
  onClose: () => void;
}) {
  const [tab, setTab] = useState<"deck" | "slide">("deck");
  return (
    <div className="ppt-modal__backdrop" onPointerDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="ppt-modal ppt-modal--wide" role="dialog" aria-modal="true" aria-label="免费演示模板库" onKeyDown={(e) => { e.stopPropagation(); if (e.key === "Escape") onClose(); }}>
        <header className="ppt-modal__header">
          <div>
            <h2>免费 PPT 模板库</h2>
            <p>一键插入完整多页演示方案或单页结构化版式</p>
          </div>
          <button type="button" className="ppt-modal__close" aria-label="关闭模板库" onClick={onClose}>×</button>
        </header>
        <div className="ppt-modal__tabs" role="tablist">
          <button type="button" role="tab" aria-selected={tab === "deck"} className={tab === "deck" ? "is-active" : ""} onClick={() => setTab("deck")}>
            整套多页模板（{DECK_TEMPLATES.length}）
          </button>
          <button type="button" role="tab" aria-selected={tab === "slide"} className={tab === "slide" ? "is-active" : ""} onClick={() => setTab("slide")}>
            单页版式模板（{SLIDE_LAYOUT_TEMPLATES.length}）
          </button>
        </div>

        {tab === "deck" ? (
          <div className="ppt-templates__grid">
            {DECK_TEMPLATES.map((tpl) => {
              const theme = PRESENTATION_THEMES.find((t) => t.id === tpl.themeId) ?? PRESENTATION_THEMES[0]!;
              return (
                <button
                  key={tpl.id}
                  aria-label={tpl.title}
                  type="button"
                  className="ppt-templates__card"
                  disabled={busy}
                  onClick={() => {
                    onApplyDeckTemplate(tpl.id);
                    onClose();
                  }}
                >
                  <div className="ppt-templates__preview" style={{ background: theme.previewGradient }}>
                    <span>{tpl.slideCount} 页 · {theme.name}</span>
                  </div>
                  <strong>{tpl.title}</strong>
                  <p>{tpl.subtitle}</p>
                </button>
              );
            })}
          </div>
        ) : (
          <div className="ppt-templates__grid ppt-templates__grid--3">
            {SLIDE_LAYOUT_TEMPLATES.map((tpl) => (
              <button
                key={tpl.id}
                aria-label={tpl.label}
                type="button"
                className="ppt-templates__card"
                disabled={busy}
                onClick={() => {
                  onApplySlideLayout(tpl.id);
                  onClose();
                }}
              >
                <strong>{tpl.label}</strong>
                <p>{tpl.description}</p>
                <em>插入此页 →</em>
              </button>
            ))}
          </div>
        )}

        <footer className="ppt-modal__footer">
          <button type="button" className="ppt-btn" onClick={onClose}>关闭</button>
        </footer>
      </div>
    </div>
  );
}

/* ======================== Cross-Slide Find & Replace Dialog ======================== */

export function PresentationFindReplaceDialog({
  deck,
  busy,
  onSelectMatch,
  onReplaceCurrent,
  onReplaceAll,
  onClose,
}: {
  deck: PresentationV5Deck | null;
  busy: boolean;
  onSelectMatch: (match: PresentationSearchMatch) => void;
  onReplaceCurrent?: (match: PresentationSearchMatch, query: string, replacement: string, matchCase: boolean) => void;
  onReplaceAll: (matches: readonly PresentationSearchMatch[], query: string, replacement: string, matchCase: boolean) => void;
  onClose: () => void;
}) {
  const [query, setQuery] = useState("");
  const [replacement, setReplacement] = useState("");
  const [matchCase, setMatchCase] = useState(false);
  const [activeIdx, setActiveIdx] = useState(0);

  const matches = useMemo(
    () => (deck ? findPresentationMatches(deck.slides, query, matchCase) : []),
    [deck, matchCase, query],
  );

  const jump = (nextIdx: number) => {
    if (matches.length === 0) return;
    const normalized = ((nextIdx % matches.length) + matches.length) % matches.length;
    setActiveIdx(normalized);
    onSelectMatch(matches[normalized]!);
  };

  return (
    <div className="ppt-find-panel" role="dialog" aria-label="幻灯片查找与替换" onKeyDown={(e) => { e.stopPropagation(); if (e.key === "Escape") onClose(); }}>
      <header className="ppt-find-panel__header">
        <strong>查找与替换</strong>
        <button type="button" className="ppt-modal__close" aria-label="关闭查找与替换" onClick={onClose}>×</button>
      </header>
      <div className="ppt-find-panel__body">
        <label>
          <span>查找内容</span>
          <input autoFocus type="text" aria-label="查找内容" value={query} onChange={(e) => { setQuery(e.target.value); setActiveIdx(0); }} />
        </label>
        <label>
          <span>替换为</span>
          <input type="text" aria-label="替换为" value={replacement} onChange={(e) => setReplacement(e.target.value)} />
        </label>
        <label className="ppt-find-panel__check">
          <input type="checkbox" checked={matchCase} onChange={(e) => setMatchCase(e.target.checked)} />
          <span>区分大小写</span>
        </label>
        <div className="ppt-find-panel__status" role="status">
          {query.trim() ? (matches.length > 0 ? `共 ${matches.length} 处匹配（当前第 ${Math.min(activeIdx + 1, matches.length)} 处）` : "未找到匹配文本") : "输入关键字在全部幻灯片中搜索"}
        </div>
        {matches.length > 0 && (
          <div className="ppt-find-panel__list">
            {matches.slice(0, 8).map((m, idx) => (
              <button
                key={`${m.slideId}-${m.nodeId}-${m.row ?? 0}-${m.column ?? 0}-${idx}`}
                type="button"
                className={idx === activeIdx ? "is-active" : ""}
                onClick={() => jump(idx)}
              >
                <strong>第 {m.slideIndex + 1} 页</strong>
                <span>{m.snippet}</span>
              </button>
            ))}
          </div>
        )}
      </div>
      <footer className="ppt-find-panel__footer">
        <button type="button" className="ppt-btn ppt-btn--sm" disabled={matches.length === 0} onClick={() => jump(activeIdx - 1)}>上一个</button>
        <button type="button" className="ppt-btn ppt-btn--sm" disabled={matches.length === 0} onClick={() => jump(activeIdx + 1)}>下一个</button>
        {onReplaceCurrent && (
          <button
            type="button"
            className="ppt-btn ppt-btn--sm"
            disabled={busy || matches.length === 0}
            onClick={() => {
              const target = matches[Math.min(activeIdx, matches.length - 1)];
              if (target) onReplaceCurrent(target, query, replacement, matchCase);
            }}
          >
            替换当前
          </button>
        )}
        <button
          type="button"
          className="ppt-btn ppt-btn--sm ppt-btn--primary"
          disabled={busy || matches.length === 0}
          onClick={() => onReplaceAll(matches, query, replacement, matchCase)}
        >
          全部替换
        </button>
      </footer>
    </div>
  );
}

/* ======================== Slide Sorter Grid View (幻灯片浏览) ======================== */

export function PresentationSlideSorter({
  artifactId,
  deck,
  slides,
  localSlides,
  activeSlideId,
  busy,
  onOpenSlide,
  onCreateSlide,
  onDuplicateSlide,
  onMoveSlide,
  onDeleteSlide,
}: {
  artifactId: string;
  deck: PresentationDeckProjection;
  slides: readonly PresentationSlideOutlineItem[];
  localSlides?: readonly PresentationSlideProjection[];
  activeSlideId: string | null;
  busy: boolean;
  onOpenSlide: (slideId: string) => void;
  onCreateSlide: () => void;
  onDuplicateSlide: (slideId: string) => void;
  onMoveSlide: (slideId: string, toIndex: number) => void;
  onDeleteSlide: (slideId: string) => void;
}) {
  const byId = useMemo(() => new Map((localSlides ?? []).map((s) => [s.slideId, s])), [localSlides]);
  return (
    <section className="ppt-sorter" aria-label="幻灯片浏览视图">
      <div className="ppt-sorter__grid">
        {slides.map((item, idx) => (
          <div key={item.slideId} className={`ppt-sorter__card${item.slideId === activeSlideId ? " is-active" : ""}`}>
            <button
              type="button"
              className="ppt-sorter__preview"
              onClick={() => onOpenSlide(item.slideId)}
              title="点击进入编辑"
            >
              <ThumbnailSurface artifactId={artifactId} slide={byId.get(item.slideId) ?? null} deck={deck} label={item.name || `幻灯片 ${idx + 1}`} />
            </button>
            <div className="ppt-sorter__meta">
              <span>{idx + 1}. {item.name || "未命名幻灯片"}</span>
              <div className="ppt-sorter__actions">
                <button type="button" title="前移" disabled={busy || idx === 0} onClick={() => onMoveSlide(item.slideId, idx - 1)}>←</button>
                <button type="button" title="后移" disabled={busy || idx === slides.length - 1} onClick={() => onMoveSlide(item.slideId, idx + 1)}>→</button>
                <button type="button" title="复制" disabled={busy} onClick={() => onDuplicateSlide(item.slideId)}>⧉</button>
                <button type="button" title="删除" disabled={busy || slides.length <= 1} onClick={() => onDeleteSlide(item.slideId)}>×</button>
              </div>
            </div>
          </div>
        ))}
        <button type="button" className="ppt-sorter__add" disabled={busy} onClick={onCreateSlide}>
          <span>＋</span>
          <strong>新建幻灯片</strong>
        </button>
      </div>
    </section>
  );
}

/* ======================== Deck Info, Shortcuts & History Drawer ======================== */

export function PresentationInfoDialog({
  title,
  revision,
  deck,
  onClose,
}: {
  title: string;
  revision: number;
  deck: PresentationV5Deck;
  onClose: () => void;
}) {
  const nodeCount = deck.slides.reduce((sum, s) => sum + s.nodes.length, 0);
  const notesCount = deck.slides.filter((s) => Boolean(s.notes?.trim())).length;
  const ratio = deck.pageSpec.width / Math.max(1, deck.pageSpec.height) > 1.55 ? "宽屏 16:9" : "标准 4:3";
  return (
    <div className="ppt-modal__backdrop" onPointerDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="ppt-modal" role="dialog" aria-modal="true" aria-label="演示文稿信息" onKeyDown={(e) => { e.stopPropagation(); if (e.key === "Escape") onClose(); }}>
        <header className="ppt-modal__header">
          <div><h2>演示文稿信息</h2></div>
          <button type="button" className="ppt-modal__close" aria-label="关闭文稿信息" onClick={onClose}>×</button>
        </header>
        <div className="ppt-modal__body ppt-info-list">
          <div><span>文稿名称</span><strong>{title || "未命名演示文稿"}</strong></div>
          <div><span>当前版本</span><strong>revision {revision}</strong></div>
          <div><span>幻灯片页数</span><strong>{deck.slides.length} 页</strong></div>
          <div><span>页面对象总数</span><strong>{nodeCount} 个</strong></div>
          <div><span>含演讲者备注页</span><strong>{notesCount} 页</strong></div>
          <div><span>页面比例</span><strong>{ratio}</strong></div>
          <div><span>当前主题</span><strong>{deck.theme.name || deck.theme.id}</strong></div>
        </div>
        <footer className="ppt-modal__footer">
          <button type="button" className="ppt-btn ppt-btn--primary" onClick={onClose}>知道了</button>
        </footer>
      </div>
    </div>
  );
}

export function PresentationShortcutsDialog({ onClose }: { onClose: () => void }) {
  const rows: ReadonlyArray<[string, string]> = [
    ["⌘/Ctrl + Z / Y", "撤销 / 重做"],
    ["⌘/Ctrl + D", "快速复制所选对象"],
    ["Delete / Backspace", "删除所选对象"],
    ["方向键 / Shift+方向键", "微调对象位置"],
    ["双击文本 / F2", "编辑文本内容"],
    ["⌘/Ctrl + K", "为选中文字或文本框设置链接，未选中时插入网页卡片"],
    ["⌘/Ctrl + B / I / U", "文字加粗 / 斜体 / 下划线"],
    ["⌘/Ctrl + F", "跨页查找与替换"],
    ["F5", "从头放映幻灯片"],
    ["放映中 L", "切换红点激光笔"],
    ["放映中 ← / → / Esc", "切换页码 / 退出放映"],
  ];
  return (
    <div className="ppt-modal__backdrop" onPointerDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="ppt-modal" role="dialog" aria-modal="true" aria-label="快捷键指南" onKeyDown={(e) => { e.stopPropagation(); if (e.key === "Escape") onClose(); }}>
        <header className="ppt-modal__header">
          <div><h2>演示文稿快捷键</h2></div>
          <button type="button" className="ppt-modal__close" aria-label="关闭快捷键指南" onClick={onClose}>×</button>
        </header>
        <div className="ppt-modal__body ppt-shortcuts-list">
          {rows.map(([k, desc]) => (
            <div key={k} className="ppt-shortcuts-row">
              <span>{desc}</span>
              <kbd>{k}</kbd>
            </div>
          ))}
        </div>
        <footer className="ppt-modal__footer">
          <button type="button" className="ppt-btn ppt-btn--primary" onClick={onClose}>关闭</button>
        </footer>
      </div>
    </div>
  );
}

export function PresentationHistoryDrawer({ onClose, ...props }: RevisionListProps & { onClose: () => void }) {
  return (
    <aside className="ppt-history-drawer" role="dialog" aria-label="历史版本">
      <header className="ppt-modal__header">
        <div><h2>历史版本</h2></div>
        <button type="button" className="ppt-modal__close" aria-label="关闭历史版本" onClick={onClose}>×</button>
      </header>
      <div className="ppt-history-drawer__list">
        <RevisionList {...props} />
      </div>
    </aside>
  );
}
