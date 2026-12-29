import { MIN_ZOOM, MAX_ZOOM } from "../runtime/documentZoom.js";
import { useState } from "react";
import { Popover } from "@open-office/ui";
import type { DocumentStats } from "../runtime/documentStats.js";

export interface EditorStatusBarProps {
  loading: boolean;
  blockCount: number;
  revision: number;
  stats: DocumentStats;
  selectedStats?: Pick<DocumentStats, CountKey> | null;
  tocOpen: boolean;
  onToggleToc: () => void;
  layoutMode: "page" | "wide" | "paged";
  onLayoutModeChange: (mode: "page" | "wide" | "paged") => void;
  onOpenPrintPreview: () => void;
  markdownEnabled: boolean;
  onToggleMarkdown: () => void;
  onStartPresentation: () => void;
  focusMode: boolean;
  onToggleFocusMode: () => void;
  zoom: number;
  onZoomChange: (zoom: number) => void;
  wordStatsOpen?: boolean;
  onWordStatsOpenChange?: (open: boolean) => void;
}

const countOptions = [
  ["words", "字数", "个字"],
  ["wordsWithoutPunctuation", "字数（不计标点）", "个字 (不计标点)"],
  ["charsWithSpaces", "字符数（计空格）", "个字符"],
  ["charsWithoutSpaces", "字符数（不计空格）", "个字符 (不计空格)"],
] as const;
type CountKey = (typeof countOptions)[number][0];
const countPreference = "agentbuff.docs.status-count";
function initialCountKey(): CountKey {
  try {
    const saved = localStorage.getItem(countPreference);
    return countOptions.find(([key]) => key === saved)?.[0] ?? "words";
  } catch {
    return "words";
  }
}

export function EditorStatusBar({
  loading,
  blockCount,
  revision,
  stats,
  selectedStats,
  tocOpen,
  onToggleToc,
  layoutMode,
  onLayoutModeChange,
  onOpenPrintPreview,
  markdownEnabled,
  onToggleMarkdown,
  onStartPresentation,
  focusMode,
  onToggleFocusMode,
  zoom,
  onZoomChange,
  wordStatsOpen,
  onWordStatsOpenChange,
}: EditorStatusBarProps) {
  const [localStatsOpen, setLocalStatsOpen] = useState(false);
  const [countKey, setCountKey] = useState<CountKey>(initialCountKey);
  const unit = countOptions.find(([key]) => key === countKey)![2];
  const count = (key: CountKey) => selectedStats ? String(selectedStats[key]) + "/" + stats[key] : stats[key];
  const statsOpen = wordStatsOpen ?? localStatsOpen;
  const setStatsOpen = onWordStatsOpenChange ?? setLocalStatsOpen;

  const todoPercent = stats.todosTotal > 0 ? Math.round((stats.todosCompleted / stats.todosTotal) * 100) : 0;

  return (
    <footer className="editor__statusbar editor__statusbar--document" aria-label="文档状态栏">
      <div className="statusbar__left">
        <button
          type="button"
          className={`statusbar__pill${tocOpen ? " is-active" : ""}`}
          onClick={onToggleToc}
          aria-pressed={tocOpen}
        >
          大纲
        </button>

        <div className="statusbar__segment" role="group" aria-label="视图模式">
          <button
            type="button"
            className={`statusbar__seg-btn${layoutMode === "page" ? " is-active" : ""}`}
            aria-pressed={layoutMode === "page"}
            onClick={() => onLayoutModeChange("page")}
          >
            连页
          </button>
          <button
            type="button"
            className={`statusbar__seg-btn${layoutMode === "paged" ? " is-active" : ""}`}
            aria-pressed={layoutMode === "paged"}
            onClick={() => onLayoutModeChange("paged")}
          >
            分页
          </button>
          <button
            type="button"
            className={`statusbar__seg-btn${layoutMode === "wide" ? " is-active" : ""}`}
            aria-pressed={layoutMode === "wide"}
            onClick={() => onLayoutModeChange("wide")}
          >
            宽屏
          </button>
          <button
            type="button"
            className="statusbar__seg-btn"
            onClick={onOpenPrintPreview}
          >
            分页预览
          </button>
        </div>

        <Popover
          open={statsOpen}
          onOpenChange={setStatsOpen}
          placement="top-start"
          role="presentation"
          popupClassName="oo-overlay--word-stats"
          content={(
            <div className="word-stats-card" role="dialog" aria-label="字数统计详情">
              <div className="word-stats-card__head">
                <strong>字数统计{selectedStats ? "（选区 / 全文）" : ""}</strong>
                <span>预计阅读 {stats.readingMinutes} 分钟</span>
              </div>
              <dl className="word-stats-card__grid">
                {countOptions.map(([key, label]) => (
                  <div key={key}>
                    <dt>
                      <button
                        type="button"
                        aria-pressed={key === countKey}
                        aria-label={label}
                        onMouseDown={event => { if (selectedStats) event.preventDefault(); }}
                        onClick={() => {
                          setCountKey(key);
                          try { localStorage.setItem(countPreference, key); } catch { /* Current session only. */ }
                          setStatsOpen(false);
                        }}
                      >
                        {label}
                      </button>
                    </dt>
                    <dd>{count(key)}</dd>
                  </div>
                ))}
              </dl>
              <div className="word-stats-card__breakdown">
                <span>不含标点字符 {stats.charsWithoutPunctuation}</span>
                <span>标题 {stats.headings}</span>
                <span>段落 {stats.paragraphs}</span>
                <span>表格 {stats.tables}</span>
                <span>图片 {stats.images}</span>
                <span>代码 {stats.codeBlocks}</span>
                <span>公式 {stats.formulas}</span>
              </div>
              {stats.todosTotal > 0 && (
                <div className="word-stats-card__todo">
                  <div className="word-stats-card__todo-row">
                    <span>待办进度</span>
                    <strong>{stats.todosCompleted} / {stats.todosTotal} ({todoPercent}%)</strong>
                  </div>
                  <div className="word-stats-card__progress">
                    <div className="word-stats-card__progress-bar" style={{ width: `${todoPercent}%` }} />
                  </div>
                </div>
              )}
            </div>
          )}
        >
          <button
            type="button"
            className="statusbar__stat-trigger"
            aria-label="字数统计"
            onMouseDown={event => { if (selectedStats) event.preventDefault(); }}
            aria-expanded={statsOpen}
          >
            <span>{loading ? "正在加载…" : `${count(countKey)} ${unit}`}</span>
          </button>
        </Popover>
        <span className="statusbar__meta">{blockCount} 个块</span>
        <span className="statusbar__meta statusbar__revision" title={`版本 ${revision}`}>
          <span className="statusbar__full-label">revision </span><span className="statusbar__short-label">版本</span>{revision}
        </span>
      </div>

      <div className="statusbar__right">
        <button
          type="button"
          className={`statusbar__pill${markdownEnabled ? " is-active" : ""}`}
          onClick={onToggleMarkdown}
          title="开启或关闭 Markdown 快捷输入（如 # 标题、- 列表、[] 待办）"
          aria-pressed={markdownEnabled}
        >
          MD 快捷 {markdownEnabled ? "开" : "关"}
        </button>

        <button
          type="button"
          className="statusbar__pill statusbar__pill--accent"
          onClick={onStartPresentation}
          title="将文档按章节全屏幻灯片演示"
        >
          开始演示
        </button>

        <button
          type="button"
          className={`statusbar__pill${focusMode ? " is-active" : ""}`}
          onClick={onToggleFocusMode}
          aria-pressed={focusMode}
          title="切换专注全屏写作模式"
        >
          {focusMode ? "退出专注" : "专注"}
        </button>

        <div className="statusbar__zoom" role="group" aria-label="页面缩放">
          <button
            type="button"
            className="statusbar__zoom-btn"
            aria-label="缩小页面"
            disabled={zoom <= MIN_ZOOM}
            onClick={() => onZoomChange(Math.max(MIN_ZOOM, zoom - 10))}
          >
            −
          </button>
          <button
            type="button"
            className="statusbar__zoom-value"
            aria-label="重置缩放为 100%"
            title="点击重置为 100%"
            onClick={() => onZoomChange(100)}
          >
            {zoom}%
          </button>
          <button
            type="button"
            className="statusbar__zoom-btn"
            aria-label="放大页面"
            disabled={zoom >= MAX_ZOOM}
            onClick={() => onZoomChange(Math.min(MAX_ZOOM, zoom + 10))}
          >
            +
          </button>
        </div>
      </div>
    </footer>
  );
}
