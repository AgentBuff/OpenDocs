import { namedStyleCss, STYLE_GALLERY_ITEMS } from "../toolbar/documentStyles.js";
import { useCallback, useEffect, useRef, useState } from "react";
import type { DocumentBlockKind } from "@open-office/schema/artifact";
import { Icon, Select, THEME_OPTIONS, type ThemeName } from "@open-office/ui";

import { canRecognizeImageLocally, recognizeImageText } from "../ocr/localImageOcr.js";
import type { ProofreadIssue } from "../toolbar/documentBulkOps.js";
import {
  formatLanguageLabel,
  inferDefaultTargetLang,
  isSupportedTargetLang,
  TRANSLATE_SOURCE_LANGUAGES,
  TRANSLATE_TARGET_LANGUAGES,
  clearTranslationCache, translateText,
  type TranslateSourceLang,
  type TranslateTargetLang,
} from "../runtime/translateService.js";
import type { ToolbarMode } from "./ToolbarModeMenu.js";

export type DocumentWatermarkConfig = import("@open-office/schema/artifact").DocumentWatermark & { enabled: boolean };

export const DEFAULT_WATERMARK: DocumentWatermarkConfig = {
  enabled: false,
  text: "内部资料 · 请勿外传",
  density: "sparse",
  opacity: 0.14,
  color: "#64748B",
};

export interface PageShadingPreset {
  id: string;
  label: string;
  color: string;
  darkText?: boolean;
}

export const PAGE_SHADING_PRESETS: readonly PageShadingPreset[] = [
  { id: "white", label: "纯净白", color: "#FFFFFF" },
  { id: "green", label: "护眼绿", color: "#EDF7EE" },
  { id: "parchment", label: "羊皮纸", color: "#FAF4E4" },
  { id: "sky", label: "晴空蓝", color: "#EEF5FC" },
  { id: "blush", label: "晨曦粉", color: "#FDF2F5" },
  { id: "warm", label: "柔米黄", color: "#FEFBE8" },
  { id: "mist", label: "极简灰", color: "#F3F5F8" },
  { id: "slate", label: "暗夜纸", color: "#1E2430", darkText: true },
];

export function DocumentStylesPane({
  disabled,
  activeKindKey,
  onSelectKind,
  onUnifyBody,
  onClearAllFormat,
  onClose,
}: {
  disabled: boolean;
  activeKindKey: string;
  onSelectKind: (kind: DocumentBlockKind, namedStyle?: string) => void;
  onUnifyBody: () => void;
  onClearAllFormat: () => void;
  onClose: () => void;
}) {
  return (
    <aside className="doc-side-drawer" aria-label="样式窗格">
      <header className="doc-side-drawer__head">
        <strong>样式窗格</strong>
        <button type="button" className="btn btn--ghost btn--sm" onClick={onClose}>关闭</button>
      </header>
      <div className="doc-side-drawer__body">
        <p className="doc-side-drawer__hint">字符样式用于选中文字。没有选区时，它会应用到接下来输入的文字。</p>
        <div className="doc-styles-pane__grid">
          {STYLE_GALLERY_ITEMS.map((item) => {
            const active = activeKindKey === item.key;
            const sampleStyle = namedStyleCss(item.namedStyle);
            return (
              <button
                key={item.key}
                type="button"
                className={`doc-styles-pane__card${active ? " is-active" : ""}`}
                disabled={disabled}
                aria-label={item.label}
                aria-description={item.character ? "字符样式，作用于选区或后续输入" : undefined}
                aria-pressed={active}
                onMouseDown={event => event.preventDefault()}
                onClick={() => onSelectKind(item.kind, item.namedStyle)}
              >
                <span
                  className="doc-styles-pane__sample"
                  style={{
                    ...sampleStyle,
                    paddingInlineStart: sampleStyle.paddingInlineStart ? 6 : 0,
                    fontSize: `${item.fontSize}px`,
                    fontWeight: item.fontWeight,
                    fontStyle: item.italic ? "italic" : "normal",
                    color: item.accent,
                  }}
                >
                  {item.sample}
                </span>
                <span className="doc-styles-pane__meta">{item.label}{item.character ? " · 字符" : ""}</span>
              </button>
            );
          })}
        </div>
        <div className="doc-side-drawer__actions">
          <button type="button" className="btn btn--ghost btn--sm" disabled={disabled} onClick={onUnifyBody}>一键统一正文排版</button>
          <button type="button" className="btn btn--ghost btn--sm" disabled={disabled} onClick={onClearAllFormat}>清除全文格式</button>
        </div>
      </div>
    </aside>
  );
}

export function DocumentPageShadingPicker({
  value,
  onSelect,
}: {
  value: string;
  onSelect: (color: string) => void;
}) {
  return (
    <div className="doc-shading-picker" role="menu" aria-label="页面底纹">
      <div className="doc-shading-picker__title">页面底纹与护眼纸色</div>
      <div className="doc-shading-picker__grid">
        {PAGE_SHADING_PRESETS.map((preset) => {
          const active = value.toLowerCase() === preset.color.toLowerCase();
          return (
            <button
              key={preset.id}
              type="button"
              role="menuitem"
              className={`doc-shading-picker__swatch${active ? " is-active" : ""}`}
              onClick={() => onSelect(preset.color)}
            >
              <span className="doc-shading-picker__chip" style={{ background: preset.color }} />
              <span>{preset.label}</span>
            </button>
          );
        })}
      </div>
      <label className="doc-shading-picker__custom">
        <span>自定义纸张底色</span>
        <input
          type="color"
          value={value.startsWith("#") ? value : "#FFFFFF"}
          aria-label="自定义纸张底色"
          onChange={(e) => onSelect(e.target.value)}
        />
      </label>
    </div>
  );
}

export function DocumentWatermarkDialog({
  value,
  onApply,
  onClose,
}: {
  value: DocumentWatermarkConfig;
  onApply: (next: DocumentWatermarkConfig) => void;
  onClose: () => void;
}) {
  // The editor mounts a fresh draft on each open. Remote edits must never
  // reset an in-progress draft or be overwritten by a stale Apply.
  const [initial] = useState(value);
  const [draft, setDraft] = useState<DocumentWatermarkConfig>(value);
  const changed = initial.enabled !== value.enabled || initial.text !== value.text ||
    initial.density !== value.density || initial.color !== value.color || initial.opacity !== value.opacity;

  return (
    <div className="oo-modal-backdrop" role="presentation" onClick={onClose}>
      <div className="doc-modal-card" role="dialog" aria-modal="true" aria-label="文档水印" onClick={(e) => e.stopPropagation()}>
        <header className="doc-modal-card__head">
          <strong>文档水印</strong>
          <button type="button" className="btn btn--ghost btn--sm" onClick={onClose}>关闭</button>
        </header>
        <div className="doc-modal-card__body">
          {changed && <div role="alert">文档水印已更新，请关闭后重新打开查看最新设置。</div>}
          <label className="doc-modal-field doc-modal-field--row">
            <input
              type="checkbox"
              checked={draft.enabled}
              onChange={(e) => setDraft((prev) => ({ ...prev, enabled: e.target.checked }))}
            />
            <span>启用文档背景水印</span>
          </label>
          <label className="doc-modal-field">
            <span>水印文字（最多 20 字）</span>
            <input
              type="text"
              value={draft.text}
              placeholder="例如：机密文件 · 请勿外传"
              onChange={(e) => setDraft((prev) => ({ ...prev, text: Array.from(e.target.value.replace(/[\p{Cc}\p{Cs}\ufffe\uffff]/gu, "")).slice(0, 20).join(""), enabled: true }))}
            />
          </label>
          <div className="doc-modal-field">
            <span>排布密度</span>
            <div className="doc-modal-seg">
              <button
                type="button"
                className={`doc-modal-seg__btn${draft.density === "sparse" ? " is-active" : ""}`}
                onClick={() => setDraft((prev) => ({ ...prev, density: "sparse" }))}
              >
                宽松型
              </button>
              <button
                type="button"
                className={`doc-modal-seg__btn${draft.density === "dense" ? " is-active" : ""}`}
                onClick={() => setDraft((prev) => ({ ...prev, density: "dense" }))}
              >
                密集型
              </button>
            </div>
          </div>
          <label className="doc-modal-field">
            <span>不透明度：{Math.round(draft.opacity * 100)}%</span>
            <input
              type="range"
              aria-label="水印不透明度"
              min="0.06"
              max="0.35"
              step="0.01"
              value={draft.opacity}
              onChange={(e) => setDraft((prev) => ({ ...prev, opacity: Number(e.target.value) }))}
            />
          </label>
          <div className="doc-modal-field">
            <span>水印颜色</span>
            <div className="doc-modal-colors">
              {["#64748B", "#71717A", "#18181B", "#C43D4B", "#168053", "#B45309"].map((c) => (
                <button
                  key={c}
                  type="button"
                  aria-label={`水印颜色 ${c}`}
                  className={`doc-modal-color-dot${draft.color === c ? " is-active" : ""}`}
                  style={{ background: c }}
                  onClick={() => setDraft((prev) => ({ ...prev, color: c }))}
                />
              ))}
            </div>
          </div>
        </div>
        <footer className="doc-modal-card__foot">
          <button
            type="button"
            className="btn btn--ghost btn--sm"
            disabled={changed}
            onClick={() => {
              if (initial.enabled) onApply({ ...draft, enabled: false });
              onClose();
            }}
          >
            清除水印
          </button>
          <button
            type="button"
            className="btn btn--primary btn--sm"
            disabled={changed || (draft.enabled && !draft.text.trim())}
            onClick={() => {
              if (initial.enabled || draft.enabled) onApply(draft);
              onClose();
            }}
          >
            应用水印
          </button>
        </footer>
      </div>
    </div>
  );
}

export function DocumentProofreadDrawer({
  issues,
  onLocate,
  onFixOne,
  onFixAll,
  onClose,
}: {
  issues: readonly ProofreadIssue[];
  onLocate: (blockId: string) => void;
  onFixOne: (issue: ProofreadIssue) => void;
  onFixAll: () => void;
  onClose: () => void;
}) {
  const kindLabel: Record<ProofreadIssue["kind"], string> = {
    typo: "用词纠错",
    punctuation: "标点规范",
    duplicate: "叠字笔误",
    bracket: "括号闭合",
    whitespace: "空白清理",
  };

  return (
    <aside className="doc-side-drawer" aria-label="智能纠错">
      <header className="doc-side-drawer__head">
        <div className="doc-side-drawer__title-group">
          <strong>智能纠错</strong>
          <span className="doc-side-drawer__badge">{issues.length}</span>
        </div>
        <button type="button" className="btn btn--ghost btn--sm" onClick={onClose}>关闭</button>
      </header>
      <div className="doc-side-drawer__body">
        {issues.length === 0 ? (
          <div className="doc-proofread__empty">
            <Icon name="check" />
            <strong>未发现错别字或标点问题</strong>
            <p>已实时扫描文档错别字、重复标点、叠字笔误与括号配对。</p>
          </div>
        ) : (
          <>
            <div className="doc-proofread__toolbar">
              <span>发现 {issues.length} 处建议优化项</span>
              <button type="button" className="btn btn--primary btn--sm" onClick={onFixAll}>
                全部修复
              </button>
            </div>
            <ul className="doc-proofread__list">
              {issues.map((issue) => (
                <li key={issue.id} className="doc-proofread__item">
                  <div className="doc-proofread__meta">
                    <span className="doc-proofread__tag">{kindLabel[issue.kind]}</span>
                    <span className="doc-proofread__label">{issue.label}</span>
                  </div>
                  <div className="doc-proofread__diff">
                    <del>{issue.wrong || "(空)"}</del>
                    <span>→</span>
                    <ins>{issue.suggestion || "(删除)"}</ins>
                  </div>
                  <p className="doc-proofread__excerpt">…{issue.excerpt}…</p>
                  <div className="doc-proofread__item-actions">
                    <button type="button" className="btn btn--ghost btn--sm" onClick={() => onLocate(issue.blockId)}>定位</button>
                    <button type="button" className="btn btn--primary btn--sm" onClick={() => onFixOne(issue)}>一键修复</button>
                  </div>
                </li>
              ))}
            </ul>
          </>
        )}
      </div>
    </aside>
  );
}

export function DocumentOcrDialog({
  open,
  onInsertLines,
  onClose,
}: {
  open: boolean;
  onInsertLines: (lines: string[]) => void;
  onClose: () => void;
}) {
  const [status, setStatus] = useState("选择包含文字的图片，所有识别均在浏览器本地离线完成。");
  const [recognizing, setRecognizing] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [resultText, setResultText] = useState("");
  const abortRef = useRef<AbortController | null>(null);
  const inputRef = useRef<HTMLInputElement>(null);

  if (!open) return null;

  const handleFile = async (file: File) => {
    abortRef.current?.abort();
    const controller = new AbortController();
    abortRef.current = controller;
    setError(null);
    setRecognizing(true);
    setStatus(`正在识别「${file.name}」…`);
    try {
      const text = await recognizeImageText(file, controller.signal, (msg) => setStatus(msg));
      setResultText(text);
      setStatus("识别完成，可在下方核对编辑后一键插入文档。");
    } catch (err) {
      if (err instanceof DOMException && err.name === "AbortError") {
        setStatus("已取消识别。");
      } else {
        setError(err instanceof Error ? err.message : "图片文字识别失败，请重试。");
      }
    } finally {
      setRecognizing(false);
    }
  };

  return (
    <div className="oo-modal-backdrop" role="presentation" onClick={onClose}>
      <div className="doc-modal-card doc-modal-card--wide" role="dialog" aria-modal="true" aria-label="图片转文档" onClick={(e) => e.stopPropagation()}>
        <header className="doc-modal-card__head">
          <strong>图片转文档（本地 OCR）</strong>
          <button type="button" className="btn btn--ghost btn--sm" onClick={() => { abortRef.current?.abort(); onClose(); }}>关闭</button>
        </header>
        <div className="doc-modal-card__body">
          <div className="doc-ocr__upload">
            <button
              type="button"
              className="btn btn--primary btn--sm"
              disabled={recognizing || !canRecognizeImageLocally()}
              onClick={() => inputRef.current?.click()}
            >
              <Icon name="image" /> {recognizing ? "识别中…" : "选择图片文件"}
            </button>
            {recognizing && (
              <button type="button" className="btn btn--ghost btn--sm" onClick={() => abortRef.current?.abort()}>
                取消识别
              </button>
            )}
            <span className="doc-ocr__status">{status}</span>
            <input
              ref={inputRef}
              type="file"
              accept="image/*"
              className="sr-only"
              onChange={(e) => {
                const file = e.currentTarget.files?.[0];
                e.currentTarget.value = "";
                if (file) void handleFile(file);
              }}
            />
          </div>
          {error && <p className="alert" role="alert">{error}</p>}
          <label className="doc-modal-field">
            <span>识别结果预览（支持直接修改后插入）</span>
            <textarea
              rows={7}
              value={resultText}
              placeholder="识别出的中英文段落会显示在此处，也可手动粘贴补充文本后点击插入文档…"
              onChange={(e) => setResultText(e.target.value)}
            />
          </label>
        </div>
        <footer className="doc-modal-card__foot">
          <button type="button" className="btn btn--ghost btn--sm" onClick={onClose}>取消</button>
          <button
            type="button"
            className="btn btn--primary btn--sm"
            disabled={!resultText.trim()}
            onClick={() => {
              const lines = resultText.split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
              if (lines.length > 0) onInsertLines(lines);
              onClose();
            }}
          >
            插入到文档
          </button>
        </footer>
      </div>
    </div>
  );
}

export function DocumentPreferencesDialog({
  shadingDisabled,
  toolbarMode,
  layoutMode,
  markdownEnabled,
  paginated,
  rulerVisible,
  theme,
  isDarkTheme = false,
  pageShading,
  onToolbarModeChange,
  onLayoutModeChange,
  onToggleMarkdown,
  onToggleRuler,
  onThemeChange,
  onToggleTheme,
  onPageShadingChange,
  onClose,
}: {
  shadingDisabled: boolean;
  toolbarMode: ToolbarMode;
  layoutMode: "page" | "wide";
  markdownEnabled: boolean;
  paginated: boolean;
  rulerVisible: boolean;
  theme?: ThemeName;
  isDarkTheme?: boolean;
  pageShading: string;
  onToolbarModeChange: (mode: ToolbarMode) => void;
  onLayoutModeChange: (mode: "page" | "wide" | "paged") => void;
  onToggleMarkdown: () => void;
  onToggleRuler: () => void;
  onThemeChange?: (theme: ThemeName) => void;
  onToggleTheme?: () => void;
  onPageShadingChange: (color: string) => boolean;
  onClose: () => void;
}) {
  const currentTheme: ThemeName = theme ?? (isDarkTheme ? "office-dark" : "office-light");

  const [original] = useState({ toolbarMode, layoutMode, paginated, markdownEnabled, rulerVisible, currentTheme });
  // This is a document edit, not a viewing preference. Submit only an explicit selection on confirmation.
  const [draft, setDraft] = useState<{ base: string; color: string } | null>(null);
  const storedColor = pageShading.toLowerCase();
  const pendingShading = draft?.color;
  const conflict = !!draft && draft.base !== storedColor && draft.color.toLowerCase() !== storedColor;
  const selectedColor = pendingShading?.toLowerCase() ?? storedColor;
  const [failed, setFailed] = useState(false);
  const cancel = () => {
    if (toolbarMode !== original.toolbarMode) onToolbarModeChange(original.toolbarMode);
    if (layoutMode !== original.layoutMode || paginated !== original.paginated)
      onLayoutModeChange(original.paginated ? "paged" : original.layoutMode);
    if (markdownEnabled !== original.markdownEnabled) onToggleMarkdown();
    if (rulerVisible !== original.rulerVisible) onToggleRuler();
    if (currentTheme !== original.currentTheme) {
      if (onThemeChange) onThemeChange(original.currentTheme);
      else onToggleTheme?.();
    }
    onClose();
  };
  const confirm = () => {
    if (conflict) return;
    if (pendingShading && selectedColor !== storedColor &&
      (shadingDisabled || !onPageShadingChange(pendingShading))) {
      setFailed(true);
      return;
    }
    onClose();
  };

  return (
    <div className="oo-modal-backdrop" role="presentation" onClick={cancel}>
      <div className="doc-modal-card doc-preferences" role="dialog" aria-modal="true" aria-label="偏好设置" onClick={(e) => e.stopPropagation()}
        onKeyDown={(event) => {
          if (event.key === "Escape" && !event.defaultPrevented) {
            event.preventDefault();
            cancel();
          }
        }}>
        <header className="doc-modal-card__head">
          <strong>文档偏好设置</strong>
          <button autoFocus type="button" className="btn btn--ghost btn--sm" onClick={cancel}>关闭</button>
        </header>
        <div className="doc-modal-card__body">
          <div className="doc-modal-field">
            <strong>界面偏好</strong>
            <span>顶部工具栏 · 即时预览，确定后用于下次打开的文档</span>
            <div className="doc-modal-seg">
              <button type="button" className={`doc-modal-seg__btn${toolbarMode === "pro" ? " is-active" : ""}`} onClick={() => onToolbarModeChange("pro")}>专业工具栏（双栏）</button>
              <button type="button" className={`doc-modal-seg__btn${toolbarMode === "simple" ? " is-active" : ""}`} onClick={() => onToolbarModeChange("simple")}>简约工具栏（单栏）</button>
              <button type="button" className={`doc-modal-seg__btn${toolbarMode === "hidden" ? " is-active" : ""}`} onClick={() => onToolbarModeChange("hidden")}>隐藏</button>
            </div>
          </div>
          <div className="doc-modal-field">
            <span>默认页面版式</span>
            <div className="doc-modal-seg">
              <button type="button" className={`doc-modal-seg__btn${!paginated && layoutMode === "page" ? " is-active" : ""}`} onClick={() => onLayoutModeChange("page")}>连页视图</button>
              <button type="button" className={`doc-modal-seg__btn${paginated ? " is-active" : ""}`} onClick={() => onLayoutModeChange("paged")}>分页视图</button>
              <button type="button" className={`doc-modal-seg__btn${layoutMode === "wide" ? " is-active" : ""}`} onClick={() => onLayoutModeChange("wide")}>Web版式</button>
            </div>
          </div>
          <label className="doc-modal-field doc-modal-field--row">
            <input type="checkbox" aria-label="启用 Markdown 快捷输入" checked={markdownEnabled} onChange={onToggleMarkdown} />
            <span>启用 Markdown 快捷输入（输入 # 、&gt; 、[] 自动转换）</span>
          </label>
          <label className="doc-modal-field doc-modal-field--row">
            <input type="checkbox" aria-label="显示页面水平和垂直标尺" disabled={!paginated} checked={paginated && rulerVisible} onChange={onToggleRuler} />
            <span>显示页面水平和垂直标尺（分页视图）</span>
          </label>
          <div className="doc-modal-field">
            <span>主题外观</span>
            <div className="doc-modal-seg" role="radiogroup" aria-label="主题外观">
              {THEME_OPTIONS.map((option) => {
                const active = currentTheme === option.id;
                return (
                  <button
                    key={option.id}
                    type="button"
                    role="radio"
                    aria-checked={active}
                    className={`doc-modal-seg__btn doc-modal-seg__btn--theme${active ? " is-active" : ""}`}
                    onClick={() => (onThemeChange ? onThemeChange(option.id) : onToggleTheme?.())}
                  >
                    <span
                      className="doc-theme-swatch"
                      style={{ background: option.swatch, borderColor: option.swatchBorder }}
                      aria-hidden="true"
                    />
                    <span>{option.label}</span>
                  </button>
                );
              })}
            </div>
          </div>
          <div className="doc-modal-field">
            <span>纸张底纹 · {shadingDisabled ? "当前无法编辑文档" : "确定后写入文档，对协作者可见"}</span>
            {conflict && <span role="alert">纸张底纹已更新，请重新选色或取消。当前底纹为 {PAGE_SHADING_PRESETS.find(preset => preset.color.toLowerCase() === storedColor)?.label ?? pageShading}。</span>}
            {failed && <span role="alert">未能更改底纹，请确认文档可编辑后重试。</span>}
            <div className="doc-modal-colors">
              {PAGE_SHADING_PRESETS.map((preset) => (
                <button
                  key={preset.id}
                  type="button"
                  title={preset.label}
                  aria-label={"纸张底纹 · " + preset.label}
                  disabled={shadingDisabled}
                  aria-pressed={selectedColor === preset.color.toLowerCase()}
                  className={`doc-modal-color-dot${selectedColor === preset.color.toLowerCase() ? " is-active" : ""}`}
                  style={{ background: preset.color }}
                  onClick={() => { setDraft(preset.color.toLowerCase() === storedColor ? null : { base: storedColor, color: preset.color }); setFailed(false); }}
                />
              ))}
            </div>
          </div>
        </div>
        <footer className="doc-modal-card__foot">
          <button type="button" className="btn btn--ghost btn--sm" onClick={cancel}>取消</button>
          <button type="button" className="btn btn--primary btn--sm" disabled={conflict} onClick={confirm}>确定</button>
        </footer>
      </div>
    </div>
  );
}

export { DocumentHorizontalRuler, type RulerIndentPatch, type RulerIndentState } from "./DocumentRuler.js";

/** Real multi-language translation drawer aligned with Tencent Docs `效率工具 -> 智能翻译`. */
export function DocumentTranslateDrawer({
  initialText,
  onReadCurrentText,
  onInsertBelow,
  onReplaceActive,
  onTranslateCopy,
  onTranslateDocument,
  onClose,
}: {
  initialText: string;
  onReadCurrentText?: () => string;
  onInsertBelow: (translated: string) => void;
  onReplaceActive: (translated: string) => void;
  onTranslateCopy?: (sourceLang: TranslateSourceLang, targetLang: TranslateTargetLang, signal: AbortSignal) => Promise<void>;
  onTranslateDocument?: (sourceLang: TranslateSourceLang, targetLang: TranslateTargetLang, signal: AbortSignal) => Promise<void>;
  onClose: () => void;
}) {
  const [source, setSource] = useState(initialText);
  const [sourceLang, setSourceLang] = useState<TranslateSourceLang>("auto");
  const [targetLang, setTargetLang] = useState<TranslateTargetLang>(() => inferDefaultTargetLang(initialText));
  const [result, setResult] = useState("");
  const [detectedLang, setDetectedLang] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [docTranslating, setDocTranslating] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);
  const abortRef = useRef<AbortController | null>(null);
  const documentRequest = useRef<AbortController | null>(null);

  const executeTranslate = useCallback(async (
    nextText: string,
    nextSourceLang: TranslateSourceLang,
    nextTargetLang: TranslateTargetLang,
  ) => {
    abortRef.current?.abort();
    if (!nextText.trim()) {
      setResult("");
      setDetectedLang(null);
      setError(null);
      setLoading(false);
      return;
    }

    const controller = new AbortController();
    abortRef.current = controller;
    setLoading(true);
    setError(null);

    try {
      const response = await translateText({
        text: nextText,
        sourceLang: nextSourceLang,
        targetLang: nextTargetLang,
        signal: controller.signal,
      });
      if (controller.signal.aborted) return;
      setResult(response.translatedText);
      setDetectedLang(response.detectedSourceLang);
      setError(null);
    } catch (err) {
      if (controller.signal.aborted) return;
      setError(err instanceof Error ? err.message : "翻译失败，请稍后重试");
    } finally {
      if (!controller.signal.aborted) {
        setLoading(false);
      }
    }
  }, []);

  // Merely opening or editing the drawer never transmits selected content.
  useEffect(() => () => {
    abortRef.current?.abort();
    documentRequest.current?.abort();
    clearTranslationCache();
  }, []);

  function invalidateResult() {
    abortRef.current?.abort();
    setLoading(false);
    setResult("");
    setDetectedLang(null);
    setError(null);
  }

  const handleSourceChange = (nextText: string) => {
    setSource(nextText);
    invalidateResult();
  };

  const handleSourceLangChange = (nextSourceLang: TranslateSourceLang) => {
    setSourceLang(nextSourceLang);
    invalidateResult();
  };

  const handleTargetLangChange = (nextTargetLang: TranslateTargetLang) => {
    setTargetLang(nextTargetLang);
    invalidateResult();
  };

  const handleSwap = () => {
    const resolvedSource: TranslateTargetLang = sourceLang === "auto"
      ? (isSupportedTargetLang(detectedLang) ? detectedLang : (targetLang === "zh-CN" ? "en" : "zh-CN"))
      : sourceLang;
    const nextSourceLang: TranslateSourceLang = targetLang;
    const nextTargetLang: TranslateTargetLang = resolvedSource === nextSourceLang
      ? (nextSourceLang === "zh-CN" ? "en" : "zh-CN")
      : resolvedSource;
    const nextText = result.trim() ? result : source;
    setSourceLang(nextSourceLang);
    setTargetLang(nextTargetLang);
    setSource(nextText);
    invalidateResult();
  };

  const handlePullCurrent = () => {
    const pulled = onReadCurrentText?.() ?? "";
    setSource(pulled);
    const nextTarget = sourceLang === "auto" && pulled.trim()
      ? inferDefaultTargetLang(pulled)
      : targetLang;
    if (nextTarget !== targetLang) setTargetLang(nextTarget);
    invalidateResult();
  };

  const handleCopyResult = async () => {
    if (!result.trim()) return;
    try {
      await navigator.clipboard.writeText(result.trim());
      setCopied(true);
      window.setTimeout(() => setCopied(false), 1600);
    } catch {
      /* Clipboard may be unavailable in restricted contexts. */
    }
  };

  const handleFullDocTranslate = async (copy = false) => {
    const translate = copy ? onTranslateCopy : onTranslateDocument;
    if (!translate || docTranslating || loading) return;
    const controller = documentRequest.current = new AbortController();
    setDocTranslating(true);
    setError(null);
    try {
      await translate(sourceLang, targetLang, controller.signal);
    } catch (err) {
      if (!controller.signal.aborted) setError(err instanceof Error ? err.message : "全文翻译失败，请稍后重试");
    } finally {
      setDocTranslating(false);
    }
  };

  const detectedLabel = sourceLang === "auto" && detectedLang ? formatLanguageLabel(detectedLang) : null;

  return (
    <aside className="doc-side-drawer" aria-label="智能翻译">
      <header className="doc-side-drawer__head">
        <div className="doc-side-drawer__title-group">
          <strong>智能翻译</strong>
        </div>
        <button
          type="button"
          className="doc-side-drawer__close"
          aria-label="关闭智能翻译"
          onClick={onClose}
        >
          ×
        </button>
      </header>
      <div className="doc-side-drawer__body">
        <div className="doc-translate__lang-bar" role="group" aria-label="语言方向">
          <Select
            size="sm"
            aria-label="源语言"
            value={sourceLang}
            onChange={(event) => handleSourceLangChange(event.target.value as TranslateSourceLang)}
          >
            {TRANSLATE_SOURCE_LANGUAGES.map((lang) => (
              <option key={lang.code} value={lang.code}>{lang.label}</option>
            ))}
          </Select>
          <button
            type="button"
            className="doc-translate__swap"
            aria-label="互换源语言与目标语言"
            title="互换语言"
            onClick={handleSwap}
          >
            ⇄
          </button>
          <Select
            size="sm"
            aria-label="目标语言"
            value={targetLang}
            onChange={(event) => handleTargetLangChange(event.target.value as TranslateTargetLang)}
          >
            {TRANSLATE_TARGET_LANGUAGES.map((lang) => (
              <option key={lang.code} value={lang.code}>{lang.label}</option>
            ))}
          </Select>
        </div>

        <p className="doc-side-drawer__hint">点击翻译会将所选原文或全文发送至翻译服务，可能由 Google 翻译或 MyMemory 处理。请勿提交敏感信息。</p>
        <div className="doc-translate__field">
          <div className="doc-translate__field-head">
            <span>原文</span>
            <div className="doc-translate__field-meta">
              {source.trim().length > 0 && <small>{source.trim().length} 字</small>}
              {onReadCurrentText && (
                <button
                  type="button"
                  className="doc-translate__link-btn"
                  onClick={handlePullCurrent}
                >
                  读取当前段
                </button>
              )}
            </div>
          </div>
          <textarea
            aria-label="翻译原文"
            rows={4}
            value={source}
            placeholder="输入或选中正文段落进行翻译…"
            onChange={(event) => handleSourceChange(event.target.value)}
          />
        </div>

        <div className="doc-translate__field">
          <div className="doc-translate__field-head">
            <span>译文结果</span>
            <div className="doc-translate__field-meta">
              {loading && <span className="doc-translate__status">翻译中…</span>}
              {!loading && detectedLabel && (
                <span className="doc-translate__pill">识别：{detectedLabel}</span>
              )}
              {!loading && result.trim() && (
                <button
                  type="button"
                  className="doc-translate__link-btn"
                  onClick={() => void handleCopyResult()}
                >
                  {copied ? "已复制 ✓" : "复制"}
                </button>
              )}
            </div>
          </div>
          <textarea
            aria-label="译文结果"
            rows={5}
            value={result}
            placeholder={loading ? "正在翻译…" : "翻译结果将在此显示"}
            onChange={(event) => setResult(event.target.value)}
          />
          {error && (
            <div className="doc-translate__error" role="alert">
              <span>{error}</span>
            </div>
          )}
        </div>

        <div className="doc-side-drawer__actions">
          <button
            type="button"
            className="doc-side-drawer__primary-btn"
            disabled={loading || !result.trim()}
            onClick={() => onInsertBelow(result.trim())}
          >
            在下方插入译文
          </button>
          <div className="doc-translate__sub-actions">
            <button
              type="button"
              className="doc-side-drawer__ghost-btn"
              disabled={loading || !result.trim()}
              onClick={() => onReplaceActive(result.trim())}
            >
              替换当前段落
            </button>
            <button
              type="button"
              className="doc-side-drawer__ghost-btn"
              disabled={docTranslating || loading || !source.trim()}
              onClick={() => void executeTranslate(source, sourceLang, targetLang)}
            >
              {loading ? "翻译中…" : result ? "重新翻译" : "翻译原文"}
            </button>
          </div>
          {onTranslateCopy && <>
            <p className="doc-side-drawer__hint">生成副本会把正文和表格文字发送给翻译服务，可能使用第三方服务。图片与代码保持原样。</p>
            <button type="button" className="doc-side-drawer__ghost-btn doc-translate__full-doc-btn"
              disabled={docTranslating || loading} onClick={() => void handleFullDocTranslate(true)}>生成译文新文档</button>
          </>}
          {onTranslateDocument && (
            <button
              type="button"
              className="doc-side-drawer__ghost-btn doc-translate__full-doc-btn"
              disabled={docTranslating || loading}
              onClick={() => void handleFullDocTranslate()}
            >
              {docTranslating ? "正在翻译文档…" : "全文双语对照翻译"}
            </button>
          )}
        </div>
      </div>
    </aside>
  );
}
