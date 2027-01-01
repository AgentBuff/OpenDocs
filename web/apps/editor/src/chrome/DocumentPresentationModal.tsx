import { AssetImage } from "../hooks/AssetImage.js";
import { scriptParts } from "../typography/scriptFonts.js";
import { capsCss, secondWaveCss, underlineCss } from "../blocks/characterStyles.js";
import { characterWidthStyle } from "../blocks/richText.js";
import { useEffect, useMemo, useRef, useState, type CSSProperties } from "react";
import type { DocumentModel, RichText } from "@open-office/schema/artifact";
import { useTheme } from "@open-office/ui";
import { buildPresentationSlides, type SlideItem } from "../runtime/documentStats.js";

interface DocumentPresentationModalProps {
  title: string;
  model: DocumentModel | null;
  assetUrl: (assetId: string) => string;
  onClose: () => void;
}

export function DocumentPresentationModal({
  title,
  model,
  assetUrl,
  onClose,
}: DocumentPresentationModalProps) {
  const { mode } = useTheme();
  const slides = useMemo(() => buildPresentationSlides(title, model), [model, title]);
  const [index, setIndex] = useState(0);
  const [stageOverride, setStageOverride] = useState<"light" | "dark" | null>(null);
  const [overviewOpen, setOverviewOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const darkStage = stageOverride ? stageOverride === "dark" : mode === "dark";

  const safeIndex = Math.min(index, Math.max(0, slides.length - 1));
  const slide = slides[safeIndex] ?? slides[0];

  useEffect(() => {
    rootRef.current?.focus();
  }, []);

  const prev = () => setIndex((i) => Math.max(0, i - 1));
  const next = () => setIndex((i) => Math.min(slides.length - 1, i + 1));

  return (
    <div
      ref={rootRef}
      tabIndex={-1}
      className={`doc-present${stageOverride === "dark" ? " is-dark" : stageOverride === "light" ? " is-light" : ""}`}
      role="dialog"
      aria-modal="true"
      aria-label="文档演示模式"
      onKeyDown={(event) => {
        if (event.key === "Escape") {
          event.preventDefault();
          onClose();
        } else if (event.key === "ArrowRight" || event.key === "PageDown" || event.key === " ") {
          event.preventDefault();
          next();
        } else if (event.key === "ArrowLeft" || event.key === "PageUp") {
          event.preventDefault();
          prev();
        } else if (event.key === "Home") {
          event.preventDefault();
          setIndex(0);
        } else if (event.key === "End") {
          event.preventDefault();
          setIndex(Math.max(0, slides.length - 1));
        }
      }}
    >
      <header className="doc-present__bar">
        <strong className="doc-present__doc-title">{title || "未命名文档"}</strong>
        <span className="doc-present__progress">第 {safeIndex + 1} / {slides.length} 页</span>
        <div className="doc-present__bar-actions">
          <button type="button" className="doc-present__btn" onClick={() => setOverviewOpen((v) => !v)}>
            {overviewOpen ? "隐藏目录" : "章节目录"}
          </button>
          <button type="button" className="doc-present__btn" onClick={() => setStageOverride(darkStage ? "light" : "dark")}>
            {darkStage ? "浅色幕布" : "暗黑幕布"}
          </button>
          <button type="button" className="doc-present__btn doc-present__btn--close" onClick={onClose}>
            退出演示 (Esc)
          </button>
        </div>
      </header>

      <div className="doc-present__body">
        {overviewOpen && (
          <aside className="doc-present__drawer" aria-label="演示页面列表">
            {slides.map((item, idx) => (
              <button
                key={item.id}
                type="button"
                className={`doc-present__thumb${idx === safeIndex ? " is-active" : ""}`}
                onClick={() => setIndex(idx)}
              >
                <span className="doc-present__thumb-num">{idx + 1}</span>
                <span className="doc-present__thumb-title">{item.title}</span>
              </button>
            ))}
          </aside>
        )}

        <main className="doc-present__stage">
          <article className={`doc-present__slide${slide.isCover ? " is-cover" : ""}`}>
            <h1 className="doc-present__slide-title">{slide.title}</h1>
            {slide.subtitle && <p className="doc-present__slide-subtitle">{slide.subtitle}</p>}
            <div className="doc-present__items">
              {slide.items.map((item, idx) => (
                <SlideItemView key={idx} item={item} assetUrl={assetUrl} />
              ))}
            </div>
          </article>
        </main>
      </div>

      <footer className="doc-present__controls">
        <button type="button" className="doc-present__nav" disabled={safeIndex <= 0} onClick={prev}>
          ← 上一页
        </button>
        <div className="doc-present__track" aria-hidden="true">
          <div
            className="doc-present__track-fill"
            style={{ width: `${slides.length > 0 ? ((safeIndex + 1) / slides.length) * 100 : 100}%` }}
          />
        </div>
        <button type="button" className="doc-present__nav" disabled={safeIndex >= slides.length - 1} onClick={next}>
          下一页 →
        </button>
      </footer>
    </div>
  );
}

function SlideRichText({ text, richText }: { text: string; richText?: RichText }) {
  if (!richText || richText.runs.length === 0) return <>{text}</>;
  const chars = Array.from(richText.text);
  const segments: Array<{ key: number; content: React.ReactNode; style?: CSSProperties }> = [];
  let cursor = 0;
  for (const run of richText.runs) {
    if (run.start > cursor) {
      segments.push({ key: cursor, content: chars.slice(cursor, run.start).join("") });
    }
    const style: CSSProperties = {};
    if (run.style.bold) style.fontWeight = 700;
    if (run.style.italic) style.fontStyle = "italic";
    Object.assign(style, capsCss(run.style.fontCaps));
    if (run.style.fontFamily) style.fontFamily = run.style.fontFamily;
    const raw = chars.slice(run.start, run.end).join("");
    const western = run.style.westernFontFamily;
    let content: React.ReactNode = western ? scriptParts(raw).map((part, index) =>
      part.western ? <span key={index} style={{fontFamily:western}}>{part.text}</span> : part.text
    ) : raw;
    const { enclosure, phonetic } = run.style;
    if (enclosure || phonetic) {
      const groups = enclosure?.pair ? raw.match(/[^\s][0-9]|[\s\S]/gu) ?? [] : Array.from(raw);
      content = groups.map((base, index) => {
        if (/\s/u.test(base)) return base;
        const glyphs = Array.from(base);
        const label = phonetic ? glyphs.map((char, i) => <ruby key={i}>{char}<rt>{phonetic}</rt></ruby>) : base;
        return enclosure ? (
          <span key={index} className="ab-enclosure" data-enclosure={enclosure.shape} data-enclosure-size={enclosure.size}>
            <span className="ab-enclosure-text" data-pair={glyphs.length === 2 || undefined}>{label}</span>
          </span>
        ) : label;
      });
    }
    if (run.style.underline) {
      const {underlineStyle, underlineColor} = run.style;
      if (underlineStyle === "doubleWavy") content = <span style={secondWaveCss(underlineColor)}>{content}</span>;
      content = <u style={underlineCss(underlineStyle ?? "solid", underlineColor)}>{content}</u>;
    }
    if (run.style.strikethrough) content = <s style={{textDecorationStyle:run.style.doubleStrike ? "double" : "solid"}}>{content}</s>;
    if (run.style.letterSpacing != null) style.letterSpacing = run.style.letterSpacing + "px";
    if (run.style.charScale && run.style.charScale !== 100) Object.assign(style, characterWidthStyle(run.style.charScale));
    if (run.style.color) style.color = run.style.color;
    if (run.style.highlight || run.style.shading) style.backgroundColor = run.style.highlight ?? run.style.shading ?? undefined;
    segments.push({ key: run.start, content, style });
    cursor = run.end;
  }
  if (cursor < chars.length) {
    segments.push({ key: cursor, content: chars.slice(cursor).join("") });
  }
  return (
    <>
      {segments.map((seg) => (
        <span key={seg.key} style={seg.style}>{seg.content}</span>
      ))}
    </>
  );
}

function SlideItemView({ item, assetUrl }: { item: SlideItem; assetUrl: (id: string) => string }) {
  switch (item.kind) {
    case "heading":
      return <h2 className={`doc-present__h doc-present__h--${item.level}`}>{item.text}</h2>;
    case "paragraph":
      return (
        <p className={`doc-present__p${item.list ? ` doc-present__p--${item.list}` : ""}`}>
          {item.list === "bullet" && <span className="doc-present__bullet">•</span>}
          <span><SlideRichText text={item.text} richText={item.richText} /></span>
        </p>
      );
    case "quote":
      return <blockquote className="doc-present__quote"><SlideRichText text={item.text} richText={item.richText} /></blockquote>;
    case "callout":
      return <div className="doc-present__callout"><SlideRichText text={item.text} richText={item.richText} /></div>;
    case "todo":
      return (
        <div className={`doc-present__todo${item.checked ? " is-done" : ""}`}>
          <span>{item.checked ? "☑" : "☐"}</span>
          <span><SlideRichText text={item.text} richText={item.richText} /></span>
        </div>
      );
    case "code":
      return (
        <pre className="doc-present__code">
          <code>{item.text}</code>
        </pre>
      );
    case "formula":
      return (
        <div className="doc-present__formula">
          <div className="oo-math" dangerouslySetInnerHTML={{ __html: item.html }} />
        </div>
      );
    case "table":
      return (
        <table className="doc-present__table">
          <tbody>
            {item.rows.map((row, rIdx) => (
              <tr key={rIdx}>
                {row.map((cell, cIdx) => (
                  rIdx === 0 ? <th key={cIdx}>{cell}</th> : <td key={cIdx}>{cell}</td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      );
    case "image":
      return <AssetImage className="doc-present__image" src={assetUrl(item.assetId)} alt={item.alt} />;
    case "divider":
      return <hr className="doc-present__divider" />;
  }
}
