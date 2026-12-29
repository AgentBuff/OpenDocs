import { PromptField } from "./PromptField.js";
import { ShapeDiagramCard } from "../shapes/ShapeDiagramCard.js";
import { TocItemsContext, readTocSettings } from "../../runtime/tocSettings.js";
import { useContext, useEffect, useMemo, useRef, useState } from "react";
import type { BlockExtension, DocumentBlock } from "@open-office/schema/artifact";
import { Icon } from "@open-office/ui";

import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import { focusBlock } from "../focus.js";
import { FORMULA_PRESETS, FORMULA_SYMBOLS, renderLatexToHtml } from "./latexRenderer.js";

interface ExtensionBlockViewProps {
  block: DocumentBlock;
  session: BlockSessionApi;
  selected: boolean;
  onSelectObject?: () => void;
}

export function ExtensionBlockView({
  block,
  session,
  selected,
  onSelectObject,
}: ExtensionBlockViewProps) {
  if (block.data.type !== "extension") return null;
  const ext = block.data.data;

  if (ext.typeId === "oo.formula") {
    return (
      <FormulaBlockCard
        blockId={block.id}
        ext={ext}
        session={session}
        selected={selected}
        onSelectObject={onSelectObject}
      />
    );
  }
  if (ext.typeId === "oo.toc") {
    return (
      <InlineTocCard
        ext={ext}
        blockId={block.id}
        session={session}
        selected={selected}
        onSelectObject={onSelectObject}
      />
    );
  }
  if (ext.typeId === "oo.countdown") {
    return (
      <CountdownBlockCard
        blockId={block.id}
        ext={ext}
        session={session}
        selected={selected}
        onSelectObject={onSelectObject}
      />
    );
  }
  if (ext.typeId === "oo.signature") {
    return (
      <SignatureBlockCard
        blockId={block.id}
        ext={ext}
        session={session}
        selected={selected}
        onSelectObject={onSelectObject}
      />
    );
  }
  if (ext.typeId === "oo.control") {
    return (
      <DocControlBlockCard
        blockId={block.id}
        ext={ext}
        session={session}
        selected={selected}
        onSelectObject={onSelectObject}
      />
    );
  }
  if (ext.typeId === "oo.shape") {
    return (
      <ShapeDiagramCard
        blockId={block.id}
        ext={ext}
        session={session}
        selected={selected}
        onSelectObject={onSelectObject}
      />
    );
  }

  return (
    <div
      className={`block-extension block-extension--unknown${selected ? " is-selected" : ""}`}
      tabIndex={0}
      role="group"
      aria-label={`扩展块 ${ext.typeId}`}
      onFocus={onSelectObject}
      onClick={() => onSelectObject?.()}
    >
      <div className="block-extension__badge">扩展块 · {ext.typeId}</div>
      <pre className="block-extension__raw">{JSON.stringify(ext.raw, null, 2)}</pre>
    </div>
  );
}

function readFormulaLatex(raw: unknown): string {
  if (raw && typeof raw === "object" && "latex" in raw && typeof (raw as { latex: unknown }).latex === "string") {
    return (raw as { latex: string }).latex;
  }
  return "";
}

function FormulaBlockCard({
  blockId,
  ext,
  session,
  selected,
  onSelectObject,
}: {
  blockId: string;
  ext: BlockExtension;
  session: BlockSessionApi;
  selected: boolean;
  onSelectObject?: () => void;
}) {
  const persistedLatex = readFormulaLatex(ext.raw);
  const [editing, setEditing] = useState(() => persistedLatex.trim().length === 0);
  const [draft, setDraft] = useState(persistedLatex);
  const textareaRef = useRef<HTMLTextAreaElement>(null);

  useEffect(() => {
    setDraft(persistedLatex);
  }, [persistedLatex]);

  useEffect(() => {
    if (editing) {
      requestAnimationFrame(() => textareaRef.current?.focus());
    }
  }, [editing]);

  const renderedHtml = useMemo(
    () => renderLatexToHtml(editing ? draft : persistedLatex),
    [draft, editing, persistedLatex],
  );

  const commit = () => {
    const nextLatex = draft.trim();
    if (nextLatex !== persistedLatex) {
      session.setExtensionData(blockId, {
        typeId: "oo.formula",
        raw: { latex: nextLatex },
      });
    }
    setEditing(false);
  };

  const insertSnippet = (snippet: string) => {
    const input = textareaRef.current;
    if (!input) {
      setDraft((prev) => `${prev}${snippet}`);
      return;
    }
    const start = input.selectionStart ?? draft.length;
    const end = input.selectionEnd ?? draft.length;
    const next = `${draft.slice(0, start)}${snippet}${draft.slice(end)}`;
    setDraft(next);
    requestAnimationFrame(() => {
      input.focus();
      const caret = start + snippet.length;
      input.setSelectionRange(caret, caret);
    });
  };

  return (
    <div
      className={`block-extension block-formula${selected ? " is-selected" : ""}${editing ? " is-editing" : ""}`}
      tabIndex={0}
      role="group"
      aria-label="数学公式块"
      onFocus={onSelectObject}
      onClick={(event) => {
        onSelectObject?.();
        if (!editing && !(event.target instanceof Element && event.target.closest("button"))) {
          setEditing(true);
        }
      }}
    >
      <div className="block-formula__preview" aria-live="polite">
        {renderedHtml ? (
          <div className="oo-math" dangerouslySetInnerHTML={{ __html: renderedHtml }} />
        ) : (
          <span className="block-formula__placeholder">点击输入 LaTeX 数学公式，例如 E = mc^2</span>
        )}
        {!editing && (
          <div className="block-formula__hover-actions">
            <button
              type="button"
              className="block-extension__chip-btn"
              onClick={(event) => {
                event.stopPropagation();
                setEditing(true);
              }}
            >
              编辑公式
            </button>
            <button
              type="button"
              className="block-extension__chip-btn block-extension__chip-btn--danger"
              aria-label="删除公式块"
              onClick={(event) => {
                event.stopPropagation();
                session.deleteBlock(blockId);
              }}
            >
              <Icon name="delete" />
            </button>
          </div>
        )}
      </div>

      {editing && (
        <div className="block-formula__editor" onClick={(event) => event.stopPropagation()}>
          <div className="block-formula__symbols" role="toolbar" aria-label="公式符号快捷栏">
            {FORMULA_SYMBOLS.map((sym) => (
              <button
                key={sym.title}
                type="button"
                className="block-formula__sym-btn"
                title={`${sym.title} (${sym.snippet.trim()})`}
                onMouseDown={(event) => event.preventDefault()}
                onClick={() => insertSnippet(sym.snippet)}
              >
                {sym.label}
              </button>
            ))}
          </div>

          <textarea
            ref={textareaRef}
            className="block-formula__input"
            rows={2}
            value={draft}
            placeholder="输入 LaTeX 公式，例如 x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}"
            aria-label="LaTeX 公式输入"
            onChange={(event) => setDraft(event.target.value)}
            onKeyDown={(event) => {
              if (event.key === "Enter" && (event.metaKey || event.ctrlKey)) {
                event.preventDefault();
                commit();
              } else if (event.key === "Escape") {
                event.preventDefault();
                setDraft(persistedLatex);
                setEditing(false);
              }
            }}
          />

          <div className="block-formula__presets" aria-label="常用公式模板">
            <span className="block-formula__presets-label">常用公式：</span>
            {FORMULA_PRESETS.map((preset) => (
              <button
                key={preset.id}
                type="button"
                className="block-formula__preset-btn"
                onClick={() => setDraft(preset.latex)}
              >
                {preset.label}
              </button>
            ))}
          </div>

          <div className="block-formula__actions">
            <span className="block-formula__hint">按 ⌘/Ctrl + Enter 完成</span>
            <div className="block-formula__actions-right">
              <button
                type="button"
                className="btn btn--ghost btn--sm"
                onClick={() => {
                  setDraft(persistedLatex);
                  setEditing(false);
                }}
              >
                取消
              </button>
              <button type="button" className="btn btn--primary btn--sm" onClick={commit}>
                完成
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function InlineTocCard({
  ext,
  blockId,
  session,
  selected,
  onSelectObject,
}: {
  ext: BlockExtension;
  blockId: string;
  session: BlockSessionApi;
  selected: boolean;
  onSelectObject?: () => void;
}) {
  const settings = readTocSettings(ext.raw);
  const read = useContext(TocItemsContext) ?? session.tableOfContents;
  const headings = read();
  const items = headings.filter(item => item.level <= settings.maxLevel);

  const jumpTo = (targetBlockId: string) => {
    const escaped = CSS.escape(targetBlockId);
    session.setActiveBlock(targetBlockId);
    const slot = document.querySelector<HTMLElement>(`[data-virtual-block-id="${escaped}"]`);
    slot?.scrollIntoView({ behavior: "smooth", block: "center" });
    requestAnimationFrame(() => {
      const target = document.querySelector<HTMLElement>(`[data-block-id="${escaped}"]`) ?? slot;
      target?.scrollIntoView({ behavior: "smooth", block: "center" });
      focusBlock(targetBlockId);
    });
  };

  return (
    <nav
      className={`block-extension block-toc${selected ? " is-selected" : ""}`}
      tabIndex={0}
      aria-label="文档内嵌目录" style={{ fontFamily: settings.font }}
      onFocus={onSelectObject}
      onClick={() => onSelectObject?.()}
    >
      <div className="block-toc__header">
        <span className="block-toc__title">{settings.title}</span>
        <span className="block-toc__count">{items.length} 个标题</span>
        <button
          type="button"
          className="block-extension__chip-btn block-extension__chip-btn--danger"
          aria-label="删除目录块"
          disabled={session.state.editingLocked}
          onClick={(event) => {
            event.stopPropagation();
            session.deleteBlock(blockId);
          }}
        >
          <Icon name="delete" />
        </button>
      </div>
      {items.length === 0 ? (
        <p className="block-toc__empty">{headings.length ? "当前级别没有标题，请在引用栏调整目录级别。" : "设置标题样式或段落大纲级别后，目录会自动更新。"}</p>
      ) : (
        <ol className="block-toc__list">
          {items.map((item) => (
            <li
              key={item.blockId}
              className="block-toc__item"
              style={{ paddingLeft: `${settings.indent ? (item.level - 1) * 16 : 0}px` }}
            >
              <button
                type="button"
                className="block-toc__link" style={{ fontFamily: settings.font }}
                onClick={(event) => {
                  event.stopPropagation();
                  jumpTo(item.blockId);
                }}
              >
                <span className="block-toc__level">H{item.level}</span>
                <span className="block-toc__text">{item.text.trim() ? item.text : "未命名标题"}</span>
              </button>
            </li>
          ))}
        </ol>
      )}
    </nav>
  );
}

interface CountdownRaw {
  title: string;
  targetDate: string;
}

function readCountdown(raw: unknown): CountdownRaw {
  const defaultTarget = formatIsoDate(new Date(Date.now() + 7 * 86_400_000));
  if (!raw || typeof raw !== "object") {
    return { title: "距离项目里程碑", targetDate: defaultTarget };
  }
  const rec = raw as Record<string, unknown>;
  return {
    title: typeof rec.title === "string" && rec.title.trim() ? rec.title : "距离项目里程碑",
    targetDate: typeof rec.targetDate === "string" && /^\d{4}-\d{2}-\d{2}/.test(rec.targetDate)
      ? rec.targetDate.slice(0, 10)
      : defaultTarget,
  };
}

function formatIsoDate(date: Date): string {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function computeCountdownParts(targetDate: string, nowMs: number) {
  const [y, m, d] = targetDate.split("-").map(Number);
  const targetMs = new Date(y, (m || 1) - 1, d || 1, 23, 59, 59).getTime();
  const diff = targetMs - nowMs;
  const expired = diff <= 0;
  const abs = Math.abs(diff);
  const days = Math.floor(abs / 86_400_000);
  const hours = Math.floor((abs % 86_400_000) / 3_600_000);
  const minutes = Math.floor((abs % 3_600_000) / 60_000);
  return { expired, days, hours, minutes };
}

function CountdownBlockCard({
  blockId,
  ext,
  session,
  selected,
  onSelectObject,
}: {
  blockId: string;
  ext: BlockExtension;
  session: BlockSessionApi;
  selected: boolean;
  onSelectObject?: () => void;
}) {
  const persisted = readCountdown(ext.raw);
  const [editing, setEditing] = useState(false);
  const [title, setTitle] = useState(persisted.title);
  const [targetDate, setTargetDate] = useState(persisted.targetDate);
  const [nowMs, setNowMs] = useState(() => Date.now());

  useEffect(() => {
    setTitle(persisted.title);
    setTargetDate(persisted.targetDate);
  }, [persisted.title, persisted.targetDate]);

  useEffect(() => {
    const timer = setInterval(() => setNowMs(Date.now()), 60_000);
    return () => clearInterval(timer);
  }, []);

  const parts = computeCountdownParts(editing ? targetDate : persisted.targetDate, nowMs);

  const save = () => {
    session.setExtensionData(blockId, {
      typeId: "oo.countdown",
      raw: {
        title: title.trim() || "倒计时",
        targetDate: targetDate || persisted.targetDate,
      },
    });
    setEditing(false);
  };

  const shiftDays = (days: number) => {
    setTargetDate(formatIsoDate(new Date(Date.now() + days * 86_400_000)));
  };

  return (
    <div
      className={`block-extension block-countdown${selected ? " is-selected" : ""}${parts.expired ? " is-expired" : ""}`}
      tabIndex={0}
      role="group"
      aria-label={`倒计时 ${persisted.title}`}
      onFocus={onSelectObject}
      onClick={() => onSelectObject?.()}
    >
      <div className="block-countdown__main">
        <div className="block-countdown__meta">
          <span className="block-countdown__tag">{parts.expired ? "已到期" : "倒计时"}</span>
          <strong className="block-countdown__title">{persisted.title}</strong>
          <span className="block-countdown__date">目标日期：{persisted.targetDate}</span>
        </div>
        <div className="block-countdown__metrics" aria-label="剩余时间">
          <div className="block-countdown__unit">
            <strong>{parts.days}</strong>
            <span>天</span>
          </div>
          <div className="block-countdown__unit">
            <strong>{String(parts.hours).padStart(2, "0")}</strong>
            <span>时</span>
          </div>
          <div className="block-countdown__unit">
            <strong>{String(parts.minutes).padStart(2, "0")}</strong>
            <span>分</span>
          </div>
        </div>
        <div className="block-countdown__actions">
          <button
            type="button"
            className="block-extension__chip-btn"
            onClick={(event) => {
              event.stopPropagation();
              setEditing((prev) => !prev);
            }}
          >
            {editing ? "收起" : "设置"}
          </button>
          <button
            type="button"
            className="block-extension__chip-btn block-extension__chip-btn--danger"
            aria-label="删除倒计时块"
            onClick={(event) => {
              event.stopPropagation();
              session.deleteBlock(blockId);
            }}
          >
            <Icon name="delete" />
          </button>
        </div>
      </div>

      {editing && (
        <div className="block-countdown__editor" onClick={(event) => event.stopPropagation()}>
          <label className="block-countdown__field">
            <span>事件名称</span>
            <input
              type="text"
              value={title}
              aria-label="倒计时事件名称"
              onChange={(event) => setTitle(event.target.value)}
            />
          </label>
          <label className="block-countdown__field">
            <span>目标日期</span>
            <input
              type="date"
              value={targetDate}
              aria-label="倒计时目标日期"
              onChange={(event) => setTargetDate(event.target.value)}
            />
          </label>
          <div className="block-countdown__quick">
            <button type="button" className="block-formula__preset-btn" onClick={() => shiftDays(3)}>+3 天</button>
            <button type="button" className="block-formula__preset-btn" onClick={() => shiftDays(7)}>+7 天</button>
            <button type="button" className="block-formula__preset-btn" onClick={() => shiftDays(30)}>+30 天</button>
            <button type="button" className="btn btn--primary btn--sm" onClick={save}>保存</button>
          </div>
        </div>
      )}
    </div>
  );
}

interface SignatureData {
  signer: string;
  signedAt: string;
  strokes: string[];
  inkColor: string;
  strokeWidth: number;
  viewBox: [number, number];
}

const SIGNATURE_DEFAULT_VIEWBOX: [number, number] = [480, 140];
const SIGNATURE_LEGACY_VIEWBOX: [number, number] = [320, 88];
const SIGNATURE_INK_COLORS = [
  { color: "#111827", label: "墨黑" },
  { color: "#1D4ED8", label: "签字蓝" },
  { color: "#B91C1C", label: "印章红" },
] as const;
const SIGNATURE_PEN_WIDTHS = [
  { width: 2.0, label: "细" },
  { width: 2.8, label: "中" },
  { width: 4.0, label: "粗" },
] as const;

function readSignatureData(raw: unknown): SignatureData {
  const rec = raw && typeof raw === "object" ? (raw as Record<string, unknown>) : {};
  const today = new Date();
  const fallbackDate = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, "0")}-${String(today.getDate()).padStart(2, "0")}`;
  const strokes = Array.isArray(rec.strokes) ? rec.strokes.filter((s): s is string => typeof s === "string" && s.trim().length > 0) : [];
  let viewBox: [number, number] = strokes.length > 0 ? SIGNATURE_LEGACY_VIEWBOX : SIGNATURE_DEFAULT_VIEWBOX;
  if (
    Array.isArray(rec.viewBox)
    && rec.viewBox.length === 2
    && typeof rec.viewBox[0] === "number"
    && typeof rec.viewBox[1] === "number"
    && rec.viewBox[0] > 10
    && rec.viewBox[1] > 10
  ) {
    viewBox = [rec.viewBox[0], rec.viewBox[1]];
  }
  const inkColor = typeof rec.inkColor === "string" && /^#([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/.test(rec.inkColor)
    ? rec.inkColor
    : "#111827";
  const strokeWidth = typeof rec.strokeWidth === "number" && Number.isFinite(rec.strokeWidth)
    ? Math.max(1.2, Math.min(8, rec.strokeWidth))
    : 2.8;
  return {
    signer: typeof rec.signer === "string" ? rec.signer : "签署人",
    signedAt: typeof rec.signedAt === "string" ? rec.signedAt : fallbackDate,
    strokes,
    inkColor,
    strokeWidth,
    viewBox,
  };
}

/** Convert sampled pointer points into a smooth quadratic Bézier SVG path. */
function pointsToSmoothSvgPath(points: ReadonlyArray<[number, number]>): string {
  if (points.length === 0) return "";
  if (points.length === 1) {
    const [x, y] = points[0];
    return `M ${x} ${y} L ${(x + 0.1).toFixed(1)} ${y}`;
  }
  if (points.length === 2) {
    return `M ${points[0][0]} ${points[0][1]} L ${points[1][0]} ${points[1][1]}`;
  }
  let d = `M ${points[0][0]} ${points[0][1]}`;
  for (let i = 1; i < points.length - 1; i += 1) {
    const [cx, cy] = points[i];
    const [nx, ny] = points[i + 1];
    const mx = Number(((cx + nx) / 2).toFixed(1));
    const my = Number(((cy + ny) / 2).toFixed(1));
    d += ` Q ${cx} ${cy} ${mx} ${my}`;
  }
  const [lx, ly] = points[points.length - 1];
  d += ` L ${lx} ${ly}`;
  return d;
}

function SignatureBlockCard({
  blockId,
  ext,
  session,
  selected,
  onSelectObject,
}: {
  blockId: string;
  ext: BlockExtension;
  session: BlockSessionApi;
  selected: boolean;
  onSelectObject?: () => void;
}) {
  const initial = useMemo(() => readSignatureData(ext.raw), [ext.raw]);
  const [signer, setSigner] = useState(initial.signer);
  const [signedAt, setSignedAt] = useState(initial.signedAt);
  const [strokes, setStrokes] = useState<string[]>(initial.strokes);
  const [inkColor, setInkColor] = useState<string>(initial.inkColor);
  const [strokeWidth, setStrokeWidth] = useState<number>(initial.strokeWidth);
  const [viewBox, setViewBox] = useState<[number, number]>(initial.viewBox);
  const [editing, setEditing] = useState(initial.strokes.length === 0);
  const drawingRef = useRef(false);
  const activePointsRef = useRef<Array<[number, number]>>([]);
  const strokesRef = useRef<string[]>(initial.strokes);
  strokesRef.current = strokes;
  const svgRef = useRef<SVGSVGElement>(null);

  useEffect(() => {
    setSigner(initial.signer);
    setSignedAt(initial.signedAt);
    setStrokes(initial.strokes);
    setInkColor(initial.inkColor);
    setStrokeWidth(initial.strokeWidth);
    setViewBox(initial.viewBox);
  }, [initial.signer, initial.signedAt, initial.strokes, initial.inkColor, initial.strokeWidth, initial.viewBox]);

  const commit = (
    nextSigner = signer,
    nextDate = signedAt,
    nextStrokes = strokesRef.current,
    nextInk = inkColor,
    nextWidth = strokeWidth,
    nextViewBox = viewBox,
  ) => {
    session.setExtensionData(blockId, {
      typeId: "oo.signature",
      raw: {
        signer: nextSigner.trim() || "签署人",
        signedAt: nextDate,
        strokes: nextStrokes,
        inkColor: nextInk,
        strokeWidth: nextWidth,
        viewBox: nextViewBox,
      },
    });
  };

  /** Exact cursor-to-SVG-viewBox mapping via getScreenCTM().inverse() so ink tracks the pointer tip 1:1. */
  const toSvgPoint = (event: React.PointerEvent<SVGSVGElement>): [number, number] => {
    const svg = svgRef.current;
    if (!svg) return [0, 0];
    const [vw, vh] = viewBox;
    const ctm = typeof svg.getScreenCTM === "function" ? svg.getScreenCTM() : null;
    if (ctm && typeof DOMPoint !== "undefined") {
      try {
        const pt = new DOMPoint(event.clientX, event.clientY).matrixTransform(ctm.inverse());
        return [
          Number(Math.max(2, Math.min(vw - 2, pt.x)).toFixed(1)),
          Number(Math.max(2, Math.min(vh - 2, pt.y)).toFixed(1)),
        ];
      } catch {
        // Fallback to rect math below.
      }
    }
    const rect = svg.getBoundingClientRect();
    if (rect.width === 0 || rect.height === 0) return [0, 0];
    return [
      Number(Math.max(2, Math.min(vw - 2, ((event.clientX - rect.left) / rect.width) * vw)).toFixed(1)),
      Number(Math.max(2, Math.min(vh - 2, ((event.clientY - rect.top) / rect.height) * vh)).toFixed(1)),
    ];
  };

  const finishStroke = (event: React.PointerEvent<SVGSVGElement>) => {
    if (!drawingRef.current) return;
    drawingRef.current = false;
    activePointsRef.current = [];
    try {
      if (event.currentTarget.hasPointerCapture(event.pointerId)) {
        event.currentTarget.releasePointerCapture(event.pointerId);
      }
    } catch {
      // Ignore synthetic pointer capture cleanup errors.
    }
    commit(signer, signedAt, strokesRef.current, inkColor, strokeWidth, viewBox);
  };

  const [vw, vh] = viewBox;

  return (
    <div
      className={`block-extension block-signature${selected ? " is-selected" : ""}${editing ? " is-editing" : ""}`}
      tabIndex={0}
      role="group"
      aria-label="电子签名"
      onFocus={onSelectObject}
      onClick={() => onSelectObject?.()}
    >
      <div className="block-signature__head">
        <div className="block-signature__meta">
          <span className="block-signature__badge">电子签名</span>
          <strong className="block-signature__signer">{signer}</strong>
          <span className="block-signature__date">签署日期：{signedAt}</span>
        </div>
        <div className="block-countdown__actions">
          <button
            type="button"
            className="block-extension__chip-btn"
            onClick={(e) => {
              e.stopPropagation();
              if (editing) {
                commit(signer, signedAt, strokesRef.current, inkColor, strokeWidth, viewBox);
                setEditing(false);
              } else {
                setEditing(true);
              }
            }}
          >
            {editing ? "完成签署" : "重签 / 编辑"}
          </button>
          <button
            type="button"
            className="block-extension__chip-btn block-extension__chip-btn--danger"
            aria-label="删除电子签名"
            onClick={(e) => {
              e.stopPropagation();
              session.deleteBlock(blockId);
            }}
          >
            <Icon name="delete" />
          </button>
        </div>
      </div>

      <div
        className={`block-signature__canvas-wrap${editing ? " is-drawable" : ""}`}
        onClick={(e) => {
          e.stopPropagation();
          onSelectObject?.();
          if (!editing) setEditing(true);
        }}
      >
        <svg
          ref={svgRef}
          className={`block-signature__svg${editing ? " is-drawable" : ""}`}
          style={{ aspectRatio: `${vw} / ${vh}` }}
          viewBox={`0 0 ${vw} ${vh}`}
          preserveAspectRatio="xMidYMid meet"
          aria-label="手写签名区"
          onPointerDown={(event) => {
            if (event.button !== 0) return;
            event.stopPropagation();
            if (!editing) {
              setEditing(true);
              return;
            }
            event.preventDefault();
            try {
              event.currentTarget.setPointerCapture(event.pointerId);
            } catch {
              // Ignore synthetic events without active pointer id.
            }
            drawingRef.current = true;
            const pt = toSvgPoint(event);
            activePointsRef.current = [pt];
            const path = pointsToSmoothSvgPath(activePointsRef.current);
            setStrokes((prev) => {
              const next = [...prev, path];
              strokesRef.current = next;
              return next;
            });
          }}
          onPointerMove={(event) => {
            if (!editing || !drawingRef.current) return;
            const pt = toSvgPoint(event);
            const pts = activePointsRef.current;
            const last = pts[pts.length - 1];
            if (last && Math.hypot(pt[0] - last[0], pt[1] - last[1]) < 1.2) return;
            pts.push(pt);
            const smooth = pointsToSmoothSvgPath(pts);
            setStrokes((prev) => {
              if (prev.length === 0) return prev;
              const next = [...prev];
              next[next.length - 1] = smooth;
              strokesRef.current = next;
              return next;
            });
          }}
          onPointerUp={finishStroke}
          onPointerCancel={finishStroke}
        >
          <line
            x1={20}
            y1={Math.round(vh * 0.8)}
            x2={vw - 20}
            y2={Math.round(vh * 0.8)}
            stroke="#E2E8F0"
            strokeWidth="1"
            strokeDasharray="4 4"
          />
          {strokes.length === 0 ? (
            <text x={vw / 2} y={Math.round(vh * 0.54)} textAnchor="middle" fill="#94A3B8" fontSize="14">
              {editing ? "按住鼠标或触控板在此手写签名（松手自动保存）" : `点击此处进行手写签名（${signer}）`}
            </text>
          ) : (
            strokes.map((d, idx) => (
              <path
                key={idx}
                d={d}
                fill="none"
                stroke={inkColor}
                strokeWidth={strokeWidth}
                strokeLinecap="round"
                strokeLinejoin="round"
              />
            ))
          )}
        </svg>
      </div>

      {editing && (
        <div className="block-signature__editor" onClick={(e) => e.stopPropagation()}>
          <div className="block-signature__row">
            <input
              type="text"
              value={signer}
              aria-label="签署人姓名"
              placeholder="签署人姓名"
              onChange={(e) => setSigner(e.target.value)}
              onBlur={() => commit(signer, signedAt, strokesRef.current, inkColor, strokeWidth, viewBox)}
            />
            <input
              type="date"
              value={signedAt}
              aria-label="签署日期"
              onChange={(e) => {
                setSignedAt(e.target.value);
                commit(signer, e.target.value, strokesRef.current, inkColor, strokeWidth, viewBox);
              }}
            />
            <div className="block-signature__tool-group" role="group" aria-label="墨水颜色">
              {SIGNATURE_INK_COLORS.map((item) => (
                <button
                  key={item.color}
                  type="button"
                  title={item.label}
                  aria-label={`墨水颜色：${item.label}`}
                  aria-pressed={inkColor === item.color}
                  className={`block-signature__ink-dot${inkColor === item.color ? " is-active" : ""}`}
                  style={{ background: item.color }}
                  onClick={() => {
                    setInkColor(item.color);
                    commit(signer, signedAt, strokesRef.current, item.color, strokeWidth, viewBox);
                  }}
                />
              ))}
            </div>
            <div className="block-signature__tool-group" role="group" aria-label="笔触粗细">
              {SIGNATURE_PEN_WIDTHS.map((item) => (
                <button
                  key={item.label}
                  type="button"
                  aria-pressed={Math.abs(strokeWidth - item.width) < 0.2}
                  className={`block-formula__preset-btn${Math.abs(strokeWidth - item.width) < 0.2 ? " is-active" : ""}`}
                  onClick={() => {
                    setStrokeWidth(item.width);
                    commit(signer, signedAt, strokesRef.current, inkColor, item.width, viewBox);
                  }}
                >
                  {item.label}
                </button>
              ))}
            </div>
          </div>

          <div className="block-signature__row block-signature__row--actions">
            <button
              type="button"
              className="block-formula__preset-btn"
              disabled={strokes.length === 0}
              onClick={() => {
                const next = strokesRef.current.slice(0, -1);
                setStrokes(next);
                strokesRef.current = next;
                commit(signer, signedAt, next, inkColor, strokeWidth, viewBox);
              }}
            >
              撤销一笔
            </button>
            <button
              type="button"
              className="block-formula__preset-btn"
              disabled={strokes.length === 0}
              onClick={() => {
                setStrokes([]);
                strokesRef.current = [];
                setViewBox(SIGNATURE_DEFAULT_VIEWBOX);
                commit(signer, signedAt, [], inkColor, strokeWidth, SIGNATURE_DEFAULT_VIEWBOX);
              }}
            >
              清空笔迹
            </button>
            <button
              type="button"
              className="block-formula__preset-btn"
              onClick={() => {
                const sample = [
                  "M 76 96 C 108 36 144 38 150 86 C 156 112 192 52 228 68 C 258 82 288 54 348 74",
                  "M 358 66 Q 386 64 414 66",
                ];
                setStrokes(sample);
                strokesRef.current = sample;
                setViewBox(SIGNATURE_DEFAULT_VIEWBOX);
                commit(signer, signedAt, sample, inkColor, strokeWidth, SIGNATURE_DEFAULT_VIEWBOX);
              }}
            >
              示例笔迹
            </button>
            <button
              type="button"
              className="btn btn--primary btn--sm"
              onClick={() => {
                commit(signer, signedAt, strokesRef.current, inkColor, strokeWidth, viewBox);
                setEditing(false);
              }}
            >
              确认签署
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

interface DocControlData {
  controlKind: "status" | "date" | "prompt";
  label: string;
  value: string;
  options: string[];
}

function readControlData(raw: unknown): DocControlData {
  const rec = raw && typeof raw === "object" ? (raw as Record<string, unknown>) : {};
  const kind = rec.controlKind === "date" || rec.controlKind === "prompt" ? rec.controlKind : "status";
  const options = Array.isArray(rec.options)
    ? rec.options.filter((v): v is string => typeof v === "string")
    : ["进行中", "已完成", "待评审", "已阻塞"];
  return {
    controlKind: kind,
    label: typeof rec.label === "string" ? rec.label : kind === "date" ? "截止日期" : kind === "prompt" ? "填写提示" : "当前状态",
    value: typeof rec.value === "string" ? rec.value : kind === "date" ? new Date().toISOString().slice(0, 10) : options[0] ?? "",
    options,
  };
}

function DocControlBlockCard({
  blockId,
  ext,
  session,
  selected,
  onSelectObject,
}: {
  blockId: string;
  ext: BlockExtension;
  session: BlockSessionApi;
  selected: boolean;
  onSelectObject?: () => void;
}) {
  const data = useMemo(() => readControlData(ext.raw), [ext.raw]);

  const updateValue = (nextValue: string) => {
    session.setExtensionData(blockId, {
      typeId: "oo.control",
      raw: { ...data, value: nextValue },
    });
  };

  return (
    <div
      className={`block-extension block-doc-control${selected ? " is-selected" : ""}`}
      tabIndex={0}
      role="group"
      aria-label={`文档控件 ${data.label}`}
      onFocus={onSelectObject}
      onClick={() => onSelectObject?.()}
    >
      <span className="block-doc-control__label">{data.label}</span>
      {data.controlKind === "status" && (
        <div className="block-doc-control__pills" onClick={(e) => e.stopPropagation()}>
          {data.options.map((opt) => (
            <button
              key={opt}
              type="button"
              disabled={session.state.editingLocked}
              className={`block-doc-control__pill${data.value === opt ? " is-active" : ""}`}
              onClick={() => updateValue(opt)}
            >
              {opt}
            </button>
          ))}
        </div>
      )}
      {data.controlKind === "date" && (
        <input
          type="date"
          disabled={session.state.editingLocked}
          className="block-doc-control__input"
          value={data.value}
          aria-label={data.label}
          onClick={(e) => e.stopPropagation()}
          onChange={(e) => updateValue(e.target.value)}
        />
      )}
      {data.controlKind === "prompt" && (
        <PromptField raw={ext.raw} label={data.label} value={data.value}
          disabled={session.state.editingLocked && !session.canFillPrompts}
          commit={(value,runs,typing) => session.setPromptValue(blockId,value,runs,typing)} />
      )}
      <button
        type="button"
        disabled={session.state.editingLocked}
        className="block-extension__chip-btn block-extension__chip-btn--danger"
        aria-label="删除文档控件"
        onClick={(e) => {
          e.stopPropagation();
          session.deleteBlock(blockId);
        }}
      >
        <Icon name="delete" />
      </button>
    </div>
  );
}
