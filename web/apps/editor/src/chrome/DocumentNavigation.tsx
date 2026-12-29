import { useEffect, useMemo, useRef, useState } from "react";

import type { DocumentTocItem, DocumentSearchMatch, DocumentSearchOptions } from "@open-office/document-engine";

import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { outlineCommands, outlineSuggestions, type OutlineSuggestion } from "../toolbar/smartOutline.js";
import { applyDomTextSelection } from "../interaction/domSelection.js";
import { clearSearchHighlights, indexSearchMatches, paintSearchHighlights, resolveMatchElement } from "./documentSearchHighlight.js";

interface FindProps {
  session: BlockSessionApi;
  revision: number;
  onClose: () => void;
}

export function DocumentFindBar({ session, revision, onClose }: FindProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const firstEnter = useRef(true);
  const locked = session.state.editingLocked;
  const [query, setQuery] = useState("");
  const [replacement, setReplacement] = useState("");
  const [caseSensitive, setCaseSensitive] = useState(false);
  const [wholeWord, setWholeWord] = useState(false);
  const [cursor, setCursor] = useState(-1);
  const [expanded, setExpanded] = useState(false);
  const [batch, setBatch] = useState<{
    stage: "confirm" | "result";
    revision: number;
    count: number;
  } | null>(null);
  const [notice, setNotice] = useState("");
  const options = useMemo<DocumentSearchOptions>(
    () => ({ caseSensitive, wholeWord }),
    [caseSensitive, wholeWord],
  );
  const matches = useMemo(
    () => query ? session.findText(query, options) : [],
    [options, query, revision, session.findText, session.snapshot],
  );

  useEffect(() => { inputRef.current?.focus(); }, []);
  // A new search invalidates any previous "已替换 N 处" notice. Splitting this from
  // the cursor reset below keeps the notice alive when a replacement shrinks the
  // match list, which would otherwise clear the status the user just triggered.
  useEffect(() => {
    firstEnter.current = true;
    setNotice("");
    setCursor(0);
  }, [query, caseSensitive, wholeWord]);
  // Clamped rather than reset: replacing the active match shrinks the list by
  // one, and Tencent Docs keeps you parked on the following match instead of
  // throwing you back to the top of the document.
  useEffect(() => {
    setCursor((current) => (matches.length === 0
      ? -1
      : Math.min(Math.max(current, 0), matches.length - 1)));
  }, [matches.length]);
  useEffect(() => {
    const match = matches[cursor];
    if (batch || !match || revealDocumentMatch(match, session.setActiveBlock)) return;
    // Activating a virtual block mounts it on the next render.
    const slot = document.querySelector<HTMLElement>(`[data-virtual-block-id="${CSS.escape(match.target.blockId)}"]`);
    if (!slot) return;
    session.setActiveBlock(match.target.blockId);
    slot.scrollIntoView({ block: "center" });
    const frame = requestAnimationFrame(() => revealDocumentMatch(match, session.setActiveBlock));
    return () => cancelAnimationFrame(frame);
  }, [cursor, matches, session.setActiveBlock, batch]);
  // Scrolling can replace entire editable subtrees without a revision change.
  // Rebuild live ranges only when slots mount or unmount, never on every pixel.
  const byBlock = useMemo(() => indexSearchMatches(matches), [matches]);
  useEffect(() => {
    if (!matches.length) {
      clearSearchHighlights();
      return;
    }
    let frame = 0;
    const schedule = () => {
      if (frame) return;
      frame = requestAnimationFrame(() => {
        frame = 0;
        paintSearchHighlights(matches, cursor, byBlock);
      });
    };
    schedule();
    const stage = document.querySelector(".block-editor__stage");
    const observer = new MutationObserver(schedule);
    if (stage) observer.observe(stage, { subtree: true, attributeFilter: ["data-virtual-mounted"] });
    return () => {
      observer.disconnect();
      cancelAnimationFrame(frame);
    };
  }, [cursor, matches, byBlock]);
  useEffect(() => () => clearSearchHighlights(), []);

  const move = (delta: -1 | 1) => {
    if (!matches.length) return;
    firstEnter.current = false;
    // Cycling one match keeps the same index, so the cursor effect won't fire.
    if (matches.length === 1 && cursor === 0) {
      revealDocumentMatch(matches[0], session.setActiveBlock);
      return;
    }
    setCursor((current) => current < 0
      ? (delta > 0 ? 0 : matches.length - 1)
      : (current + delta + matches.length) % matches.length);
  };
  const replaceCurrent = () => {
    const matched = matches[cursor];
    if (locked || !matched || !query) return;
    if (session.replaceTextMatch(matched, query, replacement, options)) {
      firstEnter.current = false;
      setNotice("已替换当前匹配");
    }
  };
  const stale = batch && batch.stage === "confirm" &&
    (locked || batch.revision !== revision || batch.count !== matches.length);
  const replaceAll = () => {
    if (!batch || stale || batch.stage !== "confirm") return;
    if (session.replaceAllText(query, replacement, options, batch.revision)) {
      setBatch({ ...batch, stage: "result" });
      setNotice(`已替换 ${batch.count} 处`);
    } else {
      setBatch(null);
      setNotice("未完成替换，请重新核对匹配项。");
    }
  };

  return (
    <section
      className="document-find"
      aria-label="查找和替换"
      onKeyDown={(event) => {
        if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
        if (event.key === "Escape" && !batch) {
          event.preventDefault();
          onClose();
        }
      }}
    >
      <header>
        <strong>{expanded ? "查找替换" : "查找"}</strong>
        <button type="button" onClick={onClose} aria-label="关闭查找">×</button>
      </header>
      <div className="document-find__query">
        <input
          ref={inputRef}
          type="search"
          value={query}
          placeholder="输入查找内容"
          aria-label="查找内容"
          onChange={(event) => setQuery(event.target.value)}
          onKeyDown={(event) => {
            if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
            if (event.key !== "Enter") return;
            event.preventDefault();
            // The first forward Enter confirms the previewed hit. Reverse
            // navigation and the arrow buttons always move immediately.
            if (!event.shiftKey && firstEnter.current && matches[cursor]) {
              firstEnter.current = false;
              revealDocumentMatch(matches[cursor], session.setActiveBlock);
            } else {
              move(event.shiftKey ? -1 : 1);
            }
          }}
        />
        <output aria-live="polite">{!query ? "" : matches.length ? `${cursor + 1}/${matches.length}` : "无结果"}</output>
        <button type="button" disabled={!matches.length} onClick={() => move(-1)} aria-label="上一个匹配" title="上一个匹配 (Shift+Enter)">↑</button>
        <button type="button" disabled={!matches.length} onClick={() => move(1)} aria-label="下一个匹配" title="下一个匹配 (Enter)">↓</button>
      </div>
      <div className="document-find__options">
        <label><input type="checkbox" checked={caseSensitive} onChange={(event) => setCaseSensitive(event.target.checked)} />区分大小写</label>
        <label><input type="checkbox" checked={wholeWord} onChange={(event) => setWholeWord(event.target.checked)} />全字匹配</label>
        {!expanded && <button type="button" aria-label="展开替换" aria-expanded={false} onClick={() => setExpanded(true)}>替换 ⌄</button>}
      </div>
      {expanded && (
        <>
          <label className="document-find__replace">替换为
            <input
              disabled={locked}
              value={replacement}
              placeholder="输入替换内容"
              aria-label="替换内容"
              onChange={(event) => { setReplacement(event.target.value); setNotice(""); }}
            />
          </label>
          <div className="document-find__actions">
            <button type="button" aria-label="返回查找" aria-expanded onClick={() => { setExpanded(false); inputRef.current?.focus(); }}>查找</button>
            <button type="button" disabled={locked || !matches[cursor]} onClick={replaceCurrent}>替换</button>
            <button type="button" disabled={locked || !matches.length} onClick={() => setBatch({ stage: "confirm", count: matches.length, revision })}>全部替换</button>
          </div>
        </>
      )}
      {notice && <span className="document-find__notice" role="status">{notice}</span>}
      {batch && (
        <ReplacementDialog
          key={batch.stage}
          title={batch.stage === "result" ? "替换结果" : "确认全部替换"}
          message={batch.stage === "result"
            ? `共完成${batch.count}处结果替换。`
            : stale ? "文档或权限已变化，请取消后重新核对匹配项。"
            : `确定将此文档内的${batch.count}处“${query}”全部替换为“${replacement}”吗？`}
          cancel={batch.stage === "confirm"}
          disabled={Boolean(stale)}
          onConfirm={batch.stage === "confirm" ? replaceAll : () => setBatch(null)}
          onClose={() => setBatch(null)}
        />
      )}
    </section>
  );
}

function ReplacementDialog({ title, message, cancel, disabled, onConfirm, onClose }: {
  title: string;
  message: string;
  cancel: boolean;
  disabled: boolean;
  onConfirm: () => void;
  onClose: () => void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  useEffect(() => {
    const dialog = ref.current!;
    dialog.showModal();
    return () => dialog.close();
  }, []);
  return (
    <dialog
      ref={ref}
      className="document-find__dialog"
      aria-label={title}
      aria-describedby="document-find-message"
      onCancel={(event) => { event.preventDefault(); onClose(); }}
    >
      <strong>{title}</strong>
      <p id="document-find-message">{message}</p>
      <div className="document-find__actions">
        {cancel && <button type="button" onClick={onClose}>取消</button>}
        <button type="button" disabled={disabled} onClick={onConfirm}>确定</button>
      </div>
    </dialog>
  );
}

interface TocProps {
  session: BlockSessionApi;
  revision: number;
  onClose: () => void;
}

export function DocumentToc({ session, revision, onClose }: TocProps) {
  const items = useMemo(
    () => session.tableOfContents(),
    [revision, session.tableOfContents],
  );
  const [draft, setDraft] = useState<{
    base: number;
    rows: OutlineSuggestion[];
    original: string;
  } | null>(null);
  const [warning, setWarning] = useState("");
  const locked = session.state.editingLocked;
  const stale = !!draft && (revision !== draft.base || !!warning);
  const start = () => {
    const model = session.readDocumentModel();
    if (!model || locked) return;
    const rows = outlineSuggestions(model);
    setWarning("");
    setDraft({ base: revision, rows, original: JSON.stringify(rows) });
  };
  const apply = () => {
    if (!draft || stale || locked) return;
    const model = session.readDocumentModel();
    if (
      !model ||
      JSON.stringify(outlineSuggestions(model)) !== draft.original
    ) {
      setWarning("正文已变化，请重新识别。");
      return;
    }
    const commands = outlineCommands(draft.rows);
    if (commands.length && session.insertCommandBatch(commands)) {
      setDraft(null);
    }
  };
  const count = draft?.rows.filter((r) => r.level > 0).length ?? 0;
  return (
    <aside className="document-toc" aria-label="文档目录">
      <header>
        <strong>{draft ? "智能大纲" : "大纲"}</strong>
        {!draft && !locked && (
          <button
            type="button"
            className="document-toc__smart"
            disabled={session.state.loading}
            onClick={start}
          >
            智能大纲
          </button>
        )}
        <button type="button" onClick={onClose} aria-label="关闭目录">
          ×
        </button>
      </header>
      {draft ? (
        <section
          className="document-toc__draft"
          aria-label="大纲建议"
          onKeyDown={(e) => {
            if (e.key === "Escape") {
              e.stopPropagation();
              setDraft(null);
            }
          }}
        >
          {stale ? (
            <p role="alert">{warning || "正文已变化，请重新识别。"}</p>
          ) : (
            <p role="status">
              {draft.rows.length
                ? "本地识别出 " +
                  draft.rows.length +
                  " 个段落。应用后只改变大纲级别。"
                : "未找到可用的段落。试试独占一行的章节名或带编号的小标题。"}
            </p>
          )}
          <div className="document-toc__actions">
            <button type="button" onClick={() => setDraft(null)}>
              取消
            </button>
            {stale ? (
              <button type="button" disabled={locked} onClick={start}>
                重新识别
              </button>
            ) : (
              <button
                type="button"
                aria-label="应用大纲"
                disabled={locked || !count}
                onClick={apply}
              >
                应用大纲{count ? " (" + count + ")" : ""}
              </button>
            )}
          </div>
          {!stale &&
            draft.rows.map((row, i) => (
              <label key={row.blockId}>
                <span>
                  <span>{row.text}</span>
                  <small>{row.reason}</small>
                </span>
                <select
                  aria-label={"第 " + (i + 1) + " 项大纲级别"}
                  value={row.level}
                  disabled={locked}
                  onChange={(e) => {
                    const level = Number(e.currentTarget.value);
                    setDraft({
                      ...draft,
                      rows: draft.rows.map((r, j) =>
                        i === j ? { ...r, level } : r,
                      ),
                    });
                  }}
                >
                  <option value={0}>跳过</option>
                  {Array.from({ length: 9 }, (_, j) => (
                    <option key={j + 1} value={j + 1}>
                      {j + 1}级
                    </option>
                  ))}
                </select>
              </label>
            ))}
        </section>
      ) : items.length ? (
        <OutlineItems items={items} activeId={session.state.activeBlockId}
          onJump={id => revealDocumentBlock(id, session.setActiveBlock)} />
      ) : (
        <p>
          文档中还没有标题。
          {!locked &&
            "可应用标题样式，在段落设置中选择大纲级别，或使用智能大纲。"}
        </p>
      )}
    </aside>
  );
}

export function revealDocumentBlock(blockId: string, setActiveBlock: (id: string) => void): boolean {
  const escaped = CSS.escape(blockId);
  const row = document.querySelector<HTMLElement>(`[data-block-id="${escaped}"]`);
  if (row) {
    row.scrollIntoView({ block: "center", behavior: "smooth" });
    row.querySelector<HTMLElement>(".block-row__content[contenteditable='true']")?.focus();
    setActiveBlock(blockId);
    return true;
  }
  const slot = document.querySelector<HTMLElement>(`[data-virtual-block-id="${escaped}"]`);
  if (!slot) return false;
  setActiveBlock(blockId);
  slot.scrollIntoView({ block: "center", behavior: "smooth" });
  requestAnimationFrame(() => {
    const mounted = document.querySelector<HTMLElement>(`[data-block-id="${escaped}"]`);
    mounted?.scrollIntoView({ block: "center", behavior: "smooth" });
    mounted?.querySelector<HTMLElement>(".block-row__content[contenteditable='true']")?.focus();
  });
  return true;
}

export function revealDocumentMatch(
  matched: DocumentSearchMatch,
  setActiveBlock: (id: string) => void,
): boolean {
  const target = resolveMatchElement(matched);
  if (!target) return false;
  target.scrollIntoView({ block: "center", behavior: "smooth" });
  // Moving the native selection into a contenteditable takes focus away from
  // the search input in Chromium. Use CSS highlights while typing instead.
  if (!document.activeElement?.closest(".document-find input")) {
    target.focus({ preventScroll: true });
    applyDomTextSelection(target, { start: matched.start, end: matched.end });
  }
  setActiveBlock(matched.target.blockId);
  return true;
}

export function OutlineItems({ items, activeId, onJump }: {
  items: readonly DocumentTocItem[];
  activeId?: string | null;
  onJump(id: string): void;
}) {
  const [folded, setFolded] = useState<Set<string>>(() => new Set());
  let hiddenBelow = 10;
  return (
    <ol>
      {items.map((item, index) => {
        if (item.level > hiddenBelow) return null;
        const branch = items[index + 1]?.level > item.level;
        const closed = branch && folded.has(item.blockId);
        hiddenBelow = closed ? item.level : 10;
        const title = item.text.trim() || "未命名标题";
        return (
          <li
            key={item.blockId}
            style={{ paddingLeft: (item.level - 1) * 14 }}
          >
            {branch && (
              <button
                type="button"
                className="document-toc__fold"
                aria-expanded={!closed}
                aria-label={(closed ? "展开" : "收起") + " " + title}
                onClick={() => {
                  const next = new Set(folded);
                  if (closed) next.delete(item.blockId);
                  else next.add(item.blockId);
                  setFolded(next);
                }}
              >
                <svg
                  width="12"
                  height="12"
                  viewBox="0 0 12 12"
                  aria-hidden="true"
                >
                  <path
                    d={closed ? "M4 2L8 6L4 10" : "M2 4L6 8L10 4"}
                    stroke="currentColor"
                    strokeWidth="1.4"
                    fill="none"
                  />
                </svg>
              </button>
            )}
            <button
              type="button"
              className="document-toc__target"
              title={title}
              aria-current={
                activeId === item.blockId
                  ? "location"
                  : undefined
              }
              onClick={() =>
                onJump(item.blockId)
              }
            >
              {title}
            </button>
          </li>
        );
      })}
    </ol>
  );
}
