import { useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import type { DocumentReviewAnchor } from "@open-office/schema/api";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { directSuggestion, extendDeletion, moveReviewCaret, type DirectReview } from "../interaction/directReview.js";
import { reviewAnchorContext, reviewQuotedText } from "../interaction/documentReviewAnchor.js";
import { directReviewRouter, type DirectReviewRouter } from "../interaction/directReviewRouter.js";
import { useReviewInputPosition } from "../hooks/useReviewInputPosition.js";
import { clearReviewHighlight, paintReviewHighlight, reviewRangeElement } from "./documentReviewHighlight.js";
import "./direct-review-input.css";

interface Props {
  router: { current: DirectReviewRouter | null };
  session: BlockSessionApi;
  onSelection?: (anchor: DocumentReviewAnchor) => void;
  capture: () => DocumentReviewAnchor | null;
  canStart: () => boolean;
  change: (edit: DirectReview | null) => void;
  submit: () => void;
  submitJoin?: (replacement: string) => void;
  notice: (text: string) => void;
}

/** The editable surface belongs to the review draft. The canonical block
 * stays read-only, including while a native IME owns provisional text. */
export function DirectReviewInput(props: Props) {
  const latest = useRef(props);
  latest.current = props;
  const [edit, setEdit] = useState<DirectReview | null>(null);
  const current = useRef<DirectReview | null>(null);
  const input = useRef<HTMLTextAreaElement>(null);
  const container = useRef<HTMLDivElement>(null);
  useReviewInputPosition(container, edit);
  const composing = useRef<DirectReview | null>(null);
  const update = (next: DirectReview) => {
    current.current = next;
    setEdit(next);
    if (next.changed) latest.current.change(next);
    else latest.current.onSelection?.(next.anchor);
  };
  function finish(cancel: boolean, join = false) {
    const active = current.current;
    if (!active) return;
    current.current = null;
    composing.current = null;
    setEdit(null);
    clearReviewHighlight();
    if (active.changed) {
      const result = directSuggestion(active);
      if (!cancel && join && latest.current.submitJoin) latest.current.submitJoin(active.value);
      else if (cancel || !result.modified) latest.current.change(null);
      else if (result.error) latest.current.notice(result.error + "。草稿已保留在审阅面板。");
      else latest.current.submit();
    }
  }
  useLayoutEffect(() => {
    function begin(target: HTMLElement, first?: string, remove?: boolean) {
      if (current.current) return;
      const { session, capture, canStart, notice } = latest.current;
      if (!canStart()) {
        if (first !== undefined || remove !== undefined) notice("请先处理审阅面板中尚未提交的草稿。");
        return;
      }
      const model = session.readDocumentModel();
      if (!model || session.state.loading) return;
      const anchor = capture();
      if (!anchor || !anchor.ranges.some((part) => reviewRangeElement(part) === target)) return;
      const context = reviewAnchorContext(model, anchor);
      if (!context) return;
      const initial = { anchor, context, value: first ?? "", changed: first !== undefined };
      update(remove === undefined ? initial : extendDeletion(initial, remove));
    }
    const route = props.router;
    route.current = directReviewRouter(begin, () => current.current !== null);
    return () => {
      route.current = null;
      if (current.current) clearReviewHighlight();
    };
  }, []);
  useLayoutEffect(() => {
    if (!edit) return;
    paintReviewHighlight(edit.anchor);
    const field = input.current!;
    if (document.activeElement !== field) {
      field.focus({ preventScroll: true });
      field.setSelectionRange(field.value.length, field.value.length);
    }
  }, [edit?.anchor]);

  if (!edit) return null;
  const result = directSuggestion(edit);
  const original = reviewQuotedText(edit.anchor, edit.context);
  const allowJoin = !!props.submitJoin && edit.changed && !result.error && !/[\r\n\u2028\u2029]/u.test(edit.value);
  const remove = (backward: boolean) => update(extendDeletion(current.current!, backward));
  return createPortal(
    <div
      ref={container}
      className="direct-review"
      role="group"
      aria-label="正文修订"
      data-active={edit.changed}
      onBlur={(event) => {
        if (event.relatedTarget instanceof Node && event.currentTarget.contains(event.relatedTarget)) return;
        finish(false);
      }}
      onKeyDown={(event) => {
        event.stopPropagation();
        if (
          event.key === "Escape" &&
          !composing.current &&
          !event.nativeEvent.isComposing &&
          event.nativeEvent.keyCode !== 229
        ) {
          event.preventDefault();
          finish(true);
        }
      }}
    >
      {edit.changed && (
        <div className="direct-review__summary">
          <b>{result.body}</b> {original && <del>{original}</del>}
        </div>
      )}
      <textarea
        ref={input}
        aria-label="直接输入修订"
        rows={2}
        value={edit.value}
        placeholder={edit.changed ? "留空提交删除建议" : ""}
        onCompositionStart={() => {
          composing.current = current.current;
        }}
        onCompositionEnd={(event) => {
          const before = composing.current;
          composing.current = null;
          if (!before || !current.current) return;
          if (!event.data) {
            setEdit(before);
            return;
          }
          update({ ...before, value: event.currentTarget.value, changed: true });
        }}
        onChange={(event) => {
          const active = current.current;
          if (!active) return;
          const value = event.currentTarget.value;
          // Do not persist IME candidates. A cancelled composition on a
          // selection must never turn its empty provisional value into deletion.
          if (composing.current) setEdit({ ...active, value, changed: true });
          else if ((event.nativeEvent as InputEvent).inputType === "historyUndo" && !value) {
            // Undoing the first replacement must not suggest deleting the selection.
            latest.current.change(null);
            update({ ...active, value, changed: false });
          } else if (active.value !== value) update({ ...active, value, changed: true });
        }}
        onCut={(event) => {
          if (edit.changed || !original) return;
          event.preventDefault();
          event.clipboardData.setData("text/plain", original);
          remove(false);
        }}
        onCopy={(event) => {
          if (edit.changed || !original) return;
          event.preventDefault();
          event.clipboardData.setData("text/plain", original);
        }}
        onKeyDown={(event) => {
          if (composing.current || event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
          if (
            (event.ctrlKey || event.metaKey) &&
            event.key.toLowerCase() === "z" &&
            !event.shiftKey &&
            edit.changed &&
            !edit.value
          ) {
            event.preventDefault();
            finish(true);
          } else if (event.key === "Enter" && !event.shiftKey) {
            event.preventDefault();
            finish(false, allowJoin && (event.ctrlKey || event.metaKey));
          } else if (!edit.value && (event.key === "Delete" || event.key === "Backspace")) {
            event.preventDefault();
            remove(event.key === "Backspace");
          } else if (!edit.changed && ["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) {
            event.preventDefault();
            update(moveReviewCaret(edit, event.key, event.shiftKey));
          }
        }}
      />
      {edit.changed && (
        <div className="direct-review__actions">
          <span className="direct-review__hint" role="status">
            {result.error ?? (result.modified ? "回车提交 · Esc 取消" : "内容无变化")}
          </span>
          <button type="button" aria-label="取消修订" onMouseDown={(e) => e.preventDefault()} onClick={() => finish(true)}>
            取消
          </button>
          {allowJoin && <button type="button" aria-label="合并段落并提交修订"
            title="移除段落间的换行，沿用首段版式（Ctrl / ⌘ + Enter）"
            disabled={!!composing.current} onMouseDown={e => e.preventDefault()} onClick={() => finish(false, true)}>
            合并段落
          </button>}
          <button
            type="button"
            aria-label="提交修订"
            disabled={!result.modified || !!result.error || !!composing.current}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => finish(false)}
          >
            提交
          </button>
        </div>
      )}
    </div>,
    document.body,
  );
}
