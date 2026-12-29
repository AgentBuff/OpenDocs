import { layoutProjectedTabs } from "../blocks/paragraphTabs.js";
import { useLayoutEffect, useMemo, useRef, useState } from "react";
import { createPortal } from "react-dom";
import type { DocumentReviewPage, DocumentReviewThread } from "@open-office/schema/api";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { projectDocumentContent } from "../interaction/documentSelection.js";
import type { ReviewAction } from "../interaction/reviewDraftStore.js";
import { formatDescription } from "../interaction/reviewFormat.js";
import { reviewProjection, reviewTextRenderer, type ReviewMode } from "../interaction/reviewProjection.js";
import "./document-review-preview.css";

const modes = { all: "显示标记", original: "原始状态", final: "最终状态", compare: "并排对照" } as const;
const labels = { all: "带标记的正文", original: "原始正文", final: "最终正文" };
interface Props {
  session: BlockSessionApi;
  page: DocumentReviewPage;
  sync: "loading" | "fresh" | "error";
  mode: ReviewMode;
  onMode: (mode: ReviewMode | null) => void;
  acceptLocked: boolean;
  rejectLocked?: boolean;
  actions: ReviewAction[];
  onDecision: (thread: DocumentReviewThread, state: "accepted" | "rejected") => void;
}

export function DocumentReviewPreview({ session, page, sync, mode, onMode, acceptLocked, rejectLocked, actions, onDecision }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const pages = useRef<HTMLDivElement>(null);
  const [selection, select] = useState<{ id: string; index: number } | null>(null);
  const { revision, loading, offline, dirty } = session.state;
  const { readDocumentModel, assetUrl } = session;
  const ready =
    sync === "fresh" &&
    !loading &&
    !offline &&
    !dirty &&
    page.revision === revision &&
    session.readCommittedRevision() === revision;
  const model = useMemo(() => (ready ? readDocumentModel() : null), [ready, readDocumentModel, revision]);
  const plan = useMemo(() => (model ? reviewProjection(model, page.threads) : null), [model, page.threads]);
  const suggestions = plan?.suggestions ?? [];
  const found = suggestions.findIndex((t) => t.threadId === selection?.id);
  const index = found >= 0 ? found : Math.min(selection?.index ?? 0, suggestions.length - 1);
  const active = suggestions[index];
  const reason = active && plan?.skipped.get(active.threadId);
  const pending = actions.find((a) => a.threadId === active?.threadId && a.kind === "state");
  const detail = mode === "all" || mode === "compare";
  function go(i: number) {
    const index = (i + suggestions.length) % suggestions.length;
    select({ id: suggestions[index].threadId, index });
  }
  useLayoutEffect(() => {
    const modal = dialog.current!;
    modal.showModal();
    return () => modal.close();
  }, []);
  useLayoutEffect(() => {
    const host = pages.current;
    if (!host || !model || !plan) return;
    const render = (view: keyof typeof labels) => {
      const article = document.createElement("article");
      article.setAttribute("aria-label", labels[view]);
      const heading = document.createElement("h3");
      heading.textContent = labels[view];
      const blocks = new Map<string, HTMLElement>();
      const renderText = reviewTextRenderer(plan, view, mode === "compare");
      const projection = projectDocumentContent(model, assetUrl, model, false, (text, target, paragraph) => {
        if (view === "final" && paragraph) blocks.set(target.blockId, paragraph);
        return renderText(text, target, paragraph);
      });
      article.append(heading, projection.container);
      if (view === "final") {
        for (const thread of plan.suggestions) {
          if (!thread.suggestion?.structure || !thread.anchor || plan.skipped.has(thread.threadId)) continue;
          const [first, ...rest] = thread.anchor.ranges.map(r => blocks.get(r.blockId));
          if (!first || rest.some(node => !node)) continue;
          for (const node of rest) {
            while (node!.firstChild) first.append(node!.firstChild);
            node!.remove();
          }
        }
      }
      return article;
    };
    host.replaceChildren(...(mode === "compare" ? [render("original"), render("final")] : [render(mode)]));
    layoutProjectedTabs(host);
  }, [model, plan, assetUrl, mode]);
  useLayoutEffect(() => {
    if (!pages.current) return;
    for (const node of pages.current.querySelectorAll<HTMLElement>("[data-suggestion]")) {
      node.toggleAttribute("data-current", detail && node.dataset.suggestion === active?.threadId);
    }
    for (const article of pages.current.querySelectorAll("article")) {
      article.querySelector("[data-current]")?.scrollIntoView({ block: "nearest", inline: "nearest" });
    }
  }, [active, detail, mode, plan]);
  return createPortal(
    <dialog
      className="review-preview"
      aria-label="修订预览"
      ref={dialog}
      onKeyDown={(event) => event.stopPropagation()}
      onCancel={() => onMode(null)}
    >
      <header>
        <strong>修订预览</strong>
        <div role="group" aria-label="正文显示方式">
          {(Object.keys(modes) as ReviewMode[]).map((key) => (
            <button key={key} type="button" aria-pressed={mode === key} onClick={() => onMode(key)}>
              {modes[key]}
            </button>
          ))}
        </div>
        <button type="button" aria-label="关闭预览" onClick={() => onMode(null)}>
          关闭预览
        </button>
      </header>
      <div className="review-preview__status" role="status">
        {!plan ? (
          offline ? (
            "请联网后查看修订"
          ) : dirty ? (
            "正在等待正文保存，请确认保存成功后查看修订"
          ) : sync === "error" ? (
            "审阅记录加载失败，正在重试…"
          ) : sync === "loading" || loading ? (
            "正在同步审阅记录…"
          ) : (
            "正文与审阅记录版本不同，请刷新文档后重试"
          )
        ) : (
          <>
            {mode === "original"
              ? "当前正文，未应用待处理建议"
              : mode === "final"
                ? "模拟接受可预览的建议"
                : suggestions.some((t) => t.suggestion?.format)
                  ? "蓝色标出格式修订，红绿标出文字删改"
                  : "删除线表示原文，下划线表示建议文字"}
            {" · "}
            {suggestions.length ? "共 " + suggestions.length + " 条建议" : "暂无待处理的修订建议"}
            {plan.skipped.size > 0 && <strong> · {plan.skipped.size} 条建议未叠加，请逐条核对</strong>}
          </>
        )}
      </div>
      {plan && (
        <div
          ref={pages}
          className="review-preview__pages"
          onClick={(event) => {
            const id = (event.target as Element).closest<HTMLElement>("[data-suggestion]")?.dataset.suggestion;
            const i = suggestions.findIndex((t) => t.threadId === id);
            if (i >= 0) go(i);
          }}
        />
      )}
      {detail && (
        <footer>
          <div>
            <button type="button" aria-label="上一处修订" disabled={suggestions.length < 2} onClick={() => go(index - 1)}>
              上一处
            </button>
            <span>
              {index + 1} / {suggestions.length}
            </span>
            <button type="button" aria-label="下一处修订" disabled={suggestions.length < 2} onClick={() => go(index + 1)}>
              下一处
            </button>
          </div>
          <section aria-live="polite" aria-label="当前建议">
            {active && (
              <>
                <bdi>{active.authorId}</bdi>　{active.messages[0]?.body}
                <div>
                  {active.suggestion?.format ? (
                    <>
                      格式修订 · {formatDescription(active.suggestion.format)}　{active.suggestion.originalText}
                    </>
                  ) : (
                    <>
                      {active.suggestion?.structure && "合并段落 · "}
                      <del>{active.suggestion?.originalText || "（空）"}</del> →{" "}
                      <ins>{active.suggestion?.replacement || "（删除）"}</ins>
                    </>
                  )}
                </div>
                {reason && <strong>{reason}，未叠加到正文。 </strong>}
                {acceptLocked && <span>请先完成同步或解除编辑限制，再接受建议。</span>}
                {pending && <span>{pending.error ?? "等待同步"}</span>}
              </>
            )}
          </section>
          <div>
            <button type="button" disabled={rejectLocked || !active || !!pending} onClick={() => onDecision(active, "rejected")}>
              拒绝建议
            </button>
            <button
              type="button"
              className="review-preview__accept"
              disabled={!active || acceptLocked || !!pending || (!!reason && reason !== "建议范围重叠")}
              onClick={() => onDecision(active, "accepted")}
            >
              接受建议
            </button>
          </div>
        </footer>
      )}
    </dialog>,
    document.body,
  );
}
