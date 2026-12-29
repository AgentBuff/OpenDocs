import { useEffect, useRef } from "react";
import { createPortal } from "react-dom";
import { api } from "../api.js";
import { ReviewPanel, useReviews } from "./ReviewPanel.js";

export type SlidePoint = { slideId: string; objectId?: string };
export type TopicPoint = { topicId: string };
export type ReaderAccess = { canComment: boolean; recheck(): void };
const slides = { title: "幻灯片评论", list: api.slideReviews, create: api.createSlideReview };
const topics = { title: "思维导图评论", list: api.topicReviews, create: api.createTopicReview };

export function useSlideReviews(id: string, revision: number, recheck?: () => void, reader?: ReaderAccess) {
  return useReviews<SlidePoint>(slides, id, reader?.canComment ?? true, reader?.recheck ?? recheck, !reader, revision);
}

export function useTopicReviews(id: string, revision: number, recheck?: () => void, reader?: ReaderAccess) {
  return useReviews<TopicPoint>(topics, id, reader?.canComment ?? true, reader?.recheck ?? recheck, !reader, revision);
}

type Reviews<P extends object> = ReturnType<typeof useReviews<P>>;
export function SceneReviewButton<P extends object>({ reviews }: { reviews: Reviews<P> }) {
  const count = reviews.page?.threads.filter(item => item.state === "open").length;
  return <button type="button" className="scene-review-button" aria-label={reviews.title + "列表"}
    aria-expanded={!!reviews.view} onClick={() => reviews.show(reviews.view ? null : { kind: "list" })}>
    <svg width="17" height="17" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.6" aria-hidden>
      <path strokeLinejoin="round" d="M5 3h10q3 0 3 3v6q0 3-3 3h-5l-5 3v-3q-3 0-3-3V6q0-3 3-3Z" />
      <path strokeLinecap="round" d="M6 7h8M6 11h5" />
    </svg>
    评论{count ? <b>{count}</b> : null}
  </button>;
}

type ReviewSlide = { id?: string; slideId?: string; name: string; nodes?: readonly { id: string; name: string | null }[] };
export function slideAddress(deck: readonly ReviewSlide[], point: SlidePoint) {
  const index = deck.findIndex(s => (s.slideId ?? s.id) === point.slideId);
  const slide = deck[index];
  if (!slide) return undefined;
  const page = "第 " + (index + 1) + " 页" + (slide.name ? " · " + slide.name : "");
  if (!point.objectId) return page;
  const position = slide.nodes?.findIndex(n => n.id === point.objectId) ?? -1;
  return position < 0 ? undefined : page + " · " + (slide.nodes?.[position]?.name || "对象 " + (position + 1));
}

export function SceneReviewPanel<P extends object>({ reviews, revision, current, synced, locate, address, target, reload }: {
  reload?: () => void;
  reviews: Reviews<P>; revision: number; current?: P; synced: boolean;
  locate(point: P): void; address(point: P): string | undefined; target: "幻灯片" | "主题";
}) {
  const initial = useRef(new URLSearchParams(location.search).get("reviewThread"));
  const { view, page, thread } = reviews;
  useEffect(() => {
    if (initial.current && thread?.threadId === initial.current && address(thread.anchor)) {
      initial.current = null;
      locate(thread.anchor);
    }
  }, [thread, address, locate]);
  if (!view) return null;
  const visible = page?.threads.filter(item => !!address(item.anchor));
  const active = thread && address(thread.anchor) ? thread : undefined;
  return createPortal(<div className="scene-reviews">
    <ReviewPanel reviews={{ ...reviews, page: page && visible ? { ...page, threads: visible } : null, thread: active }}
      reload={page && page.revision !== revision ? reload : undefined}
      revision={revision} synced={synced && page?.revision === revision}
      locationLabel={"定位" + target} searchLabel={"搜索" + target + "、内容或作者"}
      start={current ? () => reviews.show({ kind: "new", point: current }) : undefined}
      editable={point => !!address(point)} address={point => address(point) ?? "该位置已不可用"} locate={locate} />
  </div>, document.body);
}
