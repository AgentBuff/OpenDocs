import type { WhiteboardReviewAnchor, WhiteboardReviewThread } from "@open-office/schema/api";
import { api } from "../api.js";
import { ReviewPanel, useReviews } from "../reviews/ReviewPanel.js";
import type { Camera, PathPoint } from "./whiteboardTypes.js";

const source = { title: "白板评论", list: api.whiteboardReviews, create: api.createWhiteboardReview };
export function useWhiteboardReviews(id: string, writable: boolean, onAccessChange?: () => void, mayResolve = true) {
  return useReviews<Omit<WhiteboardReviewAnchor,"version"|"revision">>(source, id, writable, onAccessChange, mayResolve);
}

type Reviews = ReturnType<typeof useWhiteboardReviews>;

export function WhiteboardReviews({ reviews, camera, revision, locate, start, synced }: {
  reviews: Reviews;
  camera: Camera;
  revision: number;
  locate: (point: PathPoint) => void;
  start: () => void;
  synced: boolean;
}) {
  const { page, view, thread, show, busy } = reviews;
  const threads = page?.threads ?? [];
  const creating = view?.kind === "new";
  const position = ({ x, y }: PathPoint) => ({ left: camera.x + x * camera.scale, top: camera.y + y * camera.scale });
  const select = (item: WhiteboardReviewThread) => {
    if (busy) return;
    show({ kind: "thread", id: item.threadId });
    locate(item.anchor);
  };
  return <>
    {threads.map(item => (item.state === "open" || item.threadId === thread?.threadId) && (
      <button key={item.threadId} type="button" className="wb-review-pin" style={position(item.anchor)}
        aria-label={`查看评论 ${item.authorId} · ${item.messages.length} 条消息`}
        aria-pressed={thread?.threadId === item.threadId} title={item.messages[0]?.body}
        onPointerDown={e => e.stopPropagation()} onClick={() => select(item)}>
        {item.messages.length}
      </button>
    ))}
    {creating && <span aria-hidden="true" className="wb-review-pin is-new" style={position(view.point)}>+</span>}
    <ReviewPanel<PathPoint> {...{ reviews, revision, locate, start, synced }} />
  </>;
}
