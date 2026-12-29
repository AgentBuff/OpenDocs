import { useLayoutEffect, type RefObject } from "react";
import type { DirectReview } from "../interaction/directReview.js";
import { reviewRangeElement } from "../chrome/documentReviewHighlight.js";
import { scalarBoundaryAtOffset } from "../utils/blockSelection.js";

function caretRect(element: HTMLElement, offset: number) {
  const point = scalarBoundaryAtOffset(element, offset);
  if (point) {
    const range = document.createRange();
    range.setStart(point.node, point.offset);
    range.collapse(true);
    const rect = range.getBoundingClientRect();
    if (rect.height) return rect;
  }
  return element.getBoundingClientRect();
}

export function useReviewInputPosition(container: RefObject<HTMLDivElement | null>, edit: DirectReview | null) {
  useLayoutEffect(() => {
    if (!edit || !container.current) return;
    const host = container.current;
    const last = edit.anchor.ranges.at(-1)!;
    const position = () => {
      const target = reviewRangeElement(last);
      if (!target) {
        host.style.visibility = "hidden";
        return;
      }
      host.style.visibility = "visible";
      const rect = caretRect(target, last.end);
      const page = target.closest(".block-editor__page")?.getBoundingClientRect();
      const right = Math.min(page?.right ?? window.innerWidth, window.innerWidth);
      const left = Math.max(8, Math.min(rect.left, right - host.offsetWidth - 8));
      const top = edit.changed
        ? rect.bottom + host.offsetHeight + 12 < window.innerHeight
          ? rect.bottom + 7
          : rect.top - host.offsetHeight - 7
        : rect.top;
      host.style.left = left + "px";
      host.style.top = Math.max(6, Math.min(top, window.innerHeight - host.offsetHeight - 6)) + "px";
    };
    position();
    const observer = new ResizeObserver(position);
    observer.observe(host);
    const target = reviewRangeElement(last);
    if (target) observer.observe(target);
    window.addEventListener("resize", position);
    document.addEventListener("scroll", position, true);
    return () => {
      observer.disconnect();
      window.removeEventListener("resize", position);
      document.removeEventListener("scroll", position, true);
    };
  }, [container, edit?.anchor, edit?.changed]);
}
