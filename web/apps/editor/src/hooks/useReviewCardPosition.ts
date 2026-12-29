import { useLayoutEffect, type RefObject } from "react";

/** Keep just the active card alongside its first visible mark. Scroll the
 * independent review pane, never the document or the browser window. */
export function useReviewCardPosition(
  card: RefObject<HTMLLIElement | null>,
  threadId: string | null,
  enabled: boolean,
  marked: boolean,
) {
  useLayoutEffect(() => {
    const current = card.current;
    const pane = current?.closest<HTMLElement>(".document-review");
    if (!enabled || !threadId || !current || !pane) return;
    const surface = document.querySelector<HTMLElement>(".editor__surface--blocks");
    const header = pane.querySelector<HTMLElement>(".document-review__head");
    const selector = `[data-inline-review="${CSS.escape(threadId)}"]`;
    let frame = 0;
    function align() {
      if (!pane || !current) return;
      const bounds = pane.getBoundingClientRect();
      const top = (header?.getBoundingClientRect().bottom ?? bounds.top) + 6;
      const rect = current.getBoundingClientRect();
      const line = marked ? surface?.querySelector(selector)?.getClientRects()[0] : null;
      const target = Math.max(top, Math.min(line?.top ?? rect.top, bounds.bottom - rect.height - 8));
      if (Math.abs(target - rect.top) > 1) pane.scrollTop += rect.top - target;
    }
    const schedule = () => {
      cancelAnimationFrame(frame);
      frame = requestAnimationFrame(align);
    };
    schedule();
    const observer = new ResizeObserver(schedule);
    observer.observe(pane);
    observer.observe(current);
    if (marked && surface) {
      observer.observe(surface);
      surface.addEventListener("scroll", schedule, { passive: true });
    }
    return () => {
      cancelAnimationFrame(frame);
      observer.disconnect();
      surface?.removeEventListener("scroll", schedule);
    };
  }, [card, threadId, enabled, marked]);
}
