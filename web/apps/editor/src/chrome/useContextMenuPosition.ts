import { useLayoutEffect, type RefObject } from "react";

/** Position fixed panels using their rendered sizes, including errors and scrolled menu items. */
export function useContextMenuPosition(
  rootRef: RefObject<HTMLElement>,
  { x, y }: { x: number; y: number },
  submenu?: string | null,
  triggerRef?: RefObject<HTMLElement>,
  submenuRef?: RefObject<HTMLElement>,
) {
  useLayoutEffect(() => {
    const root = rootRef.current;
    if (!root) return;
    const nested = submenuRef?.current;
    const clamp = (value: number, limit: number) => Math.max(8, Math.min(value, limit - 8));
    const place = () => {
      const viewport = document.documentElement;
      const { width, height } = root.getBoundingClientRect();
      root.style.left = clamp(x, viewport.clientWidth - width) + "px";
      root.style.top = clamp(y, viewport.clientHeight - height) + "px";
      if (!nested || !triggerRef?.current) return;
      const trigger = triggerRef.current.getBoundingClientRect();
      const box = nested.getBoundingClientRect();
      const right = trigger.right + 4;
      const left = right + box.width <= viewport.clientWidth - 8 ? right : trigger.left - box.width - 4;
      nested.style.left = clamp(left, viewport.clientWidth - box.width) + "px";
      nested.style.top = clamp(trigger.top, viewport.clientHeight - box.height) + "px";
    };
    place();
    const observer = new ResizeObserver(place);
    // The editor sizes html to the viewport. Observe it alongside the portals
    // so a resize also repositions panels whose own dimensions stay constant.
    observer.observe(document.documentElement);
    observer.observe(root);
    if (nested) observer.observe(nested);
    root.addEventListener("scroll", place);
    return () => {
      observer.disconnect();
      root.removeEventListener("scroll", place);
    };
  }, [x, y, submenu, rootRef, triggerRef, submenuRef]);
}
