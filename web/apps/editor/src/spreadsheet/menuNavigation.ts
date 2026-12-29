import type { KeyboardEvent } from "react";

/** Keep keyboard focus in the current menu level, skipping unavailable commands. */
export function navigateMenu(event: KeyboardEvent<HTMLElement>) {
  const { key } = event;
  if (!["ArrowUp", "ArrowDown", "Home", "End"].includes(key)) return;
  const target = event.target as HTMLElement;
  const menu = target.closest<HTMLElement>('[role="menu"]');
  if (!menu) return;
  event.preventDefault();
  const entries = Array.from(menu.querySelectorAll<HTMLElement>('[role="menuitem"]:not(:disabled)'))
    .filter(item => item.closest('[role="menu"]') === menu && item.getClientRects().length);
  const index = entries.indexOf(target);
  const destination = key === "Home" ? 0 : key === "End" ? entries.length - 1 :
    index + (key === "ArrowDown" ? 1 : -1);
  if (entries.length) entries[(destination + entries.length) % entries.length].focus();
}
