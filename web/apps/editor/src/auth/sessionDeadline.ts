import { tokenDeadline } from "./jwt.js";
import { getCurrentAccessToken } from "./storage.js";

// A discarded/expired tab must not clear a newer login from a different tab.
// Watch wall time as well as timers: browser suspension can delay callbacks.
export function watchSessionDeadline(token: string, expire: () => void) {
  const deadline = tokenDeadline(token);
  let timer: number | undefined;
  let done = false;
  const check = () => {
    window.clearTimeout(timer);
    if (done || getCurrentAccessToken() !== token) return;
    const remaining = deadline - Date.now();
    if (remaining <= 0) {
      done = true;
      expire();
    } else {
      timer = window.setTimeout(check, Math.min(remaining, 2_147_483_647));
    }
  };
  const events = ["pageshow", "focus", "online", "visibilitychange"] as const;
  for (const type of events) window.addEventListener(type, check, true);
  check();
  return () => {
    done = true;
    window.clearTimeout(timer);
    for (const type of events) window.removeEventListener(type, check, true);
  };
}
