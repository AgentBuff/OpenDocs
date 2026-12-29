import { useLayoutEffect, useState } from "react";

// Install once at the shared viewing session so portals and playback windows in
// this document follow the same policy. Editors keep their normal input routing.
export function useViewerCopyGuard(restricted: boolean) {
  const [notice, setNotice] = useState(false);
  useLayoutEffect(() => {
    if (!restricted) return;
    const root = document.documentElement;
    root.dataset.restrictedViewer = "true";
    let timer = 0;
    const block = (event: Event) => {
      const target = event.target;
      if (event instanceof KeyboardEvent) {
        if (!(event.ctrlKey || event.metaKey) || !["c", "x", "s", "p"].includes(event.key.toLowerCase())) return;
      }
      if (target instanceof Element && target.closest("textarea:not([readonly]),input:not([readonly])")
        && !(event instanceof KeyboardEvent && ["s","p"].includes(event.key.toLowerCase()))) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      setNotice(true);
      window.clearTimeout(timer);
      timer = window.setTimeout(() => setNotice(false), 2200);
    };
    const events = ["keydown","copy","cut","dragstart","contextmenu"];
    const download = (event: MouseEvent) => {
      if (event.target instanceof Element && event.target.closest("a[download]")) block(event);
    };
    events.forEach(type => window.addEventListener(type, block, true));
    window.addEventListener("click", download, true);
    return () => {
      delete root.dataset.restrictedViewer;
      window.clearTimeout(timer);
      events.forEach(type => window.removeEventListener(type, block, true));
      window.removeEventListener("click", download, true);
      setNotice(false);
    };
  }, [restricted]);
  return restricted && notice;
}
