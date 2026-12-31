import { useLayoutEffect, useRef, type RefObject } from "react";
import type { FormulaEntry } from "./formulaCatalog.js";

export function SpreadsheetFormulaSuggestions({ entries, active, field, choose }: {
  entries: readonly FormulaEntry[];
  active: number;
  field: RefObject<HTMLInputElement>;
  choose: (entry: FormulaEntry) => void;
}) {
  const list = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    const input = field.current;
    const popup = list.current;
    if (!input || !popup) return;
    const position = () => {
      const rect = input.getBoundingClientRect();
      const viewport = input.closest(".ss-grid__viewport")?.getBoundingClientRect();
      const outside = viewport && (rect.bottom < viewport.top || rect.top > viewport.bottom ||
        rect.right < viewport.left || rect.left > viewport.right);
      popup.hidden = !!outside;
      if (outside) return;
      const below = window.innerHeight - rect.bottom - 10;
      const above = rect.top - 10;
      const up = below < Math.min(popup.scrollHeight, 280) && above > below;
      popup.style.maxHeight = Math.max(42, Math.min(280, up ? above : below)) + "px";
      popup.style.top = Math.max(4, up ? rect.top - popup.offsetHeight - 4 : rect.bottom + 4) + "px";
      popup.style.left = Math.max(4, Math.min(window.innerWidth - popup.offsetWidth - 6, rect.left)) + "px";
    };
    position();
    const observer = new ResizeObserver(position);
    observer.observe(input);
    window.addEventListener("resize", position);
    document.addEventListener("scroll", position, true);
    return () => {
      observer.disconnect();
      window.removeEventListener("resize", position);
      document.removeEventListener("scroll", position, true);
    };
  }, [field, entries]);
  useLayoutEffect(() => {
    const popup = list.current;
    const item = popup?.children[active] as HTMLElement | undefined;
    if (!popup || !item) return;
    if (item.offsetTop < popup.scrollTop) popup.scrollTop = item.offsetTop;
    if (item.offsetTop + item.offsetHeight > popup.scrollTop + popup.clientHeight)
      popup.scrollTop = item.offsetTop + item.offsetHeight - popup.clientHeight;
  }, [active, entries]);
  return <div ref={list} className="ss__formula-ac" id="ss-formula-options" role="listbox" aria-label="函数自动补全"
    onMouseDown={event => event.preventDefault()}>
    {entries.map((entry, index) => <button key={(entry.namedRange ? "range:" : "fn:") + entry.name} id={"ss-formula-option-" + index}
      type="button" role="option" tabIndex={-1} aria-selected={index === active}
      className={"ss__formula-ac-item" + (index === active ? " is-active" : "")}
      onClick={() => choose(entry)}>
      <span className="ss__formula-ac-name">{entry.name}</span>
      <span className="ss__formula-ac-sig">{entry.signature}</span>
      <span className="ss__formula-ac-desc">{entry.summary}</span>
    </button>)}
  </div>;
}
