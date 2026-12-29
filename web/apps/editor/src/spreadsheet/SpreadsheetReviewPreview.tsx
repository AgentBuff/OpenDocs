import { useCallback, useLayoutEffect, useRef, useState } from "react";
import { cellRef } from "@open-office/spreadsheet-ui";
import "./spreadsheet-review-preview.css";

export type CellReview = {
  id: string;
  author: string;
  text: string;
  replies: number;
  latest?: { author: string; text: string };
};

export type ReviewTarget = {
  sheetId: string;
  row: number;
  column: number;
  cell: HTMLElement;
  keyboard: boolean;
};

export function SpreadsheetReviewPreview({ target, items, close, open }: {
  target: ReviewTarget;
  items: readonly CellReview[];
  close: () => void;
  open: (threadId: string) => void;
}) {
  const ref = useRef<HTMLDivElement>(null);
  const [selected, setSelected] = useState(items[0].id);
  // A reply can reorder the list while it is open. Keep the discussion, not its old index.
  const index = Math.max(0, items.findIndex(item => item.id === selected));
  const item = items[index];
  const step = (delta: number) => setSelected(items[(index + delta + items.length) % items.length].id);
  const address = cellRef(target.row, target.column);
  const restoreGrid = useCallback(() => {
    close();
    target.cell.closest(".ss-grid")?.querySelector<HTMLElement>(".ss-grid__viewport")?.focus({ preventScroll: true });
  }, [close, target.cell]);

  useLayoutEffect(() => {
    const root = ref.current!;
    const { cell } = target;
    function place() {
      if (!cell.isConnected) return close();
      const rect = cell.getBoundingClientRect();
      const { width, height } = root.getBoundingClientRect();
      const gap = 8;
      const right = window.innerWidth - width - gap;
      const bottom = window.innerHeight - height - gap;
      const x = rect.right + gap <= right ? rect.right + gap : rect.left - width - gap;
      const y = x >= gap ? rect.top : rect.bottom + gap <= bottom ? rect.bottom + gap : rect.top - height - gap;
      root.style.left = Math.max(gap, Math.min(right, x >= gap ? x : rect.left)) + "px";
      root.style.top = Math.max(gap, Math.min(bottom, y)) + "px";
    }
    place();
    if (target.keyboard) root.querySelector<HTMLButtonElement>("[data-open]")?.focus({ preventScroll: true });
    const observer = new ResizeObserver(place);
    observer.observe(root);
    observer.observe(cell);
    const outside = (event: Event) => {
      if (!root.contains(event.target as Node)) close();
    };
    const dismiss = (event: KeyboardEvent) => {
      if (event.isComposing) return;
      if (event.key === "Escape") {
        event.preventDefault();
        event.stopPropagation();
        restoreGrid();
      } else if (!root.contains(event.target as Node)) close();
    };
    document.addEventListener("pointerdown", outside, true);
    document.addEventListener("keydown", dismiss, true);
    window.addEventListener("resize", place);
    return () => {
      document.removeEventListener("pointerdown", outside, true);
      document.removeEventListener("keydown", dismiss, true);
      window.removeEventListener("resize", place);
      observer.disconnect();
    };
  }, [target, close, restoreGrid]);

  return <div ref={ref} className="ss-review-preview" role="region" aria-label={address + " 批注预览"}
    onPointerDown={event => event.stopPropagation()} onWheel={event => event.stopPropagation()}
    onKeyDown={event => {
      event.stopPropagation();
      if (event.key === "ArrowLeft" || event.key === "ArrowRight") {
        event.preventDefault();
        step(event.key === "ArrowLeft" ? -1 : 1);
      }
    }}>
    <header><strong>{address} 批注</strong>
      {items.length > 1 && <><button type="button" aria-label="上一条批注" onClick={() => step(-1)}>‹</button>
        <span>{index + 1} / {items.length}</span>
        <button type="button" aria-label="下一条批注" onClick={() => step(1)}>›</button></>}
      <button type="button" aria-label="关闭批注预览" onClick={restoreGrid}>×</button>
    </header>
    <div aria-live="polite" aria-atomic="true">
      <b>{item.author}</b><p>{item.text}</p>
      {item.latest && <p className="ss-review-preview__reply">{item.latest.author} 回复 · {item.latest.text}</p>}
    </div>
    <footer>{item.replies} 条回复<button type="button" data-open="" onClick={() => open(item.id)}>打开讨论</button></footer>
  </div>;
}
