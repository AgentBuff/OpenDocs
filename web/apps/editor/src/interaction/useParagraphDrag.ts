import { useEffect, useRef, type PointerEvent, type MouseEvent } from "react";
import type { BlockTextBoundary, BlockTextRange } from "../blocks/behaviors/textInputCommands.js";
import { scalarBoundaryAtOffset, scalarOffsetWithin } from "../utils/blockSelection.js";

const surface = ".block-row__content[contenteditable]";
const mark = "oo-paragraph-selection";

interface Endpoint {
  element: HTMLElement;
  boundary: BlockTextBoundary;
}

// Clamp a drag in the paragraph padding or page margins to the nearest
// editable line. Do not turn clicks on controls or object blocks into text.
function textAtPointer(event: PointerEvent<HTMLElement> | MouseEvent<HTMLElement>, dragging = false): Endpoint | undefined {
  const { clientX, clientY, currentTarget } = event;
  const doc = currentTarget.ownerDocument;
  const hit = doc.elementFromPoint(clientX, clientY);
  if (!hit || !currentTarget.contains(hit)) return;
  let element = hit.closest<HTMLElement>(surface);
  if (!element && dragging) {
    const row = hit.closest(".block-row");
    element = row?.querySelector<HTMLElement>(":scope > .block-row__body > .block-row__content-shell > .block-row__content-frame " + surface) ?? null;
    if (!row && hit.closest(".block-editor__page")) {
      let nearest = Infinity;
      for (const candidate of currentTarget.querySelectorAll<HTMLElement>(surface)) {
        const box = candidate.getBoundingClientRect();
        if (clientY < box.top - 6 || clientY > box.bottom + 6) continue;
        const distance = Math.max(0, box.left - clientX, clientX - box.right);
        if (distance < nearest) { nearest = distance; element = candidate; }
      }
    }
  }
  const blockId = element?.closest<HTMLElement>("[data-block-id]")?.dataset.blockId;
  if (!element || !blockId) return;
  const rect = element.getBoundingClientRect();
  const x = Math.min(rect.right - 1, Math.max(rect.left + 1, clientX));
  // Padding is outside the line box. Chromium returns the entire line
  // at its bottom edge even when x is in the middle of the text.
  const style = getComputedStyle(element);
  const scale = rect.height / (element.offsetHeight || rect.height || 1);
  const inset = Math.min(rect.height / 2, (parseFloat(style.paddingTop) + 2) * scale);
  const y = Math.min(rect.bottom - inset, Math.max(rect.top + inset, clientY));
  const caret = doc.caretPositionFromPoint?.(x, y);
  const legacy = caret ? null : doc.caretRangeFromPoint?.(x, y);
  const node = caret?.offsetNode ?? legacy?.startContainer;
  const offset = caret?.offset ?? legacy?.startOffset;
  if (!node || offset === undefined || !element.contains(node)) return;
  return { element, boundary: { blockId, offset: scalarOffsetWithin(element, node, offset) } };
}

function host(node: Node | null) {
  return (node instanceof Element ? node : node?.parentElement)?.closest<HTMLElement>(surface);
}

// Chromium paints the native selection only in the originating editing host.
// Keep the actual DOM selection for commands, and paint its full range without
// adding elements or marks to editable RichText.
function paintSelection() {
  if (!globalThis.CSS?.highlights || !globalThis.Highlight) return;
  const sel = window.getSelection();
  const first = host(sel?.anchorNode ?? null);
  const last = host(sel?.focusNode ?? null);
  if (!sel?.rangeCount || sel.isCollapsed || !first || !last || first === last ||
      first.closest(".block-editor__stage") !== last.closest(".block-editor__stage")) {
    CSS.highlights.delete(mark);
    return;
  }
  CSS.highlights.set(mark, new Highlight(sel.getRangeAt(0)));
}

export function useParagraphDrag(revision: number | null) {
  const origin = useRef<{ point: Endpoint; id: number; revision: typeof revision; extended: boolean } | null>(null);
  const frame = useRef(0);
  const cancel = () => {
    if (frame.current) cancelAnimationFrame(frame.current);
    frame.current = 0;
    origin.current = null;
  };
  useEffect(() => {
    document.addEventListener("selectionchange", paintSelection);
    window.addEventListener("blur", cancel);
    return () => {
      cancel();
      document.removeEventListener("selectionchange", paintSelection);
      window.removeEventListener("blur", cancel);
      globalThis.CSS?.highlights?.delete(mark);
    };
  }, []);
  function extend(event: PointerEvent<HTMLElement>): BlockTextRange | null | undefined {
    const down = origin.current;
    if (!down || down.id !== event.pointerId) return;
    if (down.revision !== revision || !down.point.element.isConnected) return null;
    const end = textAtPointer(event, true);
    if (!end || (down.point.element === end.element && !down.extended)) return;
    const a = scalarBoundaryAtOffset(down.point.element, down.point.boundary.offset);
    const b = scalarBoundaryAtOffset(end.element, end.boundary.offset);
    if (!a || !b) return null;
    down.extended = true;
    const apply = () => {
      const selection = window.getSelection();
      if (selection && a.node.isConnected && b.node.isConnected &&
          (selection.anchorNode !== a.node || selection.anchorOffset !== a.offset ||
           selection.focusNode !== b.node || selection.focusOffset !== b.offset)) {
        selection.setBaseAndExtent(a.node, a.offset, b.node, b.offset);
      }
    };
    apply();
    // Native backward drags can collapse to the start of the active host
    // after pointermove. Reinstate the latest endpoint before paint.
    if (frame.current) cancelAnimationFrame(frame.current);
    frame.current = requestAnimationFrame(() => { frame.current = 0; apply(); });
    const backwards = down.point.element === end.element
      ? down.point.boundary.offset > end.boundary.offset
      : down.point.element.compareDocumentPosition(end.element) & Node.DOCUMENT_POSITION_PRECEDING;
    return backwards
      ? { start: end.boundary, end: down.point.boundary }
      : { start: down.point.boundary, end: end.boundary };
  }
  return {
    start(event: PointerEvent<HTMLElement>) {
      cancel();
      if (event.button !== 0 || event.pointerType !== "mouse" || event.shiftKey || event.altKey || event.ctrlKey || event.metaKey) return;
      const point = textAtPointer(event);
      if (point) origin.current = { point, id: event.pointerId, revision, extended: false };
    },
    move(event: PointerEvent<HTMLElement>) {
      if (!(event.buttons & 1)) return cancel();
      if (extend(event) === null) cancel();
    },
    preventNativeDrag(event: MouseEvent<HTMLElement>) {
      if (origin.current?.extended && (event.buttons & 1)) event.preventDefault();
    },
    keepContextSelection(event: MouseEvent<HTMLElement>) {
      if (event.button !== 2 && !(event.button === 0 && event.ctrlKey)) return;
      const selection = window.getSelection();
      if (!selection?.rangeCount || selection.isCollapsed || host(selection.anchorNode) === host(selection.focusNode)) return;
      const point = textAtPointer(event);
      if (!point) return;
      const cursor = scalarBoundaryAtOffset(point.element, point.boundary.offset);
      if (cursor && selection.getRangeAt(0).isPointInRange(cursor.node, cursor.offset)) event.preventDefault();
    },
    cancel,
    finish(event: PointerEvent<HTMLElement>) {
      const range = extend(event);
      cancel();
      return range;
    },
  };
}
