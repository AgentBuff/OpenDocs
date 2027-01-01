import { useLayoutEffect, useMemo, useRef, useState, type KeyboardEvent, type PointerEvent } from "react";
import { columnToLetters, rangeRef, type CellCoordinate } from "@open-office/spreadsheet-ui";
import type { GridRange } from "@open-office/schema/artifact";
import { rangeEditor, referenceAxis, tokenAt, type Extent, type Grip } from "./formulaRangeEdit.js";
import { canAppendReference, canPoint, cycleReference, referenceHighlights, sheetPrefix } from "./formulaReferences.js";

import type { GridTravel } from "./gridNavigation.js";
import { MAX_COLUMNS, MAX_ROWS } from "./sheetDimensions.js";

const hiddenReference = "引用范围包含不可见的单元格，已保留原公式";
type Axis = "row" | "column" | "cell";
type Pick = {
  axis: Axis;
  focus: CellCoordinate;
  lock: number;
  field: HTMLInputElement;
  anchor: CellCoordinate;
  prefix: string;
  suffix: string;
  value: string;
  gesture?: {
    id: number; original: string; start: number; end: number; previous: Pick | null;
    invalid: boolean;
  };
  source: string;
};

function isFormulaField(field: EventTarget | null, value: string): field is HTMLInputElement {
  return field instanceof HTMLInputElement && !field.readOnly && field.value === value &&
    field.matches(".ss-grid__editor,.ss__formula-input");
}

function coordinate(node: Element | null) {
  const target = node?.closest<HTMLElement>("[data-cell]");
  const key = target?.dataset.cell;
  if (!key || target.dataset.access === "hidden") return null;
  const [row, column] = key.split(":").map(Number);
  return { row, column };
}

// An inline editor may cover blank cells to the right. During reference
// picking, hit-test the original cell boundaries, including while dragging.
function gridTarget(node: Element | null, x: number, y: number) {
  if (!node?.matches(".ss-grid__editor")) return node;
  const owner = node.closest("[data-cell]");
  if (!owner || x < owner.getBoundingClientRect().right) return node;
  const grid = owner.closest(".ss-grid");
  return document.elementsFromPoint(x,y).find(element => element !== owner &&
    element.matches("[data-cell]") && element.closest(".ss-grid") === grid) ?? node;
}

// Keep point mode above the grid so switching source sheets cannot change the
// formula's destination, or lose the part of the expression being replaced.
export function useFormulaPointing(
  value: string | undefined,
  change: (text: string) => void,
  destination: { id: string; name: string } | null,
  origin: CellCoordinate,
  travel: GridTravel,
  visible: (range: GridRange) => boolean,
  source: { id: string; name: string } | undefined,
  notify: (message: string) => void,
) {
  const pick = useRef<Pick | null>(null);
  const formula = !!value?.trimStart().startsWith("=");
  const [textMode, setTextMode] = useState(false);
  useLayoutEffect(() => {
    if (!formula) setTextMode(false);
  }, [formula]);
  const drag = useRef<{
    pointer: number; field: HTMLInputElement; value: string; source: string;
    axis: Axis; from: number; suffix: string; original: string; start: number; end: number;
    edit: ReturnType<typeof rangeEditor>;
  } | null>(null);
  const frame = useRef<number>();
  function stopScroll() {
    if (frame.current !== undefined) cancelAnimationFrame(frame.current);
    frame.current = undefined;
  }
  useLayoutEffect(() => stopScroll, [source?.id]);
  const [highlight, setHighlight] = useState<GridRange | null>(null);
  const sourceId = source?.id ?? "";
  const sheet = source ?? destination;
  const highlights = useMemo(() => sheet ? referenceHighlights(value, sheet, !source) : [],
    [sheet?.name, sheet?.id, value, sourceId]);
  const [reveal, setReveal] = useState<CellCoordinate | null>(null);
  useLayoutEffect(() => {
    if (drag.current && (drag.current.value !== value || drag.current.source !== sourceId)) {
      drag.current = null;
      stopScroll();
      setHighlight(null);
    }
    if (pick.current && (pick.current.value !== value ||
        (pick.current.gesture && pick.current.source !== sourceId))) {
      stopScroll();
      pick.current = null;
      setHighlight(null);
      setReveal(null);
    }
  }, [value, sourceId]);

  function target(element: HTMLElement, grip = false, modifier = false) {
    const field = document.activeElement;
    if (!value || !isFormulaField(field, value) || !element.closest(".ss")?.contains(field)) return null;
    const start = field.selectionStart ?? value.length, end = field.selectionEnd ?? start;
    const last = pick.current;
    const replace = last && last.field === field && value === last.value && start === end &&
      end === value.length - last.suffix.length ? last : null;
    const append = modifier && start === end && canAppendReference(value, start);
    return grip || append || replace || canPoint(value, start, end)
      ? { field, start, end, replace: append ? null : replace, append } : null;
  }

  // Moving from the inline editor to the persistent formula bar keeps the
  // caret, even inside an argument with other arguments to its right.
  const transfer = useRef<{ field: HTMLInputElement; start: number; end: number } | null>(null);
  function prepareSheet(element: HTMLElement, bar: HTMLInputElement | null) {
    const edit = target(element);
    if (!edit || !bar) return false;
    transfer.current = { field: bar, start: edit.start, end: edit.end };
    if (edit.replace) edit.replace.field = bar;
    return true;
  }
  useLayoutEffect(() => {
    const next = transfer.current;
    if (!next) return;
    transfer.current = null;
    next.field.focus({ preventScroll: true });
    next.field.setSelectionRange(next.start, next.end);
  });

  function keyDown(event: KeyboardEvent<HTMLElement>) {
    if (event.altKey || event.nativeEvent.isComposing || !value) return;
    if (event.key === "F2" && formula && !event.ctrlKey && !event.metaKey && !event.shiftKey) {
      if (!isFormulaField(event.target, value)) return;
      event.preventDefault();
      event.stopPropagation();
      if (!event.repeat) setTextMode(mode => !mode);
      return;
    }
    if (event.key.startsWith("Arrow")) {
      if (textMode) return;
      const edit = target(event.currentTarget);
      if (!edit || edit.start !== edit.end) return;
      const prior = edit.replace?.source === sourceId ? edit.replace : null;
      const from = prior?.focus ?? origin;
      const direction = event.key === "ArrowLeft" ? "left" : event.key === "ArrowRight" ? "right"
        : event.key === "ArrowUp" ? "up" : "down";
      const focus = travel(from,direction,event.ctrlKey || event.metaKey);
      event.preventDefault();
      event.stopPropagation();
      const p: Pick = {
        axis: prior?.axis ?? "cell", focus, lock: prior?.lock ?? 0,
        anchor: event.shiftKey && prior ? prior.anchor : focus,
        field: edit.field, source: sourceId, value,
        prefix: edit.replace?.prefix ?? value.slice(0, edit.start),
        suffix: edit.replace?.suffix ?? value.slice(edit.end),
      };
      if (update(p, focus)) {
        pick.current = p;
        setReveal(focus);
      }
      return;
    }
    if (event.key !== "F4" || event.shiftKey || event.ctrlKey || event.metaKey) return;
    const field = event.target;
    if (!isFormulaField(field, value)) return;
    const next = cycleReference(value, field.selectionStart ?? 0, field.selectionEnd ?? 0);
    if (!next) return;
    event.preventDefault();
    event.stopPropagation();
    const last = pick.current;
    if (last?.field === field && last.value === value && next.start === next.end &&
        field.selectionStart === value.length - last.suffix.length) {
      last.value = next.value;
      last.lock = (last.lock + 1) % (last.axis === "cell" ? 4 : 2);
    }
    field.value = next.value;
    field.setSelectionRange(next.start, next.end);
    if (next.end === next.value.length) field.scrollLeft = field.scrollWidth;
    change(next.value);
  }

  const update = (p: Pick, focus: CellCoordinate) => {
    const { anchor, field, prefix, suffix } = p;
    const range = {
      startRow: Math.min(anchor.row, focus.row), endRow: Math.max(anchor.row, focus.row),
      startColumn: Math.min(anchor.column, focus.column), endColumn: Math.max(anchor.column, focus.column),
    };
    let token = rangeRef(range);
    if (p.axis === "column") {
      token = columnToLetters(range.startColumn) + ":" + columnToLetters(range.endColumn);
      range.startRow = 0; range.endRow = MAX_ROWS - 1;
    } else if (p.axis === "row") {
      token = (range.startRow + 1) + ":" + (range.endRow + 1);
      range.startColumn = 0; range.endColumn = MAX_COLUMNS - 1;
    }
    if (!visible(range)) return false;
    p.focus = focus;
    for (let i = 0; i < p.lock; i++) {
      const next = cycleReference("=" + token, token.length + 1, token.length + 1);
      if (next) token = next.value.slice(1);
    }
    const text = (source ? sheetPrefix(source.name) : "") + token;
    const next = prefix + text + suffix;
    if (next !== field.value) {
      // A new argument adds a comma before the selected address. The suffix
      // may itself begin with a comma, so compute offsets from its length.
      const end = field.value.length - suffix.length;
      const start = Math.min(prefix.length, end);
      field.setRangeText(prefix.slice(start) + text, start, end, "end");
      // Programmatic range replacement does not scroll the text like typing.
      // Once the editor reaches a neighbour, keep the new reference visible.
      if (!suffix) field.scrollLeft = field.scrollWidth;
      change(next);
    }
    p.value = next;
    setHighlight(prev => prev && prev.startRow === range.startRow && prev.endRow === range.endRow &&
      prev.startColumn === range.startColumn && prev.endColumn === range.endColumn ? prev : range);
    return true;
  };
  // Preserve the entire draft (including a selection or an appended comma)
  // until release. Returning to visible cells can resume the same gesture.
  function restorePick(p: Pick) {
    const before = p.gesture;
    if (!before) return;
    if (p.value !== before.original) {
      p.value = before.original;
      p.field.value = before.original;
      change(before.original);
    }
    p.field.setSelectionRange(before.start, before.end);
    setHighlight(null);
  }
  function underGrip(grid: HTMLDivElement, x: number, y: number) {
    const node = document.elementsFromPoint(x, y).find(item => item.matches("[data-cell]") && grid.contains(item));
    return coordinate(node ?? null);
  }
  function start(event: PointerEvent<HTMLDivElement>, bounds: Extent) {
    if (!value || event.button !== 0 || !event.isPrimary) return;
    const grip = (event.target as HTMLElement).dataset.refGrip as Grip | undefined;
    const edit = target(event.currentTarget, !!grip, event.ctrlKey || event.metaKey);
    if (!edit) return;
    if (grip) {
      event.preventDefault();
      event.stopPropagation();
      const index = Number((event.target as HTMLElement).dataset.refIndex);
      const item = highlights[index];
      const down = underGrip(event.currentTarget, event.clientX, event.clientY);
      if (!item || !down || !visible(item.range)) return;
      const token = tokenAt(item.tokens, edit.start, edit.end);
      stopScroll();
      pick.current = null;
      setHighlight(null);
      setReveal(null);
      drag.current = {
        pointer: event.pointerId, field: edit.field, value, original: value, source: sourceId,
        axis: referenceAxis(token.text), from: token.index, suffix: value.slice(token.index + token.text.length),
        start: edit.start, end: edit.end, edit: rangeEditor(token.text, item.range, grip, down, bounds),
      };
      event.currentTarget.setPointerCapture(event.pointerId);
      return;
    }
    const node = gridTarget(event.target as Element,event.clientX,event.clientY);
    if (!node || edit.field === node) return;
    const col = node.closest<HTMLElement>(".ss-grid__colhead-cell");
    const row = node.closest<HTMLElement>(".ss-grid__rowhead-cell");
    if ((col || row) && node.closest("button,.ss-grid__col-resize,.ss-grid__row-resize")) return;
    const axis: Axis = col ? "column" : row ? "row" : "cell";
    const cell = col ? { row: 0, column: Number(col.dataset.col) } :
      row ? { row: Number(row.dataset.row), column: 0 } : coordinate(node);
    if (!cell) {
      if (node.closest('[data-access="hidden"]')) {
        event.preventDefault();
        event.stopPropagation();
        notify(hiddenReference);
      }
      return;
    }
    event.preventDefault();
    event.stopPropagation();
    event.currentTarget.setPointerCapture(event.pointerId);
    const { field, start, end, replace } = edit;
    const p: Pick = {
      field, value, source: sourceId,
      gesture: { id: event.pointerId, original: value, start, end, previous: pick.current, invalid: false },
      axis, focus: cell, lock: replace?.axis === axis ? replace.lock : 0,
      anchor: replace && replace.axis === axis && replace.source === sourceId && event.shiftKey ? replace.anchor : cell,
      prefix: replace ? replace.prefix : value.slice(0, start) + (edit.append ? "," : ""),
      suffix: replace ? replace.suffix : value.slice(end),
    };
    stopScroll();
    if (update(p, cell)) pick.current = p;
    else notify(hiddenReference);
  }
  function move(event: PointerEvent<HTMLDivElement>, viewport: HTMLDivElement | null) {
    const resizing = drag.current;
    const p = resizing ?? pick.current;
    const pointer = resizing?.pointer ?? pick.current?.gesture?.id;
    if (!viewport || !p || pointer !== event.pointerId || p.source !== sourceId) return;
    stopScroll();
    const { currentTarget: grid, clientX, clientY } = event;
    // Pointer capture sends movement to the grid. Hit-test again as the virtual
    // rows move under a stationary pointer, including when it leaves the grid.
    function tick() {
      frame.current = undefined;
      if (!viewport || !p || p !== (drag.current ?? pick.current) || (!resizing && !pick.current?.gesture) ||
          !grid.isConnected || p.field !== document.activeElement || p.field.readOnly || p.field.value !== p.value) return;
      const rect = viewport.getBoundingClientRect();
      const right = rect.left + viewport.clientWidth, bottom = rect.top + viewport.clientHeight;
      const x = Math.max(rect.left + 1, Math.min(clientX, right - 2));
      const y = Math.max(rect.top + 1, Math.min(clientY, bottom - 2));
      if (resizing) {
        const cell = underGrip(grid, x, y);
        const preview = cell && resizing.edit(cell);
        const { field, from, suffix, original } = resizing;
        // An invalid destination must not leave a partially dragged reference
        // pointing at the last visible row on the way to a hidden row.
        const allowed = preview && visible(preview.range);
        const text = allowed ? preview.text : original.slice(from, original.length - suffix.length);
        const next = original.slice(0, from) + text + suffix;
        if (next !== field.value) {
          field.setRangeText(text, from, field.value.length - suffix.length, "end");
          const caret = next.length - suffix.length;
          if (allowed) field.setSelectionRange(caret, caret);
          else field.setSelectionRange(resizing.start, resizing.end);
          resizing.value = next;
          change(next);
          setHighlight(allowed ? preview.range : null);
        }
      } else if (pick.current?.gesture) {
        const current = pick.current;
        const node = gridTarget(document.elementFromPoint(x, y),x,y);
        const cell = node?.closest("[data-ref-grip]") ? underGrip(grid, x, y) : coordinate(node);
        if (grid.contains(node) && (cell || node?.closest('[data-access="hidden"],[data-ref-grip]'))) {
          const before = pick.current.gesture;
          before.invalid = !cell || !update(current, cell);
          if (before.invalid) restorePick(current);
        }
      }
      const dx = p.axis === "row" ? 0 : clientX < rect.left + 8 ? -1 : clientX > right - 8 ? 1 : 0;
      const dy = p.axis === "column" ? 0 : clientY < rect.top + 8 ? -1 : clientY > bottom - 8 ? 1 : 0;
      if (!dx && !dy) return;
      const { scrollLeft, scrollTop } = viewport;
      viewport.scrollBy(dx * 16, dy * 10);
      if (scrollTop !== viewport.scrollTop || scrollLeft !== viewport.scrollLeft)
        frame.current = requestAnimationFrame(tick);
    }
    tick();
  }
  function end(event: PointerEvent<HTMLDivElement>) {
    // A first-writer claim can hide the preview after the last pointermove.
    // Recheck at release, even if the pointer did not move again.
    const hidden = highlight && !visible(highlight);
    const d = drag.current;
    if (d?.pointer === event.pointerId) {
      drag.current = null;
      stopScroll();
      setHighlight(null);
      if ((hidden || event.type !== "pointerup") && d.source === sourceId && d.field === document.activeElement &&
          isFormulaField(d.field, d.value) && d.value !== d.original) {
        d.field.value = d.original;
        d.field.setSelectionRange(d.start, d.end);
        change(d.original);
        if (hidden && event.type === "pointerup") notify(hiddenReference);
      }
    }
    const p = pick.current;
    if (p?.gesture?.id === event.pointerId) {
      stopScroll();
      const before = p.gesture;
      if (p.field !== document.activeElement || !isFormulaField(p.field, p.value) || p.source !== sourceId) {
        pick.current = null;
        setHighlight(null);
        return;
      }
      if (before.invalid || hidden || event.type !== "pointerup") {
        restorePick(p);
        pick.current = before.previous;
        if (event.type === "pointerup") notify(hiddenReference);
        return;
      }
      p.gesture = undefined;
      // Chromium may reset the caret between a modified pointerdown and
      // pointerup. Resume keyboard expansion just before the original suffix.
      const caret = p.value.length - p.suffix.length;
      p.field.setSelectionRange(caret, caret);
    }
  }
  return { start, move, end, formula, textMode, highlights: highlights.flatMap((item, index) => visible(item.range) ? [{...item, index}] : []),
    reveal: pick.current?.source === sourceId ? reveal : null,
    highlight: (drag.current ?? pick.current)?.source === sourceId && highlight && visible(highlight) ? highlight : null,
    prepareSheet, keyDown };
}
