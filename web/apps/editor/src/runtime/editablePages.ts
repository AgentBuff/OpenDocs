import { parityBlank } from "./sectionLayout.js";
import type {
  SectionBreak,
  ArtifactPageSetup,
  PageColumns,
} from "@open-office/schema/artifact";
import type { BlockProjectionStore } from "../store/blockProjectionStore.js";
import { columnCount, columnWeights } from "./pageAppearance.js";
import { DEFAULT_PAGE_SETUP } from "../chrome/PageSetupPanel.js";

export const pageGap = 20;
const px = 96 / 72;
interface Section {
  appearance?: { columns?: PageColumns } | null;
  breakType?: SectionBreak;
  columnStarts?: ReadonlySet<string>;
  fullWidth?: ReadonlySet<string>;
  pageSetup: ArtifactPageSetup | null;
  rootBlockIds: readonly string[];
}

export function pageColumns(width: number, layout: PageColumns) {
  const count = columnCount(layout);
  const gutter = typeof layout === "object" ? Math.min(width/4,layout.custom.gapTwips/15) : count === 3 ? 22 : 28;
  const available = Math.max(count, width - (count - 1) * gutter);
  const weights = columnWeights(layout);
  let left = 0;
  return weights.map((weight) => {
    const column = { left, width: weight * available };
    left += column.width + gutter;
    return column;
  });
}

// Editing keeps each root in its one mounted slot. Moving a DOM subtree to
// another page would interrupt composition and invalidate native selections.
// Only the print projection splits a single long block across physical sheets.
export function placeBlocks(
  count: number,
  columns: number,
  capacity: number,
  advance: number,
  height: (
    index: number,
    column: number,
    beside?: { index: number; remaining: number },
  ) => number,
  forced: (index: number) => boolean,
  wrap?: (index: number, column: number) => "frame" | "text" | undefined,
  keepNext?: (index: number) => boolean,
  columnBreak?: (index: number) => boolean,
  blankFirst = false,
  fullWidth?: (index: number) => boolean,
) {
  const positions: { top: number; column: number; page: number }[] = [];
  const ends: number[] = [];
  let floor = 0, deepest = 0;
  let top = 0,
    column = 0,
    used = 0,
    extent = capacity;
  // A floating frame occupies vertical space until adjacent paragraphs have
  // consumed its height. A new column or an incompatible block clears the run.
  let frame: { index: number; bottom: number } | undefined;
  function finish() {
    frame = undefined;
    floor = deepest = 0;
    ends.push(top + extent);
    top += extent + advance;
    column = 0;
    used = 0;
    extent = capacity;
  }
  // Editing cannot split a block. Measure a linked run at its destination
  // width before moving it. A forced break or a floating object ends the run.
  function groupEnd(first: number, target: number, remaining: number) {
    for (let i = first; ; i++) {
      if (wrap?.(i, target) === "frame") return i - 1;
      remaining -= height(i, target);
      if (remaining < -0.05) return -1;
      if (i + 1 === count || !keepNext?.(i) || forced(i + 1) || columnBreak?.(i + 1) || fullWidth?.(i + 1)) return i;
    }
  }
  if (blankFirst) finish();
  let linkedThrough = -1;
  for (let i = 0; i < count; i++) {
    const pageBreak = i > 0 && forced(i);
    if (pageBreak) finish();
    if (fullWidth?.(i)) {
      // A spanning block clears both the left and right columns, including
      // floats. All following columns start below the same baseline.
      frame = undefined;
      const size = height(i, 0);
      if (deepest && deepest + size > capacity + 0.05) finish();
      positions.push({top: top + deepest, column:0, page:ends.length});
      deepest += size;
      floor = used = deepest;
      column = 0;
      extent = Math.max(extent, deepest);
      continue;
    }
    if (i && !pageBreak && columnBreak?.(i)) {
      if (column + 1 >= columns) finish();
      else { frame = undefined; column++; used = floor; }
    }
    let kind = wrap?.(i, column);
    if (frame && (kind !== "text" || used >= frame.bottom)) {
      used = Math.max(frame.bottom, used);
      frame = undefined;
    }
    let size = height(
      i,
      column,
      frame && { index: frame.index, remaining: frame.bottom - used },
    );
    let moveGroup = false;
    if (!frame && kind !== "frame" && i > linkedThrough && i + 1 < count && keepNext?.(i) && !forced(i + 1) && !columnBreak?.(i + 1) && !fullWidth?.(i + 1)) {
      linkedThrough = groupEnd(i, column, capacity - used);
      if (linkedThrough < i && used > 0) {
        linkedThrough = groupEnd(i, (column + 1) % columns, column + 1 < columns ? capacity - floor : capacity);
        moveGroup = linkedThrough > i;
        // A probe in a differently sized column can change the slot width.
        if (!moveGroup && columns > 1) size = height(i, column);
      }
    }
    if (moveGroup || ((used > 0 || frame) && used + size > capacity + 0.05)) {
      const remeasure = !!frame || columns > 1;
      frame = undefined;
      if (column + 1 < columns) {
        column++;
        used = floor;
      } else {
        finish();
      }
      kind = wrap?.(i, column);
      if (remeasure) size = height(i, column);
      if (floor && used + size > capacity + 0.05) {
        finish();
        kind = wrap?.(i, column);
        size = height(i, column);
      }
    }
    positions.push({ top: top + used, column, page: ends.length });
    deepest = Math.max(deepest, used + size);
    extent = Math.max(extent, deepest);
    if (kind === "frame") frame = { index: i, bottom: used + size };
    else used += size;
  }
  ends.push(top + extent);
  return { positions, ends };
}

function style(el: HTMLElement, name: string, number: number) {
  const value = number.toFixed(3) + "px";
  if (el.style.getPropertyValue(name) !== value)
    el.style.setProperty(name, value);
}

// Keep one DOM slot per block. Inline floats on the paragraph's *outer*
// frame preserve native text selections and never enter the editable DOM.
function wrapLayout(
  list: HTMLElement[],
  scale: number,
  store: BlockProjectionStore,
) {
  const frames = new Map<number, { side: string; width: number }>();
  return {
    kind(i: number) {
      const slot = list[i]!;
      const b = store.getBlock(slot.dataset.virtualBlockId!);
      const picture = b?.data.type === "image" && b.data.data.placement.wrapSide && !b.children.length;
      if (picture || (b?.data.type === "extension" && b.data.data.typeId === "oo.shape")) {
        const card = slot.querySelector<HTMLElement>("[data-frame-wrap]");
        const drawing = picture ? card : card?.querySelector(".shape-frame");
        if (
          card &&
          drawing &&
          card.closest("[data-block-id]")?.getAttribute("data-block-id") ===
            slot.dataset.virtualBlockId
        ) {
          const indent = b?.data.type === "image" && b.data.data.placement.wrapSide === "left" ? Math.max(0, b.data.data.placement.offsetX) : 0;
          const width = drawing.getBoundingClientRect().width / scale + indent + 12;
          // Leave four full-width Chinese characters and the block gutter.
          if (width + 96 <= slot.clientWidth) {
            frames.set(i, { width, side: card.dataset.frameWrap! });
            return "frame" as const;
          }
        }
      }
      if (
        b?.kind.type === "paragraph" &&
        !b.presentation.list &&
        !b.children.length &&
        !b.presentation.pageBreakBefore &&
        !b.presentation.indentStart &&
        !b.presentation.indentEnd
      )
        return "text" as const;
    },
    measure(i: number, beside?: { index: number; remaining: number }) {
      const slot = list[i]!;
      const f = beside && frames.get(beside.index);
      if (f && beside) {
        if (slot.dataset.besideFrame !== f.side)
          slot.dataset.besideFrame = f.side;
        style(slot, "--frame-gap", f.width);
        style(slot, "--frame-remaining", beside.remaining);
        // A grid cell includes its floats in its intrinsic height. Cap the
        // spacer at the actual lines so short paragraphs share one frame.
        const content = slot.querySelector(".block-row__content-frame");
        if (content) {
          const height = content.getBoundingClientRect().height / scale;
          if (height < beside.remaining)
            style(slot, "--frame-remaining", height);
        }
      } else if (slot.dataset.besideFrame) {
        clearWrap(slot);
      }
      return slot.getBoundingClientRect().height / scale;
    },
  };
}

export function observeContinuousWrap(
  stage: HTMLElement,
  store: BlockProjectionStore,
  zoom: number,
) {
  if (!stage.querySelector("[data-frame-wrap]")) return;
  const scale = zoom / 100;
  const groups = Array.from(
    stage.querySelectorAll<HTMLElement>(
      ".block-editor__page-body:not(.page-column-grid), .page-column-grid > div",
    ),
    (body) =>
      Array.from(
        body.querySelectorAll<HTMLElement>(":scope > [data-virtual-block-id]"),
      ),
  );
  const measure = () => {
    for (const list of groups) {
      if (!list.length) continue;
      const layout = wrapLayout(list, scale, store);
      const sizes: number[] = [];
      const { positions } = placeBlocks(
        list.length,
        1,
        Infinity,
        0,
        (i, _, beside) => (sizes[i] = layout.measure(i, beside)),
        () => false,
        layout.kind,
      );
      let bottom = 0,
        extent = 0;
      positions.forEach(({ top }, i) => {
        const slot = list[i]!;
        if (top !== bottom || slot.style.marginTop)
          style(slot, "margin-top", top - bottom);
        bottom = top + sizes[i]!;
        extent = Math.max(extent, bottom);
      });
      const last = list.at(-1)!;
      if (extent > bottom || last.style.marginBottom)
        style(last, "margin-bottom", extent - bottom);
    }
  };
  measure();
  const observer = new ResizeObserver(measure);
  for (const slot of groups.flat()) observer.observe(slot);
  return () => {
    observer.disconnect();
    for (const slot of groups.flat()) {
      slot.style.removeProperty("margin-top");
      slot.style.removeProperty("margin-bottom");
      clearWrap(slot);
    }
  };
}

function clearWrap(slot: HTMLElement) {
  delete slot.dataset.besideFrame;
  slot.style.removeProperty("--frame-gap");
  slot.style.removeProperty("--frame-remaining");
}

export type DividerGap = { page: number; top: number; bottom: number };

export function dividerSegments(gaps: readonly DividerGap[], page: number, extent: number) {
  const parts: { top: number; height: number }[] = [];
  let start = 0;
  for (const gap of gaps) {
    if (gap.page !== page) continue;
    if (gap.top > start) parts.push({top:start, height:gap.top-start});
    start = Math.max(start, gap.bottom);
  }
  if (extent > start) parts.push({top:start, height:extent-start});
  return parts;
}

export function observeEditablePages(
  stage: HTMLElement,
  sections: readonly Section[],
  defaultLayout: PageColumns,
  store: BlockProjectionStore,
  zoom: number,
  onEdges: (edges: number[][], gaps: DividerGap[][]) => void,
) {
  const scale = zoom / 100;
  const sheets = Array.from(
    stage.querySelectorAll<HTMLElement>(":scope > .block-editor__page"),
  );
  const bodies = sheets.map((s) =>
    s.querySelector<HTMLElement>(":scope > .block-editor__page-body")!,
  );
  const slots = bodies.map((body) =>
    Array.from(body.querySelectorAll<HTMLElement>("[data-virtual-block-id]")),
  );
  let previous: number[][] | undefined;
  let previousGaps = "";
  const measure = () => {
    let page = 1;
    const edges: number[][] = [];
    const gaps: DividerGap[][] = [];
    sections.forEach((section, index) => {
      const body = bodies[index]!,
        list = slots[index]!;
      const setup = section.pageSetup ?? DEFAULT_PAGE_SETUP;
      const capacity = Math.max(
        1,
        (setup.height - setup.marginTop - setup.marginBottom) * px,
      );
      const layout = section.appearance?.columns ?? defaultLayout;
      const width = body.getBoundingClientRect().width / scale;
      const columns = pageColumns(width, layout);
      const fullWidth = (i: number) => section.fullWidth?.has(section.rootBlockIds[i]!) ?? false;
      const advance = pageGap + (setup.marginBottom + setup.marginTop) * px;
      // Batch reads for stable column widths, including virtual placeholders.
      if (typeof layout === "string" && layout !== "left" && layout !== "right")
        for (const [i, slot] of list.entries()) style(slot, "--slot-width", fullWidth(i) ? width : columns[0]!.width);
      const flow = body.querySelector("[data-frame-wrap]")
        ? wrapLayout(list, scale, store)
        : null;
      const { positions, ends } = placeBlocks(
        list.length,
        columns.length,
        capacity,
        advance,
        (i, c, beside) => {
          const slot = list[i]!;
          style(slot, "--slot-width", fullWidth(i) ? width : columns[c]!.width);
          return flow
            ? flow.measure(i, beside)
            : slot.getBoundingClientRect().height / scale;
        },
        (i) =>
          store.getBlock(section.rootBlockIds[i]!)?.presentation
            .pageBreakBefore === true,
        flow
          ? (i, c) => {
              // Unequal columns must resolve the drawing width in its new column.
              if (typeof layout === "object" || layout === "left" || layout === "right")
                style(list[i]!, "--slot-width", columns[c]!.width);
              return flow.kind(i);
            }
          : undefined,
        (i) => store.getBlock(section.rootBlockIds[i]!)?.presentation.keepNext === true,
        i => section.columnStarts?.has(section.rootBlockIds[i]!) ?? false,
        parityBlank(section.breakType, page),
        fullWidth,
      );
      const sectionGaps: DividerGap[] = [];
      gaps.push(sectionGaps);
      positions.forEach((pos, i) => {
        const slot = list[i]!;
        if (typeof layout === "object" && layout.custom.separator && fullWidth(i)) {
          const top = pos.top - (pos.page ? ends[pos.page-1]! + advance : 0);
          sectionGaps.push({page:pos.page, top, bottom:top + slot.getBoundingClientRect().height / scale});
        }
        style(slot, "--slot-left", columns[pos.column]!.left);
        style(slot, "--slot-top", pos.top);
        const number = String(page + pos.page);
        if (slot.dataset.sheet !== number) slot.dataset.sheet = number;
      });
      style(body, "--flow-height", ends.at(-1)!);
      edges.push(
        ends.map((end) => end + (setup.marginTop + setup.marginBottom) * px),
      );
      page += ends.length;
    });
    stage.dataset.sheetCount = String(page - 1);
    const key = JSON.stringify(gaps);
    if (
      !previous || key !== previousGaps || previous.length !== edges.length ||
      edges.some(
        (row, i) =>
          row.length !== previous![i]!.length ||
          row.some((edge, j) => edge !== previous![i]![j]),
      )
    ) {
      previous = edges;
      previousGaps = key;
      onEdges(edges, gaps);
    }
  };
  measure();
  let frame = 0;
  const observer = new ResizeObserver(() => {
    if (!frame)
      frame = requestAnimationFrame(() => {
        frame = 0;
        measure();
      });
  });
  for (const item of [...bodies, ...slots.flat()]) observer.observe(item);
  return () => {
    observer.disconnect();
    cancelAnimationFrame(frame);
    delete stage.dataset.sheetCount;
    for (const el of [...bodies, ...slots.flat()]) {
      delete el.dataset.sheet;
      clearWrap(el);
      for (const key of [
        "--flow-height",
        "--slot-width",
        "--slot-left",
        "--slot-top",
      ])
        el.style.removeProperty(key);
    }
  };
}

/** Read only the sheet boundaries assigned by observeEditablePages, including virtual slots. */
export function editablePageGroups(root: HTMLElement | null): string[][] {
  const stage = root?.querySelector<HTMLElement>(
    '.block-editor__stage[data-layout-mode="paged"]',
  );
  if (!stage?.dataset.sheetCount) return [];
  const pages: string[][] = [];
  for (const slot of stage.querySelectorAll<HTMLElement>(
    "[data-virtual-block-id]",
  )) {
    const page = Number(slot.dataset.sheet);
    const id = slot.dataset.virtualBlockId;
    if (!id || (page !== pages.length && page !== pages.length + 1) || page < 1)
      return [];
    if (page > pages.length) pages.push([]);
    pages[page - 1]!.push(id);
  }
  return pages.length === Number(stage.dataset.sheetCount) ? pages : [];
}

export function samePageGroups(before: string[][], after: string[][]): boolean {
  return before.length === after.length && before.every((page, i) =>
    page.length === after[i]!.length && page.every((id, j) => id === after[i]![j]),
  );
}
