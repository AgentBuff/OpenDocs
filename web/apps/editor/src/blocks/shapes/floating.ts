import type {
  DocumentCommand,
  DocumentModel,
} from "@open-office/schema/artifact";
import { sectionFrames } from "./connections.js";

export type Floating = {
  x: number;
  y: number;
  order: number;
  behind: boolean;
  relativeH: "column" | "margin" | "page" | "character";
  relativeV: "paragraph" | "margin" | "page" | "line";
  alignH?: "left" | "center" | "right";
  alignV?: "top" | "center" | "bottom";
};
export function signedOffset(v: unknown) {
  return typeof v === "number" && Number.isFinite(v)
    ? Math.min(8192, Math.max(-8192, Math.round(v)))
    : 0;
}
export function floating(raw: Record<string, unknown>): Floating | null {
  const value = raw.floating;
  if (
    !value ||
    typeof value !== "object" ||
    Array.isArray(value) ||
    Array.isArray(raw.groupMembers) ||
    raw.wrapSide === "left" ||
    raw.wrapSide === "right"
  )
    return null;
  const v = value as Record<string, unknown>;
  return {
    x: signedOffset(v.x),
    y: signedOffset(v.y),
    order:
      typeof v.order === "number" && Number.isInteger(v.order)
        ? Math.min(4294967295, Math.max(0, v.order))
        : 0,
    behind: v.behind === true,
    relativeH:
      v.relativeH === "page" ||
      v.relativeH === "margin" ||
      v.relativeH === "character"
        ? v.relativeH
        : "column",
    relativeV:
      v.relativeV === "page" ||
      v.relativeV === "margin" ||
      v.relativeV === "line"
        ? v.relativeV
        : "paragraph",
    ...(v.alignH === "center" || v.alignH === "right" || v.alignH === "left"
      ? { alignH: v.alignH }
      : {}),
    ...(v.alignV === "top" || v.alignV === "bottom" || v.alignV === "center"
      ? { alignV: v.alignV }
      : {}),
  };
}

export function zIndex(f: Floating) {
  const order = Math.min(2147483000, f.order);
  return f.behind ? order - 2147483001 : order + 5;
}

export function floatingFrames(model: DocumentModel, id: string) {
  return [...sectionFrames(model, id)]
    .flatMap(([key, raw]) => {
      const frame = floating(raw);
      return frame ? [{ key, raw, frame }] : [];
    })
    .sort(
      (a, b) =>
        Number(b.frame.behind) - Number(a.frame.behind) ||
        a.frame.order - b.frame.order,
    );
}
export type LayerMove = "raise" | "lower" | "first" | "last";

export function changeLayer(
  model: DocumentModel,
  id: string,
  expected: Floating,
  move: LayerMove,
): DocumentCommand[] {
  const list = floatingFrames(model, id).filter(
    (row) => row.frame.behind === expected.behind,
  );
  const i = list.findIndex((row) => row.key === id);
  const row = list[i];
  if (!row || JSON.stringify(expected) !== JSON.stringify(row.frame))
    throw new Error("位置已被修改，请重新选择对象。");
  const dest =
    move === "raise"
      ? i + 1
      : move === "lower"
        ? i - 1
        : move === "first"
          ? list.length - 1
          : 0;
  if (dest < 0 || dest >= list.length || dest === i) return [];
  list.splice(i, 1);
  list.splice(dest, 0, row);
  // Equal heights from Word are ordered by document order. Normalize only
  // on an explicit stacking operation, in a single undoable batch.
  return list.flatMap(({ key, raw, frame }, index) =>
    frame.order === index + 1
      ? []
      : [
          {
            type: "setExtensionData",
            blockId: key,
            data: {
              typeId: "oo.shape",
              raw: { ...raw, floating: { ...frame, order: index + 1 } },
            },
          },
        ],
  );
}

export type Area = { left: number; top: number; width: number; height: number };
export function anchorOffset(
  f: Floating,
  w: number,
  h: number,
  column: Area,
  margin: Area,
  paper: Area,
) {
  const a =
    f.relativeH === "page" ? paper : f.relativeH === "margin" ? margin : column;
  const b =
    f.relativeV === "page" ? paper : f.relativeV === "margin" ? margin : column;
  const x =
    f.alignH === "right"
      ? a.width - w
      : f.alignH === "center"
        ? (a.width - w) / 2
        : f.alignH === "left"
          ? 0
          : f.x;
  const y =
    f.alignV === "bottom"
      ? b.height - h
      : f.alignV === "center"
        ? (b.height - h) / 2
        : f.alignV === "top"
          ? 0
          : f.y;
  return { x: a.left - column.left + x, y: b.top - column.top + y };
}

// Unscaled, local coordinates relative to the carrier. Never write measured
// screen coordinates back into the model when zoom/column geometry changes.
export function observeFloating(card: HTMLElement, f: Floating) {
  const slot = card.closest<HTMLElement>("[data-virtual-block-id]");
  const page = card.closest<HTMLElement>(".block-editor__page");
  const frame = card.querySelector<HTMLElement>(".shape-frame");
  if (!slot || !page || !frame) return;
  slot.style.setProperty("--shape-z", String(zIndex(f)));
  const measure = () => {
    const r = card.getBoundingClientRect(),
      p = page.getBoundingClientRect();
    const scale = p.width / page.offsetWidth;
    if (!scale || !r.width) return;
    const styles = getComputedStyle(page);
    const pad = (
      key: "paddingTop" | "paddingBottom" | "paddingLeft" | "paddingRight",
    ) => parseFloat(styles[key]) || 0;
    const sheet = Array.from(
      page.querySelectorAll<HTMLElement>(".editable-pages > div"),
    ).find((el) => el.dataset.label === slot.dataset.sheet);
    const base = sheet?.getBoundingClientRect() ?? p;
    const paper = {
      left: (base.left - r.left) / scale,
      top: (base.top - r.top) / scale,
      width: base.width / scale,
      height: base.height / scale,
    };
    const margin = {
      left: paper.left + pad("paddingLeft"),
      top: paper.top + pad("paddingTop"),
      width: paper.width - pad("paddingLeft") - pad("paddingRight"),
      height: paper.height - pad("paddingTop") - pad("paddingBottom"),
    };
    const d = anchorOffset(
      f,
      frame.offsetWidth,
      frame.offsetHeight,
      { left: 0, top: 0, width: r.width / scale, height: frame.offsetHeight },
      margin,
      paper,
    );
    card.style.setProperty("--shape-x", d.x + "px");
    card.style.setProperty("--shape-y", d.y + "px");
  };
  measure();
  const resize = new ResizeObserver(measure);
  for (const el of [page, frame, card]) resize.observe(el);
  const body = card.closest(".block-editor__page-body");
  if (body) resize.observe(body);
  const mutation = new MutationObserver(measure);
  mutation.observe(page, { childList: true });
  const sheets = page.querySelector(".editable-pages");
  if (sheets) mutation.observe(sheets, { childList: true });
  mutation.observe(slot, {
    attributes: true,
    attributeFilter: ["style", "data-sheet"],
  });
  return () => {
    resize.disconnect();
    mutation.disconnect();
    slot.style.removeProperty("--shape-z");
    card.style.removeProperty("--shape-x");
    card.style.removeProperty("--shape-y");
  };
}
