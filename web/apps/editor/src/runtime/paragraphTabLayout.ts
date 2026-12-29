import type { ParagraphTabStop } from "@open-office/schema/artifact";

export const DEFAULT_TAB_TWIPS = 420;

// All callers supply CSS pixels relative to the paragraph, before zoom/DPR.
// A ruler mark at the current cursor (including rounding noise) is consumed.
export function nextTabStop(
  stops: readonly ParagraphTabStop[],
  current: number,
) {
  return stops.find((stop) => stop.positionTwips / 15 > current + 0.1);
}

// For decimals the renderer measures only the part before the separator.
export function tabGap(
  stop: ParagraphTabStop,
  current: number,
  measured: number,
) {
  const offset =
    stop.align === "left"
      ? 0
      : stop.align === "center"
        ? measured / 2
        : measured;
  return Math.max(0, stop.positionTwips / 15 - current - offset);
}
