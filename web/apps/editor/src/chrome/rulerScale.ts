export interface RulerTick {
  key: string;
  leftPx: number;
  kind: "major" | "half" | "quarter";
  label?: string;
}

const PX_PER_PT = 96 / 72;
const PT_PER_CM = 72 / 2.54;
const MIN_MARGIN_PT = 18;
const MIN_CONTENT_WIDTH_PT = 180;

function clamp(value: number, min: number, max: number) {
  return Math.min(Math.max(value, min), max);
}

/**
 * Generates Word/Tencent Docs calibrated horizontal ruler ticks with 0 cm
 * anchored strictly at `contentStartPx` (left text boundary).
 */
export function computeRulerTicks(
  contentStartPx: number,
  pageWidthPx: number,
  pxPerCm: number,
): RulerTick[] {
  if (pageWidthPx <= 0 || pxPerCm <= 4) return [];
  const quarterStepPx = pxPerCm / 4;
  const minQuarter = -Math.floor(contentStartPx / quarterStepPx);
  const maxQuarter = Math.floor((pageWidthPx - contentStartPx) / quarterStepPx);
  const ticks: RulerTick[] = [];

  for (let q = minQuarter; q <= maxQuarter; q += 1) {
    const leftPx = contentStartPx + q * quarterStepPx;
    if (leftPx < 2 || leftPx > pageWidthPx - 2) continue;
    const absQ = Math.abs(q);
    if (absQ % 4 === 0) {
      const cm = absQ / 4;
      ticks.push({
        key: `cm-${q}`,
        leftPx,
        kind: "major",
        label: cm === 0 ? "0" : String(cm),
      });
    } else if (absQ % 2 === 0) {
      ticks.push({ key: `half-${q}`, leftPx, kind: "half" });
    } else {
      ticks.push({ key: `q-${q}`, leftPx, kind: "quarter" });
    }
  }
  return ticks;
}

/**
 * Pure page-margin calculation in points (`pt`), snapped to 0.1 cm increments.
 */
export function computeMarginFromDrag(
  side: "marginLeft" | "marginRight",
  startMarginPt: number,
  otherMarginPt: number,
  pageWidthPt: number,
  deltaPx: number,
  zoomScale: number,
): number {
  const zoom = Math.max(0.25, zoomScale);
  const deltaPt = deltaPx / zoom / PX_PER_PT;
  const rawPt =
    side === "marginLeft" ? startMarginPt + deltaPt : startMarginPt - deltaPt;
  const maxPt = Math.max(
    MIN_MARGIN_PT,
    pageWidthPt - otherMarginPt - MIN_CONTENT_WIDTH_PT,
  );
  const clampedPt = clamp(rawPt, MIN_MARGIN_PT, maxPt);
  const snappedCm = Math.round((clampedPt / PT_PER_CM) * 10) / 10;
  return clamp(
    Math.round(snappedCm * PT_PER_CM * 100) / 100,
    MIN_MARGIN_PT,
    maxPt,
  );
}
