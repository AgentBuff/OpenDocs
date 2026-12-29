import { useDismissableLayer } from "@open-office/ui";
import { useCallback, useLayoutEffect, useMemo, useRef, useState, type CSSProperties, type PointerEvent as ReactPointerEvent, type RefObject } from "react";
import { computeMarginFromDrag, computeRulerTicks } from "./rulerScale.js";
export { computeMarginFromDrag, computeRulerTicks, type RulerTick } from "./rulerScale.js";
import { RulerTabs, TabSelector, type CaptureTabChange } from "./RulerTabs.js";
import { VerticalRuler } from "./VerticalRuler.js";
import { DEFAULT_TAB_TWIPS } from "../blocks/paragraphTabs.js";
import "./ruler.css";
import type { ParagraphTabStop, ArtifactPageSetup } from "@open-office/schema/artifact";

export interface RulerIndentState {
  indentStart: number;
  indentEnd: number;
  firstLineIndent: number;
  hangingIndent: number;
}

export interface RulerIndentPatch {
  indentStart?: number;
  indentEnd?: number;
  firstLineIndent?: number;
  hangingIndent?: number;
}

export type RulerDragHandle = "firstLine" | "leftIndent" | "rightIndent" | "marginLeft" | "marginRight";

const PX_PER_PT = 96 / 72;
const PT_PER_CM = 72 / 2.54;
const PX_PER_CM = 96 / 2.54;
const INDENT_STEP_PX = 24;
const MIN_CONTENT_WIDTH_PX = 140;

function clamp(value: number, min: number, max: number): number {
  return Math.min(Math.max(value, min), max);
}

function roundHalf(value: number): number {
  return Math.round(value * 2) / 2;
}

function fmtPx(value: number): string {
  return `${Math.round(value * 100) / 100}px`;
}

function metricsClose(a: MeasuredPageMetrics, b: MeasuredPageMetrics): boolean {
  const eps = 0.05;
  return (
    Math.abs(a.pageLeft - b.pageLeft) < eps
    && Math.abs(a.pageWidth - b.pageWidth) < eps
    && Math.abs(a.marginLeftPx - b.marginLeftPx) < eps
    && Math.abs(a.marginRightPx - b.marginRightPx) < eps
    && Math.abs(a.contentStartPx - b.contentStartPx) < eps
    && Math.abs(a.contentEndPx - b.contentEndPx) < eps
    && Math.abs(a.tabStart - b.tabStart) < eps
    && Math.abs(a.tabEnd - b.tabEnd) < eps
    && Math.abs(a.emPx - b.emPx) < eps
    && Math.abs(a.surfaceHeight - b.surfaceHeight) < 1
  );
}

/**
 * Pure paragraph-indent calculation for dragging ruler indent sliders.
 * Keep fractional starting positions. Move a whole CSS pixel per tick and
 * allow the handle to enter the sheet margins but never leave the paper.
 * - `firstLineIndent` / `hangingIndent`: non-negative `em` floats (snapped to 0.5 chars)
 */
export function computeIndentFromDrag(
  handle: "firstLine" | "leftIndent" | "rightIndent",
  start: RulerIndentState,
  deltaPx: number,
  metrics: { contentWidthPx: number; emPx: number; zoomScale: number; leftRoom?: number; rightRoom?: number },
): RulerIndentState {
  const zoom = Math.max(0.25, metrics.zoomScale);
  const stepPx = INDENT_STEP_PX * zoom;
  const emPx = Math.max(8, metrics.emPx);
  const maxContent = Math.max(MIN_CONTENT_WIDTH_PX, metrics.contentWidthPx);

  const delta = Math.round(deltaPx / zoom) / INDENT_STEP_PX;
  if (delta === 0) return start;
  const leftRoom = Math.max(0, metrics.leftRoom ?? 0);
  const rightRoom = Math.max(0, metrics.rightRoom ?? 0);
  if (handle === "leftIndent") {
    const rightPx = start.indentEnd * stepPx;
    const maxStartLevels = Math.min(20, Math.max(0, (maxContent - rightPx - MIN_CONTENT_WIDTH_PX * zoom) / stepPx));
    const nextStart = clamp(start.indentStart + delta, Math.max(-20, -leftRoom / stepPx), maxStartLevels);
    const maxHanging = Math.max(0, (leftRoom + nextStart * stepPx) / emPx);
    return {
      ...start,
      indentStart: nextStart,
      hangingIndent: Math.min(start.hangingIndent, maxHanging),
    };
  }

  if (handle === "rightIndent") {
    const leftPx = start.indentStart * stepPx;
    const maxEndUnits = Math.min(1000, Math.max(0, (maxContent - leftPx - MIN_CONTENT_WIDTH_PX * zoom) / stepPx));
    const nextEnd = clamp(start.indentEnd - delta, Math.max(-20, -rightRoom / stepPx), maxEndUnits);
    return { ...start, indentEnd: nextEnd };
  }

  const leftPx = start.indentStart * stepPx;
  const rightPx = start.indentEnd * stepPx;
  const startNetEm = start.firstLineIndent - start.hangingIndent;
  const rawNetEm = startNetEm + deltaPx / emPx;
  const minNetEm = -Math.max(0, (leftRoom + leftPx) / emPx);
  const maxNetEm = Math.max(0, roundHalf((maxContent - leftPx - rightPx - 48 * zoom) / emPx));
  const clampedNet = clamp(roundHalf(rawNetEm), minNetEm, maxNetEm);
  if (clampedNet >= 0) {
    return { ...start, firstLineIndent: clampedNet, hangingIndent: 0 };
  }
  return { ...start, firstLineIndent: 0, hangingIndent: Math.abs(clampedNet) };
}

interface MeasuredPageMetrics {
  pageLeft: number;
  pageWidth: number;
  marginLeftPx: number;
  marginRightPx: number;
  contentStartPx: number;
  contentEndPx: number;
  tabStart: number;
  tabEnd: number;
  emPx: number;
  surfaceHeight: number;
}

interface ActiveRulerDrag {
  handle: RulerDragHandle;
  rawDeltaPx: number;
  guideX: number;
  label: string;
}

/**
 * Pixel-aligned, fluidly interactive horizontal document ruler modeled after
 * Word and Tencent Docs:
 * - Observes `.block-editor__page` & `.block-editor__page-body` via ResizeObserver
 *   so ruler edges and margins stay 1:1 aligned across page/wide/zoom/sidebar modes.
 * - Anchors 0 cm strictly to the active text left boundary.
 * - Tracks pointer movement fluidly 1:1 with zero deadzone while dragging
 *   first-line/hanging indent, left/right indent, or left/right page margins.
 */
export function DocumentHorizontalRuler({
  pageSetup,
  layoutMode,
  zoom,
  containerRef,
  indent,
  tabStops, defaultTabStopTwips = DEFAULT_TAB_TWIPS, captureTabChange,
  canEdit = true,
  layoutKey,
  onChangeIndent,
  onChangeMargins,
}: {
  pageSetup: ArtifactPageSetup;
  layoutMode: "page" | "wide";
  zoom: number;
  containerRef?: RefObject<HTMLElement | null>;
  indent?: RulerIndentState;
  tabStops?: ParagraphTabStop[];
  defaultTabStopTwips?: number;
  captureTabChange?: CaptureTabChange;
  canEdit?: boolean;
  layoutKey?: string;
  onChangeIndent?: (patch: RulerIndentPatch) => void;
  onChangeMargins?: (patch: Partial<Pick<ArtifactPageSetup, "marginLeft" | "marginRight" | "marginTop" | "marginBottom">>) => void;
}) {
  const [tabAlign,setTabAlign] = useState<ParagraphTabStop["align"]>("left");
  const rulerRef = useRef<HTMLDivElement>(null);
  const zoomScale = Math.max(0.25, zoom / 100);
  const fallbackMetrics = useMemo<MeasuredPageMetrics>(() => {
    const pageWidth = Math.round((layoutMode === "wide" ? 1140 : pageSetup.width * PX_PER_PT) * zoomScale);
    const marginLeftPx = Math.round((layoutMode === "wide" ? 56 : pageSetup.marginLeft * PX_PER_PT) * zoomScale);
    const marginRightPx = Math.round((layoutMode === "wide" ? 56 : pageSetup.marginRight * PX_PER_PT) * zoomScale);
    const gutterPx = Math.round(32 * zoomScale);
    return {
      pageLeft: 0,
      pageWidth,
      marginLeftPx,
      marginRightPx,
      contentStartPx: marginLeftPx + gutterPx,
      contentEndPx: Math.max(marginLeftPx + gutterPx + 120, pageWidth - marginRightPx),
      tabStart: marginLeftPx + gutterPx,
      tabEnd: pageWidth - marginRightPx,
      emPx: 15 * zoomScale,
      surfaceHeight: 600,
    };
  }, [layoutMode, pageSetup.marginLeft, pageSetup.marginRight, pageSetup.width, zoomScale]);

  const [measured, setMeasured] = useState<MeasuredPageMetrics | null>(null);
  const [activeDrag, setActiveDrag] = useState<ActiveRulerDrag | null>(null);

  const dragRef = useRef<{
    handle: RulerDragHandle;
    startX: number;
    startIndent: RulerIndentState;
    startMarginLeftPt: number;
    startMarginRightPt: number;
    effectivePageWidthPt: number;
    metrics: MeasuredPageMetrics;
    latestIndent: RulerIndentState;
    latestMarginLeftPt: number;
    latestMarginRightPt: number;
  } | null>(null);

  useDismissableLayer({
    enabled: activeDrag !== null, rootRef: rulerRef,
    onDismiss: () => { dragRef.current = null; setActiveDrag(null); },
  });

  const measure = useCallback(() => {
    const ruler = rulerRef.current;
    const surface = containerRef?.current ?? ruler?.parentElement ?? null;
    const focused = surface?.querySelector<HTMLElement>(".block-row.is-focused .block-row__content");
    const page = focused?.closest<HTMLElement>(".block-editor__page") ?? surface?.querySelector<HTMLElement>(".block-editor__page") ?? null;
    if (!ruler || !page) return;
    const rulerRect = ruler.getBoundingClientRect();
    const pageRect = page.getBoundingClientRect();
    if (pageRect.width <= 0) return;

    const pageBody = page.querySelector<HTMLElement>(".block-editor__page-body");
    const gutter = page.querySelector<HTMLElement>(".block-row__gutter");
    const activeEl = page.querySelector<HTMLElement>(".block-row.is-focused .block-row__content")
      ?? page.querySelector<HTMLElement>(".block-row__content");

    let marginLeftPx: number;
    let marginRightPx: number;
    if (pageBody) {
      const bodyRect = pageBody.getBoundingClientRect();
      marginLeftPx = Math.max(0, bodyRect.left - pageRect.left);
      marginRightPx = Math.max(0, pageRect.right - bodyRect.right);
    } else {
      const computed = window.getComputedStyle(page);
      marginLeftPx = (Number.parseFloat(computed.paddingLeft) || 0) * zoomScale;
      marginRightPx = (Number.parseFloat(computed.paddingRight) || 0) * zoomScale;
    }

    const gutterPx = gutter && gutter.getBoundingClientRect().width > 0
      ? gutter.getBoundingClientRect().width
      : 32 * zoomScale;
    const emPx = activeEl
      ? (Number.parseFloat(window.getComputedStyle(activeEl).fontSize) || 15) * zoomScale
      : 15 * zoomScale;
    const surfaceHeight = surface ? Math.max(240, surface.clientHeight - 28) : 600;
    const contentStartPx = Math.min(pageRect.width - 80, marginLeftPx + gutterPx);
    const contentEndPx = Math.max(contentStartPx + 80, pageRect.width - marginRightPx);

    // Use the same origin as positionTabs, including nested rows and columns.
    const rect = activeEl?.getBoundingClientRect();
    const padding = activeEl ? parseFloat(getComputedStyle(activeEl).paddingLeft) || 0 : 0;
    const nextMetrics: MeasuredPageMetrics = {
      tabStart: rect?.width ? rect.left - pageRect.left + padding * zoomScale : contentStartPx,
      tabEnd: rect?.width ? rect.right - pageRect.left : contentEndPx,
      pageLeft: pageRect.left - rulerRect.left,
      pageWidth: pageRect.width,
      marginLeftPx,
      marginRightPx,
      contentStartPx,
      contentEndPx,
      emPx,
      surfaceHeight,
    };
    setMeasured((prev) => (prev && metricsClose(prev, nextMetrics) ? prev : nextMetrics));
  }, [containerRef, zoomScale]);

  useLayoutEffect(() => {
    measure();
    const ruler = rulerRef.current;
    const surface = containerRef?.current ?? ruler?.parentElement ?? null;
    if (!ruler || !surface) return undefined;

    let frame = 0;
    const observed = new Set<HTMLElement>();
    const observer = typeof ResizeObserver !== "undefined"
      ? new ResizeObserver(() => {
          syncTargets();
          measure();
        })
      : null;

    const syncTargets = () => {
      if (!observer) return;
      const targets = [
        ruler,
        surface,
        surface.querySelector<HTMLElement>(".block-editor__stage"),
        surface.querySelector<HTMLElement>(".block-editor__page"),
        surface.querySelector<HTMLElement>(".block-editor__page-body"),
      ].filter((el): el is HTMLElement => Boolean(el));
      for (const el of observed) {
        if (!targets.includes(el)) {
          observer.unobserve(el);
          observed.delete(el);
        }
      }
      for (const el of targets) {
        if (!observed.has(el)) {
          observer.observe(el);
          observed.add(el);
        }
      }
    };

    const schedule = () => {
      if (frame) return;
      frame = requestAnimationFrame(() => {
        frame = 0;
        syncTargets();
        measure();
      });
    };

    syncTargets();

    const mutationObserver = typeof MutationObserver !== "undefined"
      ? new MutationObserver((records) => {
          const relevant = records.some((record) => {
            const target = record.target;
            if (ruler.contains(target)) return false;
            if (target instanceof Element && target.closest(".block-row__content")) return false;
            return true;
          });
          if (relevant) schedule();
        })
      : null;
    mutationObserver?.observe(surface, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ["class", "style", "data-layout-mode", "data-columns"],
    });

    const onWindowResize = () => {
      syncTargets();
      measure();
    };
    window.addEventListener("resize", onWindowResize);

    let cancelled = false;
    const fontsReady = typeof document !== "undefined" ? document.fonts?.ready : undefined;
    fontsReady?.then(() => {
      if (!cancelled) schedule();
    }).catch(() => undefined);

    return () => {
      cancelled = true;
      if (frame) cancelAnimationFrame(frame);
      observer?.disconnect();
      mutationObserver?.disconnect();
      window.removeEventListener("resize", onWindowResize);
    };
  }, [containerRef, layoutKey, layoutMode, measure, pageSetup.marginLeft, pageSetup.marginRight, pageSetup.width, zoom]);

  const metrics = measured ?? fallbackMetrics;
  const baseIndent: RulerIndentState = indent ?? {
    indentStart: 0,
    indentEnd: 0,
    firstLineIndent: 0,
    hangingIndent: 0,
  };

  // Continuous 1:1 cursor-tracked positions during drag (zero deadzone), snapping cleanly on release.
  const marginDragLeftPx = activeDrag?.handle === "marginLeft" ? activeDrag.rawDeltaPx : 0;
  const marginDragRightPx = activeDrag?.handle === "marginRight" ? activeDrag.rawDeltaPx : 0;
  const effectiveContentStartPx = clamp(
    metrics.contentStartPx + marginDragLeftPx,
    24,
    metrics.contentEndPx - MIN_CONTENT_WIDTH_PX * zoomScale,
  );
  const effectiveContentEndPx = clamp(
    metrics.contentEndPx + marginDragRightPx,
    effectiveContentStartPx + MIN_CONTENT_WIDTH_PX * zoomScale,
    metrics.pageWidth - 18,
  );
  const effectiveContentWidthPx = Math.max(80, effectiveContentEndPx - effectiveContentStartPx);

  const stepPx = INDENT_STEP_PX * zoomScale;
  const baseLeftIndentX = clamp(effectiveContentStartPx + baseIndent.indentStart * stepPx, 0, metrics.pageWidth - 24);
  const baseFirstLineX = clamp(
    baseLeftIndentX + (baseIndent.firstLineIndent - baseIndent.hangingIndent) * metrics.emPx,
    0,
    metrics.pageWidth - 12,
  );
  const baseRightIndentX = clamp(
    effectiveContentEndPx - baseIndent.indentEnd * stepPx,
    baseLeftIndentX + 24,
    metrics.pageWidth,
  );

  const leftIndentX = activeDrag?.handle === "leftIndent"
    ? clamp(baseLeftIndentX + activeDrag.rawDeltaPx, 0, baseRightIndentX - MIN_CONTENT_WIDTH_PX * zoomScale)
    : baseLeftIndentX;
  const firstLineX = activeDrag?.handle === "firstLine"
    ? clamp(baseFirstLineX + activeDrag.rawDeltaPx, 0, baseRightIndentX - 24 * zoomScale)
    : activeDrag?.handle === "leftIndent"
      ? clamp(baseFirstLineX + (leftIndentX - baseLeftIndentX), 0, baseRightIndentX - 12)
      : baseFirstLineX;
  const rightIndentX = activeDrag?.handle === "rightIndent"
    ? clamp(baseRightIndentX + activeDrag.rawDeltaPx, leftIndentX + MIN_CONTENT_WIDTH_PX * zoomScale, metrics.pageWidth)
    : baseRightIndentX;

  const pxPerCm = PX_PER_CM * zoomScale;
  const ticks = useMemo(
    () => computeRulerTicks(effectiveContentStartPx, metrics.pageWidth, pxPerCm),
    [effectiveContentStartPx, metrics.pageWidth, pxPerCm],
  );

  const canDragMargins = canEdit && Boolean(onChangeMargins);
  const canDragIndents = canEdit && Boolean(onChangeIndent);

  const formatDragLabel = (
    handle: RulerDragHandle,
    nextIndent: RulerIndentState,
    leftPt: number,
    rightPt: number,
  ): string => {
    if (handle === "firstLine") {
      if (nextIndent.hangingIndent > 0) return `悬挂缩进 ${nextIndent.hangingIndent} 字符`;
      return `首行缩进 ${nextIndent.firstLineIndent} 字符`;
    }
    if (handle === "leftIndent") {
      return `左缩进 ${Number((nextIndent.indentStart * 18).toFixed(2))} 磅`;
    }
    if (handle === "rightIndent") {
      return `右缩进 ${Number((nextIndent.indentEnd * 18).toFixed(2))} 磅`;
    }
    if (handle === "marginLeft") {
      return `左页边距 ${(leftPt / PT_PER_CM).toFixed(1)} cm`;
    }
    return `右页边距 ${(rightPt / PT_PER_CM).toFixed(1)} cm`;
  };

  const beginDrag = (handle: RulerDragHandle, event: ReactPointerEvent<HTMLElement>) => {
    if (event.button !== 0) return;
    if ((handle === "marginLeft" || handle === "marginRight") && !canDragMargins) return;
    if ((handle === "firstLine" || handle === "leftIndent" || handle === "rightIndent") && !canDragIndents) return;
    event.preventDefault();
    event.stopPropagation();

    const startMarginLeftPt = measured ? (measured.marginLeftPx / zoomScale) / PX_PER_PT : pageSetup.marginLeft;
    const startMarginRightPt = measured ? (measured.marginRightPx / zoomScale) / PX_PER_PT : pageSetup.marginRight;
    const effectivePageWidthPt = measured ? (measured.pageWidth / zoomScale) / PX_PER_PT : pageSetup.width;

    dragRef.current = {
      handle,
      startX: event.clientX,
      startIndent: baseIndent,
      startMarginLeftPt,
      startMarginRightPt,
      effectivePageWidthPt,
      metrics,
      latestIndent: baseIndent,
      latestMarginLeftPt: startMarginLeftPt,
      latestMarginRightPt: startMarginRightPt,
    };

    const initialGuideX = handle === "firstLine"
      ? baseFirstLineX
      : handle === "leftIndent"
        ? baseLeftIndentX
        : handle === "rightIndent"
          ? baseRightIndentX
          : handle === "marginLeft"
            ? metrics.contentStartPx
            : metrics.contentEndPx;
    setActiveDrag({
      handle,
      rawDeltaPx: 0,
      guideX: initialGuideX,
      label: formatDragLabel(handle, baseIndent, startMarginLeftPt, startMarginRightPt),
    });

    try {
      event.currentTarget.setPointerCapture(event.pointerId);
    } catch {
      // Synthetic pointer events in tests may lack an active browser pointer ID.
    }
  };

  const moveDrag = (event: ReactPointerEvent<HTMLElement>) => {
    const drag = dragRef.current;
    if (!drag) return;
    event.preventDefault();
    event.stopPropagation();
    const deltaPx = event.clientX - drag.startX;

    if (drag.handle === "marginLeft" || drag.handle === "marginRight") {
      const nextPt = computeMarginFromDrag(
        drag.handle,
        drag.handle === "marginLeft" ? drag.startMarginLeftPt : drag.startMarginRightPt,
        drag.handle === "marginLeft" ? drag.startMarginRightPt : drag.startMarginLeftPt,
        drag.effectivePageWidthPt,
        deltaPx,
        zoomScale,
      );
      const nextLeftPt = drag.handle === "marginLeft" ? nextPt : drag.startMarginLeftPt;
      const nextRightPt = drag.handle === "marginRight" ? nextPt : drag.startMarginRightPt;
      drag.latestMarginLeftPt = nextLeftPt;
      drag.latestMarginRightPt = nextRightPt;

      const guideX = drag.handle === "marginLeft"
        ? clamp(drag.metrics.contentStartPx + deltaPx, 24, drag.metrics.contentEndPx - MIN_CONTENT_WIDTH_PX * zoomScale)
        : clamp(drag.metrics.contentEndPx + deltaPx, drag.metrics.contentStartPx + MIN_CONTENT_WIDTH_PX * zoomScale, drag.metrics.pageWidth - 18);
      setActiveDrag({
        handle: drag.handle,
        rawDeltaPx: deltaPx,
        guideX,
        label: formatDragLabel(drag.handle, drag.startIndent, nextLeftPt, nextRightPt),
      });
      return;
    }

    const nextIndent = computeIndentFromDrag(drag.handle, drag.startIndent, deltaPx, {
      contentWidthPx: drag.metrics.contentEndPx - drag.metrics.contentStartPx,
      leftRoom: drag.metrics.contentStartPx,
      rightRoom: drag.metrics.pageWidth - drag.metrics.contentEndPx,
      emPx: drag.metrics.emPx,
      zoomScale,
    });
    drag.latestIndent = nextIndent;

    const startLeftX = clamp(drag.metrics.contentStartPx + drag.startIndent.indentStart * INDENT_STEP_PX * zoomScale, 0, drag.metrics.pageWidth - 24);
    const startFirstX = clamp(startLeftX + (drag.startIndent.firstLineIndent - drag.startIndent.hangingIndent) * drag.metrics.emPx, 0, drag.metrics.pageWidth - 12);
    const startRightX = clamp(drag.metrics.contentEndPx - drag.startIndent.indentEnd * INDENT_STEP_PX * zoomScale, startLeftX + 24, drag.metrics.pageWidth);
    const guideX = drag.handle === "firstLine"
      ? clamp(startFirstX + deltaPx, 0, startRightX - 24 * zoomScale)
      : drag.handle === "leftIndent"
        ? clamp(startLeftX + deltaPx, 0, startRightX - MIN_CONTENT_WIDTH_PX * zoomScale)
        : clamp(startRightX + deltaPx, startLeftX + MIN_CONTENT_WIDTH_PX * zoomScale, drag.metrics.pageWidth);
    setActiveDrag({
      handle: drag.handle,
      rawDeltaPx: deltaPx,
      guideX,
      label: formatDragLabel(drag.handle, nextIndent, drag.startMarginLeftPt, drag.startMarginRightPt),
    });
  };

  const endDrag = (event: ReactPointerEvent<HTMLElement>) => {
    const drag = dragRef.current;
    if (!drag) return;
    dragRef.current = null;
    event.stopPropagation();

    try {
      if (event.currentTarget.hasPointerCapture(event.pointerId)) {
        event.currentTarget.releasePointerCapture(event.pointerId);
      }
    } catch {
      // Ignore synthetic capture cleanup errors.
    }

    if (event.type !== "pointerup" || !canEdit) {
      setActiveDrag(null);
      return;
    }
    if (drag.handle === "marginLeft" && Math.abs(drag.latestMarginLeftPt - drag.startMarginLeftPt) > 0.05) {
      onChangeMargins?.({ marginLeft: drag.latestMarginLeftPt });
    } else if (drag.handle === "marginRight" && Math.abs(drag.latestMarginRightPt - drag.startMarginRightPt) > 0.05) {
      onChangeMargins?.({ marginRight: drag.latestMarginRightPt });
    } else if (drag.handle === "firstLine" || drag.handle === "leftIndent" || drag.handle === "rightIndent") {
      const next = drag.latestIndent;
      const start = drag.startIndent;
      const patch: RulerIndentPatch = {};
      if (next.indentStart !== start.indentStart) patch.indentStart = next.indentStart;
      if (next.indentEnd !== start.indentEnd) patch.indentEnd = next.indentEnd;
      if (next.firstLineIndent !== start.firstLineIndent) patch.firstLineIndent = next.firstLineIndent;
      if (next.hangingIndent !== start.hangingIndent) patch.hangingIndent = next.hangingIndent;
      if (Object.keys(patch).length > 0) onChangeIndent?.(patch);
    }

    setActiveDrag(null);
  };

  const resetMarker = (handle: "firstLine" | "leftIndent" | "rightIndent") => {
    if (!canDragIndents) return;
    if (handle === "firstLine") onChangeIndent?.({ firstLineIndent: 0, hangingIndent: 0 });
    else if (handle === "leftIndent") onChangeIndent?.({ indentStart: 0, hangingIndent: 0 });
    else onChangeIndent?.({ indentEnd: 0 });
  };

  const trackStyle: CSSProperties = measured
    ? {
        position: "absolute",
        top: 0,
        bottom: 0,
        left: fmtPx(metrics.pageLeft),
        width: fmtPx(metrics.pageWidth),
      }
    : { width: `${metrics.pageWidth}px`, margin: "0 auto" };
  const surfaceClientWidth = containerRef?.current?.clientWidth ?? 0;
  const requiredRulerWidth = measured ? Math.ceil(Math.max(0, metrics.pageLeft) + metrics.pageWidth + 16) : 0;
  const rulerStyle: CSSProperties | undefined = measured && surfaceClientWidth > 0 && requiredRulerWidth > surfaceClientWidth
    ? { minWidth: `${requiredRulerWidth}px` }
    : undefined;

  return (
    <div
      ref={rulerRef}
      className={`doc-ruler${layoutMode === "wide" ? " doc-ruler--wide" : ""}${activeDrag ? " is-dragging" : ""}`}
      style={rulerStyle}
      role="region"
      aria-label="文档标尺"
      data-ruler-aligned={measured ? "true" : "false"}
      onPointerDown={(event) => {
        // Keep text selection / caret inside the document when interacting with the ruler.
        if (event.target === event.currentTarget) event.preventDefault();
      }}
    >
      <div className="ruler-sidebar">
        <TabSelector align={tabAlign} select={setTabAlign} disabled={!canEdit || !captureTabChange}/>
        <VerticalRuler scale={zoomScale} pageSetup={pageSetup}
          change={canDragMargins ? onChangeMargins : undefined}/>
      </div>
      <div
        className={`doc-ruler__track${measured ? " is-positioned" : ""}`}
        style={trackStyle}
      >
        {/* Shaded left/right margin bands */}
        <div
          className="doc-ruler__margin doc-ruler__margin--left"
          style={{ width: fmtPx(effectiveContentStartPx) }}
          aria-hidden="true"
        />
        <div
          className="doc-ruler__margin doc-ruler__margin--right"
          style={{ width: fmtPx(Math.max(0, metrics.pageWidth - effectiveContentEndPx)) }}
          aria-hidden="true"
        />

        {/* Active white printable text band */}
        <div
          className="doc-ruler__content-band"
          style={{
            left: fmtPx(effectiveContentStartPx),
            width: fmtPx(effectiveContentWidthPx),
          }}
          aria-hidden="true"
        />

        {/* Zero-calibrated cm/half-cm/quarter-cm tick marks */}
        <div className="doc-ruler__ticks" aria-hidden="true">
          {ticks.map((tick) => (
            <span
              key={tick.key}
              className={`doc-ruler__tick doc-ruler__tick--${tick.kind}`}
              style={{ left: `${tick.leftPx}px` }}
            >
              {tick.label !== undefined && <small>{tick.label}</small>}
            </span>
          ))}
        </div>

        <RulerTabs origin={metrics.tabStart} end={metrics.tabEnd} height={metrics.surfaceHeight}
          scale={zoomScale} align={tabAlign} interval={defaultTabStopTwips} stops={tabStops}
          capture={canEdit && !activeDrag ? captureTabChange : undefined}/>
        {/* Generous draggable page margin zones on the outer side of each margin seam */}
        <button
          type="button"
          className={`doc-ruler__margin-handle doc-ruler__margin-handle--left${activeDrag?.handle === "marginLeft" ? " is-active" : ""}`}
          style={{ left: `${Math.max(0, Math.round(effectiveContentStartPx) - 24)}px` }}
          disabled={!canDragMargins}
          aria-label="调整左页边距"
          title={`拖动调整左页边距（当前 ${(pageSetup.marginLeft / PT_PER_CM).toFixed(1)} cm）`}
          onPointerDown={(e) => beginDrag("marginLeft", e)}
          onPointerMove={moveDrag}
          onPointerUp={endDrag}
          onPointerCancel={endDrag}
          onLostPointerCapture={endDrag}
        />
        <button
          type="button"
          className={`doc-ruler__margin-handle doc-ruler__margin-handle--right${activeDrag?.handle === "marginRight" ? " is-active" : ""}`}
          style={{ left: `${Math.min(Math.round(metrics.pageWidth) - 16, Math.round(effectiveContentEndPx) + 8)}px` }}
          disabled={!canDragMargins}
          aria-label="调整右页边距"
          title={`拖动调整右页边距（当前 ${(pageSetup.marginRight / PT_PER_CM).toFixed(1)} cm）`}
          onPointerDown={(e) => beginDrag("marginRight", e)}
          onPointerMove={moveDrag}
          onPointerUp={endDrag}
          onPointerCancel={endDrag}
          onLostPointerCapture={endDrag}
        />

        {/* Generous draggable paragraph indent markers (First-line / Left / Right) */}
        <button
          type="button"
          className={`doc-ruler__marker doc-ruler__marker--first-line${activeDrag?.handle === "firstLine" ? " is-active" : ""}`}
          style={{ left: `${Math.round(firstLineX)}px` }}
          disabled={!canDragIndents}
          aria-label="首行缩进"
          title={`首行缩进（当前 ${baseIndent.hangingIndent > 0 ? `悬挂 ${baseIndent.hangingIndent}` : baseIndent.firstLineIndent} 字符，拖动调整，双击归零）`}
          onDoubleClick={() => resetMarker("firstLine")}
          onPointerDown={(e) => beginDrag("firstLine", e)}
          onPointerMove={moveDrag}
          onPointerUp={endDrag}
          onPointerCancel={endDrag}
          onLostPointerCapture={endDrag}
        >
          <svg viewBox="0 0 11 8" width="11" height="8" aria-hidden="true">
            <path d="M1 1h9v2.8L5.5 7.4 1 3.8Z" fill="currentColor" />
          </svg>
        </button>
        <button
          type="button"
          className={`doc-ruler__marker doc-ruler__marker--left-indent${activeDrag?.handle === "leftIndent" ? " is-active" : ""}`}
          style={{ left: `${Math.round(leftIndentX)}px` }}
          disabled={!canDragIndents}
          aria-label="左缩进"
          title={`左缩进（当前 ${Number((baseIndent.indentStart * 18).toFixed(2))} 磅，拖动调整，双击归零）`}
          onDoubleClick={() => resetMarker("leftIndent")}
          onPointerDown={(e) => beginDrag("leftIndent", e)}
          onPointerMove={moveDrag}
          onPointerUp={endDrag}
          onPointerCancel={endDrag}
          onLostPointerCapture={endDrag}
        >
          <svg viewBox="0 0 11 10" width="11" height="10" aria-hidden="true">
            <path d="M5.5 0.6 10 4.4v2.1H1V4.4Z" fill="currentColor" />
            <rect x="1" y="7.2" width="9" height="2.4" rx="0.6" fill="currentColor" />
          </svg>
        </button>
        <button
          type="button"
          className={`doc-ruler__marker doc-ruler__marker--right-indent${activeDrag?.handle === "rightIndent" ? " is-active" : ""}`}
          style={{ left: `${Math.round(rightIndentX)}px` }}
          disabled={!canDragIndents}
          aria-label="右缩进"
          title={`右缩进（当前 ${Number((baseIndent.indentEnd * 18).toFixed(2))} 磅，拖动调整，双击归零）`}
          onDoubleClick={() => resetMarker("rightIndent")}
          onPointerDown={(e) => beginDrag("rightIndent", e)}
          onPointerMove={moveDrag}
          onPointerUp={endDrag}
          onPointerCancel={endDrag}
          onLostPointerCapture={endDrag}
        >
          <svg viewBox="0 0 11 8" width="11" height="8" aria-hidden="true">
            <path d="M5.5 0.6 10 4.4V7.2H1V4.4Z" fill="currentColor" />
          </svg>
        </button>

        {/* Vertical dashed alignment guide line & floating HUD while dragging */}
        {activeDrag && (
          <>
            <div
              className="doc-ruler__guide-line"
              style={{
                left: `${Math.round(activeDrag.guideX)}px`,
                height: `${Math.round(metrics.surfaceHeight)}px`,
              }}
              aria-hidden="true"
            />
            <div
              className="doc-ruler__hud"
              style={{ left: `${clamp(Math.round(activeDrag.guideX), 64, Math.max(64, Math.round(metrics.pageWidth) - 64))}px` }}
              role="status"
              aria-live="polite"
            >
              {activeDrag.label}
            </div>
          </>
        )}
      </div>
    </div>
  );
}
