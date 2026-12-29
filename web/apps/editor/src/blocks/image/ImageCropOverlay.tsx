import { useRef, useState, type PointerEvent } from "react";

import type { ImageTransform } from "@open-office/schema/artifact";

export type CropRect = ImageTransform["crop"];
export type CropHandle = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w" | "move";

const MIN_VISIBLE_PORTION = 0.08;

function clamp(value: number, minimum: number, maximum: number): number {
  return Math.min(Math.max(value, minimum), maximum);
}

/**
 * Fits a centered crop rectangle inside the image frame for a target aspect ratio
 * (`targetRatio = width / height`, normalized against the frame's pixel aspect ratio).
 */
export function fitCropToAspect(frameWidth: number, frameHeight: number, targetRatio: number): CropRect {
  if (frameWidth <= 0 || frameHeight <= 0 || targetRatio <= 0) {
    return { top: 0, right: 0, bottom: 0, left: 0 };
  }
  const frameRatio = frameWidth / frameHeight;
  if (frameRatio > targetRatio) {
    const visibleW = clamp(targetRatio / frameRatio, MIN_VISIBLE_PORTION, 1);
    const side = (1 - visibleW) / 2;
    return { top: 0, bottom: 0, left: side, right: side };
  }
  const visibleH = clamp(frameRatio / targetRatio, MIN_VISIBLE_PORTION, 1);
  const vert = (1 - visibleH) / 2;
  return { top: vert, bottom: vert, left: 0, right: 0 };
}

/**
 * Pure normalized crop update supporting free dragging, full-box panning,
 * and optional aspect-ratio locking (`targetRatio = width / height` in px).
 */
export function updateCrop(
  start: CropRect,
  handle: CropHandle,
  deltaX: number,
  deltaY: number,
  options: { aspectRatio?: number | null; frameWidth?: number; frameHeight?: number } = {},
): CropRect {
  if (handle === "move") {
    const shiftX = clamp(deltaX, -start.left, start.right);
    const shiftY = clamp(deltaY, -start.top, start.bottom);
    return {
      top: start.top + shiftY,
      right: start.right - shiftX,
      bottom: start.bottom - shiftY,
      left: start.left + shiftX,
    };
  }

  const next = { ...start };
  const hasN = handle.includes("n");
  const hasS = handle.includes("s");
  const hasW = handle.includes("w");
  const hasE = handle.includes("e");

  if (hasN) next.top = clamp(start.top + deltaY, 0, 1 - start.bottom - MIN_VISIBLE_PORTION);
  if (hasS) next.bottom = clamp(start.bottom - deltaY, 0, 1 - start.top - MIN_VISIBLE_PORTION);
  if (hasW) next.left = clamp(start.left + deltaX, 0, 1 - start.right - MIN_VISIBLE_PORTION);
  if (hasE) next.right = clamp(start.right - deltaX, 0, 1 - start.left - MIN_VISIBLE_PORTION);

  const ratio = options.aspectRatio;
  const fw = options.frameWidth ?? 0;
  const fh = options.frameHeight ?? 0;
  if (ratio && ratio > 0 && fw > 0 && fh > 0) {
    // Convert desired pixel aspect ratio into normalized (w/h) ratio inside [0..1]x[0..1].
    const normRatio = ratio * (fh / fw);
    const isHorizontalEdge = (hasW || hasE) && !hasN && !hasS;
    const isVerticalEdge = (hasN || hasS) && !hasW && !hasE;

    if (isVerticalEdge) {
      const maxH = hasN ? 1 - start.bottom : 1 - start.top;
      const maxAllowedH = Math.min(maxH, 1 / normRatio);
      const minAllowedH = Math.min(maxAllowedH, Math.max(MIN_VISIBLE_PORTION, MIN_VISIBLE_PORTION / normRatio));
      const h = clamp(1 - next.top - next.bottom, minAllowedH, maxAllowedH);
      const w = h * normRatio;
      if (hasN) next.top = 1 - start.bottom - h;
      else next.bottom = 1 - start.top - h;
      const centerX = (start.left + (1 - start.right)) / 2;
      const left = clamp(centerX - w / 2, 0, Math.max(0, 1 - w));
      next.left = left;
      next.right = Math.max(0, 1 - left - w);
    } else if (isHorizontalEdge) {
      const maxW = hasW ? 1 - start.right : 1 - start.left;
      const maxAllowedW = Math.min(maxW, normRatio);
      const minAllowedW = Math.min(maxAllowedW, Math.max(MIN_VISIBLE_PORTION, MIN_VISIBLE_PORTION * normRatio));
      const w = clamp(1 - next.left - next.right, minAllowedW, maxAllowedW);
      const h = w / normRatio;
      if (hasW) next.left = 1 - start.right - w;
      else next.right = 1 - start.left - w;
      const centerY = (start.top + (1 - start.bottom)) / 2;
      const top = clamp(centerY - h / 2, 0, Math.max(0, 1 - h));
      next.top = top;
      next.bottom = Math.max(0, 1 - top - h);
    } else {
      // Corner drag: drive from whichever axis moved farther, anchored at the opposite corner.
      const anchorX = hasW ? 1 - start.right : start.left;
      const anchorY = hasN ? 1 - start.bottom : start.top;
      const maxW = hasW ? anchorX : 1 - anchorX;
      const maxH = hasN ? anchorY : 1 - anchorY;
      const maxAllowedW = Math.min(maxW, maxH * normRatio);
      const minAllowedW = Math.min(maxAllowedW, Math.max(MIN_VISIBLE_PORTION, MIN_VISIBLE_PORTION * normRatio));
      const candidateW = Math.abs(deltaX) >= Math.abs(deltaY)
        ? 1 - next.left - next.right
        : (1 - next.top - next.bottom) * normRatio;
      const w = clamp(candidateW, minAllowedW, maxAllowedW);
      const h = w / normRatio;
      if (hasW) {
        next.left = Math.max(0, anchorX - w);
        next.right = 1 - anchorX;
      } else {
        next.left = anchorX;
        next.right = Math.max(0, 1 - anchorX - w);
      }
      if (hasN) {
        next.top = Math.max(0, anchorY - h);
        next.bottom = 1 - anchorY;
      } else {
        next.top = anchorY;
        next.bottom = Math.max(0, 1 - anchorY - h);
      }
    }
  }

  return next;
}

const EDGE_HANDLES: ReadonlyArray<{ id: Exclude<CropHandle, "move">; label: string }> = [
  { id: "n", label: "向上调整裁剪上边缘" },
  { id: "e", label: "向右调整裁剪右边缘" },
  { id: "s", label: "向下调整裁剪下边缘" },
  { id: "w", label: "向左调整裁剪左边缘" },
  { id: "nw", label: "调整裁剪左上角" },
  { id: "ne", label: "调整裁剪右上角" },
  { id: "se", label: "调整裁剪右下角" },
  { id: "sw", label: "调整裁剪左下角" },
];

/**
 * Direct-manipulation crop surface. Uses an overflow-hidden mask layer beneath
 * generous overflow-visible corner brackets & full-edge drag bars so handles
 * are never clipped and never misfire into move/dismiss gestures.
 */
export function ImageCropOverlay({
  crop,
  aspectRatio = null,
  onChange,
}: {
  crop: CropRect;
  aspectRatio?: number | null;
  onChange: (next: CropRect) => void;
}) {
  const [draggingHandle, setDraggingHandle] = useState<CropHandle | null>(null);
  const [liveDims, setLiveDims] = useState<{ w: number; h: number } | null>(null);
  const dragRef = useRef<{
    handle: CropHandle;
    startX: number;
    startY: number;
    crop: CropRect;
    width: number;
    height: number;
  } | null>(null);

  const canMoveSelection = crop.left > 0.001 || crop.right > 0.001 || crop.top > 0.001 || crop.bottom > 0.001;

  const begin = (handle: CropHandle, event: PointerEvent<HTMLElement>) => {
    if (event.button !== 0) return;
    if (handle === "move" && !canMoveSelection) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    const frame = event.currentTarget.closest(".block-image__frame");
    if (!frame) return;
    event.preventDefault();
    event.stopPropagation();
    const rect = frame.getBoundingClientRect();
    const width = Math.max(1, rect.width);
    const height = Math.max(1, rect.height);
    dragRef.current = {
      handle,
      startX: event.clientX,
      startY: event.clientY,
      crop,
      width,
      height,
    };
    setDraggingHandle(handle);
    setLiveDims({
      w: Math.round((1 - crop.left - crop.right) * width),
      h: Math.round((1 - crop.top - crop.bottom) * height),
    });
    try {
      event.currentTarget.setPointerCapture(event.pointerId);
    } catch {
      // Synthetic pointer events in tests may not have an active browser pointer ID.
    }
  };

  const move = (event: PointerEvent<HTMLElement>) => {
    const drag = dragRef.current;
    if (!drag) return;
    event.preventDefault();
    event.stopPropagation();
    const next = updateCrop(
      drag.crop,
      drag.handle,
      (event.clientX - drag.startX) / drag.width,
      (event.clientY - drag.startY) / drag.height,
      { aspectRatio, frameWidth: drag.width, frameHeight: drag.height },
    );
    setLiveDims({
      w: Math.round((1 - next.left - next.right) * drag.width),
      h: Math.round((1 - next.top - next.bottom) * drag.height),
    });
    onChange(next);
  };

  const end = (event: PointerEvent<HTMLElement>) => {
    if (!dragRef.current) return;
    event.stopPropagation();
    dragRef.current = null;
    setDraggingHandle(null);
    setLiveDims(null);
    try {
      if (event.currentTarget.hasPointerCapture(event.pointerId)) {
        event.currentTarget.releasePointerCapture(event.pointerId);
      }
    } catch {
      // Ignore synthetic pointer capture cleanup errors.
    }
  };

  const selectionStyle = {
    left: `${crop.left * 100}%`,
    top: `${crop.top * 100}%`,
    width: `${(1 - crop.left - crop.right) * 100}%`,
    height: `${(1 - crop.top - crop.bottom) * 100}%`,
  };

  return (
    <div
      className={`block-image__crop-overlay${draggingHandle ? " is-dragging" : ""}`}
      aria-label="图片裁剪区域"
      onPointerDown={(event) => event.stopPropagation()}
      onClick={(event) => event.stopPropagation()}
    >
      {/* Dimmed backdrop strictly clipped inside the image bounds */}
      <div className="block-image__crop-mask" aria-hidden="true">
        <div className="block-image__crop-hole" style={selectionStyle} />
      </div>

      {/* Interactive selection box & generous overflow-visible corner/edge handles */}
      <div
        className={`block-image__crop-selection${canMoveSelection ? " is-movable" : ""}`}
        style={selectionStyle}
        onPointerDown={(event) => begin("move", event)}
        onPointerMove={move}
        onPointerUp={end}
        onPointerCancel={end}
        onLostPointerCapture={end}
        role="presentation"
      >
        <div className="block-image__crop-grid" aria-hidden="true" />
        {liveDims && (
          <div className="block-image__crop-hud" aria-live="polite">
            {liveDims.w} × {liveDims.h} px
          </div>
        )}
        {!canMoveSelection && !draggingHandle && (
          <div className="block-image__crop-tip" aria-hidden="true">
            拖动四角或边缘调整裁剪范围
          </div>
        )}
        {EDGE_HANDLES.map((handle) => (
          <button
            key={handle.id}
            type="button"
            className={`block-image__crop-handle block-image__crop-handle--${handle.id}`}
            aria-label={handle.label}
            onPointerDown={(event) => begin(handle.id, event)}
            onPointerMove={move}
            onPointerUp={end}
            onPointerCancel={end}
            onLostPointerCapture={end}
          />
        ))}
      </div>
    </div>
  );
}
