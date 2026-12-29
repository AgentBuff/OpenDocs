import { useRef, type PointerEvent, type RefObject } from "react";

import type { ImagePlacement } from "@open-office/schema/artifact";
export type { ImagePlacement };

const MOVE_THRESHOLD = 5;

function clamp(value: number, minimum: number, maximum: number) {
  return Math.min(Math.max(value, minimum), maximum);
}

/**
 * Keeps image movement as an object-local interaction. The document still
 * owns the persisted placement; pointer movement only renders a transient
 * preview and produces one semantic placement patch on pointer-up.
 */
export function useImageMove({
  frameRef,
  placement,
  onPreview,
  onCommit,
  onCancel,
}: {
  frameRef: RefObject<HTMLElement>;
  placement: ImagePlacement;
  onPreview: (placement: ImagePlacement | null) => void;
  onCommit: (placement: ImagePlacement) => void;
  onCancel: () => void;
}) {
  const dragRef = useRef<{
    pointerId: number;
    scale: number;
    startX: number;
    startY: number;
    placement: ImagePlacement;
    minOffsetX: number;
    maxOffsetX: number;
    minOffsetY: number;
    moved: boolean;
    preview: ImagePlacement;
  } | null>(null);

  const onPointerDown = (event: PointerEvent<HTMLDivElement>) => {
    if (
      dragRef.current || event.button !== 0
      || (event.target instanceof Element && event.target.closest(".block-image__resize-handle, .block-image__crop-overlay, .block-image__toolbar"))
    ) return;
    const frame = frameRef.current;
    if (!frame) return;
    event.preventDefault();
    const rect = frame.getBoundingClientRect();
    const scale = rect.width / frame.offsetWidth || 1;
    const containingRow = frame.closest(".block-row__body")?.getBoundingClientRect();
    const page = frame.closest(".block-editor__page")?.getBoundingClientRect();
    dragRef.current = {
      pointerId: event.pointerId,
      scale,
      startX: event.clientX,
      startY: event.clientY,
      placement,
      minOffsetX: containingRow ? placement.offsetX + (containingRow.left - rect.left) / scale : -8192,
      maxOffsetX: containingRow ? placement.offsetX + (containingRow.right - rect.right) / scale : 8192,
      minOffsetY: page ? placement.offsetY + (page.top - rect.top) / scale : -8192,
      moved: false,
      preview: placement,
    };
    event.currentTarget.setPointerCapture(event.pointerId);
  };

  const onPointerMove = (event: PointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current;
    if (!drag || drag.pointerId !== event.pointerId) return;
    const deltaX = event.clientX - drag.startX;
    const deltaY = event.clientY - drag.startY;
    if (!drag.moved && Math.hypot(deltaX, deltaY) < MOVE_THRESHOLD) return;
    drag.moved = true;
    drag.preview = {
      offsetX: Math.round(clamp(drag.placement.offsetX + deltaX / drag.scale, drag.minOffsetX, drag.maxOffsetX)),
      offsetY: Math.round(Math.max(drag.minOffsetY, drag.placement.offsetY + deltaY / drag.scale)),
    };
    const side = drag.placement.wrapSide;
    if (side) {
      const cross = drag.placement.offsetX + deltaX / drag.scale >
        (drag.minOffsetX + drag.maxOffsetX) / 2;
      drag.preview.wrapSide = Math.abs(deltaX) < MOVE_THRESHOLD ? side : cross ? "right" : "left";
      drag.preview.offsetX = drag.preview.wrapSide === "right" ? 0
        : side === "right" ? 0 : drag.preview.offsetX;
      drag.preview.offsetY = clamp(drag.preview.offsetY, 0, 8192);
    }
    onPreview(drag.preview);
  };

  const finish = (event: PointerEvent<HTMLDivElement>, commit: boolean) => {
    const drag = dragRef.current;
    if (!drag || drag.pointerId !== event.pointerId) return;
    dragRef.current = null;
    if (event.currentTarget.hasPointerCapture(event.pointerId)) event.currentTarget.releasePointerCapture(event.pointerId);
    if (commit && drag.moved) onCommit(drag.preview);
    else onCancel();
  };

  return {
    onPointerDown,
    onPointerMove,
    onPointerUp: (event: PointerEvent<HTMLDivElement>) => finish(event, true),
    onPointerCancel: (event: PointerEvent<HTMLDivElement>) => finish(event, false),
    onLostPointerCapture: (event: PointerEvent<HTMLDivElement>) => finish(event, false),
  };
}
