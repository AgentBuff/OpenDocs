import { useCallback, useState } from "react";
import { CANVAS_BG_COLORS, CANVAS_GRID_OPTIONS, type Camera, type CanvasGridKind } from "./whiteboardTypes.js";

interface ViewPreferences {
  gridKind: CanvasGridKind;
  canvasBg: string | null;
  wheelMode: "pan" | "zoom";
}

const defaults: ViewPreferences = { gridKind: "dots", canvasBg: null, wheelMode: "pan" };

function loadPreferences(key: string): ViewPreferences {
  try {
    const stored = JSON.parse(localStorage.getItem(key) ?? "null");
    return {
      gridKind: CANVAS_GRID_OPTIONS.find(option => option.id === stored?.gridKind)?.id ?? defaults.gridKind,
      canvasBg: CANVAS_BG_COLORS.find(option => option.value === stored?.canvasBg)?.value ?? defaults.canvasBg,
      wheelMode: stored?.wheelMode === "zoom" ? "zoom" : "pan",
    };
  } catch {
    return defaults;
  }
}

// Personal display settings belong to this browser, outside the shared scene.
export function useWhiteboardView(id: string) {
  const key = "agentbuff:whiteboard:view:v1:" + id;
  const [view, setView] = useState(() => loadPreferences(key));
  const changeView = useCallback((change: Partial<ViewPreferences>) => {
    const next = { ...view, ...change };
    setView(next);
    try { localStorage.setItem(key, JSON.stringify(next)); } catch { /* Session-only when storage is unavailable. */ }
  }, [key, view]);
  return { ...view, changeView };
}

export function zoomAt(camera: Camera, scale: number, x: number, y: number): Camera {
  const next = Math.min(4, Math.max(0.15, Number(scale.toFixed(3))));
  if (next === camera.scale) return camera;
  const ratio = next / camera.scale;
  return { x: x - (x - camera.x) * ratio, y: y - (y - camera.y) * ratio, scale: next };
}

export function gridStep(scale: number) {
  let step = 24 * scale;
  // At low zoom, keep every second grid line anchored to the same world coordinates.
  while (step > 0 && step < 10) step *= 2;
  return step;
}
