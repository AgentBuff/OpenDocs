export const ZOOM_PRESETS = [50, 75, 100, 125, 150, 200, 300, 400] as const;
export const MIN_ZOOM = ZOOM_PRESETS[0];
export const MAX_ZOOM = ZOOM_PRESETS[ZOOM_PRESETS.length - 1];
