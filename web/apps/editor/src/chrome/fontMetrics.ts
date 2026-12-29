import { useState } from "react";
import type { ToolbarSelectionState } from "../toolbar/selectionState.js";

// Preserve the exact CSS pixel value across changes of display unit. Only
// explicit number edits should turn the rounded field back into model units.
export const spacingUnits = {
  磅: 96 / 72,
  英寸: 96,
  厘米: 96 / 2.54,
  毫米: 96 / 25.4,
};
type Unit = keyof typeof spacingUnits;
export const spacingModes = ["标准", "加宽", "紧缩"] as const;
type Mode = (typeof spacingModes)[number] | "";
const display = (px: number | null, unit: Unit) =>
  px === null
    ? ""
    : String(Number((Math.abs(px) / spacingUnits[unit]).toFixed(2)));

export function useFontMetrics(value: ToolbarSelectionState) {
  const initial = value.letterSpacing === undefined ? 0 : value.letterSpacing;
  const originalScale = value.charScale === undefined ? 100 : value.charScale;
  const [scaleText, setScaleText] = useState(String(originalScale ?? ""));
  const [unit, setUnit] = useState<Unit>("磅");
  const [mode, setMode] = useState<Mode>(
    initial === null
      ? ""
      : initial === 0
        ? "标准"
        : initial > 0
          ? "加宽"
          : "紧缩",
  );
  const [input, setInput] = useState(() => display(initial, "磅"));
  const [pixels, setPixels] = useState(initial);
  const scale =
    scaleText === "" && originalScale === null ? null : Number(scaleText);
  const invalidScale =
    scale !== null && (!Number.isInteger(scale) || scale < 1 || scale > 600);
  const invalidSpacing =
    mode !== "" &&
    (input === "" ||
      Number(input) < 0 ||
      pixels === null ||
      !Number.isFinite(pixels) ||
      Math.abs(pixels) > 128);
  const changeMode = (next: Mode) => {
    const amount = Math.abs(pixels ?? 0) || spacingUnits.磅;
    const px = next === "标准" ? 0 : next === "紧缩" ? -amount : amount;
    setMode(next);
    setPixels(px);
    setInput(display(px, unit));
  };
  const editSpacing = (text: string) => {
    const amount = Number(text) * spacingUnits[unit];
    setInput(text);
    if (mode === "" || mode === "标准") setMode(amount > 0 ? "加宽" : "标准");
    setPixels(mode === "紧缩" ? -amount : amount);
  };
  const changeUnit = (next: Unit) => {
    if (invalidSpacing) return;
    setUnit(next);
    setInput(display(pixels, next));
  };
  const changes: { charScale?: number | null; letterSpacing?: number | null } =
    {};
  if (!invalidScale && scale !== null && scale !== originalScale)
    changes.charScale = scale === 100 ? null : scale;
  if (!invalidSpacing && pixels !== null && pixels !== initial)
    changes.letterSpacing = pixels || null;
  return {
    scaleText,
    setScaleText,
    mode,
    changeMode,
    input,
    editSpacing,
    unit,
    changeUnit,
    invalidScale,
    invalidSpacing,
    changes,
    previewScale: invalidScale ? 100 : (scale ?? 100),
    previewSpacing: invalidSpacing ? 0 : (pixels ?? 0),
  };
}
