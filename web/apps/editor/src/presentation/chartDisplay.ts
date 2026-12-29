import type { PresentationV5ChartSpec } from "@open-office/schema";
import { colorCss } from "./presentationGeometry.js";

const palette = ["#2458d3", "#17a88b", "#ef9f28", "#8b5cf6", "#ef5e8d", "#40a9ff"];

// Share the scale, colors and legend across the canvas, thumbnails, PNG and playback.
export function chartDisplay(spec: PresentationV5ChartSpec) {
  const pie = spec.chartType === "pie";
  const color = (index: number) => (!pie && colorCss(spec.series[index]?.color)) || palette[index % palette.length]!;
  const labels = pie ? spec.categories : spec.series.map(item => item.name);
  const legend = labels.slice(0, 6).map((label, i) => {
    const chars = Array.from(label);
    const limit = Math.floor(32 / Math.min(labels.length, 6));
    const text = chars.length > limit ? chars.slice(0, limit - 1).join("") + "…" : label;
    return { color: color(i), label, text: i === 5 && labels.length > 6 ? "+" + (labels.length - 5) : text };
  });

  // Normalize before subtracting the endpoints. Large signed data can overflow
  // the difference even when each individual value is finite.
  let min = 0, max = 0;
  for (const series of spec.series) {
    for (const value of series.values) {
      min = Math.min(min, value);
      max = Math.max(max, value);
    }
  }
  const scale = Math.max(Math.abs(min), max) || 1;
  const range = (max / scale - min / scale) || 1;
  const position = (value: number) => (value / scale - min / scale) / range;
  const total = pie ? spec.series[0]!.values.reduce((sum, value) => sum + value / scale, 0) : 0;
  const fraction = (value: number) => total ? value / scale / total : 0;
  return { color, legend, position, fraction };
}
