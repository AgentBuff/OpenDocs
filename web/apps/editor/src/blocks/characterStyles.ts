import type { CSSProperties } from "react";
import type { UnderlineStyle } from "@open-office/schema/artifact";

export const underlineNames = {
  solid: "单实线",
  double: "双下划线",
  thick: "粗实线",
  dotted: "点线",
  dashed: "虚线",
  dotDash: "点划线",
  dotDotDash: "双点划线",
  wavy: "波浪线",
  doubleWavy: "双波浪线",
} as const satisfies Record<UnderlineStyle, string>;

export const underlineOptions = [
  ["solid", "单实线 ───────"],
  ["double", "双下划线 ═══════"],
  ["thick", "粗实线 ━━━━━━━"],
  ["dotted", "点线 ·········"],
  ["dashed", "虚线 - - - - -"],
  ["dotDash", "点划线 ─·─·─·─"],
  ["dotDotDash", "双点划线 ─··─··─"],
  ["wavy", "波浪线 ～～～～"],
] as const satisfies ReadonlyArray<readonly [UnderlineStyle, string]>;

// Tencent's ribbon has eight quick choices. The dialog includes a ninth.
export const dialogUnderlineOptions = [...underlineOptions, ["doubleWavy", "双波浪线 〰〰〰"] as const];
export function capsCss(caps: import("@open-office/schema/artifact").FontCaps | null | undefined): CSSProperties {
  if (caps === "allCaps") return {textTransform: "uppercase"};
  if (caps === "smallCaps") return {fontVariantCaps: "small-caps"};
  return {};
}

export function secondWaveCss(ink?: string | null): CSSProperties {
  return {textDecorationLine:"underline", textDecorationStyle:"wavy", textDecorationColor: ink ?? undefined, textUnderlineOffset:"0.29em"};
}

export function underlineCss(line: UnderlineStyle, ink?: string | null): CSSProperties {
  const color = ink ? {textDecorationColor: ink} : {};
  if (line === "doubleWavy") return {...color, textDecorationStyle:"wavy", textUnderlineOffset:"0.08em"};
  if (line === "thick") return { ...color, textDecorationThickness: "0.14em" };
  if (line !== "dotDash" && line !== "dotDotDash") return { ...color, textDecorationStyle: line };
  // CSS has no dot-dash decoration. Clone the pattern for each wrapped fragment.
  const stops = line === "dotDash"
    ? "currentColor 0 7px,transparent 7px 10px,currentColor 10px 12px,transparent 12px 15px"
    : "currentColor 0 6px,transparent 6px 8px,currentColor 8px 10px,transparent 10px 12px,currentColor 12px 14px,transparent 14px 16px";
  return {
    ...color,
    textDecorationLine: "none",
    backgroundImage: "repeating-linear-gradient(90deg," + (ink ? stops.replaceAll("currentColor", ink) : stops) + ")",
    backgroundPosition: "left bottom",
    backgroundSize: "100% max(1px, 0.07em)",
    backgroundRepeat: "no-repeat",
    boxDecorationBreak: "clone",
    WebkitBoxDecorationBreak: "clone",
  };
}

// The snapshot stores CSS pixels. Word uses twentieths of a point (15 per CSS px).
export const spacingPoints = (pixels: number) => Math.round(pixels * 7.5) / 10;
export const spacingPixels = (points: number) => Math.round(points * 10) * 2 / 15;
export function spacingLabel(pixels: number) {
  if (!pixels) return "标准";
  const points = spacingPoints(pixels);
  const amount = Math.abs(spacingPixels(points) - pixels) < 0.0001
    ? points + " 磅" : Number(pixels.toFixed(4)) + " px";
  return (pixels > 0 ? "加宽 " : "紧缩 ") + amount;
}
