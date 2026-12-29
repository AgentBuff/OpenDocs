import {
  projectWordArt,
  loadWasmDocumentEngine,
} from "@open-office/document-engine";
import { drawingLines } from "../../runtime/drawingText.js";
import type { ShapeSettings } from "./shapeView.js";

export const boxFonts = '"Microsoft YaHei", "PingFang SC", sans-serif';
const ns = "http://www.w3.org/2000/svg";

// Wrap by grapheme rather than UTF-16 code unit. A fixed frame clips overflow,
// but the persisted string and the native text editor always retain every line.
export function boxLines(s: ShapeSettings) {
  const pad = 8 + s.weight,
    step = s.fontPx * 1.4;
  if (
    s.textWarp !== "textNoShape" &&
    (s.label.length <= 1024 ||
      projectWordArt({ ...s.raw, label: s.label }) != null)
  ) {
    const lines = s.label.split("\n");
    return {
      lines,
      art: true,
      pad,
      step,
      needed: Math.ceil(2 * pad + lines.length * s.fontPx * 2.08),
    };
  }
  const length = (s.vertical ? s.height : s.width) - 2 * pad;
  const ctx = document.createElement("canvas").getContext("2d");
  if (ctx)
    ctx.font =
      (s.italic ? "italic " : "") +
      (s.bold ? "bold " : "") +
      s.fontPx +
      "px " +
      boxFonts;
  const lines = drawingLines(
    s.label.replaceAll("\t", "    "),
    (ch) =>
      s.vertical && !/^[ -~]$/.test(ch)
        ? s.fontPx
        : (ctx?.measureText(ch).width ?? s.fontPx),
    () => length,
    Math.floor(960 / step) + 1,
  );
  return {
    lines,
    art: false,
    pad,
    step,
    needed: Math.ceil(2 * pad + lines.length * step),
  };
}

export function paintBox(svg: SVGSVGElement, s: ShapeSettings) {
  svg.dataset.textBox = s.vertical ? "vertical" : "horizontal";
  svg.style.overflow = "hidden";
  const frame = document.createElementNS(ns, "rect");
  function attrs(el: SVGElement, values: Record<string, string | number>) {
    for (const [key, value] of Object.entries(values))
      el.setAttribute(key, String(value));
  }
  attrs(frame, {
    x: s.weight / 2,
    y: s.weight / 2,
    width: s.width - s.weight,
    height: s.height - s.weight,
    fill: s.noFill ? "none" : s.fill,
    stroke: s.noStroke ? "none" : s.stroke,
    "stroke-width": s.weight,
    "stroke-dasharray": s.dashed ? s.weight * 3 + " " + s.weight * 2 : "none",
  });
  svg.append(frame);
  const { lines, pad, step } = boxLines(s);
  const length = s.vertical ? s.height : s.width;
  const start =
    s.textAlign === "left"
      ? pad
      : s.textAlign === "center"
        ? length / 2
        : length - pad;
  const group = document.createElementNS(ns, "g");
  attrs(group, {
    "font-size": s.fontPx,
    "font-family": boxFonts,
    "font-weight": s.bold ? "bold" : "normal",
    "font-style": s.italic ? "italic" : "normal",
    "text-anchor":
      s.textAlign === "left"
        ? "start"
        : s.textAlign === "center"
          ? "middle"
          : "end",
    "dominant-baseline": "central",
    "writing-mode": s.vertical ? "vertical-rl" : "horizontal-tb",
    fill: s.ink,
  });
  group.style.whiteSpace = "pre";
  if (s.textWarp !== "textNoShape") {
    const glyphs = projectWordArt({
      ...s.raw,
      shapeKind: "rectangle",
      textBox: true,
      width: s.width,
      height: s.height,
      label: s.label,
      textWarp: s.textWarp,
    });
    if (glyphs === undefined) {
      void loadWasmDocumentEngine().then(() => {
        svg.replaceChildren();
        paintBox(svg, s);
      });
    } else if (glyphs) {
      svg.dataset.textWarp = s.textWarp;
      attrs(group, {
        "text-anchor": "middle",
        "writing-mode": "horizontal-tb",
      });
      for (const { text, advance, transform } of glyphs) {
        const t = document.createElementNS(ns, "text");
        attrs(t, {
          transform,
          textLength: advance,
          lengthAdjust: "spacingAndGlyphs",
        });
        t.textContent = text;
        group.append(t);
      }
      svg.append(group);
      return;
    }
  }
  for (const [i, line] of lines.entries()) {
    const pos = pad + (i + 0.5) * step;
    if (pos > (s.vertical ? s.width : s.height)) break;
    const t = document.createElementNS(ns, "text");
    attrs(t, {
      x: s.vertical ? s.width - pos : start,
      y: s.vertical ? start : pos,
    });
    t.textContent = line;
    group.append(t);
  }
  svg.append(group);
}
