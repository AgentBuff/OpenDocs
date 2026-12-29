import { floating } from "./floating.js";
import { paintBox } from "./boxView.js";
import { artById, shapeById, familiarShapes } from "./catalog.js";

export function newShape(shapeKind: string) {
  const preset = shapeById.get(shapeKind);
  if (!preset) throw new Error("没有找到该形状");
  const labels: Record<string, string> = {
    rect: "核心要点说明",
    rounded: "阶段里程碑",
    diamond: "是否通过评审？",
    flow: "执行评审",
  };
  const width =
    shapeKind === "flow" ? 414 : Math.round(Math.min(340, 150 * preset.ratio));
  return {
    shapeKind,
    label: labels[shapeKind] ?? "",
    fill: "#eff6ff",
    width,
    height: Math.round(width / preset.ratio),
  };
}
export function newTextBox(vertical: boolean) {
  return {
    ...newShape("rectangle"),
    textBox: true,
    vertical,
    width: vertical ? 116 : 320,
    height: vertical ? 262 : 110,
    align: "left",
    fill: "#ffffff",
    stroke: "#64748b",
    ink: "#172033",
    weight: 1,
    fontPx: 16,
  };
}
export type BoxMode =
  boolean | "horizontal" | "vertical" | { textWarp: string };
export function newWordArt(textWarp: string) {
  if (!artById.has(textWarp)) throw new Error("未知的艺术字形状");
  const ring = textWarp === "textCirclePour" || textWarp.startsWith("textRing");
  return {
    ...newTextBox(false),
    textWarp,
    label: "在此输入艺术字",
    textAlign: "center",
    align: "center",
    width: ring ? 240 : 364,
    height: ring ? 196 : 116,
    ink: "#214fc2",
    noFill: true,
    noStroke: true,
    bold: true,
    fontPx: 44,
  };
}
export function shapeOffset(value: unknown) {
  return typeof value === "number" && Number.isFinite(value)
    ? Math.max(0, Math.min(960, Math.round(value)))
    : 0;
}
export const shapeSize = (v: number) =>
  Math.min(960, Math.max(32, Math.round(v)));
const color = (v: unknown, fallback: string) =>
  typeof v === "string" && /^#[a-fA-F0-9]{6}$/.test(v) ? v : fallback;
export function shapeActionUrl(value: unknown) {
  if (typeof value !== "string" || value.length > 2048 || !/^https?:\/\/[^/]/i.test(value) || /[\s\\\x00-\x1f\x7f]/.test(value)) return "";
  try {
    const url = new URL(value);
    return url.username || url.password || url.href.length > 2048 ? "" : url.href;
  } catch {
    return "";
  }
}
export function shapeSettings(data: unknown) {
  const raw = (data && typeof data === "object" ? data : {}) as Record<
    string,
    unknown
  >;
  const preset =
    (typeof raw.shapeKind === "string" && shapeById.get(raw.shapeKind)) ||
    familiarShapes[0];
  const defaults = newShape(preset.id);
  const textBox = preset.id === "rectangle" && raw.textBox === true;
  const wrapSide =
    raw.wrapSide === "left" || raw.wrapSide === "right" ? raw.wrapSide : "none";
  const anchor = floating(raw);
  return {
    floating:anchor,
    wrapSide,
    preset,
    raw,
    actionUrl: shapeActionUrl(raw.actionUrl),
    textBox,
    textWarp:
      textBox && typeof raw.textWarp === "string" && artById.has(raw.textWarp)
        ? raw.textWarp
        : "textNoShape",
    fontPx:
      typeof raw.fontPx === "number" && Number.isInteger(raw.fontPx)
        ? Math.min(96, Math.max(8, raw.fontPx))
        : 16,
    textAlign:
      raw.textAlign === "center" || raw.textAlign === "right"
        ? raw.textAlign
        : "left",
    vertical: raw.vertical === true,
    bold: raw.bold === true,
    italic: raw.italic === true,
    noStroke: textBox && raw.noStroke === true,
    offsetX:
      !anchor && wrapSide === "none" && raw.align === "left"
        ? shapeOffset(raw.offsetX)
        : 0,
    offsetY: !anchor && wrapSide === "none" ? shapeOffset(raw.offsetY) : 0,
    label: typeof raw.label === "string" ? raw.label : defaults.label,
    fill: color(raw.fill, defaults.fill),
    stroke: color(raw.stroke, "#2563eb"),
    ink: color(raw.ink, "#172554"),
    noFill: raw.noFill === true,
    dashed: raw.dashed === true,
    flipX: raw.flipX === true,
    flipY: raw.flipY === true,
    angle: textBox
      ? 0
      : raw.angle === 90 || raw.angle === 180 || raw.angle === 270
        ? raw.angle
        : 0,
    weight:
      typeof raw.weight === "number" && [1, 2, 3, 4, 6].includes(raw.weight)
        ? raw.weight
        : 2,
    align: anchor ? "left" :
      wrapSide !== "none"
        ? wrapSide
        : raw.align === "left" || raw.align === "right"
          ? raw.align
          : "center",
    width:
      typeof raw.width === "number" && Number.isFinite(raw.width)
        ? shapeSize(raw.width)
        : defaults.width,
    height:
      typeof raw.height === "number" && Number.isFinite(raw.height)
        ? shapeSize(raw.height)
        : defaults.height,
  };
}
export function offsetStyle(width: number, x: number) {
  return "min(" + x + "px, max(0px, 100% - " + width + "px))";
}
export type ShapeSettings = ReturnType<typeof shapeSettings>;
export type ShapePatch = Partial<Omit<ShapeSettings, "raw" | "preset">>;

// Use the identical vector projection for the editable block, shared document and page preview.
export function shapeSvg(settings: ShapeSettings) {
  const { preset, angle, width, height, weight, label } = settings;
  const side = angle % 180 !== 0;
  const w = side ? height : width,
    h = side ? width : height;
  const ns = "http://www.w3.org/2000/svg";
  function svg<K extends keyof SVGElementTagNameMap>(
    tag: K,
    attrs: Record<string, number | string>,
  ) {
    const el = document.createElementNS(ns, tag);
    for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, String(v));
    return el;
  }
  const root = svg("svg", {
    class: "document-shape",
    viewBox: [0, 0, w, h].join(" "),
    width: w,
    height: h,
    role: "img",
    "aria-label":
      (settings.textBox ? "文本框" : preset.name) +
      (label ? " · " + label : ""),
    "data-shape": preset.id,
  });
  root.style.maxWidth = "100%";
  root.style.height = "auto";
  root.style.display = "block";
  root.style.marginInline =
    settings.align === "left"
      ? "0 auto"
      : settings.align === "right"
        ? "auto 0"
        : "auto";
  if (settings.offsetX)
    root.style.marginLeft = offsetStyle(w, settings.offsetX);
  if (settings.offsetY) root.style.marginTop = settings.offsetY + "px";
  if (settings.textBox) {
    paintBox(root, settings);
    return root;
  }
  const g = svg("g", {
    transform: "translate(" + w / 2 + " " + h / 2 + ") rotate(" + angle + ")",
  });
  const geom = svg("g", {
    transform:
      "scale(" +
      ((settings.flipX ? -1 : 1) * (width - weight - 3)) / 100 +
      " " +
      ((settings.flipY ? -1 : 1) * (height - weight - 3)) / 100 +
      ") translate(-50 -50)",
    stroke: settings.stroke,
    "stroke-width": weight,
    "stroke-linejoin": "round",
    "stroke-linecap": "round",
    "stroke-dasharray": settings.dashed
      ? weight * 3 + " " + weight * 2
      : "none",
  });
  for (const [path, fill] of [
    [preset.path, settings.noFill ? "none" : settings.fill],
    [preset.detail, "none"],
  ] as const) {
    if (path)
      geom.append(
        svg("path", {
          d: path,
          fill,
          "fill-rule": "evenodd",
          "vector-effect": "non-scaling-stroke",
        }),
      );
  }
  g.append(geom);
  function text(value: string, x: number, y: number, span: number) {
    if (!value) return;
    const font = Math.min(16, height * 0.2);
    const node = svg("text", {
      x,
      y,
      "text-anchor": "middle",
      "dominant-baseline": "central",
      "font-size": font,
      fill: settings.ink,
    });
    node.textContent = value;
    if (Array.from(value).length * font > span) {
      node.setAttribute("textLength", String(span));
      node.setAttribute("lengthAdjust", "spacingAndGlyphs");
    }
    g.append(node);
  }
  if (preset.id === "flow") {
    const dx = (width - weight - 3) * 0.36;
    text("输入阶段", -dx, 0, width * 0.24);
    text(label, 0, 0, width * 0.24);
    text("成果交付", dx, 0, width * 0.24);
  } else {
    const bubble = preset.id.startsWith("wedge"),
      leader = preset.id.startsWith("callout");
    text(
      label,
      leader ? width * 0.13 : 0,
      bubble || leader ? -height * 0.12 : 0,
      width *
        (leader || preset.id === "diamond" || preset.id === "rhombus"
          ? 0.57
          : 0.8),
    );
  }
  root.append(g);
  return root;
}

// The long image and OFD page renderer both use the same self-contained
// projection. Only one bitmap is decoded at a time, including on long pages.
export async function drawShape(
  ctx: CanvasRenderingContext2D,
  source: SVGSVGElement,
  x: number,
  y: number,
  w: number,
  h: number,
) {
  const node = source.cloneNode(true) as SVGSVGElement;
  node.removeAttribute("style");
  const svg = new XMLSerializer().serializeToString(node);
  const url = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml" }));
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    ctx.drawImage(img, x, y, w, h);
  } finally {
    URL.revokeObjectURL(url);
  }
}
