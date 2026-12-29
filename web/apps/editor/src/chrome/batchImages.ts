import type { DocumentModel } from "@open-office/schema/artifact";
import { authFetch } from "../auth/index.js";

export const imageActions = {
  all: "批量图片下载",
  rename: "批量图片重命名",
  watermark: "批量图片加水印",
  compress: "批量图片压缩",
};
export type ImageMode = keyof typeof imageActions;
export const qualities = { 轻度: 0.9, 中度: 0.76, 重度: 0.5 };
export interface ImageItem {
  id: string;
  assetId: string;
  name: string;
  size: number;
  mime: string;
}
export interface ImageOptions {
  keepName: boolean;
  custom: boolean;
  prefix: string;
  number: boolean;
  numberLast: boolean;
  watermark: string;
  tiled: boolean;
  gifAsPng: boolean;
  quality: keyof typeof qualities;
}
export const defaults: ImageOptions = {
  keepName: true,
  custom: true,
  prefix: "",
  number: true,
  numberLast: false,
  watermark: "",
  tiled: false,
  gifAsPng: false,
  quality: "中度",
};

// Traverse the block tree so selection and numbering follow reading order
// even when only a small part of the document has mounted.
export function documentImages(model: DocumentModel) {
  const lookup = new Map(model.blocks.map((b) => [b.id, b]));
  const result: ImageItem[] = [];
  const pending = [...model.root].reverse();
  while (pending.length) {
    const block = lookup.get(pending.pop()!);
    if (!block) continue;
    if (block.data.type === "image") {
      const { assetId } = block.data.data;
      result.push({ id: block.id, assetId, name: "图片" + (result.length + 1), size: 0, mime: "" });
    }
    for (let i = block.children.length - 1; i >= 0; i--) pending.push(block.children[i]!);
  }
  return result;
}

export function safeBase(input: string) {
  return Array.from(
    input
      .normalize("NFC")
      .replace(/[\\/:*?"<>|\u0000-\u001f]/g, "_")
      .replace(/^[. ]+|[. ]+$/g, ""),
  )
    .slice(0, 52)
    .join("");
}

export function nameImages(items: ImageItem[], mode: ImageMode, options: ImageOptions) {
  const used = new Set<string>();
  return items.map(({ name }, i) => {
    const original = safeBase(name.replace(/\.[a-z0-9]{1,8}$/i, "")) || "图片";
    const parts =
      mode !== "rename"
        ? [original]
        : [options.custom && safeBase(options.prefix), options.keepName && original].filter(Boolean);
    if (mode === "rename" && options.number) {
      if (options.numberLast) parts.push(String(i + 1));
      else parts.unshift(String(i + 1));
    }
    const stem = safeBase(parts.join("_"));
    if (!stem) return "";
    let unique = stem;
    for (let n = 2; used.has(unique.toLowerCase()); n++) unique = stem + "_" + n;
    used.add(unique.toLowerCase());
    return unique;
  });
}

const types: Record<string, string> = {
  "image/png": "png",
  "image/jpeg": "jpg",
  "image/webp": "webp",
  "image/gif": "gif",
  "image/svg+xml": "svg",
  "image/bmp": "bmp",
  "image/avif": "avif",
};
export function eligible(item: ImageItem, mode: ImageMode) {
  return (
    mode === "all" ||
    mode === "rename" ||
    !item.mime ||
    ["image/png", "image/jpeg", "image/webp", "image/gif"].includes(item.mime)
  );
}

export async function prepareImage(
  url: string,
  name: string,
  mode: ImageMode,
  opts: ImageOptions,
  signal: AbortSignal,
) {
  const response = await authFetch(url, { signal });
  if (!response.ok) throw new Error("图片读取失败，请检查访问权限。");
  const blob = await response.blob();
  const mime = blob.type.split(";")[0];
  if (!types[mime]) throw new Error("不支持的图片格式");
  const original = new File([blob], name + "." + types[mime], { type: mime });
  if (mode === "all" || mode === "rename") return original;
  if (!["image/png", "image/jpeg", "image/webp", "image/gif"].includes(mime)) throw new Error("请选择 PNG、JPEG、GIF 或 WebP 图片。");
  if (await mayAnimate(original)) {
    const file = await processAnimation(original, name, mode, opts, signal);
    if (file) return file;
  }
  const bitmap = await createImageBitmap(blob);
  const canvas = document.createElement("canvas");
  try {
    signal.throwIfAborted();
    if (bitmap.width * bitmap.height > 32_000_000) throw new Error("图片尺寸过大，请分开处理。");
    const w = (canvas.width = bitmap.width),
      h = (canvas.height = bitmap.height);
    const ctx = canvas.getContext("2d");
    if (!ctx) throw new Error("当前浏览器无法处理图片");
    ctx.drawImage(bitmap, 0, 0);
    if (mode === "watermark") drawWatermark(ctx, w, h, opts);
    const output = mode === "compress" ? "image/webp" : "image/png";
    const result = await new Promise<Blob | null>((resolve) =>
      canvas.toBlob(resolve, output, qualities[opts.quality]),
    );
    if (!result || result.type !== output) throw new Error("图片编码失败，原图已保留。");
    if (mode === "compress" && result.size >= blob.size) return original;
    return new File([result], name + "." + types[output], { type: output });
  } finally {
    bitmap.close();
    canvas.width = canvas.height = 0;
  }
}

function drawWatermark(ctx: CanvasRenderingContext2D, w: number, h: number, opts: ImageOptions) {
  const text = opts.watermark.trim();
  if (!text) throw new Error("请输入水印文字");
  const font = Math.max(1, Math.round(Math.min(w, h) * 0.075));
  ctx.font = `600 ${font}px sans-serif`;
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  ctx.fillStyle = "rgba(255,255,255,.78)";
  ctx.strokeStyle = "rgba(0,0,0,.35)";
  ctx.lineWidth = Math.max(1, font / 10);
  const stamp = (x: number, y: number, limit: number) => {
    ctx.strokeText(text, x, y, limit);
    ctx.fillText(text, x, y, limit);
  };
  if (opts.tiled) {
    for (let y = 0; y < 3; y++)
      for (let x = 0; x < 3; x++) {
        ctx.save();
        ctx.translate(((x + 0.5) * w) / 3, ((y + 0.5) * h) / 3);
        ctx.rotate(-Math.PI / 8);
        stamp(0, 0, Math.min(w * 0.28, h * 0.45));
        ctx.restore();
      }
  } else stamp(w / 2, h / 2, w * 0.9);
}

// APNG declares acTL before the first IDAT. Do not scan compressed pixels for markers.
async function mayAnimate(file: File) {
  if (file.type === "image/gif") return true;
  if (file.type === "image/webp") {
    const header = new Uint8Array(await file.slice(0,21).arrayBuffer());
    return String.fromCharCode(...header.slice(12,16)) === "VP8X" && !!(header[20] & 2);
  }
  if (file.type !== "image/png") return false;
  const data = new DataView(await file.arrayBuffer());
  for (let offset = 8; offset + 12 <= data.byteLength; offset += 12 + data.getUint32(offset)) {
    const type = data.getUint32(offset + 4);
    if (type === 0x6163544c) return true; // acTL
    if (type === 0x49444154) return false; // IDAT
  }
  return false;
}

async function processAnimation(original: File, name: string, mode: ImageMode, opts: ImageOptions, signal: AbortSignal) {
  if (typeof ImageDecoder === "undefined" || !await ImageDecoder.isTypeSupported(original.type)) {
    throw new Error("当前浏览器不支持处理此动图，已保留原文件。");
  }
  const decoder = new ImageDecoder({ data: await original.arrayBuffer(), type: original.type, preferAnimation: true });
  const canvas = document.createElement("canvas");
  try {
    await decoder.tracks.ready;
    const track = decoder.tracks.selectedTrack;
    if (!track) throw new Error("未能读取动图。");
    if (!track.animated && original.type === "image/gif") return null;
    if (!track.animated || track.frameCount < 1) throw new Error("未能读取全部动画帧，已保留原图。");
    const limit = "动图超过 240 帧或累计 3200 万像素，已保留原图。";
    if (track.frameCount > 240) throw new Error(limit);
    const { GIFEncoder, quantize, applyPalette } = await import("gifenc");
    const png = original.type !== "image/gif" || opts.gifAsPng
      ? (await import("./animatedPng.js")).animatedPng(track.frameCount, track.repetitionCount,
          mode === "compress" ? ({ 轻度: 1, 中度: 6, 重度: 9 } as const)[opts.quality] : 6)
      : null;
    const gif = GIFEncoder();
    const colors = mode === "watermark" ? 256 : ({ 轻度: 224, 中度: 160, 重度: 96 })[opts.quality];
    const repeat = track.repetitionCount === Infinity ? 0 : track.repetitionCount || -1;
    const ctx = canvas.getContext("2d", { willReadFrequently: true });
    if (!ctx) throw new Error("当前浏览器无法处理图片");
    for (let frameIndex = 0; frameIndex < track.frameCount; frameIndex++) {
      signal.throwIfAborted();
      const { image } = await decoder.decode({ frameIndex });
      try {
        const { displayWidth: w, displayHeight: h } = image;
        if (w * h * track.frameCount > 32_000_000 || w > 65535 || h > 65535) throw new Error(limit);
        if (frameIndex === 0) { canvas.width = w; canvas.height = h; }
        if (canvas.width !== w || canvas.height !== h) throw new Error("动图帧尺寸不一致。");
        ctx.clearRect(0, 0, w, h);
        ctx.drawImage(image, 0, 0);
        if (mode === "watermark") drawWatermark(ctx, w, h, opts);
        const frame = ctx.getImageData(0, 0, w, h);
        if (png) {
          png.add(frame, image.duration ?? 100000);
          continue;
        }
        const pixels = frame.data;
        const palette = quantize(pixels, colors - 1);
        const indices = applyPalette(pixels, palette);
        const transparentIndex = palette.length;
        palette.push([0, 0, 0]);
        for (let i = 0; i < indices.length; i++) if (pixels[4 * i + 3] < 128) indices[i] = transparentIndex;
        gif.writeFrame(indices, w, h, { palette, delay: (image.duration ?? 100000) / 1000, repeat,
          transparent: true, transparentIndex, dispose: 2 });
      } finally { image.close(); }
    }
    signal.throwIfAborted();
    if (!png) gif.finish();
    const result = png ? png.finish(name) : new File([Uint8Array.from(gif.bytes())], name + ".gif", { type: "image/gif" });
    return mode === "compress" && result.size >= original.size ? original : result;
  } finally { decoder.close(); canvas.width = canvas.height = 0; }
}
