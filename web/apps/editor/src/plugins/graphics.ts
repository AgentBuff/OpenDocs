import { wordCounts } from "./pluginText.js";

export const themes = {
  海蓝: ["#265ad9", "#008689", "#334461", "#e18937", "#8045c5", "#2579b9"],
  森林: ["#16614d", "#748a31", "#d67737", "#095979", "#993548", "#259d8e"],
  暮色: ["#593b9b", "#b65981", "#396a9b", "#dc7742", "#6f4680", "#898530"],
};
export type Palette = keyof typeof themes;
type Context = CanvasRenderingContext2D;

function surface(width: number, height: number, bg = "#ffffff") {
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext("2d");
  if (!ctx) throw Error("当前浏览器不支持绘图");
  ctx.fillStyle = bg;
  ctx.fillRect(0, 0, width, height);
  ctx.textAlign = "center";
  ctx.textBaseline = "middle";
  return ctx;
}
export function png(canvas: HTMLCanvasElement, title: string) {
  return new Promise<File>((resolve, reject) =>
    canvas.toBlob(
      (blob) =>
        blob ? resolve(new File([blob], title + ".png", { type: "image/png" })) : reject(Error("无法生成 PNG")),
      "image/png",
    ),
  );
}
function label(
  c: Context,
  text: string,
  x: number,
  y: number,
  size: number,
  color: string,
  width: number,
  bold = false,
) {
  c.fillStyle = color;
  c.font = (bold ? "bold " : "") + size + "px sans-serif";
  c.fillText(text, x, y, width);
}
export function cloud(text: string, exclude: string, palette: Palette) {
  const words = wordCounts(text, exclude, 36);
  if (!words.length) throw Error("请填写要统计的文字，或减少排除词");
  const c = surface(960, 600);
  const colors = themes[palette];
  const placed: { x: number; y: number; w: number; h: number }[] = [];
  for (const { word, count } of words) {
    const max = words[0].count;
    let size = 24 + Math.round(66 * Math.sqrt(count / max));
    c.font = "bold " + size + "px sans-serif";
    size = Math.min(size, Math.floor((680 * size) / c.measureText(word).width));
    for (; size >= 14; size = Math.floor(size * 0.8)) {
      c.font = "bold " + size + "px sans-serif";
      const w = c.measureText(word).width + 16,
        h = size * 1.12 + 8;
      let done = false;
      for (let i = 0; i < 1400; i++) {
        const r = 14 * Math.sqrt(i),
          a = i * 2.39996;
        const x = 480 + r * Math.cos(a),
          y = 300 + r * 0.64 * Math.sin(a);
        if (
          x < w / 2 + 18 ||
          x > 942 - w / 2 ||
          y < h / 2 + 18 ||
          y > 582 - h / 2 ||
          placed.some((p) => Math.abs(p.x - x) < (w + p.w) / 2 && Math.abs(p.y - y) < (h + p.h) / 2)
        )
          continue;
        label(c, word, x, y, size, colors[placed.length % colors.length], w, true);
        placed.push({ x, y, w, h });
        done = true;
        break;
      }
      if (done) break;
    }
  }
  return png(c.canvas, "词云");
}

export type ChartKind = "柱形图" | "折线图" | "环形图";
export function chartValues(data: string, kind: ChartKind) {
  const rows = data.trim().split(/\r?\n/);
  if (rows.length > 12) throw Error("每次最多绘制 12 行数据");
  const values = rows.map((line, index) => {
    const parts = line.trim().split(/\s*[,，\t]\s*|\s+(?=[+-]?[\d.]+$)/u);
    const n = Number(parts[1]);
    if (parts.length !== 2 || !parts[0] || !parts[1] || !Number.isFinite(n) || Math.abs(n) > 1e12)
      throw Error("第 " + (index + 1) + " 行需要名称和数值，请用逗号或制表符分开");
    return { name: parts[0], n };
  });
  if (kind === "折线图" && values.length < 2) throw Error("折线图至少需要两行数据");
  if (kind === "环形图" && (values.some((v) => v.n < 0) || values.every((v) => !v.n)))
    throw Error("环形图需要非负数且总和大于零");
  return values;
}
export function chart(text: string, title: string, kind: ChartKind, palette: Palette) {
  const values = chartValues(text, kind),
    colors = themes[palette];
  const c = surface(960, 600);
  label(c, title || kind, 480, 51, 32, "#152238", 880, true);
  if (kind === "环形图") {
    const total = values.reduce((sum, v) => sum + v.n, 0);
    let start = -Math.PI / 2;
    values.forEach(({ n, name }, i) => {
      const share = n / total,
        end = start + Math.PI * 2 * share,
        color = colors[i % colors.length];
      c.strokeStyle = color;
      c.lineWidth = 79;
      c.beginPath();
      c.arc(288, 329, 160, start, end);
      c.stroke();
      start = end;
      const y = 330 + (i - (values.length - 1) / 2) * 38;
      c.fillStyle = color;
      c.fillRect(552, y - 8, 16, 16);
      c.textAlign = "left";
      label(c, name, 584, y, 22, "#36445a", 210);
      c.textAlign = "right";
      label(c, (share * 100).toFixed(1) + "%", 904, y, 22, "#36445a", 96, true);
    });
    c.textAlign = "center";
    label(c, "合计", 288, 301, 22, "#59687b", 170);
    label(c, String(Number(total.toPrecision(10))), 288, 348, 34, "#152238", 190, true);
  } else {
    const ns = values.map((v) => v.n),
      max = Math.max(0, ...ns),
      min = Math.min(0, ...ns);
    const y = (n: number) => 504 - ((n - min) / (max - min || 1)) * 360;
    const step = 848 / values.length,
      x = (i: number) => 56 + (i + 0.5) * step;
    c.fillStyle = "#d6deed";
    c.fillRect(48, y(0), 864, 2);
    if (kind === "折线图") {
      c.strokeStyle = colors[0];
      c.lineWidth = 5;
      c.beginPath();
      ns.forEach((v, i) => c.lineTo(x(i), y(v)));
      c.stroke();
    }
    values.forEach(({ n, name }, i) => {
      const width = Math.min(108, step * 0.58);
      c.fillStyle = colors[kind === "折线图" ? 0 : i % colors.length];
      if (kind === "柱形图") c.fillRect(x(i) - width / 2, y(n), width, y(0) - y(n));
      else {
        c.beginPath();
        c.arc(x(i), y(n), 9, 0, Math.PI * 2);
        c.fill();
      }
      label(c, String(n), x(i), y(n) + (n < 0 ? 24 : -25), 21, "#243751", step - 10, true);
      label(c, name, x(i), 566, 22, "#36445a", step - 10);
    });
  }
  return png(c.canvas, "数据图表");
}

export const photoSizes = { 一寸: [295, 413], 二寸: [413, 579], 小二寸: [413, 531] } as const;
export async function portrait(
  file: File,
  size: keyof typeof photoSizes,
  zoom: number,
  x: number,
  y: number,
  bg: string,
  tolerance: number,
) {
  const picture = await createImageBitmap(file);
  try {
    const [w, h] = photoSizes[size],
      c = surface(w, h, bg);
    const scale = (Math.max(w / picture.width, h / picture.height) * zoom) / 100;
    const width = picture.width * scale,
      height = picture.height * scale;
    c.drawImage(picture, ((w - width) * x) / 100, ((h - height) * y) / 100, width, height);
    if (tolerance > 0) {
      // Replace only colours connected to the top corners in a plain studio backdrop.
      const data = c.getImageData(0, 0, w, h),
        rgb = data.data;
      const color = [1, 3, 5].map((i) => parseInt(bg.slice(i, i + 2), 16));
      for (const seed of [0, w - 1]) {
        const target = rgb.slice(seed * 4, seed * 4 + 3),
          filled = new Uint8Array(w * h),
          stack = [seed];
        while (stack.length) {
          const pos = stack.pop()!;
          if (filled[pos]) continue;
          filled[pos] = 1;
          const offset = 4 * pos;
          if (target.some((v, i) => Math.abs(rgb[offset + i] - v) > tolerance)) continue;
          rgb.set(color, offset);
          if (pos % w) stack.push(pos - 1);
          if (pos % w < w - 1) stack.push(pos + 1);
          if (pos >= w) stack.push(pos - w);
          if (pos < w * (h - 1)) stack.push(pos + w);
        }
      }
      c.putImageData(data, 0, 0);
    }
    return await png(c.canvas, "证件照-" + size);
  } finally {
    picture.close();
  }
}
export function sticker(emoji: string, caption: string, tone: Palette) {
  const c = surface(400, 400, "transparent");
  label(c, emoji, 200, caption ? 153 : 195, caption ? 230 : 288, "#192b41", 366);
  if (caption) {
    c.beginPath();
    c.roundRect(27, 288, 346, 84, 42);
    c.fillStyle = themes[tone][0];
    c.fill();
    label(c, caption, 200, 330, 42, "white", 298, true);
  }
  return png(c.canvas, "表情贴纸");
}

export async function ticker(text: string, theme: Palette, delay: number, signal: AbortSignal) {
  const { GIFEncoder, applyPalette } = await import("gifenc");
  const w = 600,
    h = 128,
    c = surface(w, h),
    encoder = GIFEncoder();
  const bg = themes[theme][0],
    rgb = [1, 3, 5].map((i) => parseInt(bg.slice(i, i + 2), 16));
  const palette = Array.from({ length: 32 }, (_, i) => rgb.map((v) => Math.round(v + ((255 - v) * i) / 31)));
  c.font = "bold 52px sans-serif";
  const width = Math.min(1850, c.measureText(text).width);
  const frames = Math.ceil((width + w) / 16);
  for (let i = 0; i < frames; i++) {
    if (signal.aborted) throw new DOMException("取消", "AbortError");
    c.fillStyle = bg;
    c.fillRect(0, 0, w, h);
    label(
      c,
      text,
      w + width / 2 - (((i + Math.floor(frames / 2)) % frames) * (width + w)) / frames,
      h / 2,
      52,
      "white",
      width,
      true,
    );
    const indices = applyPalette(c.getImageData(0, 0, w, h).data, palette);
    encoder.writeFrame(indices, w, h, { palette, delay, repeat: 0 });
    if (i % 8 === 0) await new Promise((resolve) => setTimeout(resolve, 0));
  }
  encoder.finish();
  return new File([Uint8Array.from(encoder.bytes())], "弹幕动图.gif", { type: "image/gif" });
}
