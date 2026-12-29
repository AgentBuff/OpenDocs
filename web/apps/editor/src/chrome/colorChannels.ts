export type Tint = { h: number; s: number; v: number; a: number };
export type Channel = "r" | "g" | "b" | "a" | "hex";
export const clamp = (n: number, max = 1) => Math.max(0, Math.min(n, max));
const byte = (n: number) => Math.round(n).toString(16).padStart(2, "0");

export function toTint(
  r: number,
  g: number,
  b: number,
  a = 255,
  previousHue = 0,
): Tint {
  const max = Math.max(r, g, b),
    diff = max - Math.min(r, g, b);
  const sector =
    max === r ? g - b : max === g ? b - r + 2 * diff : r - g + 4 * diff;
  return {
    h: diff ? ((60 * sector) / diff + 360) % 360 : previousHue,
    s: max ? diff / max : 0,
    v: max / 255,
    a,
  };
}
export function channels({ h, s, v, a }: Tint) {
  const channel = (i: number) => {
    const k = (i + h / 60) % 6;
    return Math.round(255 * v * (1 - s * clamp(Math.min(k, 4 - k))));
  };
  const r = channel(5),
    g = channel(3),
    b = channel(1);
  const hex = byte(r) + byte(g) + byte(b);
  return {
    hex,
    r,
    g,
    b,
    a: Math.round((a / 255) * 100),
    token: "#" + hex + (a === 255 ? "" : byte(a)),
  };
}
export function hexTint(value: string, alpha = 255, hue = 0): Tint | null {
  let hex = value.trim().replace(/^#/, "");
  if (!/^([a-f\d]{3,4}|[a-f\d]{6}|[a-f\d]{8})$/i.test(hex)) return null;
  if (hex.length < 5) hex = [...hex].map((c) => c + c).join("");
  const read = (i: number) => parseInt(hex.slice(i, i + 2), 16);
  return toTint(
    read(0),
    read(2),
    read(4),
    hex.length === 8 ? read(6) : alpha,
    hue,
  );
}
export function readTint(value: string): Tint | null {
  const rgb = value.match(
    /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)$/i,
  );
  if (!rgb) return hexTint(value);
  const [r, g, b, a = 1] = rgb
    .slice(1)
    .map((x) => (x === undefined ? 1 : Number(x)));
  return [r, g, b].every((n) => n <= 255) && a >= 0 && a <= 1
    ? toTint(r, g, b, Math.round(255 * a))
    : null;
}
export function editChannel(
  tint: Tint,
  key: Channel,
  text: string,
): Tint | null {
  if (key === "hex") return hexTint(text, tint.a, tint.h);
  if (!/^\d{1,3}$/.test(text)) return null;
  const n = Number(text);
  if (n > (key === "a" ? 100 : 255)) return null;
  if (key === "a") return { ...tint, a: Math.round((n * 255) / 100) };
  const rgb = channels(tint);
  rgb[key] = n;
  return toTint(rgb.r, rgb.g, rgb.b, tint.a, tint.h);
}
