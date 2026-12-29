export const bodyFontSizePt = 11;

// Both named and numeric menu choices write the same point value.
// Keep one selected option per size when reopening either menu.
const named = new Map<number, string>([
  [42, "初号"],
  [36, "小初"],
  [26, "一号"],
  [24, "小一"],
  [22, "二号"],
  [18, "小二"],
  [16, "三号"],
  [15, "小三"],
  [14, "四号"],
  [12, "小四"],
  [10.5, "五号"],
  [9, "小五"],
]);
const numeric = [
  8, 9, 10, 10.5, 11, 12, 14, 15, 16, 18, 20, 22, 24, 26, 28, 32, 36, 42, 48,
  72,
];
export const documentSizeOptions = [
  ...Array.from(named.values(), (label) => ({ value: label, label })),
  ...numeric.map((size) => ({ value: String(size), label: String(size) })),
  { value: "", label: "默认字号" },
];

export function sizeLabel(points: number | null) {
  return points === null ? "" : (named.get(points) ?? String(points));
}

export function sizePoints(label: string) {
  if (!label) return null;
  for (const [pt, name] of named) if (name === label) return pt;
  const pt = Number(label);
  return pt > 0 && pt <= 512 ? pt : null;
}
