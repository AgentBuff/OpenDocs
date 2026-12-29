import type { DocumentWatermark, ColumnPreset, PageColumns } from "@open-office/schema/artifact";

export const COLUMN_OPTIONS: Record<ColumnPreset, string> = {
  single: "一栏（默认）", two: "两栏排布", three: "三栏排布",
  left: "偏左（左窄右宽）", right: "偏右（左宽右窄）",
};

export function columnCount(layout: PageColumns) {
  if (typeof layout === "object") return layout.custom.widths[2] ? 3 : 2;
  return layout === "single" ? 1 : layout === "three" ? 3 : 2;
}

export function columnWeights(layout: PageColumns) {
  if (typeof layout === "object") return layout.custom.widths.filter(Boolean).map(n => n/100);
  const count = columnCount(layout);
  return layout === "left" ? [1/3,2/3] : layout === "right" ? [2/3,1/3] : Array.from({length:count}, () => 1/count);
}

export function customColumnStyle(layout: PageColumns) {
  if (typeof layout !== "object") return {};
  const gap = layout.custom.gapTwips / 15;
  return {
    gridTemplateColumns: columnWeights(layout).map(w => "minmax(0," + w + "fr)").join(" "),
    columnGap: "min(" + gap + "px,25%)",
    "--column-line": layout.custom.separator ? "1px" : "0px",
    "--column-shift": -gap/2 + "px",
  };
}

// CSS multicol only supports equal widths. Keep editable roots intact and
// in reading order for unequal columns in the live editor.
export function columnGroups<T>(items: readonly T[], layout: PageColumns): T[][] {
  const count = columnCount(layout);
  const weights = columnWeights(layout);
  let from = 0;
  return Array.from({ length: count }, (_, index) => {
    const desired = Math.round(items.length * weights.slice(0,index+1).reduce((a,b)=>a+b,0));
    const limit = Math.max(from + 1, items.length - (count - index - 1));
    const end = Math.min(items.length, limit, Math.max(from + 1, desired));
    const group = items.slice(from, end);
    from = end;
    return group;
  });
}

export function watermarkBackground(config: DocumentWatermark): string {
  const stepX = config.density === "dense" ? 210 : 300;
  const stepY = config.density === "dense" ? 150 : 220;
  const escaped = config.text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${stepX}" height="${stepY}"><text x="50%" y="50%" dominant-baseline="middle" text-anchor="middle" fill="${config.color}" fill-opacity="${config.opacity}" font-size="${Math.min(18, (stepX - 12) / Array.from(config.text).length)}" font-family="PingFang SC, Microsoft YaHei, sans-serif" transform="rotate(-26 ${stepX / 2} ${stepY / 2})">${escaped}</text></svg>`;
  return `url("data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}")`;
}
