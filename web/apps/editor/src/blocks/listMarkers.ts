import { sameLevels } from "./outlinePresets.js";
import { projectListLabels } from "@open-office/document-engine";
import type {
  ListLevel,
  DocumentBlock,
  DocumentModel,
  ListMarker,
  ListPresentation,
} from "@open-office/schema/artifact";

type Preset = readonly [
  marker: ListMarker | null,
  sample: string,
  label: string,
];
export const bulletPresets: readonly Preset[] = [
  [null, "●", "实心圆"],
  ["circle", "○", "空心圆"],
  ["square", "■", "方块"],
  ["diamond", "◆", "菱形"],
  ["arrow", "➢", "箭头"],
  ["check", "✓", "对勾"],
  ["star", "★", "星形"],
  ["dash", "—", "破折号"],
];
export const numberPresets: readonly Preset[] = [
  [null, "1.", "数字加点"],
  ["decimalParen", "1)", "数字加右括号"],
  ["decimalParentheses", "(1)", "括号数字"],
  ["chinese", "一、", "中文数字加顿号"],
  ["chineseParentheses", "（一）", "括号中文数字"],
  ["upperAlpha", "A.", "大写字母"],
  ["lowerAlpha", "a.", "小写字母"],
  ["circled", "①", "带圈数字"],
];

/** Bridge a gap to the closest ordered sequence in the same sibling group. */
export function previousNumbering(model: DocumentModel | null, id: string | undefined): ListPresentation | null {
  if (!model || !id) return null;
  const siblings = model.root.includes(id) ? model.root : model.blocks.find(b => b.children.includes(id))?.children;
  if (!siblings) return null;
  const index = new Map(model.blocks.map(b => [b.id, b]));
  const current = index.get(id)?.presentation.list;
  let i = siblings.indexOf(id) - 1;
  if (i < 1 || index.get(siblings[i])?.presentation.list) return null;
  while (i >= 0) {
    const previous = index.get(siblings[i--])?.presentation.list;
    if (!previous) continue;
    if (previous.kind !== "ordered") return null;
    const level = current?.kind === "ordered" ? current.level : previous.level;
    if (previous.levels && level > 8) return null;
    return { ...previous, level, continuePrevious: true };
  }
  return null;
}

/** Number siblings before virtualization or pagination. Nested lists suspend their parent's counter. */
export function listOrdinals(
  roots: readonly string[],
  blocks: ReadonlyMap<string, DocumentBlock>,
) {
  const result = new Map<string, number | string>();
  function siblings(ids: readonly string[]) {
    const levels: ({ marker?: ListMarker; n: number } | undefined)[] = [];
    let run:
      | { key: string; levels: ListLevel[]; ids: string[]; depths: number[] }
      | undefined;
    function flush() {
      if (!run) return;
      const labels = projectListLabels(run.levels, run.depths);
      if (labels) run.ids.forEach((id, i) => result.set(id, labels[i]));
      run = undefined;
    }
    let gap = false;
    for (const id of ids) {
      const list = blocks.get(id)?.presentation?.list;
      if (!list) {
        gap = true;
        continue;
      }
      if (gap && !list.continuePrevious) {
        flush();
        levels.length = 0;
      }
      gap = false;
      if (list?.levels) {
        levels.length = 0;
        const key = list.kind;
        if (run?.key !== key || !sameLevels(run.levels, list.levels)) {
          flush();
          run = { key, levels: list.levels, ids: [], depths: [] };
        }
        run.ids.push(id);
        run.depths.push(list.level);
        continue;
      }
      flush();
      const { level, marker } = list;
      levels.length = level + 1;
      const previous = levels[level];
      if (list.kind !== "ordered") {
        levels[level] = undefined;
        continue;
      }
      const n = previous && previous.marker === marker ? previous.n + 1 : 1;
      levels[level] = { marker, n };
      result.set(id, n);
    }
    flush();
  }
  siblings(roots);
  for (const block of blocks.values())
    if (block.children.length) siblings(block.children);
  return result;
}

function chinese(n: number): string {
  if (n < 10) return "零一二三四五六七八九"[n];
  const [base, unit] = (
    [
      [10000, "万"],
      [1000, "千"],
      [100, "百"],
      [10, "十"],
    ] as const
  ).find(([v]) => n >= v)!;
  const rest = n % base;
  const high = n < 20 ? "" : chinese(Math.floor(n / base));
  const connector = rest < base / 10 ? "零" : "";
  return (
    high +
    unit +
    (rest
      ? connector + (rest >= 10 && rest < 20 ? "一" : "") + chinese(rest)
      : "")
  );
}

export function listLabel(
  list: ListPresentation,
  n: number | string = 1,
): string {
  if (typeof n === "string") return n;
  if (list.kind === "bullet")
    return (
      bulletPresets.find(([marker]) => marker === (list.marker ?? null))?.[1] ??
      "●"
    );
  switch (list.marker) {
    case "decimalParen":
      return `${n})`;
    case "decimalParentheses":
      return `(${n})`;
    case "chinese":
      return `${chinese(n)}、`;
    case "chineseParentheses":
      return `（${chinese(n)}）`;
    case "upperAlpha":
    case "lowerAlpha": {
      let result = ".";
      const base = list.marker === "upperAlpha" ? 65 : 97;
      while (n > 0) {
        n--;
        result = String.fromCharCode(base + (n % 26)) + result;
        n = Math.floor(n / 26);
      }
      return result;
    }
    case "circled":
      if (n > 50) return `(${n})`;
      return String.fromCodePoint(
        n + (n <= 20 ? 0x2460 - 1 : n <= 35 ? 0x3251 - 21 : 0x32b1 - 36),
      );
    default:
      return `${n}.`;
  }
}

export function markerStyle(def: ListLevel) {
  const width = Math.max(0, def.textIndent, def.tab ?? 0) - def.indent;
  return {
    minWidth: `min(65%, ${Math.max(0, width) / 15}px)`,
    maxWidth: "min(65vw,40em)",
    overflowWrap: "anywhere" as const,
    paddingRight:
      def.suffix === "nothing"
        ? "0"
        : def.suffix === "space"
          ? "0.3em"
          : "0.5em",
    justifyContent:
      def.align === "left"
        ? "flex-start"
        : def.align === "right"
          ? "flex-end"
          : "center",
    fontFamily: def.font,
    fontSize: def.sizePt ? `${def.sizePt}pt` : undefined,
    color: def.color ?? "inherit",
    fontWeight: def.bold ? "bold" : "normal",
    fontStyle: def.italic ? "italic" : "normal",
  };
}
