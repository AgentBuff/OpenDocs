import type { Paint } from "./effectiveColors.js";
import type { CellModel, ConditionalFormatRule, GridRange } from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue, SpreadsheetGridCell } from "@open-office/schema/api";

export const COL_WIDTH = 100;

export function cellTextAlign(horizontal: string | null | undefined, value: unknown, error = false) {
  switch (horizontal) {
    case "left": case "right": case "center": return horizontal;
    case "centerContinuous": return "center";
    case "justify": case "distributed": return "justify";
  }
  if (error || typeof value === "boolean") return "center";
  return typeof value === "number" ? "right" : "left";
}

export function formulaErrorText(code: string) {
  switch (code) {
    case "emptyArray": return "#CALC!";
    case "spill": return "#SPILL!";
    case "notAvailable": return "#N/A";
    case "invalidReference": case "unknownSheet": case "unknownReference": return "#REF!";
    case "divisionByZero": return "#DIV/0!";
    case "unsupportedFunction": return "#NAME?";
    case "nonFinite": return "#NUM!";
    case "cycle": return "#CYCLE!";
    default: return "#VALUE!";
  }
}

export function cellContent(cell: Pick<CellModel,"value" | "formula"> | undefined, computed: SpreadsheetCalculatedValue | undefined): unknown {
  if (!cell?.formula && (cell?.value != null || !computed)) return cell?.value ?? null;
  if (!computed || computed.type === "blank") return null;
  if (computed.type === "error") return formulaErrorText(computed.value.code);
  return computed.value;
}

function parseHexRgb(hex: string): [number, number, number] | null {
  const clean = hex.trim().replace(/^#/, "");
  if (clean.length === 3) {
    const r = parseInt(clean[0] + clean[0], 16);
    const g = parseInt(clean[1] + clean[1], 16);
    const b = parseInt(clean[2] + clean[2], 16);
    if (Number.isFinite(r) && Number.isFinite(g) && Number.isFinite(b)) return [r, g, b];
  } else if (clean.length === 6) {
    const r = parseInt(clean.slice(0, 2), 16);
    const g = parseInt(clean.slice(2, 4), 16);
    const b = parseInt(clean.slice(4, 6), 16);
    if (Number.isFinite(r) && Number.isFinite(g) && Number.isFinite(b)) return [r, g, b];
  }
  return null;
}

function autoContrastTextColor(bg: string): string | null {
  const rgbMatch = /^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/i.exec(bg.trim());
  const rgb = rgbMatch
    ? [Number(rgbMatch[1]), Number(rgbMatch[2]), Number(rgbMatch[3])]
    : parseHexRgb(bg);
  if (!rgb) return null;
  const luminance = 0.299 * rgb[0]! + 0.587 * rgb[1]! + 0.114 * rgb[2]!;
  return luminance > 155 ? "#1d2129" : "#ffffff";
}

export function inRange(row: number, column: number, r: GridRange): boolean {
  return row >= r.startRow && row <= r.endRow && column >= r.startColumn && column <= r.endColumn;
}

export function presentationStyle(style: CellModel["style"], value: unknown, error: boolean, scale = 1) {
  const base: React.CSSProperties = {
    textAlign: cellTextAlign(style?.alignment?.horizontal, value, error),
  };

  if (scale !== 1) {
    base.fontSize = `${Math.round(13 * scale * 10) / 10}px`;
  }

  if (style) {
    if (style.font?.family) base.fontFamily = style.font.family;
    if (style.font?.size != null) base.fontSize = `${Math.round(style.font.size * scale * 10) / 10}pt`;
    if (style.font?.bold) base.fontWeight = "bold";
    if (style.font?.italic) base.fontStyle = "italic";
    if (style.font?.color) base.color = style.font.color;
    if (style.font?.underline || style.font?.strikethrough) {
      const lines = [
        style.font?.underline ? "underline" : null,
        style.font?.strikethrough ? "line-through" : null,
      ].filter(Boolean);
      base.textDecorationLine = lines.join(" ");
    }
    if (style.fill?.background) base.backgroundColor = style.fill.background;
    if (style.alignment?.vertical === "middle" || style.alignment?.vertical === "center") base.justifyContent = "center";
    if (style.alignment?.vertical === "top") base.justifyContent = "flex-start";
    if (style.alignment?.vertical === "bottom") base.justifyContent = "flex-end";
    if (style.alignment?.wrap) {
      base.whiteSpace = "pre-wrap";
      base.wordBreak = "break-word";
    }
    const borders = style.borders;
    if (borders) {
      const widthOf = (style: string | null) =>
        style === "thick" || style === "double" ? 3 : style === "medium" ? 2 : 1;
      const lineOf = (style: string | null) =>
        style === "dashed" ? "dashed" : style === "dotted" ? "dotted" : style === "double" ? "double" : "solid";
      const edge = (side: "top" | "bottom" | "left" | "right") => {
        const value = borders[side];
        if (!value?.style && !value?.color) return undefined;
        return `${value.style ? widthOf(value.style) : 1}px ${lineOf(value.style)} ${value.color ?? "#1f2329"}`;
      };
      if (borders.top) base.borderTop = edge("top");
      if (borders.bottom) base.borderBottom = edge("bottom");
      if (borders.left) base.borderLeft = edge("left");
      if (borders.right) base.borderRight = edge("right");
    }
  }
  return base;
}

// The live grid and printed sheets must use the same computed values and formatting.
export function gridCellStyles(
  formats: readonly ConditionalFormatRule[],
  cells: ReadonlyMap<string, SpreadsheetGridCell>,
  values: ReadonlyMap<string, SpreadsheetCalculatedValue>,
  conditionalHits: ReadonlyMap<string, string[]>,
  scale: number,
  colorOverrides: ReadonlyMap<string, Paint>,
  showFormulas = false,
) {
  const cfRuleById = new Map(formats.map(rule => [rule.id, rule]));

  return (row: number, column: number, cell = cells.get(`${row}:${column}`)) => {
    const key = `${row}:${column}`;
    const hits = conditionalHits.get(key);
    const computed = values.get(key);
    const formulaText = showFormulas && cell?.formula;
    const base = presentationStyle(cell?.style, formulaText || cellContent(cell, computed), !formulaText && computed?.type === "error", scale);

    // The engine orders matches and applies stopIfTrue. Paint each
    // property once, so lower priorities can still contribute other styles.
    if (hits?.length) {
      const overrides: React.CSSProperties = {};
      for (const id of hits) {
        const rule = cfRuleById.get(id);
        if (!rule) continue;
        const { predicate, style } = rule;
        if (predicate.type === "colorScale" || predicate.type === "dataBar" || predicate.type === "iconSet") continue;
        const patch = presentationStyle(style, null, false, scale);
        if (!style.alignment?.horizontal) delete patch.textAlign;
        if (!style.font?.size) delete patch.fontSize;
        // Rust resolves colors once for display, printing, sorting and filtering.
        delete patch.backgroundColor;
        delete patch.color;
        for (const [name, value] of Object.entries(patch)) {
          if (value !== undefined && !Object.hasOwn(overrides, name)) Object.assign(overrides, { [name]: value });
        }
      }
      const paint = colorOverrides.get(key);
      if (paint?.fillColor) overrides.backgroundColor = paint.fillColor;
      if (paint?.fontColor) overrides.color = paint.fontColor;
      Object.assign(base, overrides);
    }

    // Ensure high text legibility in both Light and Dark themes whenever a cell
    // carries an explicit fill or color-scale background without an explicit text color.
    if (base.backgroundColor && !base.color) {
      const contrast = autoContrastTextColor(String(base.backgroundColor));
      if (contrast) base.color = contrast;
    }
    return base;
  };
}
