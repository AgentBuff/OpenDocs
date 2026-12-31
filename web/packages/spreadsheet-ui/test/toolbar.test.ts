import { describe, expect, it } from "vitest";

import {
  clearFormatting,
  mergeBorders,
  mergeFontColor,
  mergeFontDecoration,
  mergeFontSize,
  mergeNumberFormat,
  mergeVerticalAlignment,
  mergeWrap,
  nextAutoFilter,
  NUMBER_FORMAT_PRESETS,
  toolbarStyleState,
} from "../src/toolbar.js";
import {
  SPREADSHEET_CAPABILITY_MATRIX,
  capabilitiesByToolbarGroup,
  capabilitiesForSelection,
} from "../src/capabilities.js";
import type { CellStyle } from "@open-office/schema/artifact";

const EMPTY: CellStyle = { numberFormat: null, font: null, fill: null, alignment: null, borders: null };

describe("toolbar style merges", () => {
  it("mergeFontSize writes size and preserves other font fields", () => {
    const base = mergeFontColor(EMPTY, "#d13f28");
    const styled = mergeFontSize(base, 18);
    expect(styled.font?.size).toBe(18);
    expect(styled.font?.color).toBe("#d13f28");
    expect(styled.font?.bold).toBe(false);
  });

  it("mergeNumberFormat supports custom formats and reset", () => {
    expect(mergeNumberFormat(EMPTY, "0.00").numberFormat).toBe("0.00");
    expect(mergeNumberFormat(mergeNumberFormat(EMPTY, "0.00"), null).numberFormat).toBeNull();
  });

  it("mergeVerticalAlignment and mergeWrap keep orthogonal fields", () => {
    const styled = mergeWrap(mergeVerticalAlignment(EMPTY, "middle"), true);
    expect(styled.alignment).toEqual({ horizontal: null, vertical: "middle", wrap: true });
  });

  it("mergeFontDecoration toggles strikethrough and underline independently", () => {
    const struck = mergeFontDecoration(EMPTY, "strikethrough", true);
    expect(struck.font?.strikethrough).toBe(true);
    expect(struck.font?.underline).toBe(false);
    const both = mergeFontDecoration(struck, "underline", true);
    expect(both.font?.strikethrough).toBe(true);
    expect(both.font?.underline).toBe(true);
    const unstruck = mergeFontDecoration(both, "strikethrough", false);
    expect(unstruck.font?.strikethrough).toBe(false);
    expect(unstruck.font?.underline).toBe(true);
  });

  it("mergeBorders presets map to the four edges and none clears the node", () => {
    const all = mergeBorders(EMPTY, { side: "all", style: "thin" });
    expect(all.borders?.top).toEqual({ style: "thin", color: "#1f2329" });
    expect(all.borders?.right).toEqual({ style: "thin", color: "#1f2329" });
    // 外框保留已有内部边之外的内容：top 已存在被覆盖，left 保留。
    const outer = mergeBorders(mergeBorders(EMPTY, { side: "all", style: "dashed" }), { side: "outer", style: "medium" });
    expect(outer.borders?.top?.style).toBe("medium");
    const cleared = mergeBorders(all, { side: "none", style: "thin" });
    expect(cleared.borders).toBeNull();
  });

  it("clearFormatting zeroes the whole style node", () => {
    const decorated: CellStyle = {
      numberFormat: "0.00",
      font: { family: "Arial", size: 14, bold: true, italic: false, strikethrough: true, underline: false, color: "#000" },
      fill: { foreground: null, background: "#fff" },
      alignment: { horizontal: "center", vertical: null, wrap: true },
      borders: mergeBorders(EMPTY, { side: "all", style: "thin" }).borders,
    };
    expect(clearFormatting(decorated)).toEqual(EMPTY);
  });

  it("toolbarStyleState derives activation from a focused cell", () => {
    const state = toolbarStyleState({
      ...EMPTY,
      font: { family: null, size: 12, bold: true, italic: false, strikethrough: false, underline: false, color: null },
      alignment: { horizontal: "center", vertical: null, wrap: false },
      numberFormat: "0.00",
    });
    expect(state).toEqual({
      family: null,
      size: 12,
      bold: true,
      italic: false,
      strikethrough: false,
      underline: false,
      wrap: false,
      horizontal: "center",
      vertical: null,
      numberFormat: "0.00",
      hasBorder: false,
      fontColor: null,
      fillColor: null,
    });
  });
});

describe("auto filter toggle", () => {
  it("enables filtering with an empty predicate list and disables back to null", () => {
    const range = { startRow: 0, startColumn: 0, endRow: 9, endColumn: 3 };
    const enabled = nextAutoFilter(null, range);
    expect(enabled.active).toBe(false);
    expect(enabled.autoFilter).toEqual({ range, columns: [] });
    const disabled = nextAutoFilter(enabled.autoFilter, range);
    expect(disabled.active).toBe(true);
    expect(disabled.autoFilter).toBeNull();
  });
});

describe("capability matrix grouping", () => {
  it("every toolbar group in the render order has at least one command", () => {
    const groups = capabilitiesByToolbarGroup();
    for (const entry of [
      "clipboard", "structure", "font", "align", "data",
    ] as const) {
      expect(groups.get(entry)?.length ?? 0).toBeGreaterThan(0);
    }
  });

  it("grouped commands are a subset of the matrix and no fake capabilities exist", () => {
    const typeIds = new Set(SPREADSHEET_CAPABILITY_MATRIX.map((descriptor) => descriptor.typeId));
    for (const descriptor of SPREADSHEET_CAPABILITY_MATRIX) {
      if (descriptor.toolbarGroup) expect(typeIds.has(descriptor.typeId)).toBe(true);
    }
    // 引擎不支持的能力不得以任何形式进入矩阵。
    const joined = SPREADSHEET_CAPABILITY_MATRIX.map((d) => d.typeId).join();
    expect(joined).not.toContain("border");
    expect(joined).not.toContain("chart");
    expect(joined).not.toContain("protect");
  });

  it("filters out commands the server catalog does not publish", () => {
    const selection = { isRange: true, isCell: false, intersectsMerge: false };
    // 服务端只发布了一个命令：其余矩阵条目必须被过滤掉，而不是伪装成可用。
    const available = capabilitiesForSelection(selection, new Set(["spreadsheet.setCell"]));
    expect(available.map((descriptor) => descriptor.typeId)).toEqual(["spreadsheet.setCell"]);
    // 空目录（服务端不可达）时不得放行任何命令。
    expect(capabilitiesForSelection(selection, new Set())).toEqual([]);
    // 默认参数只用于测试/无服务端场景，等于矩阵全集。
    expect(capabilitiesForSelection(selection)).toHaveLength(SPREADSHEET_CAPABILITY_MATRIX.length);
  });

  it("requires the selection shape the matrix declares", () => {
    const all = new Set(SPREADSHEET_CAPABILITY_MATRIX.map((descriptor) => descriptor.typeId));
    const singleCell = capabilitiesForSelection({ isRange: false, isCell: true, intersectsMerge: false }, all);
    const rangeOnly = capabilitiesForSelection({ isRange: true, isCell: false, intersectsMerge: false }, all);
    const typeIds = (list: typeof singleCell) => list.map((descriptor) => descriptor.typeId);
    // range 专属命令在单格选区下不可用。
    expect(typeIds(singleCell)).not.toContain("spreadsheet.sortRange");
    expect(typeIds(rangeOnly)).toContain("spreadsheet.sortRange");
    // 合并是矩阵里唯一允许单格进入的 range 命令（用于取消已有合并）。
    expect(typeIds(singleCell)).toContain("spreadsheet.mergeCells");
  });

  it("number format presets carry unique keys and samples", () => {
    const keys = NUMBER_FORMAT_PRESETS.map((preset) => preset.key);
    expect(new Set(keys).size).toBe(keys.length);
    for (const preset of NUMBER_FORMAT_PRESETS) {
      expect(preset.label.length).toBeGreaterThan(0);
      expect(preset.sample.length).toBeGreaterThan(0);
    }
  });
});

import { autoSumTarget, sumFormula } from "../src/toolbar.js";

describe("autofill sum", () => {
  it("sums a selected column into the cell below it", () => {
    const target = autoSumTarget(
      { startRow: 0, startColumn: 0, endRow: 3, endColumn: 0 },
      () => true,
    );
    expect(target).toEqual({
      row: 4,
      column: 0,
      range: { startRow: 0, startColumn: 0, endRow: 3, endColumn: 0 },
    });
    expect(sumFormula({ startRow: 0, startColumn: 0, endRow: 3, endColumn: 0 })).toBe("=SUM(A1:A4)");
  });

  it("collects the contiguous numeric block above a single cell", () => {
    // rows 0,1 数字；row 2 空 → 连续块 = [0..1]，目标 = row 2 本身？Excel 把结果放选中格。
    const target = autoSumTarget(
      { startRow: 2, startColumn: 0, endRow: 2, endColumn: 0 },
      (row) => row < 2,
    );
    expect(target).toEqual({
      row: 2,
      column: 0,
      range: { startRow: 0, startColumn: 0, endRow: 1, endColumn: 0 },
    });
    expect(sumFormula(target!.range)).toBe("=SUM(A1:A2)");
  });

  it("returns null when nothing numeric sits above", () => {
    expect(autoSumTarget({ startRow: 0, startColumn: 0, endRow: 0, endColumn: 0 }, () => false)).toBeNull();
  });

  it("renders cross-column ranges in the formula", () => {
    expect(sumFormula({ startRow: 0, startColumn: 0, endRow: 2, endColumn: 2 })).toBe("=SUM(A1:C3)");
  });
});

import { formatDisplayValue } from "../src/toolbar.js";

describe("number format display", () => {
  it("formats thousands separators", () => {
    expect(formatDisplayValue(1234567, "#,##0")).toBe("1,234,567");
    expect(formatDisplayValue(1234.5, "#,##0")).toBe("1,235");
  });
  it("formats currency and percent", () => {
    expect(formatDisplayValue(1234.5, "¥#,##0.00")).toBe("¥1,234.50");
    expect(formatDisplayValue(0.1234, "0.00%")).toBe("12.34%");
    expect(formatDisplayValue(2, "0%")).toBe("200%");
  });
  it("formats fixed decimals", () => {
    expect(formatDisplayValue(1.5, "0.00")).toBe("1.50");
    expect(formatDisplayValue(1234.567, "#,##0.00")).toBe("1,234.57");
  });
  it("passes through non-numbers and unknown formats", () => {
    expect(formatDisplayValue("text", "#,##0")).toBe("text");
    expect(formatDisplayValue(42, "General")).toBe("42");
    expect(formatDisplayValue(42, null)).toBe("42");
    expect(formatDisplayValue(null, "#,##0")).toBe("");
  });
});


describe("Excel date display", () => {
  it.each([
    [1, "1900-01-01"], [59, "1900-02-28"], [60, "1900-02-29"],
    [61, "1900-03-01"], [25569, "1970-01-01"], [46267, "2026-09-02"],
    [25569.75, "1970-01-01"], [2958465, "9999-12-31"],
    [-1, "########"], [2958466, "########"],
  ])("formats serial %s as %s", (serial, expected) => {
    expect(formatDisplayValue(serial, "yyyy-mm-dd")).toBe(expected);
  });
  it("does not silently turn invalid numeric values into zero", () => {
    expect(formatDisplayValue(Infinity, "0.00")).toBe("Infinity");
    expect(formatDisplayValue(NaN, "yyyy-mm-dd")).toBe("NaN");
  });
});

import { mergeAlignment } from "../src/commands.js";
import { decimalFormat } from "../src/toolbar.js";

describe("cell format dialog and sheet rendering", () => {
  it("retains significant zeros and rounds only for presentation", () => {
    expect(formatDisplayValue(23,"000000")).toBe("000023");
    expect(formatDisplayValue(-1234.5675,"€#,##0.000")).toBe("-€1,234.568");
    expect(formatDisplayValue(1.005,"0.00")).toBe("1.01");
    expect(formatDisplayValue(.1+.1-.22025+.01,"0.00%")).toBe("-1.03%");
    expect(formatDisplayValue(0.0102499999999999,"0.00%")).toBe("1.02%");
    expect(formatDisplayValue(1.234567890123456,"0.000000000000000")).toBe("1.234567890123456");
    expect(formatDisplayValue(12345678901234.56,"¥#,##0.00")).toBe("¥12,345,678,901,234.56");
    expect(formatDisplayValue(0.01525,"0.000%")).toBe("1.525%");
    expect(formatDisplayValue("0012","0.00")).toBe("0012");
    expect(formatDisplayValue(false,"0.00")).toBe("FALSE");
    expect(formatDisplayValue(1.23,"[Red]0")).toBe("1.23");
    for (const code of ["¥0%","0.0000000000000000","0.","#,0","0.00;0"]) expect(decimalFormat(code)).toBeUndefined();
  });

  it("distinguishes clocks, elapsed hours and calendar systems", () => {
    expect(formatDisplayValue(1.25,"hh:mm:ss")).toBe("06:00:00");
    expect(formatDisplayValue(1.25,"[h]:mm:ss")).toBe("30:00:00");
    expect(formatDisplayValue(60.5,"yyyy-mm-dd hh:mm:ss")).toBe("1900-02-29 12:00:00");
    expect(formatDisplayValue(60.9999999,"m/d/yy h:mm")).toBe("3/1/00 0:00");
    expect(formatDisplayValue(0,"yyyy/mm/dd","excel1904")).toBe("1904/01/01");
    expect(formatDisplayValue(-1,"hh:mm")).toBe("########");
  });

  it("can return to General without dropping the remaining alignment settings", () => {
    expect(mergeAlignment({ horizontal:"center", vertical:"top", wrap:true },{horizontal:null}))
      .toEqual({ horizontal:null, vertical:"top", wrap:true });
    expect(mergeBorders(EMPTY,{style:"dotted",side:"bottom",color:"#de0012"}).borders?.bottom)
      .toEqual({style:"dotted",color:"#de0012"});
  });
});
