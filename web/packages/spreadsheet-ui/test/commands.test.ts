import { describe, expect, it } from "vitest";

import {
  borderPresetCommand,
  clearCellCommand,
  createSheetCommand,
  deleteSheetCommand,
  deleteColumnsCommand,
  deleteRowsCommand,
  formatRangeCommands,
  insertColumnsCommand,
  insertRowsCommand,
  shiftCellsCommand,
  mergeAlignment,
  mergeFill,
  mergeFontStyle,
  pasteRangeCommand,
  fillRangeCommand,
  renameSheetCommand,
  setCellCommand,
  setCellFormulaCommand,
  setCellStyleCommand,
  setSheetMetadataCommand,
  groupAxisCommand,
  ungroupAxisCommand,
  setAxisGroupCollapsedCommand,
  setOutlineLevelCommand,
} from "../src/commands.js";
import type { CellStyle } from "@open-office/schema/artifact";

const EMPTY: CellStyle = { numberFormat: null, font: null, fill: null, alignment: null, borders: null };

describe("spreadsheet semantic commands", () => {
  it.each(["right", "down", "left", "up"] as const)("keeps the full selection for a %s shift", direction => {
    const range = { startRow: 1, endRow: 2, startColumn: 3, endColumn: 5 };
    expect(shiftCellsCommand("s1", range, direction)).toEqual({
      typeId: "spreadsheet.shiftCells", payload: { type: "shiftCells", sheetId: "s1", range, direction },
    });
  });

  it("maps setCell to the canonical typeId and camelCase payload", () => {
    const command = setCellCommand("s1", 4, 2, "hello");
    expect(command.typeId).toBe("spreadsheet.setCell");
    expect(command.payload).toEqual({
      type: "setCell",
      sheetId: "s1",
      row: 4,
      column: 2,
      value: "hello",
      formula: null,
      attrs: {},
    });
  });

  it("maps a formula edit to setCell with a formula and null value", () => {
    const command = setCellFormulaCommand("s1", 0, 0, "=A1+B1");
    expect(command.typeId).toBe("spreadsheet.setCell");
    expect(command.payload).toEqual({
      type: "setCell",
      sheetId: "s1",
      row: 0,
      column: 0,
      value: null,
      formula: "=A1+B1",
      attrs: {},
    });
  });

  it("maps clearCell to a typed clearCell command", () => {
    expect(clearCellCommand("s1", 1, 1)).toEqual({
      typeId: "spreadsheet.clearCell",
      payload: { type: "clearCell", sheetId: "s1", row: 1, column: 1 },
    });
  });

  it("clears only explicit font or fill fields", () => {
    const font = mergeFontStyle(null, { family: "Inter", color: "#123456", italic: true });
    expect(mergeFontStyle(font, { family: "" })).toMatchObject({ family: null, italic: true, color: "#123456" });
    expect(mergeFontStyle(font, { color: null })).toMatchObject({ family: "Inter", color: null });
    const fill = { foreground: "#000000", background: "#fafafa" };
    expect(mergeFill(fill, { background: null })).toEqual({ ...fill, background: null });
    expect(mergeFill(fill, {})).toEqual(fill);
  });

  it("limits a single edge to its outer row or column without altering the selection", () => {
    const range = Object.freeze({ startRow: 2, startColumn: 4, endRow: 6, endColumn: 9 });
    for (const [side, override, field] of [
      ["top", { endRow: 2 }, "borderTop"], ["bottom", { startRow: 6 }, "borderBottom"],
      ["left", { endColumn: 4 }, "borderLeft"], ["right", { startColumn: 9 }, "borderRight"],
      ["outer", {}, "outerBorders"], ["all", {}, "borders"], ["none", {}, "borders"],
    ] as const) {
      expect(borderPresetCommand("s1", range, { side, style: "thin" })).toMatchObject({
        typeId: "spreadsheet.formatRange", payload: { sheetId: "s1", range: { ...range, ...override }, fields: [field] },
      });
    }
  });

  it("maps formatting and metadata to their own commands", () => {
    const style: CellStyle = { numberFormat: "0.00", font: { family: null, size: null, bold: true, italic: false, strikethrough: false, underline: false, color: null }, fill: null, alignment: null, borders: null };
    expect(setCellStyleCommand("s1", 0, 0, style).typeId).toBe("spreadsheet.setCellStyle");
    expect(createSheetCommand("s2", "Sheet 2")).toEqual({
      typeId: "spreadsheet.createSheet",
      payload: { type: "createSheet", id: "s2", name: "Sheet 2" },
    });
    expect(renameSheetCommand("s1", "Rename")).toEqual({
      typeId: "spreadsheet.renameSheet",
      payload: { type: "renameSheet", sheetId: "s1", name: "Rename" },
    });
    expect(deleteSheetCommand("s1").typeId).toBe("spreadsheet.deleteSheet");
    expect(setSheetMetadataCommand("s1", { visibility: "visible", rowCount: null, columnCount: null, freeze: { rows: 1, columns: 0 }, autoFilter: null, sort: null, conditionalFormats: [], dataValidations: [], mergedRanges: [], media: [] }).payload.type).toBe("setSheetMetadata");
  });

  it("maps row/column structural edits to their own commands", () => {
    expect(insertRowsCommand("s1", 3)).toEqual({ typeId: "spreadsheet.insertRows", payload: { type: "insertRows", sheetId: "s1", at: 3, count: 1 } });
    expect(deleteRowsCommand("s1", 3, 2)).toEqual({ typeId: "spreadsheet.deleteRows", payload: { type: "deleteRows", sheetId: "s1", at: 3, count: 2 } });
    expect(insertColumnsCommand("s1", 2)).toEqual({ typeId: "spreadsheet.insertColumns", payload: { type: "insertColumns", sheetId: "s1", at: 2, count: 1 } });
    expect(deleteColumnsCommand("s1", 2)).toEqual({ typeId: "spreadsheet.deleteColumns", payload: { type: "deleteColumns", sheetId: "s1", at: 2, count: 1 } });
  });

  it("builds one command per cell inside a bounded range", () => {
    const commands = formatRangeCommands("s1", { startRow: 0, startColumn: 0, endRow: 1, endColumn: 1 }, (base) => ({ ...base, font: mergeFontStyle(base.font, { bold: true }) }), () => EMPTY);
    expect(commands).toHaveLength(4);
    expect(commands.every((command) => command.typeId === "spreadsheet.setCellStyle")).toBe(true);
  });

  it("merges style patches without leaving required fields undefined", () => {
    const bold = mergeFontStyle(EMPTY.font, { bold: true });
    expect(bold).toEqual({ family: null, size: null, bold: true, italic: false, strikethrough: false, underline: false, color: null });
    expect(mergeFill(EMPTY.fill, { background: "#fff" })).toEqual({ foreground: null, background: "#fff" });
    expect(mergeAlignment(EMPTY.alignment, { horizontal: "center" })).toEqual({ horizontal: "center", vertical: null, wrap: false });
  });

  it("builds one paste or fill command for a whole range", () => {
    const paste = pasteRangeCommand("s1", 10, 5, {
      rowCount: 100,
      columnCount: 100,
      cells: [{ rowOffset: 0, columnOffset: 0, formula: "=A1", attrs: {} }],
      sourceOrigin: { row: 0, column: 0 },
    });
    expect(paste.typeId).toBe("spreadsheet.pasteRange");
    expect(paste.payload.cells).toHaveLength(1);
    expect(paste.payload.rowCount).toBe(100);
    expect(fillRangeCommand(
      "s1",
      { startRow: 0, startColumn: 0, endRow: 0, endColumn: 0 },
      "s2",
      { startRow: 1, startColumn: 0, endRow: 10_000, endColumn: 0 },
    ).typeId).toBe("spreadsheet.fillRange");
  });

  it("builds canonical outline grouping commands", () => {
    expect(groupAxisCommand("s1", "row", 1, 5)).toEqual({
      typeId: "spreadsheet.groupAxis",
      payload: { type: "groupAxis", sheetId: "s1", axis: "row", start: 1, end: 5 },
    });
    expect(ungroupAxisCommand("s1", "column", 2, 4)).toEqual({
      typeId: "spreadsheet.ungroupAxis",
      payload: { type: "ungroupAxis", sheetId: "s1", axis: "column", start: 2, end: 4 },
    });
    expect(setAxisGroupCollapsedCommand("s1", "row", 1, 5, true)).toEqual({
      typeId: "spreadsheet.setAxisGroupCollapsed",
      payload: { type: "setAxisGroupCollapsed", sheetId: "s1", axis: "row", start: 1, end: 5, collapsed: true },
    });
    expect(setOutlineLevelCommand("s1", "both", 0)).toEqual({
      typeId: "spreadsheet.setOutlineLevel",
      payload: { type: "setOutlineLevel", sheetId: "s1", axis: "both", maxExpandedLevel: 0 },
    });
  });
});
