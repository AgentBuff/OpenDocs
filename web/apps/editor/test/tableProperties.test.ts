import { expect, it } from "vitest";
import type { TableBlock } from "@open-office/schema/artifact";
import { tablePropertyCommands } from "../src/blocks/table/tableProperties.js";
const table: TableBlock = { columns: [{ id: "c1", width: null }, { id: "c2", width: null }], rows: [{ id: "r1", height: null, cells: [{ id: "a", content: { text: "keep", runs: [] } }, { id: "b", content: { text: "", runs: [] } }] }, { id: "r2", height: null, cells: [{ id: "c", content: { text: "", runs: [] } }, { id: "d", content: { text: "", runs: [] } }] }], mergedRanges: [] };
it("builds one semantic batch for only selected rows and columns and edited properties", () => {
  const commands = tablePropertyCommands("t", table, { kind: "row", id: "r1" }, { rowHeight: 50, columnWidth: 120, horizontalAlign: "center", borderPreset: "outer", border: { style: "solid", color: "#ff0000", width: 2 } });
  expect(commands.map(command => command.type)).toEqual(["setTableRowHeight", "setTableColumnWidth", "setTableColumnWidth", "formatTableCells", "applyTableBorderPreset"]);
  expect(commands[0]).toEqual({ type: "setTableRowHeight", blockId: "t", rowId: "r1", height: 50 });
  expect(commands[3]).toMatchObject({ patch: { horizontalAlign: "center" }, selection: { kind: "row", rowId: "r1" } });
  expect(table.rows[0].cells[0].content.text).toBe("keep");
});
it("rejects stale selections and invalid dimensions and leaves untouched properties out of the batch", () => {
  expect(() => tablePropertyCommands("t", table, { kind: "row", id: "gone" }, { rowHeight: 10 })).toThrow("选区");
  expect(() => tablePropertyCommands("t", table, { kind: "all" }, { columnWidth: 0 })).toThrow("列宽");
  expect(tablePropertyCommands("t", table, { kind: "all" }, {})).toEqual([]);
});
