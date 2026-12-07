import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, parseSnapshot, type CellModel, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { spreadsheetCommandScopes } from "../src/spreadsheet/spreadsheetConflictScopes.js";

const cell = (row: number, column: number, value: string): CellModel => ({ row, column, value, attrs: {}, style: null });
function snapshot(cells: CellModel[], otherCells: CellModel[] = []): SnapshotEnvelope {
  return parseSnapshot({ protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "s", revision: 1, kind: "spreadsheet", payload: { kind: "spreadsheet", data: { metadata: {}, sheets: [
    { id: "s", name: "Main", cells, metadata: {} }, { id: "other", name: "Other", cells: otherCells, metadata: {} },
  ] } } } });
}
const paste = { typeId: "spreadsheet.pasteRange", payload: { type: "pasteRange", sheetId: "s", startRow: 1, startColumn: 1, rowCount: 2, columnCount: 2, cells: [], mode: "all", sourceOrigin: { row: 0, column: 0 } } };
const fill = { typeId: "spreadsheet.fillRange", payload: { type: "fillRange", sourceSheetId: "s", sourceRange: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, destinationSheetId: "other", destinationRange: { startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 }, mode: "all" } };
const scopes = (source: SnapshotEnvelope, command = paste as { typeId: string; payload: Record<string, unknown> }) => spreadsheetCommandScopes(source, [command]);

describe("spreadsheet range conflict witnesses", () => {
  it("allows unrelated edits while retaining conflicts anywhere in the pasted rectangle", () => {
    const original = snapshot([cell(0, 0, "copied"), cell(1, 1, "target")]);
    expect(scopes(snapshot([cell(0, 0, "new source"), cell(1, 1, "target"), cell(0, 10, "unrelated")]))).toEqual(scopes(original));
    expect(scopes(snapshot([cell(0, 0, "copied"), cell(1, 1, "target"), cell(2, 2, "conflicting blank")]))).not.toEqual(scopes(original));
  });
  it("witnesses both live source and destination for fills across sheets", () => {
    const original = snapshot([cell(0, 0, "source")], [cell(1, 1, "destination")]);
    expect(scopes(snapshot([cell(0, 0, "source"), cell(0, 10, "outside")], [cell(1, 1, "destination")]), fill)).toEqual(scopes(original, fill));
    expect(scopes(snapshot([cell(0, 0, "changed")], [cell(1, 1, "destination")]), fill)).not.toEqual(scopes(original, fill));
    expect(scopes(snapshot([cell(0, 0, "source")], [cell(1, 1, "changed")]), fill)).not.toEqual(scopes(original, fill));
  });
  it("keeps structure changes conservative and never narrows malformed ranges", () => {
    const original = snapshot([]), changed = snapshot([]);
    if (changed.artifact.payload.kind !== "spreadsheet") throw new Error("kind");
    changed.artifact.payload.data.sheets[0].metadata.mergedRanges.push({ startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 });
    expect(scopes(original)).not.toEqual(scopes(changed));
    expect(scopes(original, { ...paste, payload: { ...paste.payload, rowCount: 0 } })).toHaveProperty("工作簿");
    expect(scopes(original, { ...fill, payload: { ...fill.payload, sourceSheetId: "missing" } })).toHaveProperty("工作簿");
  });
});
