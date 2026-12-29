import { describe, expect, it } from "vitest";
import {
  createMindmapToolbarAdapter,
  createPresentationToolbarAdapter,
  createSpreadsheetToolbarAdapter,
  createWhiteboardToolbarAdapter,
  SPREADSHEET_TOOLBAR_CAPABILITY_IDS,
  type SpreadsheetToolbarCapabilityId,
  type SpreadsheetToolbarDescriptor,
} from "../src/index.js";

describe("artifact toolbar adapters", () => {
  it("start with no capabilities instead of exposing placeholder actions", () => {
    expect(createSpreadsheetToolbarAdapter().resolve({
      artifactId: "sheet-1",
      revision: 0,
      availableCapabilities: new Set(),
      selection: null,
    })).toEqual([]);
    expect(createPresentationToolbarAdapter().toolbar).toEqual([]);
    expect(createMindmapToolbarAdapter().toolbar).toEqual([]);
    expect(createWhiteboardToolbarAdapter().toolbar).toEqual([]);
  });

  it("resolves only capabilities advertised by the artifact registry", () => {
    const descriptors = [
      { id: "freeze", capability: "spreadsheet.freezePane", group: "view", kind: "button", action: "freeze", label: "冻结窗格" },
      { id: "format", capability: "spreadsheet.formatCells", group: "format", kind: "button", action: "format", label: "单元格格式" },
      { id: "shift", capability: "spreadsheet.shiftCells", group: "structure", kind: "button", action: "shift", label: "插入单元格" },
    ] satisfies (SpreadsheetToolbarDescriptor<"freeze" | "format" | "shift"> & { capability: SpreadsheetToolbarCapabilityId })[];
    const adapter = createSpreadsheetToolbarAdapter(descriptors);
    const resolved = adapter.resolve({
      artifactId: "sheet-1",
      revision: 3,
      availableCapabilities: new Set(SPREADSHEET_TOOLBAR_CAPABILITY_IDS.filter(id => id !== "spreadsheet.formatCells")),
      selection: { kind: "cell", sheetId: "s1", row: 2, column: 3 },
    });
    expect(resolved.map((item) => item.id)).toEqual(["freeze", "shift"]);
  });

  it("rejects a descriptor from another artifact namespace", () => {
    expect(() => createWhiteboardToolbarAdapter([{
      id: "wrong",
      capability: "presentation.align",
      group: "shape",
      kind: "button",
      action: "wrong",
      label: "错误能力",
    }])).toThrow("whiteboard. namespace");
  });

  it("keeps nested menu capabilities independently visible", () => {
    const adapter = createPresentationToolbarAdapter([{
      id: "shape-menu",
      capability: "presentation.shape-menu",
      group: "shape",
      kind: "menu",
      label: "形状",
      children: [{
        id: "align",
        capability: "presentation.align",
        group: "shape",
        kind: "button",
        action: "align",
        label: "对齐",
      }],
    }]);
    const context = {
      artifactId: "deck-1",
      revision: 1,
      availableCapabilities: new Set(["presentation.shape-menu", "presentation.align"]),
      selection: { kind: "element" as const, slideId: "slide-1", elementIds: ["shape-1"] },
    };
    expect(adapter.resolve(context)[0]?.children?.[0]?.id).toBe("align");
    expect(adapter.resolve({ ...context, availableCapabilities: new Set(["presentation.shape-menu"]) })[0]?.children).toEqual([]);
  });
});
