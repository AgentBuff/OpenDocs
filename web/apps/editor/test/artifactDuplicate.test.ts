import { describe, expect, it } from "vitest";
import type { DocumentModel, SpreadsheetModel } from "@open-office/schema/artifact";
import type { PresentationV5Deck } from "@open-office/schema";

import { buildDuplicateDocumentCommands, collectDocumentAssetIds } from "../src/runtime/documentDuplicate.js";
import { buildCloneSheetCommands, buildDuplicateWorkbookCommands } from "../src/spreadsheet/spreadsheetDuplicate.js";
import { buildDuplicateDeckCommands, collectPresentationAssets } from "../src/presentation/presentationDuplicate.js";

describe("artifact full-fidelity duplication command builders", () => {
  it("clones a DocumentModel recursively with assets, pageSetup, sections, notes, and references", () => {
    const basePresentation = {
      align: "left" as const,
      list: null,
      indentStart: 0,
      indentEnd: 0,
      firstLineIndent: 0,
      hangingIndent: 0,
      spacingBefore: 0,
      spacingAfter: 0,
      lineHeight: 1.5,
      namedStyle: null,
      pageBreakBefore: false,
      keepLines: false,
      wordBreak: false,
    };
    const model: DocumentModel = {
      root: ["b1", "b3"],
      blocks: [
        {
          id: "b1",
          kind: { type: "heading", level: 1 },
          data: { type: "none" },
          presentation: basePresentation,
          content: { text: "主标题", runs: [] },
          children: ["b2"],
        },
        {
          id: "b2",
          kind: { type: "paragraph" },
          data: { type: "none" },
          presentation: basePresentation,
          content: { text: "嵌套子块", runs: [] },
          children: [],
        },
        {
          id: "b3",
          kind: { type: "image" },
          data: {
            type: "image",
            data: {
              assetId: "asset-img-1",
              originalAssetId: "asset-img-1",
              alt: "图1",
              caption: "",
              size: { width: 400, height: 300, lockAspectRatio: true },
              transform: { crop: { top: 0, right: 0, bottom: 0, left: 0 }, flipHorizontal: false, flipVertical: false },
              placement: { offsetX: 0, offsetY: 0 },
            },
          },
          presentation: basePresentation,
          content: null,
          children: [],
        },
      ],
      pageSetup: { width: 595, height: 842, marginTop: 72, marginRight: 72, marginBottom: 72, marginLeft: 72 },
      references: {
        bookmarks: [{ id: "bm-1", name: "intro", blockId: "b1" }],
        captions: [{ id: "cap-1", blockId: "b2", targetBlockId: "b3", label: "图" }],
        crossReferences: [{ id: "xref-1", blockId: "b2", targetId: "bm-1", display: "text" }],
      },
      pageSemantics: {
        appearance: { columns: "right", shading: "#FAF4E4", watermark: { text: "内部", color: "#168053", opacity: 0.14, density: "dense" } },
        sections: [
          {
            id: "sec-1",
            startBlockId: "b1",
            pageSetup: { width: 595, height: 842, marginTop: 72, marginRight: 72, marginBottom: 72, marginLeft: 72 },
            header: { default: { segments: [{ type: "text", content: { text: "页眉", runs: [] } }] }, firstPage: null, evenPages: null },
            footer: null,
            pageNumbering: null,
          },
        ],
        footnotes: [
          { id: "fn-1", anchor: { blockId: "b1", rowId: null, cellId: null, start: 0, end: 0 }, content: [{ text: "脚注1", runs: [] }] },
        ],
        endnotes: [],
      },
    };

    expect(collectDocumentAssetIds(model)).toEqual(["asset-img-1"]);

    const cmds = buildDuplicateDocumentCommands(
      model,
      "initial-empty-block",
      new Map([["asset-img-1", "new-asset-img-1"]]),
      "dup",
    );

    const insertCmds = cmds.filter((c) => c.typeId === "document.insertBlock");
    expect(insertCmds).toHaveLength(3);
    const parentInsert = insertCmds[0]!.payload as { block: { id: string }; parentId: string | null };
    const childInsert = insertCmds[1]!.payload as { block: { id: string }; parentId: string | null };
    const imageInsert = insertCmds[2]!.payload as { block: { data: { type: string; data: { assetId: string } } } };
    expect(parentInsert.parentId).toBeNull();
    expect(childInsert.parentId).toBe(parentInsert.block.id);
    expect(imageInsert.block.data.data.assetId).toBe("new-asset-img-1");

    expect(cmds.some((c) => c.typeId === "document.deleteBlock")).toBe(true);
    expect(cmds.some((c) => c.typeId === "document.setPageSetup")).toBe(true);
    const appearance = cmds.find(c => c.typeId === "document.setPageAppearance")?.payload;
    expect(appearance).toEqual({ type: "setPageAppearance", appearance: model.pageSemantics.appearance });
    expect((appearance as { appearance: { watermark: unknown } }).appearance.watermark)
      .not.toBe(model.pageSemantics.appearance?.watermark);
    expect(cmds.some((c) => c.typeId === "document.upsertBookmark")).toBe(true);
    expect(cmds.some((c) => c.typeId === "document.upsertCaption")).toBe(true);
    expect(cmds.some((c) => c.typeId === "document.upsertCrossReference")).toBe(true);
    expect(cmds.some((c) => c.typeId === "document.upsertSection")).toBe(true);
    expect(cmds.some((c) => c.typeId === "document.upsertNote")).toBe(true);
  });

  it("clones a multi-sheet SpreadsheetModel with styles, formulas, checkboxes, merges, freeze, filter, CF, and validation", () => {
    const model: SpreadsheetModel = {
      metadata: { activeSheetId: "s1", calculationMode: "manual", dateSystem: "excel1900", namedRanges: [] },
      sheets: [
        {
          id: "s1",
          name: "销售明细",
          cells: [
            { row: 0, column: 0, value: "地区", attrs: {}, style: { numberFormat: null, font: { family: null, size: 12, bold: true, italic: false, strikethrough: false, underline: false, color: "#111111" }, fill: null, alignment: null, borders: null } },
            { row: 1, column: 0, value: true, attrs: { widget: "checkbox" } },
            { row: 1, column: 1, formula: "=SUM(B2:B10)", attrs: {} },
          ],
          metadata: {
            rowCount: 100,
            columnCount: 26,
            visibility: "visible",
            sort: null,
            media: [],
            mergedRanges: [{ startRow: 0, startColumn: 0, endRow: 0, endColumn: 2 }],
            freeze: { rows: 1, columns: 1 },
            rowLayout: [{ row: 0, height: 28, hidden: false }],
            columnLayout: [{column:1,width:184,hidden:true}],
            columnGroups: [{start:1,end:2,collapsed:true}],
            charts: [{ id: "chartA", title: "销售", type: "column", range: { startRow: 0, startColumn: 0, endRow: 1, endColumn: 1 }, seriesInRows: false, showLegend: true, showDataLabels: true }],
            autoFilter: { range: { startRow: 0, startColumn: 0, endRow: 10, endColumn: 3 }, columns: [{ column: 0, predicate: { type: "contains", value: "华东" } }] },
            conditionalFormats: [{
              id: "cf1",
              range: { startRow: 1, startColumn: 1, endRow: 10, endColumn: 1 },
              predicate: { type: "cellIs", value: { operator: "greaterThan", value: 100 } },
              style: { numberFormat: null, font: null, fill: { foreground: null, background: "#fff1f0" }, alignment: null, borders: null },
            }],
            dataValidations: [{
              id: "dv1",
              range: { startRow: 1, startColumn: 0, endRow: 10, endColumn: 0 },
              kind: { type: "list", value: ["A", "B"] },
              allowBlank: true,
              errorMessage: null,
            }],
          },
        },
        {
          id: "s2",
          name: "汇总表",
          cells: [{ row: 0, column: 0, value: 42, attrs: {} }],
          metadata: {
            rowCount: 100,
            columnCount: 26,
            visibility: "visible",
            sort: null,
            media: [],
            mergedRanges: [],
            freeze: { rows: 0, columns: 0 },
            rowLayout: [],
            autoFilter: null,
            conditionalFormats: [],
            dataValidations: [],
          },
        },
      ],
    };

    const range = { startRow: 1, endRow: 2, startColumn: 3, endColumn: 4 };
    model.sheets[0]!.cells[0]!.attrs.internalLink = { sheetId: "s2", range, namedRange: { name: "销售额", scopeSheetId: "s1" } };
    model.sheets[0]!.cells[2]!.attrs.internalLink = { sheetId: "s1", range };
    model.metadata.namedRanges.push({name:"销售额",sheetId:"s2",scopeSheetId:"s1",range});
    const cmds = buildDuplicateWorkbookCommands(model, "dest-sheet-0", "dup");
    expect(cmds.find(c => c.typeId === "spreadsheet.editNamedRange")?.payload)
      .toMatchObject({before:null,after:{name:"销售额",sheetId:"dup-sheet-1",scopeSheetId:"dest-sheet-0",range}});
    expect(cmds.some((c) => c.typeId === "spreadsheet.setCalculationMode")).toBe(true);
    expect(cmds.some((c) => c.typeId === "spreadsheet.renameSheet")).toBe(true);
    expect(cmds.some((c) => c.typeId === "spreadsheet.createSheet")).toBe(true);
    expect(cmds.some((c) => c.typeId === "spreadsheet.formatRange")).toBe(true);
    expect(cmds.some((c) => c.typeId === "spreadsheet.mergeCells")).toBe(true);
    expect(cmds.some((c) => c.typeId === "spreadsheet.setFreezePane")).toBe(true);
    expect(cmds.some((c) => c.typeId === "spreadsheet.setRowLayout")).toBe(true);
    expect(cmds.some((c) => c.typeId === "spreadsheet.setAutoFilter")).toBe(true);
    expect(cmds.some((c) => c.typeId === "spreadsheet.upsertFilterColumn")).toBe(true);
    expect(cmds.some((c) => c.typeId === "spreadsheet.upsertConditionalFormat")).toBe(true);
    expect(cmds.some((c) => c.typeId === "spreadsheet.upsertDataValidation")).toBe(true);

    expect(cmds.find(c => c.typeId === "spreadsheet.upsertChart")?.payload).toMatchObject({
      sheetId: "dest-sheet-0",
      chart: { ...model.sheets[0].metadata.charts![0], id: "dup-s0-chart-0" },
    });
    const checkboxCmd = cmds.find(
      (c) => c.typeId === "spreadsheet.setCell" && (c.payload as { attrs?: { widget?: string } }).attrs?.widget === "checkbox",
    );
    expect(checkboxCmd).toBeDefined();

    const singleSheetCmds = buildCloneSheetCommands(model.sheets[0]!, "copied-sheet");
    const links = (commands: typeof cmds) => commands.filter(c => c.typeId === "spreadsheet.setCell")
      .map(c => (c.payload.attrs as {internalLink?: {sheetId: string}}).internalLink?.sheetId).filter(Boolean);
    expect(links(cmds)).toEqual(["dup-sheet-1", "dest-sheet-0"]);
    for (const [commands, scopeSheetId] of [[cmds, "dest-sheet-0"], [singleSheetCmds, "copied-sheet"]] as const) {
      expect(commands.find(c => c.typeId === "spreadsheet.setColumnLayout")?.payload)
        .toMatchObject({sheetId:scopeSheetId,columns:[{column:1,width:184,hidden:true}]});
      expect(commands.find(c => c.typeId === "spreadsheet.setAxisGroupCollapsed")?.payload)
        .toMatchObject({sheetId:scopeSheetId,axis:"column",start:1,end:2,collapsed:true});
      expect(commands.find(c => c.typeId === "spreadsheet.setCell")?.payload).toMatchObject({
        attrs: { internalLink: { namedRange: { name: "销售额", scopeSheetId } } },
      });
    }
    expect(links(singleSheetCmds)).toEqual(["s2", "copied-sheet"]);
    expect(model.sheets[0]!.cells[2]!.attrs.internalLink.sheetId).toBe("s1");
    expect(singleSheetCmds.filter((c) => c.typeId === "spreadsheet.setCell")).toHaveLength(3);
  });

  it("clones a PresentationV5Deck with slides, topologically ordered nodes, connectors, assets, notes, transitions, and animations", () => {
    const deck: PresentationV5Deck = {
      pageSpec: { width: 12_192_000, height: 6_858_000, unit: "emu", safeArea: null },
      theme: { id: "business-blue", name: "商务蓝" },
      masters: [],
      layouts: [],
      assets: [
        { assetId: "img-1", originalAssetId: "img-1", digest: "sha256:abc", mimeType: "image/png", width: 800, height: 600 },
      ],
      slides: [
        {
          id: "sl-1",
          orderKey: "0001",
          name: "封面页",
          layoutId: null,
          background: { type: "solid", value: { type: "rgba", value: { r: 15, g: 23, b: 42, a: 255 } } },
          notes: "开场白备注",
          transition: { kind: "fade", durationMs: 450 },
          nodes: [
            {
              id: "conn-1",
              parentId: null,
              orderKey: "0003",
              name: "连接线",
              altText: null,
              layoutPlaceholderId: null,
              transform: { x: 0, y: 0, width: 100, height: 100, rotation: 0 },
              visible: true,
              locked: false,
              opacity: 1,
              kind: {
                type: "connector",
                data: {
                  start: { type: "node", value: { nodeId: "child-1", anchor: "right" } },
                  end: { type: "free", value: { x: 500, y: 500 } },
                },
              },
            },
            {
              id: "child-1",
              parentId: "grp-1",
              orderKey: "0002",
              name: "子图形",
              altText: null,
              layoutPlaceholderId: null,
              transform: { x: 100, y: 100, width: 200, height: 200, rotation: 0 },
              visible: true,
              locked: false,
              opacity: 1,
              kind: {
                type: "shape",
                data: {
                  geometry: "rectangle",
                  style: { fill: { type: "solid", value: { type: "rgba", value: { r: 255, g: 255, b: 255, a: 255 } } }, stroke: null },
                },
              },
            },
            {
              id: "grp-1",
              parentId: null,
              orderKey: "0001",
              name: "组合",
              altText: null,
              layoutPlaceholderId: null,
              transform: { x: 100, y: 100, width: 200, height: 200, rotation: 0 },
              visible: true,
              locked: false,
              opacity: 1,
              kind: { type: "group", data: {} },
            },
            {
              id: "img-node",
              parentId: null,
              orderKey: "0004",
              name: "图片",
              altText: null,
              layoutPlaceholderId: null,
              transform: { x: 300, y: 100, width: 400, height: 300, rotation: 0 },
              visible: true,
              locked: false,
              opacity: 1,
              kind: {
                type: "image",
                data: {
                  assetId: "img-1",
                  originalAssetId: "img-1",
                  crop: { left: 0, top: 0, right: 0, bottom: 0 },
                  flipH: false,
                  flipV: false,
                  caption: null,
                },
              },
            },
          ],
          timeline: {
            entries: [
              { id: "anim-1", orderKey: "0001", targetNodeId: "child-1", preset: "fade", trigger: "onClick", durationMs: 450, delayMs: 0 },
            ],
          },
        },
      ],
    };

    expect(collectPresentationAssets(deck)).toHaveLength(1);

    const newAsset = { ...deck.assets[0]!, assetId: "new-img-1", originalAssetId: "new-img-1" };
    const cmds = buildDuplicateDeckCommands(deck, ["initial-blank-slide"], new Map([["img-1", newAsset]]), "dup");

    expect(cmds.some((c) => c.typeId === "presentation.setPageSpec")).toBe(true);
    expect(cmds.some((c) => c.typeId === "presentation.setTheme")).toBe(true);
    expect(cmds.some((c) => c.typeId === "presentation.registerAsset")).toBe(true);
    expect(cmds.some((c) => c.typeId === "presentation.createSlide")).toBe(true);
    expect(cmds.some((c) => c.typeId === "presentation.setSlideBackground")).toBe(true);
    expect(cmds.some((c) => c.typeId === "presentation.setSlideNotes")).toBe(true);
    expect(cmds.some((c) => c.typeId === "presentation.setSlideTransition")).toBe(true);
    expect(cmds.some((c) => c.typeId === "presentation.upsertAnimation")).toBe(true);
    expect(cmds.some((c) => c.typeId === "presentation.deleteSlide")).toBe(true);

    const nodeInserts = cmds.filter((c) => c.typeId === "presentation.insertNode").map((c) => (c.payload as { node: PresentationV5Deck["slides"][number]["nodes"][number] }).node);
    expect(nodeInserts).toHaveLength(4);
    // Parent group MUST be inserted before its child, and connector MUST be inserted last.
    const grpIdx = nodeInserts.findIndex((n) => n.kind.type === "group");
    const childIdx = nodeInserts.findIndex((n) => n.kind.type === "shape");
    const connIdx = nodeInserts.findIndex((n) => n.kind.type === "connector");
    expect(grpIdx).toBeLessThan(childIdx);
    expect(nodeInserts[childIdx]!.parentId).toBe(nodeInserts[grpIdx]!.id);
    expect(connIdx).toBe(3);
    const connNode = nodeInserts[connIdx]!;
    if (connNode.kind.type === "connector" && connNode.kind.data.start.type === "node") {
      expect(connNode.kind.data.start.value.nodeId).toBe(nodeInserts[childIdx]!.id);
    }
    const imgNode = nodeInserts.find((n) => n.kind.type === "image");
    expect(imgNode?.kind.type === "image" && imgNode.kind.data.assetId).toBe("new-img-1");
  });
});
