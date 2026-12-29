import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION } from "@open-office/schema/artifact";

import { initSync, loadSnapshot } from "../wasm/oo_document_wasm.js";

initSync({ module: readFileSync(new URL("../wasm/oo_document_wasm_bg.wasm", import.meta.url)) });

describe("canonical WASM transaction atomicity", () => {
  it("clears explicit null image and border fields while preserving omitted fields", () => {
    const line = { style: "solid", color: "#1677ff", width: 1 };
    const session = loadSnapshot(JSON.stringify({
      protocolVersion: 1,
      artifact: {
        format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "patch-test", revision: 1,
        kind: "document", payload: { kind: "document", data: {
          root: ["image", "table"], blocks: [
            { id: "image", kind: { type: "image" }, data: { type: "image", data: { assetId: "small", originalAssetId: "original" } } },
            { id: "table", kind: { type: "table" }, data: { type: "table", data: {
              columns: [{ id: "column" }], mergedRanges: [],
              rows: [{ id: "row", cells: [{ id: "cell", content: { text: "", runs: [] }, style: { borders: { top: line, left: line } } }] }],
            } } },
          ],
          references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] },
        } },
      },
    }));
    try {
      const blocks = () => JSON.parse(session.readSnapshot()).artifact.payload.data.blocks;
      session.dispatch(JSON.stringify({ baseRevision: 1, commands: [
        { type: "setImageConfig", blockId: "image", patch: { alt: "图" } },
      ] }));
      expect(blocks()[0].data.data.originalAssetId).toBe("original");
      session.dispatch(JSON.stringify({ baseRevision: 2, commands: [
        { type: "setImageConfig", blockId: "image", patch: { assetId: "original", originalAssetId: null } },
        { type: "setTableBorders", blockId: "table", selection: { kind: "cell", rowId: "row", cellId: "cell" }, patch: { top: null } },
      ] }));
      const [image, table] = blocks();
      expect(image.data.data).toMatchObject({ assetId: "original", alt: "图" });
      expect(image.data.data).not.toHaveProperty("originalAssetId");
      expect(table.data.data.rows[0].cells[0].style.borders).toEqual({ left: line });
      expect(session.revision()).toBe(3n);
    } finally {
      session.free();
    }
  });

  it("preserves the snapshot, revision and last change when a later image patch field rejects", () => {
    const session = loadSnapshot(JSON.stringify({
      protocolVersion: 1,
      artifact: {
        format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "atomic-image", revision: 1,
        kind: "document", payload: { kind: "document", data: {
          root: ["image"], blocks: [{ id: "image", kind: { type: "image" }, data: { type: "image", data: { assetId: "asset" } } }],
          references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] },
        } },
      },
    }));
    const before = session.readSnapshot();
    const lastChange = session.readChangeSet();
    expect(() => session.dispatch(JSON.stringify({ baseRevision: 1, commands: [{
      type: "setImageConfig", blockId: "image", patch: { alt: "rejected mutation", caption: "x".repeat(513) },
    }] }))).toThrow();
    expect(session.revision()).toBe(1n);
    expect(session.readSnapshot()).toBe(before);
    expect(session.readChangeSet()).toBe(lastChange);
    session.free();
  });
});
