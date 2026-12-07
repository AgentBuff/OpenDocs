import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION } from "@open-office/schema/artifact";

import { initSync, loadSnapshot } from "../wasm/oo_document_wasm.js";

initSync({ module: readFileSync(new URL("../wasm/oo_document_wasm_bg.wasm", import.meta.url)) });

describe("canonical WASM transaction atomicity", () => {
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
