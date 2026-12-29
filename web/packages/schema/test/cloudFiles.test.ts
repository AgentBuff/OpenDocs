import { describe, expect, it } from "vitest";
import { ArtifactApiClient } from "../src/api.js";

const file = { key: "asset:image", fileName: "预算.pdf", size: 5 };
const menu = { artifactId: "a", version: 3, files: [file, { key: "current", fileName: "纪要.docx", size: null }] };
const client = (value: unknown) => new ArtifactApiClient({ fetcher: async () => Response.json(value) });
describe("workspace file copy boundaries", () => {
  it("rejects wrong sources, duplicate and unknown keys, invalid versions, file names and sizes", async () => {
    expect(await client(menu).cloudFiles("a")).toEqual(menu);
    for (const invalid of [
      { artifactId: "b" },
      { version: 0 },
      { version: 1.5 },
      { files: [file, file] },
      ...[
        { size: null },
        { size: -4 },
        { key: "asset:" },
        { key: "path" },
        { fileName: "../file" },
        { fileName: "bad\\path" },
        { fileName: " " },
        { fileName: "x".repeat(256) },
      ].map((change) => ({ files: [{ ...file, ...change }] })),
    ])
      await expect(client({ ...menu, ...invalid }).cloudFiles("a")).rejects.toThrow();
  });
  it("checks staging is in the destination, unreferenced, sized and correctly named", async () => {
    const asset = {
      assetId: "b",
      artifactId: "c",
      objectKey: "private",
      fileName: file.fileName,
      contentType: "application/octet-stream",
      checksum: "v",
      size: 5,
      refCount: 0,
      createdAt: "time",
      updatedAt: "time",
    };
    const choice = { sourceId: "a", version: 3, key: file.key, fileName: file.fileName };
    expect(await client(asset).stageCloudFile("c", choice)).toEqual(asset);
    for (const change of [
      { artifactId: "a" },
      { fileName: "unexpected" },
      { refCount: 1 },
      { size: 0 },
      { size: 32 * 1024 * 1024 + 1 },
    ])
      await expect(client({ ...asset, ...change }).stageCloudFile("c", choice)).rejects.toThrow();
  });
});
