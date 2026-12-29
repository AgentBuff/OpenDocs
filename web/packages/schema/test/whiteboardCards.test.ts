import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, parseSnapshot, type SnapshotEnvelope } from "../src/artifact.js";
import { ArtifactApiClient } from "../src/api.js";

function snapshot(kind: string, attrs: Record<string, unknown>, children: string[] = []): SnapshotEnvelope {
  const transform = { x: 0, y: 0, width: 320, height: 88, rotation: 0 };
  const elements = [
    { id: "card", typeId: "whiteboard." + kind, transform, attrs, children },
    { id: "child", typeId: "whiteboard.shape", transform, attrs: {}, children: [] },
  ];
  return {
    protocolVersion: 1,
    artifact: {
      format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "board", revision: 1,
      kind: "whiteboard", payload: { kind: "whiteboard", data: { elements, camera: { x: 0, y: 0, scale: 1 } } },
    },
  };
}

const link = { href: "https://example.org/资料?a=1&b=2", title: "链接 <示例>" };
const file = { assetId: "asset-1", fileName: "设计说明.pdf", size: 100 };
const target = { artifactId: "other", kind: "document", role: "viewer", title: "设计" };
const client = (body: unknown) => new ArtifactApiClient({ fetcher: async () => Response.json(body) });

describe("whiteboard card boundaries", () => {
  it("accepts all three card types and leaves extension data intact", () => {
    for (const data of [
      snapshot("link", { ...link, locked: true }), snapshot("artifact", { targetId: "a_2" }),
      snapshot("attachment", file), snapshot("future", { content: { version: 3 } }, ["child"]),
    ]) expect(parseSnapshot(data)).toEqual(data);
  });

  it.each(["ftp://example.org", "javascript:alert(1)", "https:///example.org", "https://", "https://a b",
    "https://user:pw@example.org", "https://a\nb", "https://example.org/" + "文".repeat(2800)])("rejects malformed or unsafe URLs (#%#)", href => {
    expect(() => parseSnapshot(snapshot("link", { ...link, href }))).toThrow(/卡片/);
  });

  it("rejects forged display metadata, invalid references, control characters and child elements", () => {
    for (const data of [
      snapshot("link", { ...link, title: " " }), snapshot("link", { ...link, title: "字".repeat(256) }),
      snapshot("link", link, ["child"]), snapshot("artifact", { targetId: "../other" }),
      snapshot("artifact", { targetId: "other", title: "private" }), snapshot("attachment", { ...file, locked: 1 }),
      ...["a/b", "..", "a\\b", "a\tb"].map(fileName => snapshot("attachment", { ...file, fileName })),
      ...[0, -1, 0.1, 2 ** 53].map(size => snapshot("attachment", { ...file, size })),
    ]) expect(() => parseSnapshot(data)).toThrow(/卡片/);
  });

  it("checks scoped picker metadata and rejects another user's favorites", async () => {
    const own = { ...target, role:"owner", starred:true, lastViewedAt:"2026-07-01T20:00:00Z" };
    await expect(client({ targets:[own] }).linkTargets()).resolves.toEqual([own]);
    await expect(client({ targets:[{...target,starred:true}] }).linkTargets()).rejects.toThrow();
    await expect(client({ targets:[{...own,lastViewedAt:"yesterday"}] }).linkTargets()).rejects.toThrow();
  });

  it("validates roles, kinds and the identity returned by the access check", async () => {
    await expect(client({ targets: [target] }).linkTargets()).resolves.toEqual([target]);
    await expect(client({ targets: [{ ...target, role: "guest" }] }).linkTargets()).rejects.toThrow();
    await expect(client({ ...target, kind: "other" }).linkTarget("other")).rejects.toThrow();
    await expect(client(target).linkTarget("other")).resolves.toEqual(target);
    await expect(client(target).linkTarget("board")).rejects.toThrow(/标识/);
  });
});
