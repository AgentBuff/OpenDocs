import { afterEach, describe, expect, it, vi } from "vitest";
import { api } from "../src/api.js";

afterEach(() => vi.unstubAllGlobals());

const revision = {
  version: 3,
  createdAt: "2026-12-25T00:00:00Z",
  current: true,
  name: null,
  labelVersion: 0,
  canRestore: true,
  canCopy: true,
  action: "restore",
  restoredFrom: 1,
  authorId: "owner",
};
const reply = (body: unknown) => vi.stubGlobal("fetch", vi.fn().mockResolvedValue(Response.json(body)));

describe("revision and browsing metadata", () => {
  it("preserves unrecorded authors and authenticated restore provenance", async () => {
    const history = [
      revision,
      { ...revision, current: false, version: 2, action: "unknown", restoredFrom: null, authorId: null },
    ];
    reply(history);
    expect(await api.listSnapshots("sample")).toEqual(history);
  });

  it.each([
    { restoredFrom: 3 },
    { restoredFrom: null },
    { restoredFrom: -1 },
    { action: "edit" },
    { action: "bogus" },
    { authorId: 17 },
  ])("rejects malformed revision metadata %j", async (change) => {
    reply([{ ...revision, ...change }]);
    await expect(api.listSnapshots("sample")).rejects.toThrow();
  });

  it("rejects malformed view records and never lets the client set a viewer identity", async () => {
    reply({
      enabled: true,
      version: 1,
      total: 1,
      viewers: 1,
      entries: [{ id: 2, viewerId: null, viewedAt: "2026-12-24" }],
      nextCursor: null,
    });
    await expect(api.listViews("sample")).rejects.toThrow();
    const post = vi.fn().mockResolvedValue(new Response(null, { status: 204 }));
    vi.stubGlobal("fetch", post);
    await api.recordView("a/b", "11111111-1111-4111-8111-111111111111");
    expect(post).toHaveBeenCalledWith("/api/artifacts/a%2Fb/views", {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ visitId: "11111111-1111-4111-8111-111111111111" }),
    });
  });
});
