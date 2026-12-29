import { describe, expect, it, vi } from "vitest";
import { ArtifactApiClient, parsePresentationPresencePage } from "../src/api.js";

const lock = { slideId: "intro", actorId: "li", displayName: "李", mine: false };
const page = { artifactId: "deck", ttlMs: 30000, participants: [], slideLocks: [lock] };

describe("presentation editing locks", () => {
  it("checks identities, ownership and uniqueness across the transport boundary", () => {
    expect(parsePresentationPresencePage(page)).toEqual(page);
    for (const locks of [null, [lock, lock], [{ ...lock, slideId: " " }], [{ ...lock, actorId: "" }],
      [{ ...lock, mine: 1 }], [{ ...lock, displayName: 1 }]]) {
      expect(() => parsePresentationPresencePage({ ...page, slideLocks: locks })).toThrow();
    }
  });
  it("locks a page by session without a content write or a caller-supplied actor", async () => {
    const fetcher = vi.fn().mockImplementation(async () => new Response(null, { status: 204 }));
    const client = new ArtifactApiClient({ fetcher });
    await client.setPresentationSlideLock("deck/1", "tab-1", "intro");
    await client.setPresentationSlideLock("deck/1", "tab-1", null);
    await expect(client.setPresentationSlideLock("deck", "../bad", "intro")).rejects.toThrow();
    expect(fetcher).toHaveBeenCalledTimes(2);
    expect(fetcher.mock.calls[0][0]).toBe("/api/artifacts/deck%2F1/presence/tab-1/slide-lock");
    expect(fetcher.mock.calls[0][1]).toMatchObject({ method: "PUT", body: '{"slideId":"intro"}' });
    expect(fetcher.mock.calls[1][1]).toEqual({ method: "DELETE", keepalive: true });
  });
});
