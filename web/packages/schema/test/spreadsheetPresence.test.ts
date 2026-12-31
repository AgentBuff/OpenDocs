import { describe, expect, it, vi } from "vitest";
import { ArtifactApiClient, parseSpreadsheetPresencePage } from "../src/api.js";

const grid = { sheetId: "sheet-1", startRow: 1, startColumn: 2, endRow: 3, endColumn: 4, editing: true };
const participant = { revision: 5, sessionId: "tab-3", actorId: "user", displayName: "填表人", grid };
const page = { artifactId: "book", participants: [participant], ttlMs: 30000 };

describe("spreadsheet presence", () => {
  it("rejects ambiguous or invalid positions and keeps cell text out of parsed events", () => {
    expect(parseSpreadsheetPresencePage({ ...page, participants: [{ ...participant, draft: "sample",
      grid: { ...grid, value: "secret" } }] })).toEqual(page);
    for (const participants of [[participant, participant], [{ ...participant, sessionId: "../tab" }],
      [{ ...participant, revision: -1 }], ...[{ endRow: 0 }, { endColumn: 16384 }, { endRow: 1048576 },
        { editing: 1 }, { sheetId: "" }].map(change => [{ ...participant, grid: { ...grid, ...change } }])]) {
      expect(() => parseSpreadsheetPresencePage({ ...page, participants })).toThrow();
    }
  });
  it("sends just the coordinates and revision, then deletes only that session", async () => {
    const fetcher = vi.fn().mockImplementation(async () => new Response(null, { status: 204 }));
    const client = new ArtifactApiClient({ fetcher });
    const input = { ...participant, grid: { ...grid, draft: "sensitive" } };
    await client.updateSpreadsheetPresence("book/1", "tab-3", input);
    await client.updateSpreadsheetPresence("book/1", "tab-3", null);
    await expect(client.updateSpreadsheetPresence("book/1", "../bad", input)).rejects.toThrow();
    expect(fetcher).toHaveBeenCalledTimes(2);
    expect(fetcher.mock.calls[0][0]).toEqual("/api/artifacts/book%2F1/presence/tab-3");
    expect(JSON.parse(fetcher.mock.calls[0][1].body)).toEqual({ revision: 5, grid });
    expect(fetcher.mock.calls[1][1]).toEqual({ method: "DELETE", keepalive: true });
  });
});
