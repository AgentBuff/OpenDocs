import { describe, expect, it, vi } from "vitest";
import { ArtifactApiClient, parseDocumentReviewPage, parseSpreadsheetReviewPage, parseWhiteboardReviewPage } from "../src/api.js";

const anchor = { version: 1, revision: 3, sheetId: "sheet-1", row: 1, column: 5 } as const;
const message = { messageId: "m", authorId: "alice", body: "请核对", mentions: [], createdAt: "2026-12-01T09:00:00Z" };
const thread = {
  threadId: "t", artifactId: "grid", kind: "comment", state: "open", stateVersion: 0,
  authorId: "alice", anchor, anchorState: "current", baseRevision: 1, quotedText: "", messages: [message],
  createdAt: message.createdAt, updatedAt: message.createdAt,
};
const page = { artifactId: "grid", revision: 3, viewer: { userId: "alice", canComment: true }, threads: [thread] };

describe("spreadsheet reviews", () => {
  it("binds a cell to a workbook and keeps other review types distinct", () => {
    expect(parseSpreadsheetReviewPage(page, "grid")).toEqual(page);
    expect(() => parseDocumentReviewPage(page)).toThrow();
    expect(() => parseWhiteboardReviewPage(page, "grid")).toThrow();
    expect(() => parseSpreadsheetReviewPage(page, "different")).toThrow();
    expect(() => parseSpreadsheetReviewPage({ ...page, threads: [thread, thread] }, "grid")).toThrow();
    expect(() => parseSpreadsheetReviewPage({ ...page, viewer: { ...page.viewer, canComment: 1 } }, "grid")).toThrow();
  });
  it.each([
    { row: -1 }, { row: 1.5 }, { row: 1048576 }, { column: 16384 }, { sheetId: "  " },
    { version: 2 }, { revision: 2 }, { ranges: [] }, { x: 1, y: 2 },
  ])("rejects malformed anchor %o", patch => {
    expect(() => parseSpreadsheetReviewPage({ ...page, threads: [{ ...thread, anchor: { ...anchor, ...patch } }] }, "grid")).toThrow();
  });
  it.each([{ artifactId: "other" }, { messages: [] }, { messages: [{ ...message, body: "" }] },
    { kind: "suggestion" }, { state: "accepted" }, { baseRevision: 9 }])("rejects mismatched thread %o", patch => {
    expect(() => parseSpreadsheetReviewPage({ ...page, threads: [{ ...thread, ...patch }] }, "grid")).toThrow();
  });
  it("uses the artifact reviews resource without writing a transaction", async () => {
    const fetcher = vi.fn().mockResolvedValueOnce(Response.json(page)).mockResolvedValueOnce(Response.json(page, { status: 201 }));
    const client = new ArtifactApiClient({ fetcher });
    expect(await client.spreadsheetReviews("grid")).toEqual(page);
    const create = { threadId: "t", messageId: "m", body: message.body, mentions: [], anchor };
    await client.createSpreadsheetReview("grid", create);
    expect(fetcher.mock.calls[1][0]).toBe("/api/artifacts/grid/reviews");
    expect(JSON.parse(fetcher.mock.calls[1][1].body)).toEqual(create);
  });
});
