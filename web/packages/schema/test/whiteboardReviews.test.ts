import { describe, expect, it, vi } from "vitest";
import { ArtifactApiClient, parseSlideReviewPage, parseTopicReviewPage, parseDocumentReviewPage, parseWhiteboardReviewPage } from "../src/api.js";

const anchor = { version: 1, revision: 3, x: -44.25, y: 192.125 } as const;
const message = { messageId: "m", authorId: "alice", body: "确认标题", mentions: [], createdAt: "2026-12-01T09:00:00Z" };
const thread = {
  threadId: "t", artifactId: "wb", kind: "comment", state: "open", stateVersion: 0,
  authorId: "alice", anchor, anchorState: "current", baseRevision: 1, quotedText: "", messages: [message],
  createdAt: message.createdAt, updatedAt: message.createdAt,
};
const page = { artifactId: "wb", revision: 3, viewer: { userId: "alice", canComment: true }, threads: [thread] };

describe("scene reviews", () => {
  it("keeps slide, object and topic identities distinct", () => {
    const scene = (fields: object) => ({ ...page, threads: [{ ...thread, anchor: { version: 1, revision: 3, ...fields } }] });
    for (const fields of [{ slideId: "s" }, { slideId: "s", objectId: "x" }]) {
      expect(parseSlideReviewPage(scene(fields), "wb")).toEqual(scene(fields));
      expect(() => parseTopicReviewPage(scene(fields), "wb")).toThrow();
    }
    const topic = scene({ topicId: "n" });
    expect(parseTopicReviewPage(topic, "wb")).toEqual(topic);
    expect(() => parseSlideReviewPage(topic, "wb")).toThrow();
    for (const fields of [{ topicId: "" }, { slideId: "s", objectId: null }, { topicId: "x", slideId: "s" },
      { slideId: " " }, { topicId: "n", revision: 2 }, { objectId: "x" }, anchor]) {
      expect(() => parseSlideReviewPage(scene(fields), "wb")).toThrow();
      expect(() => parseTopicReviewPage(scene(fields), "wb")).toThrow();
    }
  });
});

describe("whiteboard reviews", () => {
  it("keeps document selection ranges and scene coordinates distinct", () => {
    expect(parseWhiteboardReviewPage(page, "wb")).toEqual(page);
    expect(() => parseDocumentReviewPage(page)).toThrow();
    expect(() => parseWhiteboardReviewPage(page, "different")).toThrow();
    expect(() => parseWhiteboardReviewPage({ ...page, viewer: { ...page.viewer, canComment: 1 } }, "wb")).toThrow();
  });
  it.each([
    { anchor: null }, { anchor: { ...anchor, x: Infinity } }, { anchor: { ...anchor, y: "1" } },
    { anchor: { ...anchor, y: -10_000_001 } }, { anchor: { ...anchor, revision: 2 } },
    { anchor: { ...anchor, ranges: [] } }, { artifactId: "elsewhere" }, { messages: [] },
    { state: "accepted" }, { kind: "suggestion" }, { anchorState: "detached" }, { baseRevision: 9 },
  ])("rejects mismatched thread %o", patch => {
    expect(() => parseWhiteboardReviewPage({ ...page, threads: [{ ...thread, ...patch }] }, "wb")).toThrow();
  });
  it("sends only the anchor and message fields and leaves identity to the server", async () => {
    const fetcher = vi.fn().mockResolvedValueOnce(Response.json(page)).mockResolvedValueOnce(Response.json(page, { status: 201 }));
    const client = new ArtifactApiClient({ fetcher });
    expect(await client.whiteboardReviews("wb")).toEqual(page);
    const create = { threadId: "t", messageId: "m", body: "确认标题", mentions: [], anchor };
    await client.createWhiteboardReview("wb", create);
    expect(fetcher.mock.calls[1][0]).toBe("/api/artifacts/wb/reviews");
    expect(JSON.parse(fetcher.mock.calls[1][1].body)).toEqual(create);
  });
});

describe("PDF review anchors", () => {
  const pdf = { page: 2, style: "highlight", color: "green", quote: "交付", rects: [[0.5, 0.1, 0.5, 0.05]] };
  const sample = (patch: object) => ({ ...page, threads: [{ ...thread,
    anchor: { ...anchor, x: 0.5, y: 0.1, pdf: { ...pdf, ...patch } } }] });
  it("preserves text and point annotations", () => {
    for (const patch of [{}, { style: "note", quote: "" }]) {
      expect(parseWhiteboardReviewPage(sample(patch), "wb")).toEqual(sample(patch));
    }
  });
  it.each([{ page: 0 }, { page: 2001 }, { page: 1.5 }, { color: "pink" }, { style: "erase" },
    { quote: " " }, { quote: "字".repeat(4097) }, { rects: [] }, { rects: Array(129).fill(pdf.rects[0]) },
    { rects: [[0.51, 0.1, 0.4, 0.1]] }, { rects: [[0.5, 0.1, 0.6, 0.1]] }, { rects: [[0.5, 0.1, 0, 1]] },
  ])("rejects invalid annotation %#", patch => {
    expect(() => parseWhiteboardReviewPage(sample(patch), "wb")).toThrow();
  });
});
