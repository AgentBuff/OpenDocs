// @vitest-environment jsdom
import { StrictMode, act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { DocumentReviewPage } from "@open-office/schema/api";
import { api } from "../src/api.js";
import { DocumentReviewPanel } from "../src/chrome/DocumentReviewPanel.js";
import type { BlockSessionApi } from "../src/hooks/useBlockSession.js";
import { emptyReviewDraft, loadReviewDraft, saveReviewCache, saveReviewDraft, type ReviewAction } from "../src/interaction/reviewDraftStore.js";

const artifactId = "doc";
const thread = {
  threadId: "comment", artifactId, kind: "comment", state: "open", stateVersion: 0, authorId: "user",
  anchorState: "stale", baseRevision: 3, quotedText: "正文", messages: [],
  createdAt: "2026-11-24T00:00:00Z", updatedAt: "2026-11-24T00:00:00Z",
} as const;
const page: DocumentReviewPage = { artifactId, revision: 3, threads: [{ ...thread, messages: [] }] };
const session = {
  state: { loading: false, revision: 3 }, save: vi.fn(async () => true),
  reload: vi.fn(async () => {}), readDocumentModel: () => ({ blocks: [], root: [] }),
} as unknown as BlockSessionApi;
const recover = vi.fn();
const reply: ReviewAction = { id: "stable-message", threadId: "comment", kind: "reply", body: "收到 @alice", mentions: ["alice"] };
const resolve: ReviewAction = { id: "resolve", threadId: "comment", kind: "state", state: "resolved", expectedStateVersion: 0 };

function storage() {
  const map = new Map<string, string>();
  return { getItem: (key: string) => map.get(key) ?? null, setItem: (key: string, value: string) => map.set(key, value),
    removeItem: (key: string) => map.delete(key), get length() { return map.size; }, key: (index: number) => [...map.keys()][index] ?? null };
}
let node: HTMLDivElement, root: Root, online: boolean;
async function render(open = true) {
  await act(async () => root.render(<StrictMode><DocumentReviewPanel artifactId={artifactId} session={session}
    open={open} onRecover={recover} onClose={() => undefined} selectionAnchor={null} /></StrictMode>));
}
async function reconnect() {
  online = true;
  await act(async () => { window.dispatchEvent(new Event("online")); });
}
function click(label: string) {
  const button = [...node.querySelectorAll("button")].find(item => item.textContent === label);
  if (!button) throw new Error(`missing button ${label}`);
  button.click();
}
beforeEach(() => {
  online = false;
  vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
  vi.stubGlobal("localStorage", storage());
  vi.stubGlobal("sessionStorage", storage());
  vi.spyOn(navigator, "onLine", "get").mockImplementation(() => online);
  vi.spyOn(api, "documentReviews").mockResolvedValue(page);
  vi.spyOn(api, "documentPresence").mockResolvedValue({ artifactId, participants: [], ttlMs: 30000 });
  node = document.createElement("div"); document.body.append(node); root = createRoot(node);
  saveReviewCache(page);
});
afterEach(() => {
  act(() => root.unmount()); node.remove(); vi.restoreAllMocks(); vi.clearAllMocks(); vi.unstubAllGlobals();
});

describe("offline review actions", () => {
  it("sends replies and decisions from the editor, survives remount and a lost reply ACK, and finishes with the panel closed", async () => {
    saveReviewDraft(artifactId, { ...emptyReviewDraft(), replies: { comment: reply.body } });
    const post = vi.spyOn(api, "replyDocumentReview").mockRejectedValueOnce(new TypeError("lost ack")).mockResolvedValue(undefined);
    const patch = vi.spyOn(api, "updateDocumentReview").mockResolvedValue(undefined);
    await render(); await act(async () => click("回复")); await act(async () => click("解决"));
    const queued = loadReviewDraft(artifactId)!;
    expect(queued.actions.map(item => item.kind)).toEqual(["reply", "state"]); expect(post).not.toHaveBeenCalled();
    act(() => root.unmount()); root = createRoot(node); await render(false);
    await reconnect();
    expect(post).toHaveBeenCalledTimes(1); expect(patch).not.toHaveBeenCalled();
    expect(loadReviewDraft(artifactId)?.actions).toEqual(queued.actions);
    await reconnect();
    expect(post.mock.calls[0]).toEqual(post.mock.calls[1]);
    expect(post.mock.calls[1][2]).toEqual({ messageId: queued.actions[0].id, body: reply.body, mentions: ["alice"] });
    expect(patch.mock.calls).toEqual([[artifactId, "comment", "resolved", 0]]);
    expect(loadReviewDraft(artifactId)).toBeNull();
    expect(session.reload).not.toHaveBeenCalled();
  });

  it("retains a stale decision for inspection, continues independent threads and never replays the conflict on reconnect", async () => {
    saveReviewDraft(artifactId, { ...emptyReviewDraft(), actions: [resolve, { ...reply, threadId: "other" }] });
    const patch = vi.spyOn(api, "updateDocumentReview").mockRejectedValue(Object.assign(new Error("stale"), { status: 409 }));
    const post = vi.spyOn(api, "replyDocumentReview").mockResolvedValue(undefined);
    await render(); await reconnect(); await reconnect();
    expect(patch).toHaveBeenCalledTimes(1); expect(post).toHaveBeenCalledTimes(1);
    expect(loadReviewDraft(artifactId)?.actions).toHaveLength(1);
    expect(node.textContent).toContain("引用或审阅状态已变化");
    await act(async () => click("移除操作")); expect(loadReviewDraft(artifactId)).toBeNull();
  });

  it("retries the exact suggested replacement after an uncertain create response", async () => {
    const anchor = { version: 2 as const, revision: 3, ranges: [{ blockId: "p", start: 0, end: 1 }] };
    const request = { threadId: "suggestion", messageId: "message", body: "意见", anchor, mentions: [],
      suggestion: { originalText: "A", replacement: "新" } };
    const create = vi.spyOn(api, "createDocumentSuggestion").mockRejectedValueOnce(new TypeError("lost ack")).mockResolvedValue(page);
    saveReviewDraft(artifactId, { ...emptyReviewDraft(), body: "意见", replacement: "新", context: ["A"], anchor,
      pending: { attempted: true, request } });
    await render(); await reconnect(); expect(loadReviewDraft(artifactId)?.pending?.request).toEqual(request);
    await reconnect(); expect(create.mock.calls).toEqual([[artifactId, request], [artifactId, request]]);
    expect(loadReviewDraft(artifactId)).toBeNull();
  });
});
