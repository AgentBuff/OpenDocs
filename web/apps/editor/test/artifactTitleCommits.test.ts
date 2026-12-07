// @vitest-environment jsdom
import { afterEach, beforeEach, expect, it, vi } from "vitest";
const patch = vi.hoisted(() => vi.fn());
vi.mock("../src/api.js", () => ({ api: { patch } }));
import { commitArtifactTitle, openArtifactTitleDraft, retryArtifactTitleDraft, waitForArtifactTitleCommits } from "../src/interaction/artifactTitleCommits.js";
import { BrowserDraftLease } from "../src/runtime/browserDraftLease.js";

class StorageMock implements Storage {
  private values = new Map<string, string>();
  get length() { return this.values.size; }
  key(index: number) { return [...this.values.keys()][index] ?? null; }
  getItem(key: string) { return this.values.get(key) ?? null; }
  setItem(key: string, value: string) { this.values.set(key, value); }
  removeItem(key: string) { this.values.delete(key); }
  clear() { this.values.clear(); }
}
beforeEach(() => { vi.stubGlobal("localStorage", new StorageMock()); vi.stubGlobal("sessionStorage", new StorageMock()); patch.mockReset(); });
afterEach(() => { vi.useRealTimers(); vi.restoreAllMocks(); vi.unstubAllGlobals(); });
it("uses the preceding successful title as the atomic precondition for queued renames", async () => {
  patch.mockImplementation(async (_id, changes) => ({ id: "doc", title: changes.title }));
  const first = commitArtifactTitle("doc", "first", "original");
  const second = commitArtifactTitle("doc", "second", "original");
  await Promise.all([first, second]); await waitForArtifactTitleCommits("doc");
  expect(patch.mock.calls).toEqual([["doc", { title: "first", expectedTitle: "original" }], ["doc", { title: "second", expectedTitle: "first" }]]);
});
it("retains the original baseline after a rejected rename rather than authorizing a remote overwrite", async () => {
  patch.mockRejectedValueOnce(Object.assign(new Error("conflict"), { status: 409 }));
  patch.mockResolvedValueOnce({ id: "doc", title: "second" });
  const first = commitArtifactTitle("doc", "first", "original").catch(() => undefined);
  await commitArtifactTitle("doc", "second", "original"); await first;
  expect(patch.mock.calls[1][1]).toEqual({ title: "second", expectedTitle: "original" });
});
it("recovers unfinished title input and cannot clear a newer draft with an older acknowledgement", async () => {
  const first = await openArtifactTitleDraft("doc"); first.write({ title: "first", baseline: "base" });
  first.write({ title: "latest", baseline: "base" }); first.acknowledge("first"); first.release();
  sessionStorage.clear(); const reopened = await openArtifactTitleDraft("doc");
  expect(reopened.read()).toEqual({ title: "latest", baseline: "first" });
  reopened.acknowledge("latest"); expect(reopened.read()).toBeNull(); reopened.release();
});
it("recovers a pending title under one owner despite setup/cleanup/setup before the browser lock resolves", async () => {
  const held = new Set<string>();
  const request = vi.fn(async (key: string, _options: unknown, callback: (lock: unknown) => Promise<void>) => {
    await Promise.resolve();
    if (held.has(key)) return callback(null);
    held.add(key); try { await callback({ name: key }); } finally { held.delete(key); }
  });
  vi.stubGlobal("navigator", { locks: { request } });
  const original = await openArtifactTitleDraft("doc");
  original.write({ title: "pending while visiting another document", baseline: "original" }); original.release();
  await Promise.all(request.mock.results.map(result => result.value));
  const lease = new BrowserDraftLease(() => openArtifactTitleDraft("doc"));
  const cancelled = lease.acquire(); lease.release(); const active = lease.acquire();
  expect(active).toBe(cancelled);
  const recovered = await active;
  expect(recovered.read()).toEqual({ title: "pending while visiting another document", baseline: "original" });
  expect(request).toHaveBeenCalledTimes(2);
  lease.release(); await Promise.all(request.mock.results.map(result => result.value));
  expect(held.size).toBe(0);
});
it("retries a recovered title without an online event and retains its original compare-and-set baseline", async () => {
  vi.useFakeTimers();
  patch.mockRejectedValueOnce(new TypeError("Failed to fetch"));
  patch.mockResolvedValueOnce({ id: "doc", title: "offline draft" });
  const stop = retryArtifactTitleDraft(() => commitArtifactTitle("doc", "offline draft", "original").then(() => true, () => false));
  await vi.advanceTimersByTimeAsync(1_000); expect(patch).toHaveBeenCalledTimes(1);
  await vi.advanceTimersByTimeAsync(2_000); expect(patch).toHaveBeenCalledTimes(2);
  expect(patch.mock.calls.map(call => call[1])).toEqual([
    { title: "offline draft", expectedTitle: "original" },
    { title: "offline draft", expectedTitle: "original" },
  ]);
  await vi.advanceTimersByTimeAsync(60_000); expect(patch).toHaveBeenCalledTimes(2); stop();
});
it("does not restart a disposed retry loop when an outstanding request settles", async () => {
  vi.useFakeTimers(); let resolve!: (done: boolean) => void;
  const attempt = vi.fn(() => new Promise<boolean>(done => { resolve = done; }));
  const stop = retryArtifactTitleDraft(attempt);
  await vi.advanceTimersByTimeAsync(1_000); stop(); resolve(false);
  await vi.advanceTimersByTimeAsync(60_000); expect(attempt).toHaveBeenCalledTimes(1);
});
