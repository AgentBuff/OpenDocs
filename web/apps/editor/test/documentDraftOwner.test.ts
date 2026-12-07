import { afterEach, describe, expect, it, vi } from "vitest";
import { CURRENT_SCHEMA_VERSION, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { claimDocumentDraftOwner } from "../src/runtime/documentOfflineCache.js";
import { BrowserDraftLease } from "../src/runtime/browserDraftLease.js";
import { AutosaveOutbox } from "../src/runtime/autosaveOutbox.js";
import { DurableOutbox } from "../src/runtime/durableOutbox.js";

class MemoryStorage implements Storage {
  data = new Map<string, string>();
  get length() { return this.data.size; }
  clear() { this.data.clear(); }
  key(index: number) { return [...this.data.keys()][index] ?? null; }
  getItem(key: string) { return this.data.get(key) ?? null; }
  setItem(key: string, value: string) { this.data.set(key, value); }
  removeItem(key: string) { this.data.delete(key); }
}
function lockHarness() {
  const held = new Set<string>();
  const request = vi.fn(async (name: string, _options: unknown, callback: (lock: unknown) => Promise<void>) => {
    await Promise.resolve();
    if (held.has(name)) return callback(null);
    held.add(name);
    try { await callback({ name }); } finally { held.delete(name); }
  });
  vi.stubGlobal("navigator", { locks: { request } });
  return { held, request, settled: () => Promise.all(request.mock.results.map(result => result.value)) };
}
function base(): SnapshotEnvelope {
  return { protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "doc", revision: 1, kind: "document", payload: { kind: "document", data: { root: [], blocks: [], pageSetup: null, references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] } } } } };
}
afterEach(() => vi.unstubAllGlobals());

describe("Document draft owner lifecycle", () => {
  it.each(["pending", "redo"] as const)("keeps the same %s draft through setup/cleanup/setup while a lock claim is unresolved", async branch => {
    const { request, held, settled } = lockHarness(); const storage = new MemoryStorage();
    const queue = new AutosaveOutbox();
    queue.enqueue({ artifactId: "doc", baseRevision: 1, sequence: 1, commands: [{ type: "setPageSetup", pageSetup: null }] });
    const entries = queue.entries();
    new DurableOutbox(storage, "doc", "original-owner").save(base(), branch === "pending" ? entries : [], branch === "redo" ? entries : []);
    const owner = new BrowserDraftLease(() => claimDocumentDraftOwner(storage, "doc", "original-owner"));
    const abandoned = owner.acquire(); owner.release(); const current = owner.acquire();
    expect(current).toBe(abandoned);
    const lease = await current; expect(lease.ownerId).toBe("original-owner");
    expect(request).toHaveBeenCalledTimes(1);
    const recovered = new DurableOutbox(storage, "doc", lease.ownerId).load("doc")!;
    expect((branch === "pending" ? recovered.transactions : recovered.redoTransactions)![0].envelope.transactionId).toBe(entries[0].envelope.transactionId);
    owner.release(); await settled(); expect(held.size).toBe(0);
  });
  it("releases a claim that resolves after the actual session unmount", async () => {
    const { held, settled } = lockHarness(); const storage = new MemoryStorage();
    const owner = new BrowserDraftLease(() => claimDocumentDraftOwner(storage, "doc", "owner"));
    const pending = owner.acquire(); owner.release(); await pending; await settled();
    expect(held.size).toBe(0);
  });
  it("still prevents another live session from claiming the same owner", async () => {
    const { settled } = lockHarness(); const storage = new MemoryStorage();
    const first = new BrowserDraftLease(() => claimDocumentDraftOwner(storage, "doc", "owner"));
    const second = new BrowserDraftLease(() => claimDocumentDraftOwner(storage, "doc", "owner"));
    const firstLease = await first.acquire(); const secondLease = await second.acquire();
    expect(secondLease.ownerId).not.toBe(firstLease.ownerId);
    first.release(); second.release(); await settled();
  });
});
