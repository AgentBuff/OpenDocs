// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { ApiRequestError } from "../src/api.js";
import { ArtifactApiError } from "@open-office/schema/api";
import { CURRENT_SCHEMA_VERSION, parseSnapshot, type ArtifactCommandEnvelope, type SnapshotEnvelope, type CellModel } from "@open-office/schema/artifact";
import { OfflineArtifactSession, isOfflineTransportError, type OfflineArtifactOptions, type OfflineCommand } from "../src/runtime/offlineArtifactSession.js";

class MemoryStorage implements Storage {
  data = new Map<string, string>();
  get length() { return this.data.size; }
  clear() { this.data.clear(); }
  key(index: number) { return [...this.data.keys()][index] ?? null; }
  getItem(key: string) { return this.data.get(key) ?? null; }
  setItem(key: string, value: string) { this.data.set(key, value); }
  removeItem(key: string) { this.data.delete(key); }
}
const clone = <T,>(value: T): T => JSON.parse(JSON.stringify(value)) as T;
function initial() {
  return parseSnapshot({ protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "sheet", revision: 1, kind: "spreadsheet", payload: { kind: "spreadsheet", data: { metadata: {}, sheets: [{ id: "s", name: "Sheet", cells: [], metadata: {} }] } } } });
}
const command = (column: number, value: string): OfflineCommand => ({ typeId: "spreadsheet.setCell", payload: { type: "setCell", sheetId: "s", cell: { row: 0, column, value, attrs: {} } } });
function value(snapshot: SnapshotEnvelope | null, column: number) {
  if (snapshot?.artifact.payload.kind !== "spreadsheet") return undefined;
  return snapshot.artifact.payload.data.sheets[0].cells.find(cell => cell.column === column)?.value;
}
// Test transport/queue semantics independently of a domain engine. Integration tests use real WASM.
function apply(snapshot: SnapshotEnvelope, envelope: ArtifactCommandEnvelope): SnapshotEnvelope {
  const result = clone(snapshot);
  if (result.artifact.payload.kind !== "spreadsheet") throw new Error("wrong model");
  if (envelope.origin === "undo") { result.artifact.payload.data.sheets[0].cells.pop(); result.artifact.revision += 1; return parseSnapshot(result); }
  for (const command of envelope.commands) {
    const payload = command.payload as { cell: { row: number; column: number; value: string; attrs: Record<string, unknown> } };
    if (payload.cell.value === "invalid") throw new Error("invalid canonical command");
    const cells: CellModel[] = result.artifact.payload.data.sheets[0].cells;
    const index = cells.findIndex(cell => cell.column === payload.cell.column);
    if (index < 0) cells.push(payload.cell); else cells[index] = payload.cell;
  }
  result.artifact.revision += 1;
  return parseSnapshot(result);
}
function scopes(snapshot: SnapshotEnvelope, commands: readonly OfflineCommand[]) {
  return Object.fromEntries(commands.map(command => {
    const column = (command.payload.cell as { column: number }).column;
    return [`cell:${column}`, value(snapshot, column)];
  }));
}
function harness(storage = new MemoryStorage(), ownerId: string | null = "tab") {
  let remote = initial();
  let available = true;
  let failAfterCommit = false;
  let permission = true;
  const attempts: ArtifactCommandEnvelope[] = [];
  const acknowledged = new Map<string, { revision: number; canUndo: boolean; canRedo: boolean }>();
  const transport = {
    readSnapshot: async () => {
      if (!permission) throw Object.assign(new Error("forbidden"), { status: 403 });
      if (!available) throw new TypeError("Failed to fetch");
      return clone(remote);
    },
    submit: async (_id: string, envelope: ArtifactCommandEnvelope) => {
      attempts.push(clone(envelope));
      if (!available) throw new TypeError("Failed to fetch");
      const cached = acknowledged.get(envelope.transactionId);
      if (cached) return cached;
      if (envelope.baseRevision !== remote.artifact.revision) throw Object.assign(new Error("conflict"), { status: 409 });
      remote = apply(remote, envelope);
      const result = { revision: remote.artifact.revision, canUndo: true, canRedo: false };
      acknowledged.set(envelope.transactionId, result);
      if (failAfterCommit) { failAfterCommit = false; throw new TypeError("Failed to fetch: lost acknowledgement"); }
      return result;
    },
  };
  const create = (adapter: OfflineArtifactOptions["adapter"] = { apply }) => new OfflineArtifactSession({ artifactId: "sheet", kind: "spreadsheet", actorId: "test", adapter, scopes,
    independentTarget: (base, _latest, commands) => commands.length === 1 ? Object.keys(scopes(base, commands))[0] : undefined,
    storage, ownerId: ownerId ?? undefined, transport });
  return { create, storage, attempts, transport, get remote() { return remote; }, set available(next: boolean) { available = next; }, set permission(next: boolean) { permission = next; }, set failAfterCommit(next: boolean) { failAfterCommit = next; }, remoteEdit(column: number, text: string) { remote = apply(remote, { commands: [command(column, text)] } as ArtifactCommandEnvelope); } };
}
let online = true;
beforeEach(() => { online = true; vi.spyOn(window.navigator, "onLine", "get").mockImplementation(() => online); });
afterEach(() => { vi.restoreAllMocks(); vi.unstubAllGlobals(); });

describe("durable semantic offline session", () => {
  it("drops only synchronized copies and keeps later offline edits in memory", async () => {
    const h = harness(), session = h.create();
    await session.open();
    const prefix = "open-office:offline-artifact:v1:sheet:";
    const clean = h.storage.getItem(prefix + "tab")!;
    expect(clean).toBeTruthy();
    h.storage.setItem(prefix + "peer", clean);
    h.storage.setItem(prefix + "malformed", "{");
    h.storage.setItem("open-office:offline-artifact:v1:sheet-2:tab", clean);
    h.storage.setItem("open-office:input-draft:v1:sheet:peer:spreadsheet", "unfinished");
    online = false;
    await session.submit([command(0, "before")]);
    const unsent = h.storage.getItem(prefix + "tab");
    session.restrictSheetCopies();
    expect(h.storage.getItem(prefix + "peer")).toBeNull();
    expect(h.storage.getItem("open-office:offline-snapshot:v1:sheet")).toBeNull();
    expect(h.storage.getItem(prefix + "malformed")).toBe("{");
    expect(h.storage.getItem("open-office:offline-artifact:v1:sheet-2:tab")).toBe(clean);
    expect(h.storage.getItem("open-office:input-draft:v1:sheet:peer:spreadsheet")).toBe("unfinished");
    expect(await session.submit([command(1, "after")])).toBe(true);
    expect(h.storage.getItem(prefix + "tab")).toBe(unsent);
    expect(session.readState()).toMatchObject({ memoryOnly: true, pendingCount: 2 });
    online = true;
    await session.retry();
    await session.refresh();
    expect(value(h.remote, 1)).toBe("after");
    expect(session.readState().memoryOnly).toBe(true);
    expect(h.storage.getItem("open-office:offline-snapshot:v1:sheet")).toBeNull();
    session.dispose();
  });
  it("never opens a stored base after a privacy notice and failed remote read", async () => {
    const h = harness(), first = h.create();
    await first.open();
    online = false;
    await first.submit([command(0, "old")]);
    first.dispose();
    h.available = false;
    const next = h.create();
    next.restrictSheetCopies();
    expect(await next.open()).toBeNull();
    expect(next.readState().error).toContain("联网打开");
    expect(next.readState().snapshot).toBeNull();
    expect(h.storage.getItem("open-office:offline-artifact:v1:sheet:tab")).toContain("old");
    next.dispose();
  });
  it("refreshes stale synchronized caches, preserving old pending drafts for explicit offline upgrade",async()=>{
    const key="open-office:offline-artifact:v1:sheet:tab";
    const h=harness();
    const old = initial();
    const base={...old,artifact:{...old.artifact,schemaVersion:CURRENT_SCHEMA_VERSION-1}};
    const record={version:1,base,pending:[],redo:[]};
    h.storage.setItem(key,JSON.stringify(record));
    const clean=h.create();
    await clean.open();
    expect(clean.readState().recoveryWarning).toBeNull();
    expect(JSON.parse(h.storage.getItem(key)!).base.artifact.schemaVersion).toBe(CURRENT_SCHEMA_VERSION);
    clean.dispose();
    const draft=JSON.stringify({...record,pending:[{attempted:false}]});
    h.storage.setItem(key,draft);
    const dirty=h.create();
    await dirty.open();
    expect(dirty.readState().recoveryWarning).toContain("upgrade-drafts");
    expect(h.storage.getItem(key)).toBe(draft);
    dirty.dispose();
  });
  it("waits for protected edits, reflects server history and never queues a rejected edit", async () => {
    const h = harness();
    const session = h.create();
    await session.open();
    const send = (text: string) => session.submit([command(0, text)], "local", session.readState().snapshot!.artifact, true);
    expect(await send("verified")).toBe(true);
    expect(session.readState()).toMatchObject({ canUndo: true, canRedo: false, pendingCount: 0, committedSnapshot: h.remote });
    vi.spyOn(h.transport, "submit").mockRejectedValueOnce(Object.assign(new Error("forbidden"), { status: 403 }));
    expect(await send("forbidden")).toBe(false);
    expect(value(session.readState().snapshot, 0)).toBe("verified");
    expect(session.readState()).toMatchObject({ pendingCount: 0, saving: false, canUndo: true });
    expect(session.readState().error).toContain("受保护");
    session.dispose();
  });
  it("keeps an authoritative schema error visible even when a cached snapshot exists", async () => {
    const storage = new MemoryStorage(); const original = harness(storage).create(); await original.open(); original.dispose();
    const session = new OfflineArtifactSession({ artifactId: "sheet", kind: "spreadsheet", actorId: "test", adapter: { apply }, scopes, storage, ownerId: "tab", transport: {
      readSnapshot: async () => ({ ...initial(), protocolVersion: 99 } as unknown as SnapshotEnvelope),
      submit: async () => ({ revision: 2, canUndo: true, canRedo: false }),
    } });
    expect(await session.open()).toBeNull();
    expect(session.readState()).toMatchObject({ snapshot: null, offline: false, loading: false });
    expect(session.readState().error).toBeTruthy(); session.dispose();
  });
  it("keeps an active tab's lease private and recovers only the closed tab's draft", async () => {
    const locks = new Set<string>();
    vi.stubGlobal("sessionStorage", new MemoryStorage());
    Object.defineProperty(navigator, "locks", { configurable: true, value: { request: async (key: string, _options: unknown, callback: (lock: unknown) => Promise<void>) => {
      if (locks.has(key)) return callback(null);
      locks.add(key); try { return await callback({ name: key }); } finally { locks.delete(key); }
    } } });
    const h = harness(new MemoryStorage(), null); const first = h.create(); await first.open(); online = false;
    await first.submit([command(0, "active private draft")]);
    const second = h.create(); await second.open(); await second.submit([command(1, "closed draft")]);
    expect(second.readState().ownerId).not.toBe(first.readState().ownerId);
    expect(value(second.readState().snapshot, 0)).toBeUndefined();
    second.dispose(); await Promise.resolve(); sessionStorage.clear();
    const recovered = h.create(); await recovered.open();
    expect(recovered.readState().ownerId).toBe(second.readState().ownerId);
    expect(value(recovered.readState().snapshot, 1)).toBe("closed draft");
    expect(value(recovered.readState().snapshot, 0)).toBeUndefined();
    recovered.dispose(); first.dispose(); delete (navigator as unknown as { locks?: unknown }).locks;
  });
  it("resolves a lost ACK before comparing later local work against intervening remote edits", async () => {
    const h = harness(); const session = h.create(); await session.open(); h.failAfterCommit = true;
    await session.submit([command(0, "already committed")]); await session.retry();
    online = false; await session.submit([command(1, "queued local")]); h.remoteEdit(1, "later remote");
    online = true; await session.retry();
    expect(h.attempts[1]).toEqual(h.attempts[0]);
    expect(session.readState().conflicts).toEqual([{ target: "cell:1", local: "queued local", remote: "later remote" }]);
    expect(value(h.remote, 0)).toBe("already committed"); expect(value(h.remote, 1)).toBe("later remote");
    await session.resolveConflict("local"); expect(value(h.remote, 1)).toBe("queued local");
  });
  it("restores an uncertain history transaction after reload without undoing twice", async () => {
    const h = harness(); const first = h.create(); await first.open();
    await first.submit([command(0, "keep")]); await first.retry();
    await first.submit([command(1, "undo once")]); await first.retry();
    h.failAfterCommit = true;
    expect(await first.submitHistory("undo")).toBe(false);
    expect(first.readState().pendingCount).toBe(1);
    first.dispose(); const reopened = h.create(); await reopened.open(); await reopened.retry();
    const undoAttempts = h.attempts.filter(attempt => attempt.origin === "undo");
    expect(undoAttempts).toHaveLength(2); expect(undoAttempts[1]).toEqual(undoAttempts[0]);
    expect(value(h.remote, 0)).toBe("keep"); expect(value(h.remote, 1)).toBeUndefined();
    expect(h.remote.artifact.revision).toBe(4); expect(reopened.readState().pendingCount).toBe(0);
  });
  it("does not reject a durable intent when only the secondary clean cache is full", async () => {
    const storage = new MemoryStorage(); const h = harness(storage); const session = h.create(); await session.open();
    const set = storage.setItem.bind(storage);
    storage.setItem = (key, value) => { if (key.startsWith("open-office:offline-snapshot:")) throw new Error("quota"); set(key, value); };
    online = false; h.available = false;
    expect(await session.submit([command(0, "durable")])).toBe(true);
    session.dispose(); const reopened = h.create(); await reopened.open();
    expect(value(reopened.readState().snapshot, 0)).toBe("durable");
    expect(reopened.readState().pendingCount).toBe(1);
  });
  it("opens a cached canonical snapshot while disconnected and restores new edits after reload", async () => {
    const h = harness(); const first = h.create(); await first.open();
    online = false; h.available = false;
    expect(await first.submit([command(0, "offline")])).toBe(true);
    expect(first.readState()).toMatchObject({ pendingCount: 1, offline: true, canUndoPending: true });
    expect(h.attempts).toHaveLength(0);
    first.dispose(); const reopened = h.create(); await reopened.open();
    expect(value(reopened.readState().snapshot, 0)).toBe("offline");
    expect(reopened.readState().pendingCount).toBe(1);
    online = true; h.available = true; await reopened.retry();
    expect(value(h.remote, 0)).toBe("offline");
    expect(reopened.readState().pendingCount).toBe(0);
  });
  it("stops an existing flush when connectivity is lost before the next queued transaction", async () => {
    const h = harness(); const session = h.create(); await session.open(); await session.retry();
    let release!: () => void;
    const gate = new Promise<void>(resolve => { release = resolve; });
    const read = h.transport.readSnapshot;
    let reconciling = false;
    h.transport.readSnapshot = async () => { reconciling = true; await gate; return read(); };
    await session.submit([command(0, "sent before disconnect")]);
    await vi.waitFor(() => expect(reconciling).toBe(true));
    online = false;
    await session.submit([command(1, "not sent while offline")]);
    release(); await session.retry();
    expect(h.attempts).toHaveLength(1);
    expect(value(h.remote, 1)).toBeUndefined();
    expect(session.readState()).toMatchObject({ pendingCount: 1, canUndoPending: true, offline: true });
    online = true; await session.retry();
    expect(value(h.remote, 1)).toBe("not sent while offline");
    expect(h.attempts).toHaveLength(2);
    session.dispose();
  });
  it("reuses the exact uncertain envelope after an ACK is lost and a new session opens", async () => {
    const h = harness(); const first = h.create(); await first.open(); h.failAfterCommit = true;
    await first.submit([command(0, "once")]); await first.retry();
    expect(h.remote.artifact.revision).toBe(2); expect(first.readState().pendingCount).toBe(1);
    first.dispose(); const reopened = h.create(); await reopened.open(); await reopened.retry();
    expect(h.attempts).toHaveLength(2); expect(h.attempts[1]).toEqual(h.attempts[0]);
    expect(h.remote.artifact.revision).toBe(2); expect(reopened.readState().pendingCount).toBe(0);
  });
  it.each(["ack", "canonical apply", "remote read", "history ack"])("a disposed session's late %s cannot overwrite its successor's durable queue", async point => {
    const h = harness();
    let release!: () => void;
    const gate = new Promise<void>(resolve => { release = resolve; });
    let blocked = false, armed = false;
    const submit = h.transport.submit, read = h.transport.readSnapshot;
    h.transport.submit = async (id, envelope) => {
      const result = await submit(id, envelope);
      if (armed && !blocked && (point === "ack" || point === "history ack" && envelope.origin === "undo")) { blocked = true; await gate; }
      return result;
    };
    h.transport.readSnapshot = async () => {
      const result = await read();
      if (armed && !blocked && point === "remote read") { blocked = true; await gate; }
      return result;
    };
    let applications = 0;
    const first = h.create({ apply: async (snapshot, envelope) => {
      const result = apply(snapshot, envelope);
      if (armed && ++applications === 2 && point === "canonical apply") { blocked = true; await gate; }
      return result;
    } });
    await first.open(); await first.retry();
    if (point === "history ack") { await first.submit([command(0, "undo this")]); await first.retry(); }
    armed = true;
    const history = point === "history ack" ? first.submitHistory("undo") : null;
    if (!history) await first.submit([command(0, "old page edit")]);
    await vi.waitFor(() => expect(blocked).toBe(true));
    const oldFlight = first.retry();
    first.dispose();
    const successor = h.create(); await successor.open(); await successor.retry();
    online = false; await successor.submit([command(1, "successor edit")]);
    const durable = h.storage.getItem("open-office:offline-artifact:v1:sheet:tab");
    release(); await oldFlight; await history;
    expect(h.storage.getItem("open-office:offline-artifact:v1:sheet:tab")).toBe(durable);
    successor.dispose(); h.available = false;
    const recovered = h.create(); await recovered.open();
    expect(value(recovered.readState().snapshot, 1)).toBe("successor edit");
    expect(recovered.readState()).toMatchObject({ pendingCount: 1, canUndoPending: true });
    recovered.dispose();
  });
  it("reopening the same instance does not reactivate an earlier lifecycle's late ACK", async () => {
    const h = harness(); const session = h.create(); await session.open(); await session.retry();
    let release!: () => void;
    const gate = new Promise<void>(resolve => { release = resolve; });
    const submit = h.transport.submit;
    let blocked = false;
    h.transport.submit = async (id, envelope) => {
      const result = await submit(id, envelope);
      if (!blocked) { blocked = true; await gate; }
      return result;
    };
    await session.submit([command(0, "original")]);
    await vi.waitFor(() => expect(blocked).toBe(true));
    const oldFlight = session.retry(); session.dispose();
    await session.open(); await session.retry();
    expect(h.attempts).toHaveLength(2); expect(h.attempts[1]).toEqual(h.attempts[0]);
    online = false; await session.submit([command(1, "new lifecycle")]);
    const durable = h.storage.getItem("open-office:offline-artifact:v1:sheet:tab");
    release(); await oldFlight;
    expect(h.storage.getItem("open-office:offline-artifact:v1:sheet:tab")).toBe(durable);
    expect(session.readState()).toMatchObject({ pendingCount: 1, conflicts: null, canUndoPending: true });
    session.dispose();
  });
  it("starts a fresh open when cleanup runs while the previous open is awaiting its snapshot", async () => {
    const h = harness(); let release!: () => void;
    const gate = new Promise<void>(resolve => { release = resolve; });
    const read = h.transport.readSnapshot;
    let reads = 0;
    h.transport.readSnapshot = async () => { if (++reads === 1) await gate; return read(); };
    const session = h.create(), first = session.open();
    await vi.waitFor(() => expect(reads).toBe(1));
    session.dispose(); const reopened = session.open();
    expect(reopened).not.toBe(first);
    release(); expect(await first).toBeNull(); expect(await reopened).not.toBeNull();
    expect(session.readState()).toMatchObject({ loading: false, error: null });
    session.dispose();
  });
  it("rebases different cell edits while preserving remote content", async () => {
    const h = harness(); const session = h.create(); await session.open(); online = false;
    await session.submit([command(0, "local")]); h.remoteEdit(1, "remote"); online = true;
    await session.retry();
    expect(value(h.remote, 0)).toBe("local"); expect(value(h.remote, 1)).toBe("remote");
    expect(session.readState().conflicts).toBeNull();
  });
  it("keeps both conflicting values and remote choice retains unrelated queued work", async () => {
    const h = harness(); const session = h.create(); await session.open(); online = false;
    await session.submit([command(0, "local overlap")]); await session.submit([command(1, "local safe")]);
    h.remoteEdit(0, "remote overlap"); online = true; await session.retry();
    expect(session.readState().conflicts).toEqual([{ target: "cell:0", local: "local overlap", remote: "remote overlap" }]);
    expect(session.readState().pendingCount).toBe(2); expect(value(h.remote, 1)).toBeUndefined();
    await session.resolveConflict("remote");
    expect(value(h.remote, 0)).toBe("remote overlap"); expect(value(h.remote, 1)).toBe("local safe");
    expect(session.readState().pendingCount).toBe(0);
  });
  it("accepts a quick edit across an identical ACK but rejects changed content at the same revision", async () => {
    const h = harness();
    const session = h.create();
    await session.open();
    online = false;
    expect(await session.submit([command(0, "item")])).toBe(true);
    const visible = session.readState().snapshot!.artifact;
    online = true;
    await session.retry();
    const acknowledged = session.readState().snapshot!.artifact;
    expect(acknowledged).not.toBe(visible);
    expect(acknowledged).toEqual(visible);
    const other = apply(initial(), { commands: [command(0, "other")] } as ArtifactCommandEnvelope);
    expect(other.artifact.revision).toBe(visible.revision);
    expect(await session.submit([command(1, "wrong")], "local", other.artifact)).toBe(false);
    expect(await session.submit([command(1, "next")], "local", visible)).toBe(true);
    await session.retry();
    expect(value(h.remote, 0)).toBe("item");
    expect(value(h.remote, 1)).toBe("next");
    session.dispose();
  });
  it("checks the exact dialog snapshot inside the serial queue before accepting a link edit", async () => {
    const h = harness(); const session = h.create(); await session.open(); online = false;
    const reviewed = session.readState().snapshot!.artifact;
    const pending = session.submit([command(1, "newer edit")]);
    const stale = session.submit([command(0, "stale dialog edit")], "local", reviewed);
    expect(await pending).toBe(true);
    expect(await stale).toBe(false);
    expect(session.readState().pendingCount).toBe(1);
    expect(value(session.readState().snapshot, 0)).toBeUndefined();
    expect(value(session.readState().snapshot, 1)).toBe("newer edit");
  });
  it("rejects incomplete choices, drops every edit to the remote cell and preserves retained transaction IDs", async () => {
    const h = harness(); const session = h.create(); await session.open(); online = false;
    await session.submit([command(0, "one")]); await session.submit([command(1, "keep")]);
    await session.submit([command(0, "two")]); await session.submit([command(2, "untouched")]);
    h.remoteEdit(0, "other"); h.remoteEdit(1, "changed"); online = true; await session.retry();
    expect(session.readState().independentConflicts).toBe(true);
    const before = JSON.parse(session.exportDraft()).pending;
    const choices = new Map<string, "local" | "remote">([["cell:0", "remote"]]);
    await session.resolveConflict(choices);
    choices.set("cell:9", "local"); await session.resolveConflict(choices);
    expect(session.readState().pendingCount).toBe(4);
    expect(h.attempts).toHaveLength(1);
    choices.delete("cell:9"); choices.set("cell:1", "local"); await session.resolveConflict(choices);
    expect(h.attempts.slice(1)).toEqual([1, 3].map((index, i) => ({ ...before[index].envelope, baseRevision: i + 3 })));
    expect([0, 1, 2].map(i => value(h.remote, i))).toEqual(["other", "keep", "untouched"]);
    expect(session.readState()).toMatchObject({ pendingCount: 0, conflicts: null });
  });
  it("keeps a multi-command transaction indivisible and preserves independent transactions", async () => {
    const h = harness(); const session = h.create(); await session.open(); online = false;
    await session.submit([command(0, "first"), command(1, "part of first")]);
    await session.submit([command(2, "second")]); await session.submit([command(3, "third")]);
    h.remoteEdit(0, "a"); h.remoteEdit(2, "b"); online = true; await session.retry();
    expect(session.readState().independentConflicts).toBe(false);
    await session.resolveConflict(new Map([["cell:0", "remote"], ["cell:2", "local"]] as const));
    expect(session.readState().pendingCount).toBe(3);
    await session.resolveConflict("remote");
    expect([0, 1, 2, 3].map(i => value(h.remote, i))).toEqual(["a", undefined, "b", "third"]);
    expect(h.remote.artifact.revision).toBe(4);
  });
  it("preserves the original durable queue through permission denial, another disconnect and quota failure", async () => {
    const h = harness(); const session = h.create(); await session.open(); online = false;
    await session.submit([command(0, "draft")]); await session.submit([command(1, "keep")]);
    h.remoteEdit(0, "server"); online = true; await session.retry();
    const draft = session.exportDraft();
    h.permission = false; await session.resolveConflict("remote");
    expect(session.readState()).toMatchObject({ saving: false, offline: false, error: expect.stringContaining("forbidden") });
    expect(session.exportDraft()).toBe(draft);
    h.permission = true; h.available = false; await session.resolveConflict("local");
    expect(session.readState()).toMatchObject({ saving: false, offline: true, pendingCount: 2 });
    expect(session.exportDraft()).toBe(draft);
    h.available = true;
    const full = vi.spyOn(h.storage, "setItem").mockImplementation(() => { throw new Error("quota"); });
    await session.resolveConflict("remote");
    expect(session.readState().error).toContain("无法保存选择");
    expect(session.exportDraft()).toBe(draft); expect(h.attempts).toHaveLength(1);
    full.mockRestore(); session.dispose();
    const recovered = h.create(); await recovered.open(); await recovered.retry();
    expect(recovered.readState().conflicts).toEqual([{ target: "cell:0", local: "draft", remote: "server" }]);
    await recovered.resolveConflict("remote");
    expect([0, 1].map(i => value(h.remote, i))).toEqual(["server", "keep"]);
  });
  it("local conflict choice submits only semantic edits over the remote snapshot", async () => {
    const h = harness(); const session = h.create(); await session.open(); online = false;
    await session.submit([command(0, "local")]); h.remoteEdit(0, "remote"); h.remoteEdit(1, "preserve");
    online = true; await session.retry(); await session.resolveConflict("local");
    expect(value(h.remote, 0)).toBe("local"); expect(value(h.remote, 1)).toBe("preserve");
  });
  it("undo and redo only cancel unsent intents and persist the resulting queue", async () => {
    const h = harness(); const session = h.create(); await session.open(); online = false;
    await session.submit([command(0, "one")]); await session.submit([command(1, "two")]);
    expect(await session.submitHistory("undo")).toBe(true); expect(value(session.readState().snapshot, 1)).toBeUndefined();
    expect(session.readState()).toMatchObject({ pendingCount: 1, canRedoPending: true });
    session.dispose(); h.available = false; const reopened = h.create(); await reopened.open();
    expect(await reopened.submitHistory("redo")).toBe(true); expect(value(reopened.readState().snapshot, 1)).toBe("two");
    online = true; h.available = true; await reopened.retry(); expect(h.remote.artifact.revision).toBe(3);
  });
  it.each(["reload", "closed tab"])("recovers a redo-only record after %s without submitting the canceled edit", async mode => {
    const locks = new Set<string>();
    vi.stubGlobal("sessionStorage", new MemoryStorage());
    Object.defineProperty(navigator, "locks", { configurable: true, value: { request: async (key: string, _options: unknown, callback: (lock: unknown) => Promise<void>) => {
      if (locks.has(key)) return callback(null);
      locks.add(key); try { return await callback({ name: key }); } finally { locks.delete(key); }
    } } });
    const h = harness(new MemoryStorage(), null); const first = h.create(); let reopened: OfflineArtifactSession | undefined;
    try {
      await first.open(); online = false; h.available = false;
      await first.submit([command(0, "redo after reopening")]);
      const original = JSON.parse(first.exportDraft()).pending[0].envelope as ArtifactCommandEnvelope;
      expect(await first.submitHistory("undo")).toBe(true);
      expect(first.readState()).toMatchObject({ pendingCount: 0, canUndoPending: false, canRedoPending: true });
      first.dispose(); await Promise.resolve();
      if (mode === "closed tab") sessionStorage.clear();
      reopened = h.create(); await reopened.open();
      expect(reopened.readState()).toMatchObject({ ownerId: first.readState().ownerId, pendingCount: 0, canRedoPending: true });
      expect(value(reopened.readState().snapshot, 0)).toBeUndefined();
      expect(h.attempts).toHaveLength(0);
      expect(await reopened.submitHistory("redo")).toBe(true);
      expect(value(reopened.readState().snapshot, 0)).toBe("redo after reopening");
      online = true; h.available = true; await reopened.retry();
      expect(h.attempts).toEqual([original]);
      expect(h.remote.artifact.revision).toBe(2);
    } finally {
      first.dispose(); reopened?.dispose(); delete (navigator as unknown as { locks?: unknown }).locks;
    }
  });
  it("does not cancel an uncertain request as if it was never delivered", async () => {
    const h = harness(); const session = h.create(); await session.open(); h.failAfterCommit = true;
    await session.submit([command(0, "sent")]); await session.retry();
    expect(await session.undoPending()).toBe(false); expect(session.readState().pendingCount).toBe(1);
  });
  it("refuses a cached snapshot after an explicit permission rejection", async () => {
    const h = harness(); const first = h.create(); await first.open(); first.dispose(); h.permission = false;
    const denied = h.create(); expect(await denied.open()).toBeNull();
    expect(denied.readState().snapshot).toBeNull(); expect(denied.readState().error).toBe("forbidden");
  });
  it("rejects invalid commands without adding any local change or queue entry", async () => {
    const h = harness(); const session = h.create(); await session.open(); online = false;
    expect(await session.submit([command(0, "invalid")])).toBe(false);
    expect(session.readState().pendingCount).toBe(0); expect(session.readState().snapshot?.artifact.revision).toBe(1);
  });
  it("does not acknowledge an offline edit if persistence fails", async () => {
    const h = harness(); const session = h.create(); await session.open(); online = false;
    h.available = false; await session.refresh();
    vi.spyOn(h.storage, "setItem").mockImplementation(() => { throw new Error("quota"); });
    expect(await session.submit([command(0, "not durable")])).toBe(false);
    expect(value(session.readState().snapshot, 0)).toBeUndefined(); expect(session.readState().recoveryWarning).toContain("离线副本");
  });
  it("does not copy a live tab's intent when a separate owner opens the same artifact", async () => {
    const storage = new MemoryStorage(); const a = harness(storage, "a"), b = harness(storage, "b");
    const first = a.create(); await first.open(); online = false; await first.submit([command(0, "a draft")]);
    online = true; const second = b.create(); await second.open();
    expect(second.readState().pendingCount).toBe(0); expect(value(second.readState().snapshot, 0)).toBeUndefined();
    expect(first.readState().pendingCount).toBe(1);
  });
});

describe("offline transport error boundary", () => {
  it("recognizes browser fetch failures and transient HTTP responses", () => {
    for (const error of [new TypeError("Failed to fetch"), new TypeError("fetch failed"), new TypeError("NetworkError when attempting to fetch resource."), new TypeError("Load failed"), new DOMException("connection failed", "NetworkError"), { status: 503 }]) expect(isOfflineTransportError(error)).toBe(true);
  });
  it("does not treat schema, JSON, programming or permission errors as disconnected", () => {
    for (const error of [new Error("unsupported schema"), new SyntaxError("Invalid JSON"), new TypeError("Cannot read properties of undefined"), new DOMException("aborted", "AbortError"), { status: 0 }, { status: 400 }, { status: 401 }, { status: 403 }, { status: 404 }, { status: 408 }, { status: 409 }, { status: 429 }, { status: 503, code: "directory_expired" }, { status: 503, envelope: { code: "directory_expired" } }, { status: 600 }]) expect(isOfflineTransportError(error)).toBe(false);
  });
});

describe("shared spreadsheet session", () => {
  it("never reopens an owner's cached data or writes a collaborator copy", async () => {
    const h = harness();
    h.remoteEdit(0, "private");
    const owner = h.create();
    await owner.open(); owner.dispose();
    const saved = [...h.storage.data];
    const other = harness(h.storage);
    const session = new OfflineArtifactSession({ artifactId: "sheet", kind: "spreadsheet", actorId: "shared", onlineOnly: true,
      storage: h.storage, ownerId: "tab", adapter: { apply }, scopes, transport: other.transport });
    other.available = false;
    expect(await session.open()).toBeNull();
    expect(session.readState().snapshot).toBeNull();
    other.available = true;
    await session.open();
    expect(value(session.readState().snapshot, 0)).toBeUndefined();
    expect(await session.submit([command(1, "visible")])).toBe(true);
    expect(value(session.readState().snapshot, 1)).toBe("visible");
    expect([...h.storage.data]).toEqual(saved);
    session.dispose();
  });
  it("pins the cell policy across lost responses and respects the server's final conflict", async () => {
    vi.useFakeTimers();
    const h = harness();
    let version = 3;
    const submit = vi.fn(async (_id: string, _tx: ArtifactCommandEnvelope, _mentions?: readonly string[], _options?: { cellProtectionVersion: number }) => {
      if (version === 3) {
        version++;
        h.remoteEdit(1, "remote");
        throw new TypeError("Failed to fetch");
      }
      throw new ArtifactApiError(409, "stale", { code: "version_conflict", error: "stale", requestId: "1", retryable: false });
    });
    const session = new OfflineArtifactSession({ artifactId: "sheet", kind: "spreadsheet", actorId: "shared", onlineOnly: true,
      independentTarget: () => "cell:0", storage: h.storage, adapter: { apply }, scopes: () => ({}),
      transport: { ...h.transport, cellProtectionVersion: () => version, submit } });
    try {
      await session.open();
      const result = session.submit([{ typeId: "spreadsheet.setCell", payload: {
        type: "setCell", sheetId: "s", row: 0, column: 0, value: "mine", formula: null, attrs: {},
      } }]);
      await vi.runAllTimersAsync();
      expect(await result).toBe(false);
      expect(submit).toHaveBeenCalledTimes(2);
      expect(submit.mock.calls[0][3]).toEqual({ cellProtectionVersion: 3 });
      expect(submit.mock.calls[1]).toEqual(submit.mock.calls[0]);
      expect(value(session.readState().snapshot, 1)).toBe("remote");
      expect(h.storage.length).toBe(0);
    } finally { session.dispose(); vi.useRealTimers(); }
  });
  for (const overlapping of [true, false]) it("rechecks a shared cell after a stale write, overlap=" + overlapping, async () => {
    const h = harness();
    const submit = vi.fn(async (id: string, envelope: ArtifactCommandEnvelope) => {
      if (envelope.baseRevision === 1) throw new ArtifactApiError(409, "stale", {
        code: "version_conflict", error: "stale", requestId: "1", retryable: false,
      });
      return h.transport.submit(id, envelope);
    });
    const session = new OfflineArtifactSession({ artifactId: "sheet", kind: "spreadsheet", actorId: "shared", onlineOnly: true,
      independentTarget: () => "cell:0", storage: h.storage, adapter: { apply }, scopes, transport: { ...h.transport, submit } });
    await session.open();
    h.remoteEdit(overlapping ? 0 : 1, "remote");
    expect(await session.submit([command(0, "mine")])).toBe(!overlapping);
    expect(submit).toHaveBeenCalledTimes(overlapping ? 1 : 2);
    if (!overlapping) {
      expect(submit.mock.calls[1][1]).toEqual({ ...submit.mock.calls[0][1], baseRevision: 2 });
      expect(value(h.remote, 1)).toBe("remote");
    }
    expect(value(h.remote, 0)).toBe(overlapping ? "remote" : "mine");
    expect(h.storage.length).toBe(0);
    session.dispose();
  });
  for (const outcome of ["success", "overlap", "denied", "saturated", "closed"] as const) {
    it("handles projection races before a retry and after acknowledgement: " + outcome, async () => {
      vi.useFakeTimers();
      const h = harness();
      const submit = vi.fn(async (id: string, envelope: ArtifactCommandEnvelope) => {
        if (envelope.baseRevision === 1) {
          h.remoteEdit(1, "remote");
          throw new ArtifactApiError(409, "stale", { code: "version_conflict", error: "stale", requestId: "1", retryable: false });
        }
        return h.transport.submit(id, envelope);
      });
      let reads = 0;
      const readSnapshot = async () => {
        reads++;
        if (reads === 2 && outcome === "denied") throw new ApiRequestError(403, "revoked", "forbidden");
        if (reads === 2 && outcome === "overlap") h.remoteEdit(0, "concurrent");
        if (reads === 2 || reads === 4 || (reads > 1 && outcome === "saturated"))
          throw new ApiRequestError(409, "stale read", "version_conflict");
        return h.transport.readSnapshot();
      };
      const session = new OfflineArtifactSession({ artifactId: "sheet", kind: "spreadsheet", actorId: "shared", onlineOnly: true,
        independentTarget: () => "cell:0", storage: h.storage, adapter: { apply }, scopes, transport: { ...h.transport, submit, readSnapshot } });
      try {
        await session.open();
        const result = session.submit([command(0, "mine")]);
        await vi.advanceTimersByTimeAsync(0);
        if (outcome === "closed") session.dispose();
        await vi.runAllTimersAsync();
        expect(await result).toBe(outcome === "success");
        expect(submit).toHaveBeenCalledTimes(outcome === "success" ? 2 : 1);
        if (outcome === "success") {
          expect(reads).toBe(5);
          expect(submit.mock.calls[1][1]).toEqual({ ...submit.mock.calls[0][1], baseRevision: 2 });
          expect(value(session.readState().snapshot, 0)).toBe("mine");
        }
        if (outcome === "denied" || outcome === "closed") expect(reads).toBe(2);
        expect(value(h.remote, 0)).toBe(outcome === "success" ? "mine" : outcome === "overlap" ? "concurrent" : undefined);
      } finally { session.dispose(); vi.useRealTimers(); }
    });
  }
  for (const outcome of ["success", "overlap", "denied", "saturated", "closed"] as const) {
    it("rechecks shared-cell bursts and preserves identity: " + outcome, async () => {
      vi.useFakeTimers();
      vi.spyOn(Math, "random").mockReturnValue(0.5);
      const h = harness();
      const submit = vi.fn(async (id: string, envelope: ArtifactCommandEnvelope) => {
        if (envelope.baseRevision === 6 && outcome === "success") return h.transport.submit(id, envelope);
        if (envelope.baseRevision === 4 && outcome === "denied") throw Object.assign(new Error("forbidden"), { status: 403 });
        h.remoteEdit(envelope.baseRevision === 4 && outcome === "overlap" ? 0 : 1, "remote-" + envelope.baseRevision);
        throw new ArtifactApiError(409, "stale", { code: "version_conflict", error: "stale", requestId: "1", retryable: false });
      });
      const session = new OfflineArtifactSession({ artifactId: "sheet", kind: "spreadsheet", actorId: "shared", onlineOnly: true,
        independentTarget: () => "cell:0", storage: h.storage, adapter: { apply }, scopes, transport: { ...h.transport, submit } });
      try {
        await session.open();
        const result = session.submit([command(0, "mine")]);
        if (outcome === "closed") {
          await vi.advanceTimersByTimeAsync(0);
          session.dispose();
        }
        await vi.runAllTimersAsync();
        expect(await result).toBe(outcome === "success");
        expect(submit).toHaveBeenCalledTimes({ success: 6, saturated: 9, denied: 4, overlap: 4, closed: 2 }[outcome]!);
        const original = submit.mock.calls[0][1];
        submit.mock.calls.forEach(([, envelope], i) => expect(envelope).toEqual({ ...original, baseRevision: i + 1 }));
        expect(value(h.remote, 0)).toBe(outcome === "success" ? "mine" : outcome === "overlap" ? "remote-4" : undefined);
        expect(h.storage.length).toBe(0);
      } finally { session.dispose(); vi.useRealTimers(); }
    });
  }
  for (const fault of ["before", "after", "read", "read-down", "read-denied", "revoked", "closed", "offline", "invalid"] as const) {
    it("recovers a shared edit without duplicating it or caching it: " + fault, async () => {
      vi.useFakeTimers();
      const h = harness();
      h.failAfterCommit = fault === "after";
      let writes = 0, reads = 0;
      const transport = {
        submit: async (id: string, tx: ArtifactCommandEnvelope) => {
          writes++;
          if (fault === "invalid") throw new ApiRequestError(400, "invalid", "bad_request");
          if (fault === "revoked" && writes > 1) throw new ApiRequestError(403, "revoked", "forbidden");
          if (fault === "offline" || (writes === 1 && ["before", "closed", "revoked"].includes(fault)))
            throw new ApiRequestError(502, "unavailable", "bad_gateway");
          return h.transport.submit(id, tx);
        },
        readSnapshot: async () => {
          reads++;
          if (reads > 1 && fault === "read-denied") throw new ApiRequestError(403, "revoked", "forbidden");
          if ((reads === 2 && fault === "read") || (reads > 1 && fault === "read-down")) throw new TypeError("Failed to fetch");
          return h.transport.readSnapshot();
        },
      };
      const session = new OfflineArtifactSession({ artifactId: "sheet", kind: "spreadsheet", actorId: "shared", onlineOnly: true,
        independentTarget: () => "cell:0", storage: h.storage, adapter: { apply }, scopes, transport });
      try {
        await session.open();
        const result = session.submit([command(0, "mine")]);
        await vi.advanceTimersByTimeAsync(0);
        if (fault === "closed") session.dispose();
        await vi.runAllTimersAsync();
        const saved = ["before", "after", "read", "read-down", "read-denied"].includes(fault);
        expect(await result).toBe(saved);
        expect(writes).toBe(fault === "offline" ? 3 : ["before", "after", "revoked"].includes(fault) ? 2 : 1);
        if (fault === "after") expect(h.attempts[1]).toEqual(h.attempts[0]);
        if (fault === "read-down" || fault === "read-denied") {
          expect(reads).toBe(fault === "read-down" ? 4 : 2);
          expect(session.readState().error).toContain("已保存");
        } else if (saved) expect(value(session.readState().snapshot, 0)).toBe("mine");
        expect(h.remote.artifact.revision).toBe(saved ? 2 : 1);
        expect(session.readState().pendingCount).toBe(0);
        expect(h.storage.length).toBe(0);
      } finally { session.dispose(); vi.useRealTimers(); }
    });
  }

  it("does not apply, queue or replay a rejected command", async () => {
    const h = harness();
    const submit = vi.fn(async () => { throw Object.assign(new Error("forbidden"), { status: 403 }); });
    const local = vi.fn(apply);
    const session = new OfflineArtifactSession({ artifactId: "sheet", kind: "spreadsheet", actorId: "shared", onlineOnly: true,
      storage: h.storage, adapter: { apply: local }, scopes, transport: { ...h.transport, submit } });
    await session.open();
    expect(await session.submit([command(0, "rejected")])).toBe(false);
    expect(session.readState()).toMatchObject({ pendingCount: 0, saving: false, error: expect.stringContaining("受保护") });
    expect(value(session.readState().snapshot, 0)).toBeUndefined();
    expect(await session.submitHistory("undo")).toBe(false);
    await session.retry(); await session.refresh();
    expect(local).not.toHaveBeenCalled();
    expect(submit).toHaveBeenCalledTimes(1);
    expect(h.storage.length).toBe(0);
    session.dispose();
  });
});


describe("shared sheet revision delivery", () => {
  it("queued hints behind a write use its verified snapshot and still process a later revision", async () => {
    const h = harness();
    let resolve!: () => void;
    const gate = new Promise<void>(r => { resolve = r; });
    const readSnapshot = vi.fn(h.transport.readSnapshot);
    const session = new OfflineArtifactSession({ artifactId: "sheet", kind: "spreadsheet", actorId: "shared", onlineOnly: true,
      adapter: {apply}, scopes, transport: {readSnapshot, submit: async (id, tx) => {
        const result = await h.transport.submit(id, tx);
        await gate;
        return result;
      }}});
    await session.open();
    const writing = session.submit([command(0, "mine")]);
    await vi.waitFor(() => expect(h.attempts).toHaveLength(1));
    h.remoteEdit(1, "peer");
    const notices = [2, 3, 2, 3].map(revision => session.refreshFromRevision(revision));
    expect(readSnapshot).toHaveBeenCalledTimes(1);
    resolve();
    expect(await writing).toBe(true);
    await Promise.all(notices);
    expect(readSnapshot).toHaveBeenCalledTimes(2);
    expect(value(session.readState().snapshot, 1)).toBe("peer");
    h.remoteEdit(2, "new");
    await session.refreshFromRevision(4);
    expect(value(session.readState().snapshot, 2)).toBe("new");
    expect(readSnapshot).toHaveBeenCalledTimes(3);
    await session.refresh();
    expect(readSnapshot).toHaveBeenCalledTimes(4);
  });

  it("a notice received during a read is rechecked against the delivered revision", async () => {
    const h = harness();
    let release!: () => void;
    const gate = new Promise<void>(r => { release = r; });
    let reads = 0;
    const session = new OfflineArtifactSession({ artifactId: "sheet", kind: "spreadsheet", actorId: "shared", onlineOnly: true,
      adapter: {apply}, scopes, transport: {...h.transport, readSnapshot: async () => {
        const result = await h.transport.readSnapshot();
        if (++reads === 2) await gate;
        return result;
      }}});
    await session.open();
    h.remoteEdit(0, "one");
    const first = session.refreshFromRevision(2);
    await vi.waitFor(() => expect(reads).toBe(2));
    h.remoteEdit(0, "two");
    const second = session.refreshFromRevision(3);
    release();
    await Promise.all([first, second]);
    expect(reads).toBe(3);
    expect(value(session.readState().snapshot, 0)).toBe("two");
  });
});
