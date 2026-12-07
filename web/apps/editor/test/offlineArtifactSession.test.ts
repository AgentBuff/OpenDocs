// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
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
  const create = (adapter: OfflineArtifactOptions["adapter"] = { apply }) => new OfflineArtifactSession({ artifactId: "sheet", kind: "spreadsheet", actorId: "test", adapter, scopes, storage, ownerId: ownerId ?? undefined, transport });
  return { create, storage, attempts, transport, get remote() { return remote; }, set available(next: boolean) { available = next; }, set permission(next: boolean) { permission = next; }, set failAfterCommit(next: boolean) { failAfterCommit = next; }, remoteEdit(column: number, text: string) { remote = apply(remote, { commands: [command(column, text)] } as ArtifactCommandEnvelope); } };
}
let online = true;
beforeEach(() => { online = true; vi.spyOn(window.navigator, "onLine", "get").mockImplementation(() => online); });
afterEach(() => { vi.restoreAllMocks(); vi.unstubAllGlobals(); });

describe("durable semantic offline session", () => {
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
    for (const error of [new Error("unsupported schema"), new SyntaxError("Invalid JSON"), new TypeError("Cannot read properties of undefined"), new DOMException("aborted", "AbortError"), { status: 0 }, { status: 400 }, { status: 401 }, { status: 403 }, { status: 404 }, { status: 408 }, { status: 409 }, { status: 429 }, { status: 600 }]) expect(isOfflineTransportError(error)).toBe(false);
  });
});
