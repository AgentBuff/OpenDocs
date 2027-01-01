import { discardSheetCopies, grantSheetCopy } from "./sheetOfflineCopy.js";
import { accountStorage } from "../auth/accountStorage.js";
import { isVersionConflict } from "@open-office/sdk";
import { isDirectoryExpiry } from "./directoryAccess.js";
import { CURRENT_SCHEMA_VERSION, parseSnapshot, type ArtifactCommandEnvelope, type ArtifactKind, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { completeSelection, type ConflictChoice } from "./conflictChoice.js";
import { api, ApiRequestError } from "../api.js";

export interface OfflineCommand { typeId: string; payload: Record<string, unknown>; commandId?: string }
export interface OfflineConflict { target: string; local: unknown; remote: unknown }
export interface OfflineArtifactState {
  snapshot: SnapshotEnvelope | null;
  committedSnapshot: SnapshotEnvelope | null;
  loading: boolean;
  saving: boolean;
  /** Local changes already applied and queued. New cell input can be serialized behind them. */
  syncingLocalEdits?: boolean;
  offline: boolean;
  /** The owner may edit, but this workbook cannot create durable browser copies. */
  memoryOnly?: boolean;
  pendingCount: number;
  error: string | null;
  conflicts: OfflineConflict[] | null;
  independentConflicts?: boolean;
  recoveryWarning: string | null;
  ownerId: string;
  canUndo: boolean;
  canRedo: boolean;
  canUndoPending: boolean;
  canRedoPending: boolean;
}
export interface OfflineArtifactOptions {
  artifactId: string;
  kind: ArtifactKind;
  actorId: string;
  adapter: { apply: (snapshot: SnapshotEnvelope, envelope: ArtifactCommandEnvelope) => SnapshotEnvelope | Promise<SnapshotEnvelope> };
  /** Conservative read/write scopes, derived from immutable canonical snapshots. */
  scopes: (snapshot: SnapshotEnvelope, commands: readonly OfflineCommand[]) => Record<string, unknown>;
  /** Opt in only when one whole transaction can be accepted independently by target. */
  independentTarget?: (base: SnapshotEnvelope, remote: SnapshotEnvelope, commands: readonly OfflineCommand[]) => string | undefined;
  transport?: {
    readSnapshot: (id: string, reportCopy?: (allow: boolean) => void) => Promise<SnapshotEnvelope>;
    cellProtectionVersion?: () => number | undefined;
    submit: (id: string, envelope: ArtifactCommandEnvelope, mentions?: readonly string[], options?: { cellProtectionVersion: number }) => Promise<{ revision: number; canUndo?: boolean; canRedo?: boolean }>;
    history?: (id: string) => Promise<{ canUndo: boolean; canRedo: boolean }>;
  };
  /** Permission-filtered sessions must never load or create local copies. */
  onlineOnly?: boolean;
  storage?: Storage;
  ownerId?: string;
}
interface QueuedIntent { envelope: ArtifactCommandEnvelope; attempted: boolean }
interface StoredArtifact { version: 1; base: SnapshotEnvelope; pending: QueuedIntent[]; redo: QueuedIntent[]; history?: ArtifactCommandEnvelope }
const MAX_SHARED_CELL_RETRIES = 8;
const PREFIX = "open-office:offline-artifact:v1:";
const CACHE = "open-office:offline-snapshot:v1:";
const randomId = () => globalThis.crypto?.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(16).slice(2)}`;
export function offlineOwnerId(): string {
  try {
    const key = "open-office:offline-owner:v1";
    const owner = sessionStorage.getItem(key) ?? randomId();
    sessionStorage.setItem(key, owner);
    return owner;
  } catch { return randomId(); }
}
export function isOfflineTransportError(error: unknown): boolean {
  if (!error || typeof error !== "object") return false;
  if ("status" in error) {
    const status = Number(error.status);
    if (isDirectoryExpiry(error)) return false;
    return status >= 500 && status <= 599;
  }
  if (typeof DOMException !== "undefined" && error instanceof DOMException) return error.name === "NetworkError" || error.name === "TimeoutError";
  // Fetch rejects with a TypeError in browsers. Ordinary validation/JSON/programming errors
  // must remain visible and must never authorize an offline fallback to older data.
  return error instanceof TypeError && /^(?:failed to fetch(?:\b|:)|fetch failed$|networkerror(?:\b|:)|network request failed$|load failed$)/i.test(error.message);
}

const errorText = (error: unknown) => error instanceof Error ? error.message : String(error);
const statusOf = (error: unknown) => typeof error === "object" && error !== null && "status" in error ? Number(error.status) : 0;

/** An immutable server snapshot plus durable semantic intent. All local writes use the supplied canonical engine. */
export class OfflineArtifactSession {
  private state: OfflineArtifactState;
  private pending: QueuedIntent[] = [];
  private redo: QueuedIntent[] = [];
  private historyIntent: ArtifactCommandEnvelope | null = null;
  private readonly listeners = new Set<() => void>();
  private work: Promise<unknown> = Promise.resolve();
  private flight: Promise<void> | null = null;
  private opening: Promise<SnapshotEnvelope | null> | null = null;
  private disposed = false;
  private lifecycle = 0;
  private latest: SnapshotEnvelope | null = null;
  private releaseOwner: (() => void) | null = null;
  private storage: Storage | null;
  private unreadable = false;
  private readonly transport: NonNullable<OfflineArtifactOptions["transport"]>;

  constructor(private readonly options: OfflineArtifactOptions) {
    this.transport = options.transport ?? { readSnapshot: (id, report) => api.getArtifact(id, undefined, report), submit: api.submitTransaction, history: api.getHistoryState };
    try { this.storage = options.storage ?? accountStorage(); } catch { this.storage = null; }
    this.state = { snapshot: null, committedSnapshot: null, loading: true, saving: false, offline: false, pendingCount: 0, error: null, conflicts: null, recoveryWarning: null, ownerId: options.ownerId ?? offlineOwnerId(), canUndo: false, canRedo: false, canUndoPending: false, canRedoPending: false };
  }
  readState = (): OfflineArtifactState => this.state;
  subscribe = (listener: () => void): (() => void) => { this.listeners.add(listener); return () => { this.listeners.delete(listener); }; };
  private publish(patch: Partial<OfflineArtifactState>) {
    this.state = { ...this.state, ...(patch.saving !== undefined && {syncingLocalEdits:false}), ...patch, pendingCount: this.pending.length + (this.historyIntent ? 1 : 0), canUndoPending: this.pending.at(-1)?.attempted === false, canRedoPending: this.redo.length > 0 };
    if (!this.disposed) this.listeners.forEach(listener => listener());
  }
  private serial<T>(operation: () => Promise<T>): Promise<T> {
    const next = this.work.then(operation);
    this.work = next.catch(() => undefined);
    return next;
  }
  private active(lifecycle: number): boolean { return !this.disposed && lifecycle === this.lifecycle; }
  private key(owner = this.state.ownerId) { return `${PREFIX}${encodeURIComponent(this.options.artifactId)}:${encodeURIComponent(owner)}`; }
  restrictSheetCopies = () => {
    if (this.disposed || this.options.onlineOnly || this.options.kind !== "spreadsheet" || this.state.memoryOnly) return;
    // Sticky for this editor. A delayed older snapshot must never undo a denial.
    this.publish({ memoryOnly: true });
    try { discardSheetCopies(this.storage, this.options.artifactId); }
    catch { this.publish({ recoveryWarning: "无法清理旧的离线副本，请检查浏览器存储。" }); }
  };
  // A protected read can itself race another commit between loading the
  // document and validating the projection. Repeat only that read. In
  // particular an acknowledged write must never be sent again here.
  private async readSnapshot(lifecycle: number): Promise<SnapshotEnvelope> {
    for (let retry = 0; ; retry++) {
      try {
        const id = this.options.artifactId;
        let allowCopy: boolean | undefined;
        const snapshot = this.checked(await this.transport.readSnapshot(id, allow => { allowCopy = allow; }));
        if (this.active(lifecycle) && !this.options.onlineOnly && this.options.kind === "spreadsheet") {
          if (allowCopy === false) this.restrictSheetCopies();
          else if (allowCopy && this.state.loading && !this.state.memoryOnly) {
            await grantSheetCopy(id, () => this.active(lifecycle) && !this.state.memoryOnly && this.storage === accountStorage());
          }
        }
        return snapshot;
      } catch (error) {
        const conflict = isVersionConflict(error) ||
          (error instanceof ApiRequestError && error.status === 409 && error.code === "version_conflict");
        if (!this.options.onlineOnly || !conflict || retry >= 5 || !this.active(lifecycle)) throw error;
        const delay = (15 + Math.random() * 25) * 2 ** retry;
        await new Promise<void>(resolve => setTimeout(resolve, delay));
        if (!this.active(lifecycle)) throw error;
      }
    }
  }
  private checked(snapshot: SnapshotEnvelope): SnapshotEnvelope {
    const parsed = parseSnapshot(snapshot);
    if (parsed.artifact.artifactId !== this.options.artifactId || parsed.artifact.kind !== this.options.kind) throw new Error("离线快照与当前文件不匹配");
    return parsed;
  }
  private readStored(owner = this.state.ownerId): StoredArtifact | null {
    const raw = this.storage?.getItem(this.key(owner));
    if (!raw) return null;
    const value = JSON.parse(raw) as StoredArtifact;
    if (value.version !== 1 || !Array.isArray(value.pending) || !Array.isArray(value.redo)) throw new Error("离线恢复记录无效，原始数据已保留");
    // A synchronized base is disposable. Older drafts must be upgraded separately,
    // never replayed against a newly fetched revision or overwritten on reconnect.
    const version = value.base?.artifact?.schemaVersion;
    if (typeof version === "number" && version > 0 && version < CURRENT_SCHEMA_VERSION) {
      const prefix = "open-office:input-draft:v1:" + encodeURIComponent(this.options.artifactId) + ":" + encodeURIComponent(owner) + ":";
      const hasInput = Array.from({length:this.storage!.length}, (_,i)=>this.storage!.key(i)).some(key=>key?.startsWith(prefix));
      if (!value.pending.length && !value.redo.length && !value.history && !hasInput) return null;
      throw new Error("存在旧版离线草稿，请关闭编辑页后在本站 /upgrade-drafts.html 升级。原始草稿已保留。");
    }
    value.base = this.checked(value.base);
    const ids = new Set<string>();
    for (const [index, intent] of value.pending.entries()) {
      const e = intent.envelope;
      if (!e || e.protocolVersion !== 1 || e.artifactId !== this.options.artifactId || e.baseRevision !== value.base.artifact.revision + index
        || typeof intent.attempted !== "boolean" || typeof e.transactionId !== "string" || !e.transactionId || ids.has(e.transactionId)
        || e.origin !== "local" || !Array.isArray(e.commands) || e.commands.length === 0
        || e.commands.some(c => !c.typeId.startsWith(`${this.options.kind}.`) || typeof c.commandId !== "string" || !c.payload)) throw new Error("离线事务记录无效，原始数据已保留");
      ids.add(e.transactionId);
    }
    // Redo entries have not crossed the network; canonical replay validates their payload when used.
    if (value.redo.some(item => item.attempted || item.envelope?.artifactId !== this.options.artifactId || !Array.isArray(item.envelope.commands))) throw new Error("离线重做记录无效");
    if (value.history && (value.pending.length || value.history.protocolVersion !== 1 || value.history.artifactId !== this.options.artifactId
      || !["undo", "redo"].includes(value.history.origin) || typeof value.history.transactionId !== "string"
      || value.history.commands.length !== 1 || value.history.commands[0]?.typeId !== `${this.options.kind}.history`)) throw new Error("离线历史记录无效");
    return value;
  }
  private retain(base = this.state.committedSnapshot, pending = this.pending, redo = this.redo): boolean {
    if (this.options.onlineOnly) return false;
    if (!base || this.disposed) return false;
    if (this.state.memoryOnly) {
      // Pre-policy outboxes stay intact until the last intent is settled.
      // Never overwrite their base with a response containing private data.
      if (!this.unreadable && !pending.length && !redo.length && !this.historyIntent && this.releaseOwner) {
        try { this.storage?.removeItem(this.key()); }
        catch { this.publish({ recoveryWarning: "无法清理旧的离线副本，请检查浏览器存储。" }); }
      }
      return true;
    }
    if (this.unreadable) return false;
    try {
      if (!this.storage) throw new Error("local storage unavailable");
      // One atomic record prevents a manifest from referring to a partially-written base.
      this.storage.setItem(this.key(), JSON.stringify({ version: 1, base, pending, redo, ...(this.historyIntent ? { history: this.historyIntent } : {}) } satisfies StoredArtifact));
      // The owner record is the atomic durable source. A secondary cache failure cannot reject an accepted intent.
      try {
        this.storage.setItem(`${CACHE}${encodeURIComponent(this.options.artifactId)}`, JSON.stringify(base));
        this.publish({ recoveryWarning: null });
      } catch { this.publish({ recoveryWarning: "更改已保存，但无法更新共享离线副本。请保持页面打开完成同步。" }); }
      return true;
    } catch {
      this.publish({ recoveryWarning: "浏览器无法保存离线副本。请保持页面打开并联网完成保存。" });
      return false;
    }
  }
  private async claimOwner() {
    const lifecycle = this.lifecycle;
    if (this.disposed || this.releaseOwner || !this.storage || this.options.ownerId || typeof navigator === "undefined" || !navigator.locks) return;
    const claim = (owner: string) => new Promise<boolean>((resolve, reject) => {
      void navigator.locks.request(`open-office-draft:${this.options.artifactId}:${owner}`, { ifAvailable: true }, async lock => {
        if (!lock || !this.active(lifecycle)) { resolve(false); return; }
        let release!: () => void;
        const hold = new Promise<void>(r => { release = r; });
        this.releaseOwner = release;
        this.publish({ ownerId: owner });
        resolve(true);
        await hold;
      }).catch(reject);
    });
    if (this.readStored() && await claim(this.state.ownerId)) return;
    if (!this.active(lifecycle)) return;
    const prefix = `${PREFIX}${encodeURIComponent(this.options.artifactId)}:`;
    for (let i = 0; i < this.storage.length; i++) {
      const key = this.storage.key(i);
      if (!key?.startsWith(prefix)) continue;
      const owner = decodeURIComponent(key.slice(prefix.length));
      const stored = this.readStored(owner);
      const inputPrefix = `open-office:input-draft:v1:${encodeURIComponent(this.options.artifactId)}:${encodeURIComponent(owner)}:`;
      const hasInput = Array.from({ length: this.storage.length }, (_, index) => this.storage!.key(index)).some(key => key?.startsWith(inputPrefix));
      if (stored && (stored.pending.length || stored.redo.length || stored.history || hasInput) && await claim(owner)) return;
      if (!this.active(lifecycle)) return;
    }
    // Enabling privacy removes synchronized bases. A pre-existing unfinished
    // input still belongs to its original lease even without a base record.
    if (this.options.kind === "spreadsheet") {
      const start = "open-office:input-draft:v1:" + encodeURIComponent(this.options.artifactId) + ":";
      for (let i = 0; i < this.storage.length; i++) {
        const key = this.storage.key(i);
        if (!key?.startsWith(start) || !key.endsWith(":spreadsheet")) continue;
        const owner = decodeURIComponent(key.slice(start.length, -":spreadsheet".length));
        if (owner && await claim(owner)) return;
        if (!this.active(lifecycle)) return;
      }
    }
    if (!await claim(this.state.ownerId) && this.active(lifecycle)) await claim(randomId());
  }
  open(): Promise<SnapshotEnvelope | null> {
    this.disposed = false;
    if (!this.opening) {
      const opening = this.openInternal(this.lifecycle).finally(() => { if (this.opening === opening) this.opening = null; });
      this.opening = opening;
    }
    return this.opening;
  }
  private async openInternal(lifecycle: number): Promise<SnapshotEnvelope | null> {
    const result = await this.serial(async () => {
      if (!this.active(lifecycle)) return null;
      this.publish({ loading: true, error: null });
      if (this.options.onlineOnly) {
        try {
          const snapshot = await this.readSnapshot(lifecycle);
          if (!this.active(lifecycle)) return null;
          this.publish({ snapshot, committedSnapshot: snapshot, loading: false, offline: false, error: null });
          return snapshot;
        } catch (reason) {
          if (this.active(lifecycle)) this.publish({ loading: false, error: errorText(reason) });
          return null;
        }
      }
      let stored: StoredArtifact | null = null;
      try { await this.claimOwner(); stored = this.readStored(); }
      catch (reason) { if (this.active(lifecycle)) { this.unreadable = true; this.publish({ recoveryWarning: errorText(reason) }); } }
      if (!this.active(lifecycle)) return null;
      let remote: SnapshotEnvelope | null = null;
      let offline = false;
      try {
        remote = await this.readSnapshot(lifecycle);
        if (!this.active(lifecycle)) return null;
        this.latest = remote;
      }
      catch (reason) {
        if (!this.active(lifecycle)) return null;
        if (this.state.memoryOnly || !isOfflineTransportError(reason)) {
          this.publish({ loading: false, error: this.state.memoryOnly && isOfflineTransportError(reason)
            ? "此表格需要联网打开，请恢复连接后重试。" : errorText(reason) });
          return null;
        }
        offline = true;
        if (!stored) {
          try { const raw = this.storage?.getItem(`${CACHE}${encodeURIComponent(this.options.artifactId)}`); if (raw) remote = this.checked(JSON.parse(raw)); } catch { /* unreadable cache is never a writable base */ }
        }
        if (!stored && !remote) { this.publish({ loading: false, offline: true, error: "此文件还没有本机离线副本，请联网打开一次。" }); return null; }
      }
      if (!this.active(lifecycle)) return null;
      try {
        const base = stored && (stored.pending.length || stored.history) ? stored.base : remote ?? stored!.base;
        this.pending = stored?.pending ?? [];
        this.redo = stored?.redo ?? [];
        this.historyIntent = stored?.history ?? null;
        const snapshot = await this.replay(base, this.pending, lifecycle);
        if (!this.active(lifecycle)) return null;
        if (!this.releaseOwner) await this.claimOwner();
        if (!this.active(lifecycle)) return null;
        this.publish({ snapshot, committedSnapshot: base, loading: false, offline, error: null, conflicts: null });
        this.retain();
        if (!offline && this.transport.history) {
          try { const history = await this.transport.history(this.options.artifactId); if (this.active(lifecycle)) this.publish(history); } catch { /* snapshot availability does not depend on history */ }
        }
        return this.active(lifecycle) ? snapshot : null;
      } catch (reason) { if (this.active(lifecycle)) this.publish({ loading: false, error: errorText(reason) }); return null; }
    });
    if (result && this.active(lifecycle) && !this.state.offline) void this.retry();
    return result;
  }
  private async replay(base: SnapshotEnvelope, intents: readonly QueuedIntent[], lifecycle = this.lifecycle): Promise<SnapshotEnvelope> {
    let snapshot = base;
    for (const item of intents) {
      if (!this.active(lifecycle)) break;
      snapshot = this.checked(await this.options.adapter.apply(snapshot, { ...item.envelope, baseRevision: snapshot.artifact.revision }));
    }
    return snapshot;
  }
  // A response may disappear on either side of a commit. Only a short,
  // in-memory retry is allowed for filtered sheets. Never fall back to disk.
  private async retryBriefOutage<T>(lifecycle: number, run: () => Promise<T>): Promise<T> {
    for (let i = 0; ; i++) {
      try {
        return await run();
      } catch (error) {
        if (!this.active(lifecycle) || i >= 2 || !isOfflineTransportError(error) ||
            ![0, 502, 503, 504].includes(statusOf(error))) throw error;
        await new Promise<void>(resolve => setTimeout(resolve, i === 0 ? 250 : 750));
        if (!this.active(lifecycle)) throw error;
      }
    }
  }

  // Shared workbooks cannot use the durable offline queue. A concurrent
  // commit to another cell can still be reconciled against a filtered read.
  private async submitOnline(before: SnapshotEnvelope, envelope: ArtifactCommandEnvelope, lifecycle: number) {
    const id = this.options.artifactId;
    const commands = commandInputs(envelope);
    const singleCell = this.options.onlineOnly && this.options.kind === "spreadsheet" &&
      this.options.independentTarget?.(before, before, commands);
    const [command] = commands;
    if (singleCell && commands.length === 1 && command?.typeId === "spreadsheet.setCell" &&
        command.payload.type === "setCell" && command.payload.formula == null &&
        ["string", "boolean", "number"].includes(typeof command.payload.value)) {
      const cellProtectionVersion = this.transport.cellProtectionVersion?.();
      if (cellProtectionVersion !== undefined) {
        // Pin the original policy for every delivery attempt. A server conflict
        // means the journal could not prove independence, even if the visible
        // value changed back. Never silently retry against a different base.
        return this.retryBriefOutage(lifecycle, () =>
          this.transport.submit(id, envelope, undefined, {cellProtectionVersion}));
      }
    }
    let attempt = envelope;
    for (let retries = 0; this.active(lifecycle); retries++) {
      try {
        // Replay the identical envelope on transport errors. Only a definitive
        // revision conflict below allows a new base after rechecking the cell.
        const send = () => this.transport.submit(id, attempt);
        return await (singleCell ? this.retryBriefOutage(lifecycle, send) : send());
      } catch (error) {
        if (!this.active(lifecycle) || retries >= MAX_SHARED_CELL_RETRIES || !isVersionConflict(error) || !this.options.independentTarget) throw error;
        // A burst of simultaneous submissions can otherwise all re-read the
        // same revision and collide again. Delay before the filtered read, not
        // between checking the target and submitting the reviewed revision.
        if (retries > 0) {
          const windowMs = Math.min(720, 60 * 2 ** (retries - 1));
          await new Promise<void>(resolve => setTimeout(resolve, Math.random() * windowMs));
          if (!this.active(lifecycle)) throw error;
        }
        const latest = await this.readSnapshot(lifecycle);
        if (!this.active(lifecycle) || latest.artifact.revision <= attempt.baseRevision ||
            !this.options.independentTarget(before, latest, commands) || this.conflicts(before, latest, commands).length) throw error;
        // Keep request identity. The server checks the new revision and the
        // current owner/row permissions for each submission.
        attempt = { ...envelope, baseRevision: latest.artifact.revision };
      }
    }
  }
  async submit(commands: readonly OfflineCommand[], origin: "local" | "undo" | "redo" = "local", expectedSnapshot?: SnapshotEnvelope["artifact"], serverValidated = false, mentions?: readonly string[]): Promise<boolean> {
    if (mentions?.length) {
      if (this.options.kind !== "spreadsheet" || origin !== "local") return false;
      serverValidated = true;
    }
    if (origin !== "local") return this.submitHistory(origin);
    const lifecycle = this.lifecycle;
    const accepted = await this.serial(async () => {
      const before = this.state.snapshot;
      // A queued remote update may have replaced the reviewed selection since the dialog checked it.
      // A local ACK and canonical replay also rebuild the object, even when
      // its content is identical. A revision alone cannot distinguish a
      // concurrent edit from the optimistic snapshot at the same revision.
      if (expectedSnapshot && before?.artifact !== expectedSnapshot &&
          (before?.artifact.revision !== expectedSnapshot.revision ||
           JSON.stringify(before.artifact) !== JSON.stringify(expectedSnapshot))) return false;
      if (!before || !commands.length || this.state.conflicts || !this.active(lifecycle)) return false;
      if (this.historyIntent) { this.publish({ error: "请先完成上一次撤销或重做的同步。" }); return false; }
      try {
        const envelope: ArtifactCommandEnvelope = { protocolVersion: 1, transactionId: randomId(), intentId: randomId(), artifactId: this.options.artifactId, actorId: this.options.actorId, baseRevision: before.artifact.revision, origin: "local", commands: commands.map(command => ({ ...command, commandId: command.commandId ?? randomId() })) };
        if (this.options.onlineOnly || serverValidated) {
          // Coordinate protection and assignments live on the server. Do not
          // queue an optimistic move that the local engine cannot authorize.
          if (serverValidated && (!expectedSnapshot || this.pending.length || this.state.offline)) {
            this.publish({ error: mentions?.length ? "请联网并等待表格同步后再发送提及提醒。" : "请联网并等待表格同步后再调整受保护的行列。" });
            return false;
          }
          this.publish({ saving: true, error: null });
          let confirmed = false;
          try {
            const ack = expectedSnapshot
              ? await this.transport.submit(this.options.artifactId, envelope, mentions)
              : await this.submitOnline(before, envelope, lifecycle);
            if (!this.active(lifecycle)) return false;
            confirmed = Boolean(this.options.onlineOnly && this.options.kind === "spreadsheet" && ack);
            const snapshot = confirmed
              ? await this.retryBriefOutage(lifecycle, () => this.readSnapshot(lifecycle))
              : await this.readSnapshot(lifecycle);
            if (!this.active(lifecycle)) return false;
            if (serverValidated) this.redo = [];
            this.publish({ snapshot, committedSnapshot: snapshot, offline: false,
              ...(serverValidated && ack ? { canUndo: ack.canUndo ?? false, canRedo: ack.canRedo ?? false } : {}) });
            if (serverValidated) this.retain();
            return true;
          } catch (reason) {
            if (this.active(lifecycle)) {
              const denied = statusOf(reason) === 403;
              if (confirmed) {
                this.publish({ error: denied ? "已保存，查看权限已变化。" : "已保存，暂时无法刷新表格，请恢复连接后刷新。", offline: isOfflineTransportError(reason) });
                return true;
              }
              this.publish({ error: denied ? "操作涉及受保护的区域，未保存任何更改。" : errorText(reason) });
              if (!denied) {
                try {
                  const snapshot = await this.readSnapshot(lifecycle);
                  if (this.active(lifecycle)) this.publish({ snapshot, committedSnapshot: snapshot });
                } catch { /* Keep the submit error until the next refresh. */ }
              }
            }
            return false;
          } finally { if (this.active(lifecycle)) this.publish({ saving: false }); }
        }
        const after = this.checked(await this.options.adapter.apply(before, envelope));
        if (!this.active(lifecycle)) return false;
        if (after.artifact.revision === before.artifact.revision && JSON.stringify(after) === JSON.stringify(before)) return true;
        if (after.artifact.revision !== before.artifact.revision + 1) throw new Error("本地引擎返回了不连续的事务版本");
        const pending = [...this.pending, { envelope, attempted: false }];
        // A memory-only outbox remains in this page until synchronization.
        const retained = this.retain(this.state.committedSnapshot, pending, []);
        if (!retained && (this.state.offline || typeof navigator !== "undefined" && navigator.onLine === false)) return false;
        this.pending = pending; this.redo = [];
        this.publish({ snapshot: after, error: null });
        return true;
      } catch (reason) {
        if (!this.active(lifecycle)) return false;
        if (reason && typeof reason === "object" && "code" in reason && reason.code === "noChanges") return true;
        this.publish({ error: errorText(reason) }); return false;
      }
    });
    if (accepted && !this.options.onlineOnly && this.active(lifecycle)) void this.retry();
    return accepted;
  }
  retry(): Promise<void> {
    if (this.flight) return this.flight;
    const lifecycle = this.lifecycle;
    const flight = this.flush(lifecycle).finally(() => {
      if (this.flight === flight) this.flight = null;
      if ((this.pending.length || this.historyIntent) && !this.state.error && !this.state.offline && !this.state.conflicts && this.active(lifecycle)) queueMicrotask(() => { if (this.active(lifecycle)) void this.retry(); });
    });
    this.flight = flight;
    return flight;
  }
  private transferPaused(lifecycle: number): boolean {
    if (!this.active(lifecycle)) return true;
    if (typeof navigator !== "undefined" && navigator.onLine === false) {
      this.publish({ offline: true, saving: false }); return true;
    }
    return false;
  }
  private async flush(lifecycle: number): Promise<void> {
    if (this.transferPaused(lifecycle)) return;
    if (this.historyIntent && !await this.flushHistory(lifecycle)) return;
    while (this.active(lifecycle) && !this.state.conflicts) {
      try {
        const transfer = await this.serial(async () => {
          // A previous ACK, snapshot read or canonical replay may have awaited across
          // a disconnect/unmount. Keep unsent intents undoable until dispatch begins.
          if (this.transferPaused(lifecycle)) return null;
          const head = this.pending[0];
          if (!head) return null;
          head.attempted = true;
          this.retain(); this.publish({ saving: true, syncingLocalEdits: true, error: null });
          // Start the request in the same turn as its connectivity check and durable mark.
          return { head, response: this.transport.submit(this.options.artifactId, head.envelope) };
        });
        if (!transfer) { if (this.active(lifecycle)) this.publish({ saving: false }); return; }
        const { head } = transfer;
        const result = await transfer.response;
        if (!this.active(lifecycle)) return;
        await this.serial(async () => {
          if (!this.active(lifecycle) || this.pending[0] !== head || !this.state.committedSnapshot) return;
          const applied = await this.options.adapter.apply(this.state.committedSnapshot, head.envelope);
          if (!this.active(lifecycle)) return;
          const committed = { ...applied, artifact: { ...applied.artifact, revision: result.revision } };
          this.pending.shift(); this.retarget(result.revision);
          const snapshot = await this.replay(committed, this.pending, lifecycle);
          if (!this.active(lifecycle)) return;
          this.publish({ committedSnapshot: committed, snapshot, offline: false, canUndo: result.canUndo ?? this.state.canUndo, canRedo: result.canRedo ?? this.state.canRedo });
          this.retain();
        });
        if (!this.active(lifecycle)) return;
        // Reconcile newer remote work after an idempotent replay, even when the queue is empty.
        const latest = await this.readSnapshot(lifecycle);
        if (!this.active(lifecycle)) return;
        await this.serial(async () => { await this.reconcile(latest, lifecycle); });
      } catch (reason) {
        if (!this.active(lifecycle)) return;
        if (statusOf(reason) === 409) {
          try {
            const latest = await this.readSnapshot(lifecycle);
            if (!this.active(lifecycle)) return;
            const safe = await this.serial(async () => this.reconcile(latest, lifecycle));
            if (safe) continue;
          } catch (readError) { if (this.active(lifecycle)) this.publish({ error: errorText(readError), offline: isOfflineTransportError(readError) }); }
        } else {
          // A transport failure says nothing about whether the browser persisted the queue.
          const offline = isOfflineTransportError(reason);
          this.publish({ offline, error: offline ? null : errorText(reason) });
        }
        if (this.active(lifecycle)) this.publish({ saving: false }); return;
      }
    }
    if (this.active(lifecycle)) this.publish({ saving: false });
  }
  private retarget(revision: number) {
    this.pending = this.pending.map((item, index) => ({ ...item, envelope: { ...item.envelope, baseRevision: revision + index } }));
  }
  private conflicts(base: SnapshotEnvelope, remote: SnapshotEnvelope, commands: readonly OfflineCommand[]) {
    const original = this.options.scopes(base, commands), latest = this.options.scopes(remote, commands);
    return Object.keys(original).filter(key => JSON.stringify(original[key]) !== JSON.stringify(latest[key]));
  }
  private independentTargets(base: SnapshotEnvelope, latest: SnapshotEnvelope): string[] | null {
    const identify = this.options.independentTarget;
    if (!identify) return null;
    const targets = this.pending.map(item => identify(base, latest, commandInputs(item.envelope)));
    return targets.every((target): target is string => target !== undefined) ? targets : null;
  }
  private async reconcile(latest: SnapshotEnvelope, lifecycle: number): Promise<boolean> {
    if (!this.active(lifecycle)) return false;
    this.latest = latest;
    const base = this.state.committedSnapshot;
    if (!base || latest.artifact.revision < base.artifact.revision) return true;
    if (this.pending.length) {
      const commands = this.pending.flatMap(item => commandInputs(item.envelope));
      const changed = this.conflicts(base, latest, commands);
      if (changed.length) {
        const local = this.options.scopes(this.state.snapshot!, commands), remote = this.options.scopes(latest, commands);
        const targets = changed.length > 1 ? this.independentTargets(base, latest) : null;
        const independentConflicts = !!targets && changed.every(key => targets.includes(key));
        this.publish({ independentConflicts, conflicts: changed.map(target => ({ target, local: local[target], remote: remote[target] })), error: null, offline: false });
        this.retain(); return false;
      }
    }
    this.retarget(latest.artifact.revision);
    const snapshot = await this.replay(latest, this.pending, lifecycle);
    if (!this.active(lifecycle)) return false;
    this.publish({ committedSnapshot: latest, snapshot, offline: false, error: null, conflicts: null });
    this.retain(); return true;
  }
  async resolveConflict(choice: ConflictChoice): Promise<void> {
    const lifecycle = this.lifecycle;
    const reviewed = this.state.conflicts;
    if (!reviewed || this.state.saving) return;
    await this.serial(async () => {
      const base = this.state.committedSnapshot;
      if (!this.active(lifecycle) || reviewed !== this.state.conflicts || !base || !this.latest) return;
      const targets = typeof choice === "string" ? null : this.independentTargets(base, this.latest);
      if (typeof choice !== "string" && (!this.state.independentConflicts || !targets
        || !completeSelection(reviewed.map(item => item.target), choice))) return;

      // Never apply a choice made against an older comparison to a newer snapshot.
      // The subsequent submit still carries If-Match to cover edits after this read.
      this.publish({ saving: true, error: null });
      try {
        const latest = await this.readSnapshot(lifecycle);
        if (!this.active(lifecycle)) return;
        if (latest.artifact.revision !== this.latest.artifact.revision) {
          if (latest.artifact.revision < this.latest.artifact.revision) throw new Error("尚未读到最新版本，请稍后重试。");
          const safe = await this.reconcile(latest, lifecycle);
          if (!safe && this.active(lifecycle)) this.publish({ error: "远端内容再次更新，请重新比较后选择。" });
          return;
        }
        const pending = this.pending.filter((item, index) => {
          if (typeof choice !== "string") return choice.get(targets![index]) !== "remote";
          // Keep multi-command operations atomic, including range and structural changes.
          return choice === "local" || !this.conflicts(base, latest, commandInputs(item.envelope)).length;
        }).map((item, index) => ({ ...item, attempted: false, envelope: { ...item.envelope, baseRevision: latest.artifact.revision + index } }));
        const snapshot = await this.replay(latest, pending, lifecycle);
        if (!this.active(lifecycle)) return;
        if (!this.retain(latest, pending, [])) {
          this.publish({ error: "无法保存选择，原始更改仍保留。请释放浏览器存储空间后重试。" });
          return;
        }
        this.pending = pending; this.redo = [];
        this.publish({ snapshot, committedSnapshot: latest, conflicts: null, independentConflicts: false, error: null, offline: false });
      } catch (reason) {
        if (this.active(lifecycle)) this.publish({
          error: isOfflineTransportError(reason) ? "无法核对远端版本，请联网后重新确认。" : `无法应用选择，原始更改仍保留：${errorText(reason)}`,
          offline: isOfflineTransportError(reason),
        });
      } finally {
        if (this.active(lifecycle)) this.publish({ saving: false });
      }
    });
    if (this.active(lifecycle) && !this.state.conflicts) await this.retry();
  }
  async undoPending(): Promise<boolean> {
    const lifecycle = this.lifecycle;
    return this.serial(async () => {
      const last = this.pending.at(-1), base = this.state.committedSnapshot;
      if (!this.active(lifecycle) || !last || last.attempted || !base || this.state.conflicts) return false;
      const pending = this.pending.slice(0, -1), redo = [...this.redo, last];
      const snapshot = await this.replay(base, pending, lifecycle);
      if (!this.active(lifecycle)) return false;
      if (!this.retain(base, pending, redo)) return false;
      this.pending = pending; this.redo = redo; this.publish({ snapshot }); return true;
    });
  }
  async redoPending(): Promise<boolean> {
    const lifecycle = this.lifecycle;
    return this.serial(async () => {
      const last = this.redo.at(-1), before = this.state.snapshot;
      if (!this.active(lifecycle) || !last || !before || this.state.conflicts) return false;
      const item = { ...last, envelope: { ...last.envelope, baseRevision: before.artifact.revision } };
      const snapshot = await this.options.adapter.apply(before, item.envelope);
      if (!this.active(lifecycle)) return false;
      const pending = [...this.pending, item], redo = this.redo.slice(0, -1);
      if (!this.retain(this.state.committedSnapshot, pending, redo)) return false;
      this.pending = pending; this.redo = redo; this.publish({ snapshot }); return true;
    });
  }
  private async flushHistory(lifecycle: number): Promise<boolean> {
    if (this.transferPaused(lifecycle)) return false;
    const envelope = this.historyIntent;
    if (!envelope) return true;
    try {
      this.publish({ saving: true, error: null });
      const result = await this.transport.submit(this.options.artifactId, envelope);
      if (!this.active(lifecycle)) return false;
      const snapshot = await this.readSnapshot(lifecycle);
      if (!this.active(lifecycle)) return false;
      await this.serial(async () => {
        if (!this.active(lifecycle) || this.historyIntent !== envelope) return;
        this.historyIntent = null;
        await this.reconcile(snapshot, lifecycle);
        if (!this.active(lifecycle)) return;
        this.publish({ saving: false, canUndo: result.canUndo ?? false, canRedo: result.canRedo ?? false });
        this.retain();
      });
      return this.active(lifecycle);
    } catch (reason) {
      if (!this.active(lifecycle)) return false;
      if (statusOf(reason) === 409 || statusOf(reason) === 423) {
        // A rejected history request is definitive. Never apply it to a different remote history automatically.
        try {
          const latest = await this.readSnapshot(lifecycle);
          if (!this.active(lifecycle)) return false;
          await this.serial(async () => {
            if (!this.active(lifecycle)) return;
            this.historyIntent = null;
            await this.reconcile(latest, lifecycle);
            if (this.active(lifecycle)) this.retain();
          });
          if (!this.active(lifecycle)) return false;
          this.publish({ saving: false, error: statusOf(reason) === 423 ? errorText(reason) : "文件已发生变化，请检查最新内容后重新执行撤销或重做。" });
        } catch (readError) { if (this.active(lifecycle)) this.publish({ saving: false, error: errorText(readError), offline: isOfflineTransportError(readError) }); }
      } else this.publish({ saving: false, error: isOfflineTransportError(reason) ? "撤销或重做正在等待确认，联网后会继续同步。" : errorText(reason), offline: isOfflineTransportError(reason) });
      return false;
    }
  }
  async submitHistory(action: "undo" | "redo"): Promise<boolean> {
    if (this.options.onlineOnly) return false;
    const lifecycle = this.lifecycle;
    if (!this.active(lifecycle)) return false;
    if (action === "undo" && this.pending.at(-1)?.attempted === false) return this.undoPending();
    if (action === "redo" && this.redo.length) { const restored = await this.redoPending(); if (restored && this.active(lifecycle)) void this.retry(); return restored; }
    await this.retry();
    if (!this.active(lifecycle)) return false;
    if (this.pending.length || this.historyIntent || this.state.conflicts || !this.state.committedSnapshot) { this.publish({ error: "请先联网完成待同步更改，再撤销已发送的操作。" }); return false; }
    if (typeof navigator !== "undefined" && navigator.onLine === false) { this.publish({ offline: true, error: "离线时可撤销尚未发送的更改。已同步内容的历史需要联网后操作。" }); return false; }
    const accepted = await this.serial(async () => {
      if (!this.active(lifecycle) || this.pending.length || this.historyIntent || !this.state.committedSnapshot) return false;
      const envelope: ArtifactCommandEnvelope = { protocolVersion: 1, artifactId: this.options.artifactId, transactionId: randomId(), intentId: randomId(), actorId: this.options.actorId, baseRevision: this.state.committedSnapshot.artifact.revision, origin: action, commands: [{ commandId: randomId(), typeId: `${this.options.kind}.history`, payload: { action } }] };
      this.historyIntent = envelope;
      if (!this.retain()) { this.historyIntent = null; return false; }
      this.publish({ saving: true }); return true;
    });
    if (!accepted || !this.active(lifecycle)) return false;
    await this.retry();
    return this.active(lifecycle) && !this.historyIntent && !this.state.error;
  }
  // Notifications are hints, not snapshots. A pending write already reads
  // its authorized post-commit state. Check the cursor *inside* the queue so
  // every notice covered by that read (or another refresh) becomes a no-op.
  async refreshFromRevision(revision: number): Promise<void> {
    if (!this.options.onlineOnly || this.options.kind !== "spreadsheet") return this.refresh();
    const lifecycle = this.lifecycle;
    await this.serial(async () => {
      if (!this.active(lifecycle) || revision <= (this.state.committedSnapshot?.artifact.revision ?? 0)) return;
      try {
        const latest = await this.retryBriefOutage(lifecycle, () => this.readSnapshot(lifecycle));
        await this.reconcile(latest, lifecycle);
      } catch (reason) {
        if (this.active(lifecycle)) this.publish({ error: errorText(reason), offline: isOfflineTransportError(reason) });
      }
    });
  }
  async refresh(): Promise<void> {
    const lifecycle = this.lifecycle;
    if (!this.active(lifecycle)) return;
    if (this.pending.length || this.historyIntent) { await this.retry(); return; }
    try {
      // A stream advances its cursor once per revision. A single lost GET must
      // not leave the shared grid stale until somebody edits it again.
      const latest = this.options.onlineOnly && this.options.kind === "spreadsheet"
        ? await this.retryBriefOutage(lifecycle, () => this.readSnapshot(lifecycle))
        : await this.readSnapshot(lifecycle);
      await this.serial(async () => { await this.reconcile(latest, lifecycle); });
    } catch (reason) {
      if (this.active(lifecycle)) this.publish({ error: errorText(reason), offline: isOfflineTransportError(reason) });
    }
  }
  exportDraft(): string { return JSON.stringify({ version: 1, base: this.state.committedSnapshot, pending: this.pending, redo: this.redo, history: this.historyIntent }, null, 2); }
  dispose() {
    this.disposed = true; this.lifecycle += 1;
    // Reopening this instance starts a new lifecycle. Its promises must not reuse or
    // be cleared by callbacks from the released owner's earlier lifecycle.
    this.opening = null; this.flight = null;
    this.releaseOwner?.(); this.releaseOwner = null; this.listeners.clear();
  }
}

function commandInputs(envelope: ArtifactCommandEnvelope): OfflineCommand[] {
  return envelope.commands.map(command => {
    if (!command.payload || typeof command.payload !== "object" || Array.isArray(command.payload)) throw new Error("离线命令payload必须是对象");
    return { typeId: command.typeId, commandId: command.commandId, payload: command.payload as Record<string, unknown> };
  });
}
