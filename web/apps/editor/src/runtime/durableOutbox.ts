import { parseSnapshot, type SnapshotEnvelope } from "@open-office/schema/artifact";

import type { AutosaveTransaction } from "./autosaveOutbox.js";

export interface DurableDocumentDraft {
  committedSnapshot: SnapshotEnvelope;
  transactions: AutosaveTransaction[];
  redoTransactions?: AutosaveTransaction[];
}

/** Synchronous write-ahead storage: page lifecycle events cannot await IndexedDB or HTTP. */
export class DurableOutbox {
  private readonly prefix: string;
  private writtenRevision: number | null = null;

  constructor(private readonly storage: Pick<Storage, "getItem" | "setItem" | "removeItem">, artifactId: string, ownerId = "default") {
    this.prefix = `open-office:document-draft:v1:${encodeURIComponent(artifactId)}:${encodeURIComponent(ownerId)}`;
  }

  save(committedSnapshot: SnapshotEnvelope, transactions: readonly AutosaveTransaction[], redoTransactions: readonly AutosaveTransaction[] = []): void {
    if (transactions.length === 0 && redoTransactions.length === 0) {
      this.clear();
      return;
    }
    const revision = committedSnapshot.artifact.revision;
    const previous = this.writtenRevision;
    // Keep the large, immutable base separate so typing only serializes the small command queue.
    // Write the base before switching the manifest; a crash always leaves a complete draft.
    if (previous !== revision) {
      this.storage.setItem(this.baseKey(revision), JSON.stringify(committedSnapshot));
    }
    this.storage.setItem(this.prefix, JSON.stringify({ version: 1, baseRevision: revision, transactions, redoTransactions }));
    this.writtenRevision = revision;
    if (previous !== null && previous !== revision) this.storage.removeItem(this.baseKey(previous));
  }

  load(artifactId: string): DurableDocumentDraft | null {
    const raw = this.storage.getItem(this.prefix);
    if (!raw) return null;
    const manifest = JSON.parse(raw) as Record<string, unknown>;
    if (manifest.version !== 1 || !Number.isSafeInteger(manifest.baseRevision) || !Array.isArray(manifest.transactions)) {
      throw new Error("本地未保存更改的存储格式无效；已保留原始数据");
    }
    const revision = manifest.baseRevision as number;
    const base = this.storage.getItem(this.baseKey(revision));
    if (!base) throw new Error("本地未保存更改缺少原始快照；已保留原始数据");
    const committedSnapshot = parseSnapshot(JSON.parse(base));
    if (committedSnapshot.artifact.artifactId !== artifactId
      || committedSnapshot.artifact.revision !== revision
      || committedSnapshot.artifact.payload.kind !== "document") {
      throw new Error("本地未保存更改与当前文档不匹配；已保留原始数据");
    }
    const ids = new Set<string>();
    const readTransaction = (value: unknown, index: number, redo = false) => {
      const transaction = value as AutosaveTransaction;
      if (!transaction || !Number.isSafeInteger(transaction.sequence)
        || !Number.isSafeInteger(transaction.attempts) || transaction.attempts < 0
        || !["pending", "sending", "retrying", "failed", "conflicted"].includes(transaction.state)
        || !Array.isArray(transaction.commands) || transaction.commands.length === 0
        || transaction.envelope?.artifactId !== artifactId
        || transaction.envelope.protocolVersion !== 1
        || (!redo && transaction.envelope.baseRevision !== revision + index)
        || (redo && (transaction.attempts !== 0 || transaction.state !== "pending"))
        || typeof transaction.envelope.transactionId !== "string" || !transaction.envelope.transactionId
        || ids.has(transaction.envelope.transactionId)
        || !Array.isArray(transaction.envelope.commands)
        || JSON.stringify(transaction.envelope.commands.map((command) => command.payload)) !== JSON.stringify(transaction.commands)) {
        throw new Error("本地未保存事务无效；已保留原始数据");
      }
      ids.add(transaction.envelope.transactionId);
      return transaction;
    };
    const transactions = manifest.transactions.map((value, index) => readTransaction(value, index));
    const redoTransactions = Array.isArray(manifest.redoTransactions) ? manifest.redoTransactions.map((value, index) => readTransaction(value, index, true)) : [];
    this.writtenRevision = revision;
    return { committedSnapshot, transactions, ...(redoTransactions.length ? { redoTransactions } : {}) };
  }

  clear(): void {
    const raw = this.storage.getItem(this.prefix);
    const revision = this.writtenRevision ?? (raw ? (JSON.parse(raw) as { baseRevision: number }).baseRevision : null);
    // Remove the manifest first: the base is no longer needed once no pending intent exists.
    this.storage.removeItem(this.prefix);
    if (revision !== null) this.storage.removeItem(this.baseKey(revision));
    this.writtenRevision = null;
  }

  private baseKey(revision: number): string {
    return `${this.prefix}:base:${revision}`;
  }
}
