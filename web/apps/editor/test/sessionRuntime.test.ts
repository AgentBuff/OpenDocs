import { describe, expect, it } from "vitest";

import type {
  DocumentEngineAdapter,
  DocumentEngineSession,
  DocumentChangeSet,
  DocumentCommandBatch,
} from "@open-office/document-engine";
import { CURRENT_SCHEMA_VERSION, type DocumentBlock, type SnapshotEnvelope } from "@open-office/schema/artifact";

import { AutosaveOutbox } from "../src/runtime/autosaveOutbox.js";
import { CommitApplier } from "../src/runtime/commitApplier.js";
import { ConflictRebaser, DocumentConflictError } from "../src/runtime/conflictRebaser.js";
import { DurableOutbox } from "../src/runtime/durableOutbox.js";
import { HistoryAdapter } from "../src/runtime/historyAdapter.js";
import { DocumentLoader } from "../src/runtime/loader.js";

describe("document session runtime", () => {
  it("loads the authoritative snapshot and history together", async () => {
    const snapshot = createSnapshot(3);
    const loader = new DocumentLoader({
      getArtifact: async () => snapshot,
      getHistoryState: async () => ({ canUndo: true, canRedo: false }),
    });

    await expect(loader.load("doc-1")).resolves.toEqual({
      snapshot,
      history: { canUndo: true, canRedo: false },
    });
  });

  it("returns typed history CommitResult without writing a client snapshot", async () => {
    const adapter = new HistoryAdapter({
      getState: async () => ({ canUndo: true, canRedo: false }),
      submit: async (documentId, action, baseRevision) => ({
        protocolVersion: 1,
        artifactId: documentId,
        transactionId: `history-${action}`,
        revision: baseRevision + 1,
        invalidation: { changedEntities: [], changedContainers: [], structureChanged: true },
        mutations: [],
        events: [{ eventId: "event-1", typeId: "document.historyApplied", payload: { action } }],
        canUndo: action === "redo",
        canRedo: action === "undo",
      }),
    });

    await expect(adapter.readState("doc-1")).resolves.toEqual({ canUndo: true, canRedo: false });
    await expect(adapter.submit("doc-1", "undo", 7)).resolves.toMatchObject({
      artifactId: "doc-1",
      revision: 8,
      events: [{ typeId: "document.historyApplied" }],
      canUndo: false,
      canRedo: true,
    });
  });

  it("rejects a history result for another artifact", async () => {
    const adapter = new HistoryAdapter({
      getState: async () => ({ canUndo: false, canRedo: false }),
      submit: async () => ({
        protocolVersion: 1,
        artifactId: "other-doc",
        transactionId: "history-1",
        revision: 1,
        invalidation: { changedEntities: [], changedContainers: [], structureChanged: false },
        mutations: [],
        events: [],
        canUndo: false,
        canRedo: false,
      }),
    });

    await expect(adapter.submit("doc-1", "undo", 0)).rejects.toThrow("artifactId");
  });

  it("reuses one history transaction id after an uncertain network failure", async () => {
    const transactionIds: string[] = [];
    let attempts = 0;
    const adapter = new HistoryAdapter({
      getState: async () => ({ canUndo: true, canRedo: false }),
      submit: async (documentId, _action, baseRevision, transactionId) => {
        transactionIds.push(transactionId);
        attempts += 1;
        if (attempts === 1) throw new Error("network disconnected");
        return {
          protocolVersion: 1,
          artifactId: documentId,
          transactionId,
          revision: baseRevision + 1,
          invalidation: { changedEntities: [], changedContainers: [], structureChanged: true },
          mutations: [],
          events: [],
          canUndo: false,
          canRedo: true,
        };
      },
    });

    await expect(adapter.submit("doc-1", "undo", 7)).rejects.toThrow("network");
    await expect(adapter.submit("doc-1", "undo", 7)).resolves.toMatchObject({ revision: 8 });
    expect(transactionIds[0]).toBe(transactionIds[1]);
  });

  it("refreshes history affordances when recovery installs a snapshot newer than its cached ACK", async () => {
    let stateReads = 0;
    const adapter = new HistoryAdapter({
      // A later remote undo removed the only edit; these flags differ from the lost ACK.
      getState: async () => { stateReads += 1; return { canUndo: false, canRedo: true }; },
      submit: async () => { throw new Error("history must not be applied during recovery"); },
    });
    const cachedCommit = {
      protocolVersion: 1 as const, artifactId: "doc-1", transactionId: "original-transaction", revision: 2,
      invalidation: { changedEntities: [], changedContainers: [], structureChanged: false },
      mutations: [], events: [], canUndo: true, canRedo: false,
    };
    await expect(adapter.stateAfterCommit("doc-1", cachedCommit, 3)).resolves.toEqual({ canUndo: false, canRedo: true });
    expect(stateReads).toBe(1);
    // A normal acknowledgement already carries authoritative flags for its snapshot.
    await expect(adapter.stateAfterCommit("doc-1", cachedCommit, 2)).resolves.toEqual({ canUndo: true, canRedo: false });
    expect(stateReads).toBe(1);
  });

  it("keeps transaction ordering stable while retargeting revisions", () => {
    const outbox = new AutosaveOutbox();
    const command = {
      type: "setPageSetup" as const,
      pageSetup: null,
    };
    const first = outbox.enqueue({ artifactId: "doc-1", baseRevision: 4, sequence: 1, commands: [command] });
    const second = outbox.enqueue({ artifactId: "doc-1", baseRevision: 4, sequence: 2, commands: [command] });

    outbox.retarget(20);

    expect(outbox.entries().map((entry) => [entry.sequence, entry.envelope.baseRevision]))
      .toEqual([[1, 20], [2, 21]]);
    expect(outbox.beginAttempt(first.envelope.transactionId, 100)).not.toBeNull();
    expect(outbox.acknowledge(first.envelope.transactionId)?.sequence).toBe(1);
    expect(outbox.peek()?.envelope.transactionId).toBe(second.envelope.transactionId);
  });

  it("keeps the same transaction id across bounded exponential retries", () => {
    const outbox = new AutosaveOutbox({ maxAttempts: 3, retryBaseDelayMs: 10, retryMaxDelayMs: 100 });
    const transaction = outbox.enqueue({
      artifactId: "doc-1",
      baseRevision: 4,
      sequence: 1,
      commands: [{ type: "setPageSetup", pageSetup: null }],
    });
    const transactionId = transaction.envelope.transactionId;

    expect(outbox.beginAttempt(transactionId, 0)?.attempts).toBe(1);
    expect(outbox.markRetry(transactionId, new Error("offline"), 0)).toEqual({
      state: "retrying",
      attempts: 1,
      nextAttemptAt: 10,
    });
    expect(outbox.peekReady(9)).toBeNull();
    expect(outbox.beginAttempt(transactionId, 10)?.envelope.transactionId).toBe(transactionId);
    expect(outbox.markRetry(transactionId, new Error("offline"), 10)).toEqual({
      state: "retrying",
      attempts: 2,
      nextAttemptAt: 30,
    });
    expect(outbox.beginAttempt(transactionId, 30)?.attempts).toBe(3);
    expect(outbox.markRetry(transactionId, new Error("offline"), 30)?.state).toBe("failed");
    expect(outbox.blocked).toBe(true);
    expect(outbox.retry(transactionId, 40)).toBe(true);
    expect(outbox.peek()?.state).toBe("pending");
  });

  it("applies an acknowledgement and replays the remaining local queue", () => {
    const adapter = fakeAdapter();
    const applier = new CommitApplier(adapter);
    const outbox = new AutosaveOutbox();
    const command = { type: "setPageSetup" as const, pageSetup: null };
    const first = outbox.enqueue({ artifactId: "doc-1", baseRevision: 4, sequence: 1, commands: [command] });
    const second = outbox.enqueue({ artifactId: "doc-1", baseRevision: 4, sequence: 2, commands: [command] });

    const result = applier.applyAcknowledgement({
      committedSnapshot: createSnapshot(4),
      transaction: first,
      revision: 5,
      invalidation: {
        changedEntities: [{ entityType: "document.block", entityId: "p-1" }],
        changedContainers: [],
        structureChanged: false,
      },
    }, [second]);

    expect(result.committedSnapshot.artifact.revision).toBe(5);
    expect(result.localSnapshot.artifact.revision).toBe(6);
    expect(result.localChangedBlockIds).toContain("p-1");
    expect(result.localStructureChanged).toBe(false);
  });

  it("rebases queued commands on the latest committed snapshot", () => {
    const adapter = fakeAdapter();
    const outbox = new AutosaveOutbox();
    outbox.enqueue({
      artifactId: "doc-1",
      baseRevision: 4,
      sequence: 1,
      commands: [{ type: "setPageSetup", pageSetup: null }],
    });

    const result = new ConflictRebaser(new CommitApplier(adapter)).rebase(createSnapshot(4), createSnapshot(9), outbox.entries());

    expect(result.committedSnapshot.artifact.revision).toBe(9);
    expect(result.localSnapshot.artifact.revision).toBe(10);
  });

  it("blocks overlapping text edits and preserves both versions until explicit resolution", () => {
    const base = snapshotWithText(4, "original");
    const latest = snapshotWithText(5, "remote text");
    const outbox = new AutosaveOutbox();
    const transaction = outbox.enqueue({
      artifactId: "doc-1", baseRevision: 4, sequence: 1,
      commands: [{ type: "replaceBlockText", blockId: "p-1", content: { text: "local text", runs: [] } }],
    });
    const rebaser = new ConflictRebaser(new CommitApplier(fakeAdapter()));
    let error: DocumentConflictError | null = null;
    try { rebaser.rebase(base, latest, outbox.entries()); } catch (caught) { error = caught as DocumentConflictError; }
    expect(error).toBeInstanceOf(DocumentConflictError);
    expect(error?.conflicts).toEqual([{ targetId: "block:p-1", localText: "local text", remoteText: "remote text" }]);
    expect(outbox.peek()?.envelope.transactionId).toBe(transaction.envelope.transactionId);
    expect(latest.artifact.payload.kind === "document" && latest.artifact.payload.data.blocks[0].content?.text).toBe("remote text");
    const resolved = rebaser.rebase(base, latest, outbox.entries(), true);
    expect(resolved.localSnapshot.artifact.payload.kind === "document" && resolved.localSnapshot.artifact.payload.data.blocks[0].content?.text).toBe("local text");
  });

  it("rechecks newer server revisions before filtering, including previously safe paragraphs", () => {
    const base = snapshotWithText(4, "a", "b");
    const first = snapshotWithText(5, "remote A", "b");
    const latest = snapshotWithText(6, "remote A", "remote B");
    const outbox = new AutosaveOutbox();
    for (const [index, text] of ["local A", "local B"].entries()) {
      outbox.enqueue({ artifactId: "doc-1", baseRevision: 4 + index, sequence: index + 1,
        commands: [{ type: "replaceBlockText", blockId: `p-${index + 1}`, content: { text, runs: [] } }] });
    }
    const pending = outbox.entries();
    const rebaser = new ConflictRebaser(new CommitApplier(fakeAdapter()));
    function review(action: () => unknown) {
      try { action(); } catch (error) { if (error instanceof DocumentConflictError) return error; throw error; }
      throw new Error("expected conflict");
    }
    const previous = review(() => rebaser.rebase(base, first, pending));
    expect(previous.revision).toBe(5);
    expect(previous.conflicts).toHaveLength(1);
    const reviewed = review(() => rebaser.resolve(base, latest, pending, previous, "remote"));
    expect(reviewed.conflicts.map(item => item.paragraph)).toEqual([1, 2]);
    expect(() => rebaser.resolve(base, latest, pending, previous, "local")).toThrow(DocumentConflictError);
    expect(() => rebaser.resolve(base, latest, pending, reviewed, new Map([["block:p-1", "local"]] as const))).toThrow("请重新核对");
    const mixed = rebaser.resolve(base, latest, pending, reviewed, new Map([["block:p-1", "local"], ["block:p-2", "remote"]] as const));
    expect(mixed.retained).toEqual([pending[0]]);
    expect(mixed.localSnapshot.artifact.revision).toBe(7);
    const result = mixed.localSnapshot.artifact.payload;
    expect(result.kind === "document" && result.data.blocks.map(item => item.content?.text)).toEqual(["local A", "remote B"]);
    expect(rebaser.resolve(base, snapshotWithText(7, "a", "b"), pending, reviewed, "remote").retained).toEqual(pending);
    expect(() => rebaser.resolve(base, first, pending, reviewed, "local")).toThrow("最新版本");
    expect(outbox.entries()).toEqual(pending);
  });

  it("automatically rebases edits to an unchanged block while retaining remote edits elsewhere", () => {
    const base = snapshotWithText(4, "original", "other original");
    const latest = snapshotWithText(5, "original", "remote other");
    const outbox = new AutosaveOutbox();
    outbox.enqueue({
      artifactId: "doc-1", baseRevision: 4, sequence: 1,
      commands: [{ type: "replaceBlockText", blockId: "p-1", content: { text: "local text", runs: [] } }],
    });
    const result = new ConflictRebaser(new CommitApplier(fakeAdapter())).rebase(base, latest, outbox.entries());
    expect(result.localSnapshot.artifact.payload.kind === "document" && result.localSnapshot.artifact.payload.data.blocks.map((block) => block.content?.text)).toEqual(["local text", "remote other"]);
  });

  it("treats a remotely deleted target and changed insertion order as conflicts", () => {
    const base = snapshotWithText(4, "original");
    const outbox = new AutosaveOutbox();
    outbox.enqueue({ artifactId: "doc-1", baseRevision: 4, sequence: 1, commands: [
      { type: "replaceBlockText", blockId: "p-1", content: { text: "local", runs: [] } },
    ] });
    const rebaser = new ConflictRebaser(new CommitApplier(fakeAdapter()));
    expect(() => rebaser.rebase(base, createSnapshot(5), outbox.entries())).toThrow(DocumentConflictError);
    outbox.clear();
    outbox.enqueue({ artifactId: "doc-1", baseRevision: 4, sequence: 2, commands: [
      { type: "insertDivider", blockId: "new", index: 1 },
    ] });
    expect(() => rebaser.rebase(base, snapshotWithText(5, "original", "new root"), outbox.entries())).toThrow(DocumentConflictError);
  });

  it("restores an uncertain delivery with its unchanged transaction id and payload", () => {
    const storage = memoryStorage();
    const durable = new DurableOutbox(storage, "doc-1");
    const first = new AutosaveOutbox();
    const transaction = first.enqueue({
      artifactId: "doc-1", baseRevision: 4, sequence: 1, coalesceKey: "block-text:p-1",
      commands: [{ type: "replaceBlockText", blockId: "p-1", content: { text: "survivor", runs: [] } }],
    });
    first.beginAttempt(transaction.envelope.transactionId);
    durable.save(snapshotWithText(4, "original"), first.entries());
    const recovered = new DurableOutbox(storage, "doc-1").load("doc-1")!;
    const restored = new AutosaveOutbox();
    restored.restore(recovered.transactions);
    expect(restored.peekReady()?.envelope).toEqual(transaction.envelope);
    restored.enqueue({
      artifactId: "doc-1", baseRevision: 4, sequence: 2, coalesceKey: "block-text:p-1",
      commands: [{ type: "replaceBlockText", blockId: "p-1", content: { text: "survivor plus", runs: [] } }],
    });
    expect(restored.size).toBe(2);
    expect(restored.peek()?.commands[0]).toMatchObject({ content: { text: "survivor" } });
  });

  it("persists offline undo and redo without exposing an attempted transaction to cancellation", () => {
    const storage = memoryStorage(); const outbox = new AutosaveOutbox();
    const first = outbox.enqueue({ artifactId: "doc-1", baseRevision: 4, sequence: 1, commands: [{ type: "replaceBlockText", blockId: "p-1", content: { text: "offline", runs: [] } }] });
    const undone = outbox.takeUnsentTail()!;
    expect(undone.envelope.transactionId).toBe(first.envelope.transactionId); expect(outbox.size).toBe(0);
    new DurableOutbox(storage, "doc-1").save(snapshotWithText(4, "original"), outbox.entries(), [undone]);
    const recovered = new DurableOutbox(storage, "doc-1").load("doc-1")!;
    expect(recovered.transactions).toHaveLength(0); expect(recovered.redoTransactions).toHaveLength(1);
    outbox.appendUnsent(recovered.redoTransactions![0], 4);
    expect(outbox.peek()?.envelope).toEqual(first.envelope);
    outbox.beginAttempt(first.envelope.transactionId);
    expect(outbox.takeUnsentTail()).toBeNull(); expect(outbox.size).toBe(1);
  });

  it("persists drafts before autosave and removes durable state only after acknowledgement", () => {
    const storage = memoryStorage();
    const durable = new DurableOutbox(storage, "doc-1");
    const outbox = new AutosaveOutbox();
    const transaction = outbox.enqueue({ artifactId: "doc-1", baseRevision: 4, sequence: 1, commands: [
      { type: "replaceBlockText", blockId: "p-1", content: { text: "before refresh", runs: [] } },
    ] });
    durable.save(snapshotWithText(4, "original"), outbox.entries());
    expect(durable.load("doc-1")?.transactions[0].envelope.transactionId).toBe(transaction.envelope.transactionId);
    expect([...storage.values.keys()].filter((key) => key.includes(":base:"))).toHaveLength(1);
    durable.save(snapshotWithText(4, "original"), outbox.entries());
    expect(storage.baseWrites).toBe(1);
    outbox.beginAttempt(transaction.envelope.transactionId);
    outbox.acknowledge(transaction.envelope.transactionId);
    durable.save(snapshotWithText(5, "before refresh"), outbox.entries());
    expect(durable.load("doc-1")).toBeNull();
    expect(storage.values.size).toBe(0);
  });

  it("keeps the previous durable checkpoint if the next manifest write fails", () => {
    const storage = memoryStorage();
    const durable = new DurableOutbox(storage, "doc-1");
    const outbox = new AutosaveOutbox();
    outbox.enqueue({ artifactId: "doc-1", baseRevision: 4, sequence: 1, commands: [{ type: "setPageSetup", pageSetup: null }] });
    durable.save(createSnapshot(4), outbox.entries());
    const originalSetItem = storage.setItem;
    storage.setItem = (key, value) => { if (!key.includes(":base:")) throw new Error("storage full"); originalSetItem(key, value); };
    outbox.retarget(5);
    expect(() => durable.save(createSnapshot(5), outbox.entries())).toThrow("storage full");
    expect(new DurableOutbox(storage, "doc-1").load("doc-1")?.committedSnapshot.artifact.revision).toBe(4);
  });

  it("isolates drafts and acknowledgements belonging to two tabs editing the same document", () => {
    const storage = memoryStorage();
    const a = new DurableOutbox(storage, "doc-1", "tab-a");
    const b = new DurableOutbox(storage, "doc-1", "tab-b");
    const outbox = (text: string) => {
      const queue = new AutosaveOutbox();
      queue.enqueue({ artifactId: "doc-1", baseRevision: 4, sequence: 1, commands: [
        { type: "replaceBlockText", blockId: "p-1", content: { text, runs: [] } },
      ] });
      return queue;
    };
    const first = outbox("draft a");
    const second = outbox("draft b");
    a.save(snapshotWithText(4, "original"), first.entries());
    b.save(snapshotWithText(4, "original"), second.entries());
    a.clear();
    expect(new DurableOutbox(storage, "doc-1", "tab-a").load("doc-1")).toBeNull();
    const recoveredB = new DurableOutbox(storage, "doc-1", "tab-b").load("doc-1")!;
    expect(recoveredB.transactions[0].envelope.transactionId).toBe(second.peek()!.envelope.transactionId);
    expect(recoveredB.transactions[0].commands[0]).toMatchObject({ content: { text: "draft b" } });
  });

  it("a remote conflict choice discards only overlapping intent while preserving safe commands and ids", () => {
    const base = snapshotWithText(4, "original", "other original");
    const latest = snapshotWithText(5, "remote conflict", "other original");
    const outbox = new AutosaveOutbox();
    outbox.enqueue({ artifactId: "doc-1", baseRevision: 4, sequence: 1, commands: [
      { type: "replaceBlockText", blockId: "p-1", content: { text: "local conflict", runs: [] } },
      { type: "replaceBlockText", blockId: "p-2", content: { text: "safe local", runs: [] } },
    ] });
    const id = outbox.peek()!.envelope.transactionId;
    const rebaser = new ConflictRebaser(new CommitApplier(fakeAdapter()));
    const retained = rebaser.retainNonConflicting(base, latest, outbox.entries());
    expect(retained[0].commands).toHaveLength(1);
    expect(retained[0].envelope.commands[0].payload).toMatchObject({ blockId: "p-2" });
    const rebased = rebaser.rebase(base, latest, retained);
    outbox.markConflicted(id, "conflict");
    outbox.replaceRejected(retained, 5);
    expect(outbox.peekReady()!.envelope.transactionId).toBe(id);
    expect(outbox.peekReady()!.envelope.baseRevision).toBe(5);
    expect(rebased.localSnapshot.artifact.payload.kind === "document" && rebased.localSnapshot.artifact.payload.data.blocks.map((block) => block.content?.text)).toEqual(["remote conflict", "safe local"]);
  });

  it("a remote choice also drops dependencies of rejected local creations, preserving independent edits", () => {
    const base = snapshotWithText(4, "original A");
    const latest = snapshotWithText(5, "original A", "remote C");
    const block = (base.artifact.payload.kind === "document" && base.artifact.payload.data.blocks[0]) as DocumentBlock;
    const outbox = new AutosaveOutbox();
    const enqueue = (sequence: number, commands: Parameters<AutosaveOutbox["enqueue"]>[0]["commands"]) => outbox.enqueue({ artifactId: "doc-1", baseRevision: 4, sequence, commands });
    enqueue(1, [{ type: "insertBlock", block: { ...block, id: "local-B", content: { text: "", runs: [] } }, index: 1 }]);
    enqueue(2, [{ type: "replaceBlockText", blockId: "local-B", content: { text: "dependent B draft", runs: [] } }]);
    enqueue(3, [{ type: "insertBlock", block: { ...block, id: "local-child", content: { text: "", runs: [] } }, parentId: "local-B", index: 0 }]);
    enqueue(4, [{ type: "replaceTextMatch", target: { type: "block", blockId: "local-child" }, range: { start: 0, end: 0 }, query: "", replacement: "dependent child" }]);
    const independent = enqueue(5, [{ type: "replaceBlockText", blockId: "p-1", content: { text: "safe A draft", runs: [] } }]);
    const rebaser = new ConflictRebaser(new CommitApplier(fakeAdapter()));
    const retained = rebaser.retainNonConflicting(base, latest, outbox.entries());
    expect(retained).toHaveLength(1);
    expect(retained[0].envelope.transactionId).toBe(independent.envelope.transactionId);
    const rebuilt = rebaser.rebase(base, latest, retained).localSnapshot;
    expect(rebuilt.artifact.payload.kind === "document" && rebuilt.artifact.payload.data.blocks.map((item) => item.content?.text)).toEqual(["safe A draft", "remote C"]);
  });
});

function memoryStorage() {
  const values = new Map<string, string>();
  const storage = {
    values, baseWrites: 0,
    getItem: (key: string) => values.get(key) ?? null,
    setItem: (key: string, value: string) => { values.set(key, value); if (key.includes(":base:")) storage.baseWrites += 1; },
    removeItem: (key: string) => { values.delete(key); },
  };
  return storage;
}

function snapshotWithText(revision: number, text: string, other?: string): SnapshotEnvelope {
  const snapshot = createSnapshot(revision);
  if (snapshot.artifact.payload.kind !== "document") throw new Error("document required");
  const blocks = [text, ...(other === undefined ? [] : [other])].map((content, index) => ({
    id: `p-${index + 1}`, kind: { type: "paragraph" },
    presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
    content: { text: content, runs: [] }, children: [], data: { type: "none" },
  } satisfies DocumentBlock));
  snapshot.artifact.payload.data.blocks = blocks;
  snapshot.artifact.payload.data.root = blocks.map((block) => block.id);
  return snapshot;
}

function createSnapshot(revision: number): SnapshotEnvelope {
  return {
    protocolVersion: 1,
    artifact: {
      format: "open-office-artifact",
      schemaVersion: CURRENT_SCHEMA_VERSION,
      artifactId: "doc-1",
      revision,
      kind: "document",
      payload: {
        kind: "document",
        data: {
          root: [],
          blocks: [],
          pageSetup: null,
          references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] },
        },
      },
    },
  };
}

function fakeAdapter(): DocumentEngineAdapter {
  return {
    loadSnapshot(snapshot: SnapshotEnvelope): DocumentEngineSession {
      snapshot = structuredClone(snapshot);
      let revision = snapshot.artifact.revision;
      const session = {
        dispatch: (batch: DocumentCommandBatch): DocumentChangeSet => {
          if (snapshot.artifact.payload.kind === "document") {
            for (const command of batch.commands) {
              if (command.type === "replaceBlockText") {
                const block = snapshot.artifact.payload.data.blocks.find((item) => item.id === command.blockId);
                if (!block) throw new Error("block missing");
                block.content = command.content;
              }
            }
          }
          revision += 1;
          return {
            revision,
            changedBlocks: [],
            changedContainers: [],
            structureChanged: false,
            mutations: [],
          };
        },
        undo: () => { throw new Error("not implemented"); },
        redo: () => { throw new Error("not implemented"); },
        canUndo: () => false,
        canRedo: () => false,
        readBlock: () => { throw new Error("not implemented"); },
        readBlocks: () => { throw new Error("not implemented"); },
        findText: () => "[]",
        tableOfContents: () => "[]",
        readChangeSet: () => null,
        readSnapshot: () => ({ ...snapshot, artifact: { ...snapshot.artifact, revision } }),
        revision: () => revision,
        dispose: () => undefined,
      };
      return session as unknown as DocumentEngineSession;
    },
  } as DocumentEngineAdapter;
}
