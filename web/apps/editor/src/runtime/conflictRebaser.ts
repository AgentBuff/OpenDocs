import type { DocumentCommand, DocumentModel, SnapshotEnvelope } from "@open-office/schema/artifact";

import type { AutosaveTransaction } from "./autosaveOutbox.js";
import { CommitApplier } from "./commitApplier.js";

export interface RebaseResult {
  committedSnapshot: SnapshotEnvelope;
  localSnapshot: SnapshotEnvelope;
  /** A conflict response has no server invalidation; remote blocks are therefore unknown. */
  requiresFullProjectionRefresh: true;
}

export interface DocumentConflict {
  targetId: string;
  localText: string;
  remoteText: string;
}

export class DocumentConflictError extends Error {
  constructor(readonly conflicts: DocumentConflict[]) {
    super("其他编辑者修改了相同内容。你的未保存更改已保留，请选择要保存的版本。");
    this.name = "DocumentConflictError";
  }
}

/** Rebuilds the local projection from the latest server snapshot without mutating queued intent. */
export class ConflictRebaser {
  constructor(private readonly applier: CommitApplier) {}

  /** A remote choice discards overlapping scopes only; unrelated local work stays queued. */
  retainNonConflicting(base: SnapshotEnvelope, latest: SnapshotEnvelope, pending: readonly AutosaveTransaction[]): AutosaveTransaction[] {
    const original = documentModel(base);
    const remote = documentModel(latest);
    const commands = pending.flatMap((transaction) => transaction.commands);
    const rejected = new Set<number>();
    const discardedCreatedIds = new Set<string>();
    commands.forEach((command, index) => {
      if (commandTargets(command).some((target) => JSON.stringify(targetValue(original, target)) !== JSON.stringify(targetValue(remote, target)))) {
        rejected.add(index);
        createdIds(command).forEach((id) => discardedCreatedIds.add(id));
      }
    });
    // Removing a creation also removes commands whose meaning depends on that new entity.
    // Compute the closure, including new children, table cells, and section/note references.
    let changed = true;
    while (changed) {
      changed = false;
      commands.forEach((command, index) => {
        if (rejected.has(index) || !referencedIds(command).some((id) => discardedCreatedIds.has(id))) return;
        rejected.add(index);
        createdIds(command).forEach((id) => discardedCreatedIds.add(id));
        changed = true;
      });
    }
    let offset = 0;
    return pending.flatMap((transaction) => {
      const retained = transaction.commands.flatMap((_command, index) => rejected.has(offset + index) ? [] : [index]);
      offset += transaction.commands.length;
      if (retained.length === 0) return [];
      return [{
        ...transaction,
        commands: retained.map((index) => transaction.commands[index]),
        envelope: { ...transaction.envelope, commands: retained.map((index) => transaction.envelope.commands[index]) },
      }];
    });
  }

  rebase(
    base: SnapshotEnvelope,
    latest: SnapshotEnvelope,
    pending: readonly AutosaveTransaction[],
    overwrite = false,
  ): RebaseResult {
    if (!overwrite) {
      const original = documentModel(base);
      const remote = documentModel(latest);
      const changedTargets = new Set<string>();
      for (const transaction of pending) {
        for (const command of transaction.commands) {
          for (const target of commandTargets(command)) {
            if (JSON.stringify(targetValue(original, target)) !== JSON.stringify(targetValue(remote, target))) {
              changedTargets.add(target);
            }
          }
        }
      }
      if (changedTargets.size > 0) {
        const local = documentModel(this.applier.replayWithChange(base, pending).snapshot);
        throw new DocumentConflictError([...changedTargets].map((targetId) => ({
          targetId,
          localText: targetText(local, targetId),
          remoteText: targetText(remote, targetId),
        })));
      }
    }
    const local = this.applier.replayWithChange(latest, pending);
    return {
      committedSnapshot: latest,
      localSnapshot: {
        ...local.snapshot,
        artifact: {
          ...local.snapshot.artifact,
          revision: latest.artifact.revision + pending.length,
        },
      },
      requiresFullProjectionRefresh: true,
    };
  }
}

function createdIds(command: DocumentCommand): string[] {
  switch (command.type) {
    case "insertBlock": return [command.block.id, ...command.block.children];
    case "insertQuote":
    case "insertTodo":
    case "insertLink":
    case "insertAttachment":
    case "insertDivider": return [command.blockId];
    case "insertTableRow": return [command.row.id, ...command.row.cells.map((cell) => cell.id)];
    case "insertTableColumn": return [command.column.id, ...command.cells.map((cell) => cell.id)];
    case "upsertSection": return [command.section.id];
    case "upsertNote": return [command.note.id];
    default: return [];
  }
}

function referencedIds(value: unknown, key = ""): string[] {
  if (typeof value === "string") {
    return (key === "id" || key === "children" || /Ids?$/.test(key)) && key !== "assetId" && key !== "originalAssetId" ? [value] : [];
  }
  if (Array.isArray(value)) return value.flatMap((item) => referencedIds(item, key));
  if (value && typeof value === "object") return Object.entries(value).flatMap(([name, item]) => referencedIds(item, name));
  return [];
}

function documentModel(snapshot: SnapshotEnvelope): DocumentModel {
  if (snapshot.artifact.payload.kind !== "document") throw new Error("冲突恢复要求 Document 快照");
  return snapshot.artifact.payload.data;
}

/** Conservatively compare read/write scopes; unknown/global commands require an unchanged model. */
function commandTargets(command: DocumentCommand): string[] {
  switch (command.type) {
    case "insertBlock":
    case "insertQuote":
    case "insertTodo":
    case "insertLink":
    case "insertAttachment":
    case "insertDivider":
      return [command.parentId ? `children:${command.parentId}` : "root"];
    case "moveBlock":
    case "deleteBlock":
      // Ordering/deletion also reads ancestors and descendants. Comparing the whole model
      // avoids replaying a stale index or deleting a remotely edited subtree.
      return ["document"];
    case "replaceTextMatch":
      return [`block:${command.target.blockId}`];
    case "setPageSetup":
      return ["pageSetup"];
    case "upsertSection":
    case "deleteSection":
    case "upsertNote":
    case "deleteNote":
      return ["pageSemantics"];
    default:
      return "blockId" in command ? [`block:${command.blockId}`] : ["document"];
  }
}

function targetValue(model: DocumentModel, target: string): unknown {
  if (target === "document") return model;
  if (target === "root") return model.root;
  if (target === "pageSetup") return model.pageSetup;
  if (target === "pageSemantics") return model.pageSemantics;
  const [kind, ...parts] = target.split(":");
  const block = model.blocks.find((item) => item.id === parts.join(":"));
  return kind === "children" ? block?.children : block;
}

function targetText(model: DocumentModel, target: string): string {
  if (!target.startsWith("block:")) return JSON.stringify(targetValue(model, target), null, 2) ?? "（已删除）";
  const block = model.blocks.find((item) => item.id === target.slice(6));
  if (!block) return "（已删除）";
  if (block.content) return block.content.text;
  if (block.data.type === "table") return block.data.data.rows.flatMap((row) => row.cells.map((cell) => cell.content.text)).join("\n");
  return JSON.stringify(block.data, null, 2);
}
