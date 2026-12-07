import { claimStoredDraftOwner } from "./browserDraftLease.js";
import { parseSnapshot, type SnapshotEnvelope } from "@open-office/schema/artifact";

const cacheKey = (id: string) => `open-office:offline-snapshot:v1:${encodeURIComponent(id)}`;

/** Read-only canonical snapshot cache; never substitutes for a successful server acknowledgement. */
export function readOfflineDocument(storage: Pick<Storage, "getItem">, id: string): SnapshotEnvelope | null {
  const raw = storage.getItem(cacheKey(id));
  if (!raw) return null;
  const snapshot = parseSnapshot(JSON.parse(raw));
  if (snapshot.artifact.artifactId !== id || snapshot.artifact.kind !== "document") throw new Error("本机文档副本与当前文件不匹配");
  return snapshot;
}
export function cacheOfflineDocument(storage: Pick<Storage, "setItem">, snapshot: SnapshotEnvelope): void {
  if (snapshot.artifact.kind !== "document") throw new Error("本机文档副本必须是Document");
  storage.setItem(cacheKey(snapshot.artifact.artifactId), JSON.stringify(snapshot));
}

/** Browser-owned locks distinguish abandoned drafts from another live editor's private queue. */
export async function claimDocumentDraftOwner(storage: Storage, id: string, preferred: string): Promise<{ ownerId: string; release: () => void }> {
  return claimStoredDraftOwner(storage, `open-office:document-draft:v1:${encodeURIComponent(id)}:`, `open-office-document-draft:${id}:`, preferred, raw => {
    const manifest = JSON.parse(raw);
    return Boolean(manifest?.transactions?.length || manifest?.redoTransactions?.length);
  });
}
