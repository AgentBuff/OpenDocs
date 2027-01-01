import { offlineMarker, offlineOwnerKey, ownerStamp, revokeOfflineOwner } from "../auth/offlineOwner.js";

// A policy change can arrive without a new document revision. Remove clean
// copies from all tabs of this account, but never discard unsubmitted work.
export function discardSheetCopies(storage: Storage | null, id: string) {
  revokeOfflineOwner(id);
  if (!storage) return;
  const encoded = encodeURIComponent(id);
  const prefix = "open-office:offline-artifact:v1:" + encoded + ":";
  storage.removeItem("open-office:offline-snapshot:v1:" + encoded);
  for (let index = storage.length - 1; index >= 0; index--) {
    const key = storage.key(index);
    if (!key?.startsWith(prefix)) continue;
    const raw = storage.getItem(key);
    if (!raw) continue;
    try {
      const record = JSON.parse(raw);
      if (record.version === 1 && record.base?.artifact?.artifactId === id &&
          record.base.artifact.kind === "spreadsheet" && !record.history &&
          Array.isArray(record.pending) && !record.pending.length &&
          Array.isArray(record.redo) && !record.redo.length) storage.removeItem(key);
    } catch { /* Keep unrecognized drafts for recovery. */ }
  }
}

// /access proves ownership, but only the snapshot response knows the exact
// privacy policy and whether this workbook contains a collection result.
export async function grantSheetCopy(id: string, current: () => boolean) {
  try {
    const previous = offlineMarker(id);
    const stamp = await ownerStamp(id);
    if (stamp && current() && previous === offlineMarker(id)) localStorage.setItem(offlineOwnerKey(id), stamp);
  } catch { /* Browser storage can be unavailable. */ }
}
