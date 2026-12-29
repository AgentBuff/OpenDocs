import { startFileDownload } from "../interaction/fileDownload.js";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";

// A user copy contains the current canonical snapshot, never the transaction queue
// (which also contains actor IDs, previous content and discarded redo entries).
export function downloadLocalSnapshot(snapshot: SnapshotEnvelope) {
  const blob = new Blob([JSON.stringify(snapshot, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `${snapshot.artifact.artifactId}-local-draft.json`;
  try {
    document.body.appendChild(link);
    startFileDownload(link);
  } finally {
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }
}
