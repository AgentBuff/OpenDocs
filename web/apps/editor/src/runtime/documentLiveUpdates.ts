import { openArtifactEvents } from "./fileAccessUpdates.js";
import { parseDocumentPresencePage, type DocumentPresencePage } from "@open-office/schema/api";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";

interface LiveDocument<T extends { snapshot: SnapshotEnvelope }> {
  presence?(page: DocumentPresencePage): void;
  currentRevision(): number;
  ready(): boolean;
  read(): Promise<T>;
  apply(loaded: T, changedBlocks: readonly string[] | null): void;
}

/** An SSE notice only invalidates the view. Document state always comes from the canonical read API. */
export function subscribeDocumentRevisions<T extends { snapshot: SnapshotEnvelope }>(
  id: string,
  document: LiveDocument<T>,
): () => void {
  const source = openArtifactEvents(id, document.currentRevision());
  let wanted = document.currentRevision();
  let changed = new Set<string>();
  let structureChanged = false;
  let loading = false;
  let closed = false;
  let timer: ReturnType<typeof setTimeout> | undefined;
  let retryDelay = 250;
  const check = async () => {
    if (closed || loading) return;
    if (wanted <= document.currentRevision()) { changed.clear(); structureChanged = false; return; }
    loading = true;
    try {
      if (!document.ready()) return;
      const loaded = await document.read();
      if (closed || !document.ready()) return;
      const snapshot: SnapshotEnvelope = loaded.snapshot;
      if (snapshot.artifact.artifactId !== id || snapshot.artifact.kind !== "document" ||
          snapshot.artifact.revision <= document.currentRevision() || snapshot.artifact.revision < wanted) return;
      // A later commit can land between the notice and the read. Its invalidations
      // have not arrived yet, so reconcile the complete returned projection.
      document.apply(loaded, !structureChanged && snapshot.artifact.revision === wanted ? [...changed] : null);
      changed = new Set();
      structureChanged = false;
      retryDelay = 250;
    } catch { retryDelay = Math.min(retryDelay * 2, 5000); }
    finally {
      loading = false;
      if (!closed && wanted > document.currentRevision() && !timer) {
        timer = setTimeout(() => { timer = undefined; void check(); }, retryDelay);
      }
    }
  };
  if (document.presence) source.addEventListener("presence", event => {
    try {
      const page = parseDocumentPresencePage(JSON.parse((event as MessageEvent<string>).data));
      if (!closed && page.artifactId === id) document.presence?.(page);
    } catch { /* An invalid presence frame cannot change the document. */ }
  });
  source.addEventListener("revision", event => {
    let notice;
    try { notice = JSON.parse((event as MessageEvent<string>).data); } catch { return; }
    if (notice?.artifactId !== id || notice.kind !== "revision" || !Number.isSafeInteger(notice.revision)
      || notice.revision <= document.currentRevision() || notice.revision < wanted ||
      !Array.isArray(notice.changedEntities) || !notice.changedEntities.every((item: unknown) => typeof item === "string")) return;
    wanted = notice.revision;
    structureChanged ||= notice.structureChanged !== false;
    for (const entity of notice.changedEntities) changed.add(entity);
    void check();
  });
  return () => { closed = true; source.close(); clearTimeout(timer); };
}
