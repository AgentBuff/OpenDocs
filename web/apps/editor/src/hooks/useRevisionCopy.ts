import { useCallback, useEffect, useRef } from "react";
import { api, randomId, type ArtifactKind } from "../api.js";
import type { OfflineArtifactSession } from "../runtime/offlineArtifactSession.js";

export async function syncedRevision(session: OfflineArtifactSession): Promise<number> {
  await session.retry();
  const state = session.readState();
  if (!state.committedSnapshot || state.pendingCount || state.saving || state.offline || state.conflicts ||
      state.committedSnapshot.artifact.revision !== state.snapshot?.artifact.revision) {
    throw new Error("最新更改尚未同步，请同步后再生成副本。");
  }
  return state.committedSnapshot.artifact.revision;
}

/** A retry after a dropped response must reopen the same independent file. */
export function useRevisionCopy(id: string, kind: ArtifactKind, onOpen?: (id: string, title: string, kind: ArtifactKind) => void) {
  const requests = useRef(new Map<number, string>());
  const mounted = useRef(false);
  const pending = useRef(false);
  useEffect(() => {
    mounted.current = true;
    return () => { mounted.current = false; };
  }, []);
  return useCallback(async (version: number) => {
    if (!mounted.current || pending.current) return;
    pending.current = true;
    const key = requests.current.get(version) ?? randomId();
    requests.current.set(version, key);
    try {
      const meta = await api.copyRevision(id, version, kind, key);
      if (!mounted.current) return;
      requests.current.delete(version);
      if (onOpen) onOpen(meta.id, meta.title, meta.kind);
      else window.location.assign(`/?doc=${encodeURIComponent(meta.id)}`);
    } finally {
      pending.current = false;
    }
  }, [id, kind, onOpen]);
}
