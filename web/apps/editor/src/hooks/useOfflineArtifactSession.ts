import { offlineOwnerKey } from "../auth/offlineOwner.js";
import { notifySpreadsheetRevision, openArtifactEvents } from "../runtime/fileAccessUpdates.js";
import { authFetch } from "../auth/index.js";
import { trackOfflineEngineLoad } from "../offline/registerOfflineShell.js";
import { loadWasmMindmapEngine } from "@open-office/mindmap-engine";
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { applyArtifactCommands, loadArtifactEngine } from "@open-office/artifact-engine";
import { OpenOfficeSdk } from "@open-office/sdk";
import type { ArtifactKind } from "@open-office/schema/artifact";
import { api } from "../api.js";
import { OfflineArtifactSession } from "../runtime/offlineArtifactSession.js";
import { independentCellTarget } from "../spreadsheet/spreadsheetConflictScopes.js";
import { artifactCommandScopes } from "../runtime/offlineArtifactScopes.js";

const sdk = new OpenOfficeSdk({ fetcher: authFetch });

/** Lifecycle only: all local domain edits execute in the canonical WASM engine. */
export function useOfflineArtifactSession(artifactId: string, kind: ArtifactKind, actorId: string, onlineOnly = false,
  onPresence?: (data: string | null) => void, protectionVersion?: number, cellWrites = false) {
  // The parent remounts on a change of effective permissions or grid geometry.
  // An unrelated roster change can keep this session and its unsaved draft.
  const version = useRef(protectionVersion);
  useLayoutEffect(() => { version.current = protectionVersion; }, [protectionVersion]);
  const session = useMemo(() => new OfflineArtifactSession({
    artifactId, kind, actorId, onlineOnly,
    adapter: { apply: async (snapshot, envelope) => (await applyArtifactCommands(snapshot, envelope.commands)).snapshot },
    scopes: artifactCommandScopes,
    independentTarget: kind === "spreadsheet" ? independentCellTarget : undefined,
    transport: {
      readSnapshot: (_, report) => api.getArtifact(artifactId, version.current, report),
      cellProtectionVersion: cellWrites ? () => version.current : undefined,
      submit: (id, envelope, mentions, options) => mentions?.length ? api.submitTransaction(id, envelope, mentions) : sdk.submit(envelope, options),
      history: id => sdk.history(id),
    },
  }), [artifactId, kind, actorId, onlineOnly, cellWrites]);
  const [state, setState] = useState(() => session.readState());
  useEffect(() => {
    const unsubscribe = session.subscribe(() => setState(session.readState()));
    setState(session.readState());
    void trackOfflineEngineLoad<unknown>(kind === "mindmap" ? loadWasmMindmapEngine() : loadArtifactEngine()).catch(() => undefined);
    void session.open();
    const online = () => { void session.refresh(); };
    const beforeUnload = (event: BeforeUnloadEvent) => {
      const current = session.readState();
      if (!current.pendingCount && !(current.memoryOnly && current.saving)) return;
      event.preventDefault(); event.returnValue = "";
    };
    const onStorage = (event: StorageEvent) => {
      if (event.key === offlineOwnerKey(artifactId) && !event.newValue) session.restrictSheetCopies();
    };
    if (kind === "spreadsheet" && !onlineOnly) window.addEventListener("storage", onStorage);
    window.addEventListener("online", online);
    window.addEventListener("beforeunload", beforeUnload);
    return () => {
      unsubscribe(); session.dispose();
      window.removeEventListener("storage", onStorage);
      window.removeEventListener("online", online);
      window.removeEventListener("beforeunload", beforeUnload);
    };
  }, [session, kind, artifactId, onlineOnly]);
  // The server advances the cursor on a live stream. Reconnecting every page
  // after every edit multiplies auth and presence traffic during a write burst.
  const ready = Boolean(state.committedSnapshot);
  useEffect(() => {
    // Mindmap already consumes this stream for projection hints and presence.
    const committed = session.readState().committedSnapshot;
    if (kind === "mindmap" || !ready || !committed) return;
    const source = openArtifactEvents(artifactId, committed.artifact.revision);
    if (onPresence) {
      source.addEventListener("presence", event => onPresence((event as MessageEvent<string>).data));
      source.addEventListener("error", () => onPresence(null));
    }
    source.addEventListener("revision", event => {
      try {
        const notice: unknown = JSON.parse((event as MessageEvent<string>).data);
        if (!notice || typeof notice !== "object" || !("artifactId" in notice) || notice.artifactId !== artifactId || !("revision" in notice) || typeof notice.revision !== "number" || !Number.isSafeInteger(notice.revision)) return;
        if (notice.revision > (session.readState().committedSnapshot?.artifact.revision ?? 0)) {
          if (kind === "spreadsheet" && onlineOnly) notifySpreadsheetRevision(artifactId);
          void session.refreshFromRevision(notice.revision);
        }
      } catch { /* Malformed stream data cannot change the canonical snapshot. */ }
    });
    return () => source.close();
  }, [session, kind, artifactId, ready, onPresence, onlineOnly]);
  useEffect(() => {
    if (!state.offline || !state.pendingCount) return;
    let stopped = false;
    let delay = 1_000;
    let timer: number | undefined;
    const retry = async () => {
      const current = session.readState();
      if (stopped || !current.pendingCount || current.conflicts) return;
      if (navigator.onLine !== false && !current.saving) await session.retry();
      delay = Math.min(delay * 2, 30_000);
      if (!stopped) timer = window.setTimeout(() => { void retry(); }, delay);
    };
    timer = window.setTimeout(() => { void retry(); }, delay);
    return () => { stopped = true; if (timer !== undefined) window.clearTimeout(timer); };
  }, [session, state.offline, state.pendingCount]);
  return { session, state };
}
