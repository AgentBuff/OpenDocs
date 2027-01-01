import { useLayoutEffect, useState } from "react";
import { openAuthenticatedEventStream, type EventStreamHandle } from "../auth/index.js";
import { acknowledgeDirectory, directoryGeneration } from "./directoryAccess.js";

const interrupted = new EventTarget();
const spreadsheetAccess = new EventTarget();
const spreadsheetRevisions = new EventTarget();

// A first write can claim a row without changing protectionVersion. A
// revision only requests a fresh policy, never grants access on its own.
export function notifySpreadsheetRevision(id: string) {
  spreadsheetRevisions.dispatchEvent(new Event(id));
}

export function watchSpreadsheetClaims(id: string, refresh: () => Promise<void>) {
  let disposed = false, queued = false, running = false;
  let timer: number | undefined;
  const schedule = () => {
    if (disposed || timer !== undefined) return;
    if (running) { queued = true; return; }
    timer = window.setTimeout(async () => {
      timer = undefined;
      running = true;
      try { await refresh(); }
      finally {
        running = false;
        if (queued) { queued = false; schedule(); }
      }
    }, 150);
  };
  spreadsheetRevisions.addEventListener(id, schedule);
  return () => {
    disposed = true;
    window.clearTimeout(timer);
    spreadsheetRevisions.removeEventListener(id, schedule);
  };
}


export type SpreadsheetAccessNotice = {
  role: "editor" | "viewer" | "owner"; protectionVersion: number; securityVersion: number;
};

export function readSpreadsheetAccess(id: string, event: Event): SpreadsheetAccessNotice | undefined {
  try {
    const value = JSON.parse((event as MessageEvent<string>).data);
    if (value?.artifactId === id && ["owner", "editor", "viewer"].includes(value.role) &&
      [value.protectionVersion, value.securityVersion].every(n => Number.isSafeInteger(n) && n >= 0)) {
      return { role: value.role, protectionVersion: value.protectionVersion, securityVersion: value.securityVersion };
    }
  } catch { /* A notice can request revalidation, never grant permissions. */ }
}

export function watchSpreadsheetAccess(id: string, refresh: (notice: SpreadsheetAccessNotice) => void) {
  const listener = (event: Event) => refresh((event as MessageEvent<SpreadsheetAccessNotice>).data);
  spreadsheetAccess.addEventListener(id, listener);
  return () => spreadsheetAccess.removeEventListener(id, listener);
}

/** A closed stream can mean lost access or a transient outage. Only /access decides. */
export function openArtifactEvents(id: string, revision: number): EventStreamHandle {
  const query = new URLSearchParams({ sinceRevision: String(revision) });
  const source = openAuthenticatedEventStream(
    `/api/artifacts/${encodeURIComponent(id)}/event-stream?${query}`,
  );
  source.addEventListener("spreadsheet-access", event => {
    const notice = readSpreadsheetAccess(id, event);
    if (!notice) return;
    spreadsheetAccess.dispatchEvent(new MessageEvent(id, { data: notice }));
  });
  source.addEventListener("error", () => interrupted.dispatchEvent(new Event(id)));
  return source;
}

// Apply role changes and watermark requirements before making the viewer visible.
export function useDirectoryVerification() {
  const [checked, setChecked] = useState(0);
  useLayoutEffect(() => acknowledgeDirectory(checked), [checked]);
  return setChecked;
}

export function retryDirectoryCheck() {
  interrupted.dispatchEvent(new Event("retry-directory"));
}

/** Keep permission checks independent of document revisions, edits and focus. */
export function watchFileAccess(id: string, read: (generation: number) => Promise<void>) {
  let disposed = false;
  let timer: number | undefined;
  let sequence = 0;
  const refresh = () => {
    if (disposed) return;
    window.clearTimeout(timer);
    const token = ++sequence;
    void read(directoryGeneration()).finally(() => {
      if (!disposed && sequence === token) timer = window.setTimeout(refresh, 15_000);
    });
  };
  const visible = () => { if (!document.hidden) refresh(); };
  // Keep the last stamp across revision-driven stream reconnections.
  let previous: SpreadsheetAccessNotice | undefined;
  const stopAccess = watchSpreadsheetAccess(id, notice => {
    if (!previous || previous.role !== notice.role || previous.securityVersion !== notice.securityVersion) refresh();
    previous = notice;
  });
  interrupted.addEventListener(id, refresh);
  interrupted.addEventListener("retry-directory", refresh);
  window.addEventListener("focus", refresh);
  window.addEventListener("online", refresh);
  document.addEventListener("visibilitychange", visible);
  refresh();
  return () => {
    disposed = true;
    window.clearTimeout(timer);
    stopAccess();
    interrupted.removeEventListener(id, refresh);
    interrupted.removeEventListener("retry-directory", refresh);
    window.removeEventListener("focus", refresh);
    window.removeEventListener("online", refresh);
    document.removeEventListener("visibilitychange", visible);
  };
}
