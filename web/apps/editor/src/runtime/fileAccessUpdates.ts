import { useLayoutEffect, useState } from "react";
import { openAuthenticatedEventStream, type EventStreamHandle } from "../auth/index.js";
import { acknowledgeDirectory, directoryGeneration } from "./directoryAccess.js";

const interrupted = new EventTarget();

/** A closed stream can mean lost access or a transient outage. Only /access decides. */
export function openArtifactEvents(id: string, revision: number): EventStreamHandle {
  const query = new URLSearchParams({ sinceRevision: String(revision) });
  const source = openAuthenticatedEventStream(
    `/api/artifacts/${encodeURIComponent(id)}/event-stream?${query}`,
  );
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
  interrupted.addEventListener(id, refresh);
  interrupted.addEventListener("retry-directory", refresh);
  window.addEventListener("focus", refresh);
  window.addEventListener("online", refresh);
  document.addEventListener("visibilitychange", visible);
  refresh();
  return () => {
    disposed = true;
    window.clearTimeout(timer);
    interrupted.removeEventListener(id, refresh);
    interrupted.removeEventListener("retry-directory", refresh);
    window.removeEventListener("focus", refresh);
    window.removeEventListener("online", refresh);
    document.removeEventListener("visibilitychange", visible);
  };
}
