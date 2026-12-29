import { useEffect, useRef } from "react";
import { api } from "../api.js";

/** One visible opening, independent of re-renders, revision polling or reconnects. */
export function useArtifactVisit(id: string, ready: boolean) {
  const sent = useRef<string | null>(null);
  useEffect(() => {
    if (!ready || sent.current === id) return;
    const record = () => {
      if (document.hidden || sent.current === id || !globalThis.crypto?.randomUUID) return;
      sent.current = id;
      // Only owners can opt in. Never queue offline visits or delay loading a document.
      void api.recordView(id, crypto.randomUUID()).catch(() => undefined);
    };
    record();
    document.addEventListener("visibilitychange", record);
    return () => document.removeEventListener("visibilitychange", record);
  }, [id, ready]);
}
