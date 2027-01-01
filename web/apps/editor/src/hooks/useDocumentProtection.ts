import { accountStorage } from "../auth/accountStorage.js";
import { useCallback, useEffect, useState } from "react";
import { api, type DocumentProtection, type DocumentProtectionUpdate } from "../api.js";

function cachedPolicy(id: string): DocumentProtection | null {
  try {
    const value = JSON.parse(accountStorage().getItem("oo:doc-protection:" + id) ?? "null");
    if (
      Number.isSafeInteger(value?.version) &&
      value.version >= 0 &&
      ["readOnly", "controlsOnly", "commentsOnly", "suggestionsOnly", "off"].includes(value.mode)
    ) {
      return { version: value.version, mode: value.mode };
    }
  } catch {
    /* Offline storage may be disabled. */
  }
  return null;
}

// Protection changes do not create a content revision or an outbox transaction.
export function useDocumentProtection(id: string) {
  const [state, setState] = useState<{ id: string; policy: DocumentProtection | null; offline: boolean }>();
  const accept = useCallback(
    (policy: DocumentProtection) => {
      setState((old) =>
        old?.id === id && old.policy && (old.policy.version > policy.version || (old.policy.version === policy.version && JSON.stringify(old.policy.editableBlocks) === JSON.stringify(policy.editableBlocks)))
          ? old.offline
            ? { ...old, offline: false }
            : old
          : { id, policy, offline: false },
      );
    },
    [id],
  );
  const policy = state?.id === id ? state.policy : null;

  useEffect(() => {
    if (!policy || state?.offline) return;
    try {
      if ((cachedPolicy(id)?.version ?? -1) < policy.version) {
        accountStorage().setItem("oo:doc-protection:" + id, JSON.stringify({ version: policy.version, mode: policy.mode }));
      }
    } catch {
      /* Server authorization still applies. */
    }
  }, [id, policy, state?.offline]);

  useEffect(() => {
    let active: AbortController | undefined;
    const refresh = async () => {
      if (active) return;
      const controller = new AbortController();
      active = controller;
      const timeout = window.setTimeout(() => controller.abort(), 8000);
      try {
        const result = await api.documentProtection(id, undefined, controller.signal);
        if (active) accept(result);
      } catch {
        if (active)
          setState((old) =>
            old?.id === id && old.offline
              ? old
              : {
                  id,
                  policy: old?.id === id ? old.policy : cachedPolicy(id),
                  offline: true,
                },
          );
      } finally {
        window.clearTimeout(timeout);
        active = undefined;
      }
    };
    void refresh();
    const visible = () => {
      if (!document.hidden) void refresh();
    };
    const timer = window.setInterval(visible, 2000);
    window.addEventListener("focus", visible);
    window.addEventListener("online", refresh);
    document.addEventListener("visibilitychange", visible);
    return () => {
      active?.abort();
      active = undefined;
      window.clearInterval(timer);
      window.removeEventListener("focus", visible);
      window.removeEventListener("online", refresh);
      document.removeEventListener("visibilitychange", visible);
    };
  }, [id, accept]);

  const update = async (request: DocumentProtectionUpdate) => {
    accept(await api.documentProtection(id, request));
  };
  return { policy, offline: state?.id === id && state.offline, update };
}
