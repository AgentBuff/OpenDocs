import { useEffect, useRef } from "react";
import { request } from "../api.js";
import type { OfflineArtifactSession } from "../runtime/offlineArtifactSession.js";
import type { StudioConnection } from "../studioBridge.js";

interface InputState {
  ready: boolean;
  editing: boolean;
  beforeSave?: () => Promise<unknown>;
}

// Grid and graph editors use their own WASM transaction queues. Only acknowledge a
// revision after both the editor and the server agree on the same snapshot.
export function useStudioSession(
  studio: StudioConnection | undefined,
  session: OfflineArtifactSession,
  input: InputState,
) {
  const current = useRef(input);
  current.current = input;
  const state = session.readState();
  useEffect(() => {
    if (!studio) return;
    if (input.ready) studio.port.postMessage({ type: "loaded" });
    else if (!state.loading && !state.snapshot && state.error)
      studio.port.postMessage({ type: "failed", message: state.error });
  }, [studio, input.ready, state.loading, state.snapshot, state.error]);

  useEffect(() => {
    if (!studio) return;
    const { port, id } = studio;
    const metadata = () => request<{ version: number }>("/api/artifacts/" + id, { cache: "no-store" });
    let active = true;
    let checking = false;
    const timer = window.setInterval(async () => {
      if (checking || !navigator.onLine || !current.current.ready || current.current.editing) return;
      checking = true;
      try {
        const remote = await metadata();
        const s = session.readState();
        if (
          active &&
          !current.current.editing &&
          !s.saving &&
          !s.pendingCount &&
          !s.conflicts &&
          remote.version > (s.committedSnapshot?.artifact.revision ?? 0)
        ) {
          await session.refresh();
        }
      } catch {
        /* The host revokes the port on access failure. */
      } finally {
        checking = false;
      }
    }, 2500);
    port.onmessage = async ({ data, ports }) => {
      const reply = ports[0];
      if (!reply) return;
      try {
        if (data.type !== "flush") throw new Error("此文件不支持正文修订");
        if (!navigator.onLine) throw new Error("网络不可用，无法保存到文件库");
        if (document.activeElement instanceof HTMLElement) document.activeElement.blur();
        const deadline = Date.now() + 6000;
        await current.current.beforeSave?.();
        while (active && current.current.editing && Date.now() < deadline)
          await new Promise((resolve) => window.setTimeout(resolve, 50));
        // Blur can already have submitted and failed before this poll. A
        // host flush must not resend a rejected change or acknowledge it.
        const pending = session.readState();
        if (!active || !current.current.ready || current.current.editing || pending.conflicts ||
            (pending.error && !pending.offline)) {
          throw new Error(pending.error || "编辑尚未完成，请检查同步状态后重试");
        }
        await session.retry();
        const remote = await metadata();
        const s = session.readState();
        if (
          !active ||
          !current.current.ready ||
          current.current.editing ||
          s.loading ||
          s.error ||
          s.offline ||
          s.saving ||
          s.conflicts ||
          s.pendingCount ||
          !navigator.onLine ||
          s.snapshot?.artifact.revision !== remote.version ||
          s.committedSnapshot?.artifact.revision !== remote.version
        ) {
          throw new Error(s.error || "编辑尚未完成或文件已更新，请检查同步状态后重试");
        }
        reply.postMessage({ revision: remote.version });
      } catch (error) {
        reply.postMessage({ error: error instanceof Error ? error.message : "同步失败" });
      } finally {
        reply.close();
      }
    };
    return () => {
      active = false;
      window.clearInterval(timer);
      port.onmessage = null;
    };
  }, [studio, session]);
}
