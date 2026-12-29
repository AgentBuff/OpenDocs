import { authFetch } from "../auth/index.js";
import { useCallback, useEffect, useRef, useState } from "react";
import { OpenOfficeSdk, type SemanticCommandInput } from "@open-office/sdk";
import type { PresentationSlideLock } from "@open-office/schema/api";
import { randomId } from "../api.js";
import { isOfflineTransportError, type OfflineArtifactSession } from "../runtime/offlineArtifactSession.js";

const sdk = new OpenOfficeSdk({ fetcher: authFetch });
const renewalMs = 4_000;
type Claim = { session: string; slideId: string; confirmed: number; flight?: Promise<boolean> };

// Locks protect in-progress edits. Navigation, selection and discussion are read-only.
export function useSlideEditing(
  artifactId: string, session: OfflineArtifactSession, current: string | null,
  locks: readonly PresentationSlideLock[], editingText: boolean, report: (message: string) => void,
) {
  const [field, setField] = useState<string | null>(null);
  const [gesture, setGesture] = useState<string | null>(null);
  const editing = !!current && (editingText || field === current || gesture === current);
  const held = useRef<Claim>();
  const active = useRef<string | null>(null);
  const idle = useRef<number>();
  const remote = useRef(locks);
  remote.current = locks;
  active.current = editing ? current : null;

  const release = useCallback(() => {
    window.clearTimeout(idle.current);
    const claim = held.current;
    held.current = undefined;
    if (!claim) return;
    const remove = () => sdk.setPresentationSlideLock(artifactId, claim.session, null).catch(() => undefined);
    if (claim.flight) void claim.flight.then(remove);
    else void remove();
  }, [artifactId]);

  const releaseIfIdle = useCallback(() => {
    window.clearTimeout(idle.current);
    idle.current = window.setTimeout(function check() {
      if (!held.current || active.current === held.current.slideId) return;
      const state = session.readState();
      if (state.saving && !state.offline) idle.current = window.setTimeout(check, 400);
      else release();
    }, 500);
  }, [session, release]);

  const claim = useCallback((slideId: string): Promise<boolean> => {
    const state = session.readState();
    const payload = state.committedSnapshot?.artifact.payload;
    if (state.offline || payload?.kind !== "presentation" || !payload.data.slides.some(s => s.id === slideId)) {
      // Offline drafts are rechecked under the server write lock on replay.
      return Promise.resolve(true);
    }
    if (held.current?.slideId !== slideId) {
      release();
      held.current = { session: randomId(), slideId, confirmed: 0 };
    }
    const entry = held.current;
    if (entry.flight) return entry.flight;
    if (Date.now() - entry.confirmed < renewalMs - 500) return Promise.resolve(true);
    entry.flight = sdk.setPresentationSlideLock(artifactId, entry.session, slideId).then(() => {
      entry.confirmed = Date.now();
      return true;
    }, (error: unknown) => {
      entry.confirmed = 0;
      if (isOfflineTransportError(error)) return true;
      if (entry === held.current) report(error instanceof Error ? error.message : "未能锁定当前页");
      return false;
    }).finally(() => { entry.flight = undefined; });
    return entry.flight;
  }, [artifactId, release, report, session]);

  useEffect(() => {
    if (!editing || !current) { releaseIfIdle(); return; }
    const renew = () => { void claim(current); };
    renew();
    const timer = window.setInterval(renew, renewalMs);
    window.addEventListener("pageshow", renew);
    return () => {
      window.clearInterval(timer);
      window.removeEventListener("pageshow", renew);
    };
  }, [claim, current, editing, releaseIfIdle]);
  useEffect(() => {
    window.addEventListener("pagehide", release);
    return () => { window.removeEventListener("pagehide", release); release(); };
  }, [release]);

  const beginEditing = useCallback(async (slideId: string) => {
    const granted = await claim(slideId);
    releaseIfIdle();
    return granted;
  }, [claim, releaseIfIdle]);

  const maySubmit = useCallback(async (commands: readonly SemanticCommandInput[]) => {
    const pages = new Set(commands.flatMap(({ payload }) => typeof payload.slideId === "string" ? [payload.slideId] : []));
    const global = commands.some(c => /^presentation\.(setPageSpec|setTheme|(?:create|update|delete)(?:Layout|Master))$/.test(c.typeId));
    const blocked = remote.current.find(l => !l.mine && (global || pages.has(l.slideId)));
    if (blocked) {
      report((blocked.displayName || blocked.actorId) + " 正在编辑该页，请稍后重试");
      return false;
    }
    // The server also checks the complete candidate for multi-page actions.
    if (pages.size !== 1) return true;
    const [id] = pages;
    if (!id || (active.current && active.current !== id)) return true;
    return beginEditing(id);
  }, [beginEditing, report]);

  return { beginEditing, maySubmit, setField, setGesture };
}
