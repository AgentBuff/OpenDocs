import { authFetch } from "../auth/index.js";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";

import { OpenOfficeSdk, type SemanticCommandInput } from "@open-office/sdk";
import type {
  ArtifactTransactionHistoryState,
  PresentationDeckProjection,
  PresentationPresenceParticipant,
  PresentationSlideLock,
  PresentationSlideOutlineItem,
  PresentationSlideProjection,
} from "@open-office/schema/api";

import { useSlideEditing } from "./useSlideEditing.js";
import { projectOfflinePresentation } from "./projectOfflinePresentation.js";
import { useOfflineArtifactSession } from "../hooks/useOfflineArtifactSession.js";
import { useArtifactCapabilities } from "../hooks/useArtifactCapabilities.js";

const sdk = new OpenOfficeSdk({ fetcher: authFetch });
const ACTOR_ID = "presentation-web";

export type PresentationStudioData = {
  deck: PresentationDeckProjection;
  slides: PresentationSlideOutlineItem[];
  activeSlide: PresentationSlideProjection | null;
  thumbnailSlides: PresentationSlideProjection[];
  history: ArtifactTransactionHistoryState;
  revision: number;
};

export type PresentationTransactionOrigin = "local" | "undo" | "redo";

export type PresentationSubmit = (
  commands: readonly SemanticCommandInput[],
  origin?: PresentationTransactionOrigin,
  preferredSlideId?: string | null,
) => Promise<boolean>;

export function presentationErrorMessage(reason: unknown) {
  return reason instanceof Error ? reason.message : String(reason);
}

export function usePresentationSession(
  artifactId: string,
  selectedNodeIds: readonly string[],
  editingText = false,
) {
  const { session: offlineSession, state: offlineState } = useOfflineArtifactSession(artifactId, "presentation", ACTOR_ID);
  const [activeSlideId, setActiveSlideId] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [externalSaving, setSaving] = useState(false);
  // Lock acquisition and local WASM execution both precede offlineState.saving.
  // Keep commands disabled until the next insertion can use the updated slide.
  const [submitting, setSubmitting] = useState(false);
  const saving = submitting || externalSaving || offlineState.saving;
  const { availableCapabilities, capabilitiesLoaded } = useArtifactCapabilities("presentation");
  const data = useMemo(() => offlineState.snapshot ? projectOfflinePresentation(offlineState.snapshot, { canUndo: offlineState.canUndo || offlineState.canUndoPending, canRedo: offlineState.canRedo || offlineState.canRedoPending }, undefined, activeSlideId) : null, [offlineState.snapshot, offlineState.canUndo, offlineState.canRedo, offlineState.canUndoPending, offlineState.canRedoPending, activeSlideId]);
  const thumbnailDirtyIds = useMemo(() => data?.slides.map(slide => slide.slideId) ?? [], [data]);
  const [remotePresence, setRemotePresence] = useState<readonly PresentationPresenceParticipant[]>([]);
  const [slideLocks, setSlideLocks] = useState<readonly PresentationSlideLock[]>([]);
  const { beginEditing, maySubmit, setField, setGesture } = useSlideEditing(
    artifactId, offlineSession, activeSlideId, slideLocks, editingText, setError,
  );
  const presenceSessionId = useRef(createPresenceSessionId());
  const presenceCursor = useRef<{ x: number; y: number } | undefined>(undefined);
  const presenceState = useRef<{ slideId: string | null; selectedNodeIds: readonly string[] }>({
    slideId: null,
    selectedNodeIds: [],
  });
  const presenceTimer = useRef<number | null>(null);

  presenceState.current = { slideId: activeSlideId, selectedNodeIds };

  const publishPresence = useCallback(() => {
    if (presenceTimer.current !== null) window.clearTimeout(presenceTimer.current);
    presenceTimer.current = window.setTimeout(() => {
      presenceTimer.current = null;
      const current = presenceState.current;
      void sdk.updatePresentationPresence(artifactId, presenceSessionId.current, {
        ...(current.slideId ? { slideId: current.slideId } : {}),
        selectedNodeIds: [...current.selectedNodeIds],
        ...(presenceCursor.current ? { cursor: presenceCursor.current } : {}),
      }).catch(() => undefined);
    }, 100);
  }, [artifactId]);

  useEffect(() => {
    publishPresence();
    return () => {
      if (presenceTimer.current !== null) window.clearTimeout(presenceTimer.current);
    };
  }, [activeSlideId, publishPresence, selectedNodeIds]);

  useEffect(() => {
    let disposed = false;
    let sequence = 0;
    const read = () => {
      const number = ++sequence;
      void sdk.presentationPresence(artifactId).then((page) => {
        if (!disposed && number === sequence) {
          setSlideLocks(page.slideLocks);
          setRemotePresence(page.participants.filter(
            (participant) => participant.sessionId !== presenceSessionId.current,
          ));
        }
      }).catch(() => undefined);
    };
    read();
    window.addEventListener("focus", read);
    const timer = window.setInterval(read, 1_500);
    return () => {
      disposed = true;
      window.removeEventListener("focus", read);
      window.clearInterval(timer);
    };
  }, [artifactId]);

  useEffect(() => { if (data && !data.slides.some(slide => slide.slideId === activeSlideId)) setActiveSlideId(data.activeSlide?.slideId ?? null); }, [data, activeSlideId]);

  const refresh = useCallback(async (preferredSlideId?: string | null) => {
    if (preferredSlideId !== undefined) setActiveSlideId(preferredSlideId);
    if (offlineSession.readState().snapshot) {
      // Navigation uses the immutable local deck. Explicit refresh and restore
      // must fetch server changes even with an already loaded snapshot.
      if (preferredSlideId === undefined) await offlineSession.refresh();
      return;
    }
    await offlineSession.open();
  }, [offlineSession]);

  // Slide lock acquisition precedes the transaction queue. A host save must await both.
  const commandsInFlight = useRef(new Set<Promise<boolean>>());
  const waitForCommands = useCallback(async () => {
    const results = await Promise.all(commandsInFlight.current);
    if (results.includes(false)) throw new Error("幻灯片更改未能提交，请检查当前页");
  }, []);
  const submit = useCallback((
    commands: readonly SemanticCommandInput[],
    origin: PresentationTransactionOrigin = "local",
    preferredSlideId?: string | null,
  ) => {
    const commit = async () => {
      if (!offlineSession.readState().snapshot || commands.length === 0) return false;
      setError(null);
      if (origin === "local" && !await maySubmit(commands)) return false;
      const accepted = await offlineSession.submit(commands, origin);
      if (accepted && preferredSlideId !== undefined) setActiveSlideId(preferredSlideId);
      return accepted;
    };
    const task = commit();
    commandsInFlight.current.add(task);
    setSubmitting(true);
    return task.finally(() => {
      commandsInFlight.current.delete(task);
      if (!commandsInFlight.current.size) setSubmitting(false);
    });
  }, [offlineSession, maySubmit]);

  const submitHistory = useCallback((action: "undo" | "redo") => {
    if (!availableCapabilities.has("presentation.history") || saving) return;
    void offlineSession.submitHistory(action);
  }, [availableCapabilities, saving, offlineSession]);

  const updatePresenceCursor = useCallback((cursor: { x: number; y: number }) => {
    const previous = presenceCursor.current;
    if (previous && Math.abs(previous.x - cursor.x) < 4 && Math.abs(previous.y - cursor.y) < 4) {
      return;
    }
    presenceCursor.current = cursor;
    publishPresence();
  }, [publishPresence]);

  return {
    waitForCommands,
    data,
    activeSlideId,
    error: error ?? offlineState.error,
    saving,
    offlineSession,
    offlineState,
    availableCapabilities,
    capabilitiesLoaded,
    thumbnailDirtyIds,
    remotePresence,
    slideLocks,
    beginEditing,
    setField,
    setGesture,
    refresh,
    submit,
    submitHistory,
    setError,
    setSaving,
    updatePresenceCursor,
  };
}

function createPresenceSessionId(): string {
  return typeof crypto !== "undefined" && "randomUUID" in crypto
    ? crypto.randomUUID()
    : `presentation-${Date.now()}-${Math.random().toString(36).slice(2)}`;
}
