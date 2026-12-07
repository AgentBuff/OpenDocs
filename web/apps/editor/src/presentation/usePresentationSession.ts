import { useCallback, useEffect, useMemo, useRef, useState } from "react";

import { OpenOfficeSdk, type SemanticCommandInput } from "@open-office/sdk";
import type {
  ArtifactTransactionHistoryState,
  PresentationDeckProjection,
  PresentationPresenceParticipant,
  PresentationSlideOutlineItem,
  PresentationSlideProjection,
} from "@open-office/schema/api";

import { projectOfflinePresentation } from "./projectOfflinePresentation.js";
import { useOfflineArtifactSession } from "../hooks/useOfflineArtifactSession.js";
import { useArtifactCapabilities } from "../hooks/useArtifactCapabilities.js";

const sdk = new OpenOfficeSdk();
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
) {
  const { session: offlineSession, state: offlineState } = useOfflineArtifactSession(artifactId, "presentation", ACTOR_ID);
  const [activeSlideId, setActiveSlideId] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [externalSaving, setSaving] = useState(false);
  const saving = externalSaving || offlineState.saving;
  const { availableCapabilities, capabilitiesLoaded } = useArtifactCapabilities("presentation");
  const data = useMemo(() => offlineState.snapshot ? projectOfflinePresentation(offlineState.snapshot, { canUndo: offlineState.canUndo || offlineState.canUndoPending, canRedo: offlineState.canRedo || offlineState.canRedoPending }, undefined, activeSlideId) : null, [offlineState.snapshot, offlineState.canUndo, offlineState.canRedo, offlineState.canUndoPending, offlineState.canRedoPending, activeSlideId]);
  const thumbnailDirtyIds = useMemo(() => data?.slides.map(slide => slide.slideId) ?? [], [data]);
  const [remotePresence, setRemotePresence] = useState<readonly PresentationPresenceParticipant[]>([]);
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
    const read = () => {
      void sdk.presentationPresence(artifactId).then((page) => {
        if (!disposed) {
          setRemotePresence(page.participants.filter(
            (participant) => participant.sessionId !== presenceSessionId.current,
          ));
        }
      }).catch(() => undefined);
    };
    read();
    const timer = window.setInterval(read, 2_000);
    return () => {
      disposed = true;
      window.clearInterval(timer);
    };
  }, [artifactId]);

  useEffect(() => { if (data && !data.slides.some(slide => slide.slideId === activeSlideId)) setActiveSlideId(data.activeSlide?.slideId ?? null); }, [data, activeSlideId]);

  const refresh = useCallback(async (preferredSlideId?: string | null) => {
    if (preferredSlideId !== undefined) setActiveSlideId(preferredSlideId);
    if (offlineSession.readState().snapshot) return;
    await offlineSession.open();
  }, [offlineSession]);

  const submit = useCallback(async (
    commands: readonly SemanticCommandInput[],
    origin: PresentationTransactionOrigin = "local",
    preferredSlideId?: string | null,
  ) => {
    if (!offlineSession.readState().snapshot || commands.length === 0) return false;
    setError(null);
    const accepted = await offlineSession.submit(commands, origin);
    if (accepted && preferredSlideId !== undefined) setActiveSlideId(preferredSlideId);
    return accepted;
  }, [offlineSession]);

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
