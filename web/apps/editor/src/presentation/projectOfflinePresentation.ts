import type { ArtifactTransactionHistoryState } from "@open-office/schema/api";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import type { PresentationStudioData } from "./usePresentationSession.js";
import { presentationSlideOrder } from "./presentationGeometry.js";
import { nextActiveSlideId } from "./loadPresentationOutline.js";

/** Read-only UI projection of the canonical engine snapshot; no commands execute here. */
export function projectOfflinePresentation(snapshot: SnapshotEnvelope, history: ArtifactTransactionHistoryState, preferredSlideId: string | null | undefined, activeSlideId: string | null): PresentationStudioData {
  if (snapshot.artifact.payload.kind !== "presentation") throw new Error("此文件不是演示文稿");
  const model = snapshot.artifact.payload.data;
  const ordered = presentationSlideOrder(model.slides);
  const slides = ordered.map(slide => ({ slideId: slide.id, orderKey: slide.orderKey, name: slide.name, layoutId: slide.layoutId, nodeCount: slide.nodes.length, timelineEntryCount: slide.timeline.entries.length, hasNotes: Boolean(slide.notes) }));
  const selectedId = nextActiveSlideId(slides, preferredSlideId, activeSlideId);
  const selected = model.slides.find(slide => slide.id === selectedId);
  const projectSlide = (slide: typeof model.slides[number]) => ({ slideId: slide.id, orderKey: slide.orderKey, name: slide.name, layoutId: slide.layoutId, background: slide.background, transition: slide.transition, notes: slide.notes, nodes: slide.nodes, assetIds: model.assets.map(asset => asset.assetId), timeline: slide.timeline });
  return {
    revision: snapshot.artifact.revision,
    history,
    deck: {
      pageSpec: model.pageSpec,
      themeId: model.theme.id, themeName: model.theme.name,
      slideCount: model.slides.length, masterCount: model.masters.length, layoutCount: model.layouts.length, assetCount: model.assets.length,
      masters: model.masters.map(master => ({ id: master.id, name: master.name, placeholderCount: master.placeholders.length, master })),
      layouts: model.layouts.map(layout => ({ id: layout.id, masterId: layout.masterId, name: layout.name, placeholderCount: layout.placeholders.length, layout })),
    },
    slides,
    activeSlide: selected ? projectSlide(selected) : null,
    thumbnailSlides: ordered.map(projectSlide),
  };
}
