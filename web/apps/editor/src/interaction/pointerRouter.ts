import type { PointerEvent as ReactPointerEvent } from "react";

import type { InteractionStore } from "./interactionStore.js";

/**
 * Routes editor-surface pointer transitions that do not belong to a block
 * behavior. It never prevents native editing events: a text/table/image
 * behavior receives the same event afterwards and may claim it explicitly.
 */
export function routeEditorPointerDown(event: ReactPointerEvent<HTMLElement>, interaction: InteractionStore): void {
  const target = event.target;
  if (!(target instanceof Element)) return;
  // React portals bubble through their logical block parent. Menu presses
  // outside the actual page DOM must retain the selection they operate on.
  if (!event.currentTarget.contains(target)) return;
  // Floating chrome — a table or image toolbar menu, a colour palette — is
  // portalled out of the block it belongs to, so it is not a DOM descendant of
  // `.block-table-wrap` / `.block-image`. A press on it still belongs to the
  // current selection: clearing here unmounted the very control being pressed,
  // so its click never fired and the command was silently dropped.
  if (target.closest(".oo-overlay") !== null) return;
  const current = interaction.getSnapshot();
  if (current.kind === "document" && event.button === 0) {
    interaction.clear();
    return;
  }
  if (current.kind === "object" && target.closest(".block-shape-card")
    && target.closest<HTMLElement>("[data-block-id]")?.dataset.blockId === current.blockId) return;
  if (current.kind === "object" && !target.closest(".block-image, .block-attachment")) {
    interaction.clear();
    return;
  }
  if (current.kind === "table" && !target.closest(".block-table-wrap")) interaction.clear();
}
