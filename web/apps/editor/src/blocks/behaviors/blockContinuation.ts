import { flushSync } from "react-dom";
import type { DocumentBlock } from "@open-office/schema/artifact";
import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import { galleryLayout } from "../../toolbar/paragraphCommands.js";
import { restoreBlockTextSelection } from "../../utils/blockSelection.js";

function plainBody(block: DocumentBlock) {
  return (
    block.kind.type === "paragraph" &&
    !block.presentation.list &&
    !block.presentation.namedStyle
  );
}

/** Activate before looking for a DOM node so virtualized siblings are mounted too. */
function focusSurface(id: string, code: boolean, offset: number) {
  const row = document.querySelector<HTMLElement>(
    `[data-block-id="${CSS.escape(id)}"]`,
  );
  const surface = row?.querySelector<HTMLElement>(
    code
      ? ".code-block__textarea"
      : '.block-row__content[contenteditable="true"]',
  );
  if (!surface || surface.closest("[data-block-id]") !== row) return;
  surface.focus();
  if (!code)
    restoreBlockTextSelection([{ blockId: id, start: offset, end: offset }]);
}

/** The model has no artificial trailing paragraph. Insert only on an explicit
 * continuation gesture, at the same depth as the source. Arrow navigation
 * can also enter existing text, while an explicit new line never overwrites it. */
export function continueAfterBlock(
  session: BlockSessionApi,
  id: string,
  mode: "line" | "down" | "paper" = "line",
) {
  if (session.state.editingLocked) return;
  const store = session.projection;
  const block = store.getBlock(id);
  const loc = store.findLocation(id);
  if (!block || !loc) return;
  const siblings = loc.parentId
    ? store.getBlock(loc.parentId)?.children
    : store.getStructureSnapshot().root;
  const next = siblings?.[loc.index + 1];
  const sibling = next ? store.getBlock(next) : null;
  const atEnd = mode === "paper" && plainBody(block) && !block.children.length;
  const reuse =
    sibling &&
    plainBody(sibling) &&
    !sibling.presentation.pageBreakBefore &&
    (mode === "down" || !sibling.content?.text);
  let target: string | null = atEnd ? id : reuse ? sibling.id : null;
  flushSync(() => {
    if (!target) {
      const body = { type: "paragraph" } as const;
      target = session.insertAfter(id, body, galleryLayout(body));
    }
    if (target) session.setActiveBlock(target);
  });
  if (target)
    focusSurface(
      target,
      false,
      atEnd ? Array.from(block.content?.text ?? "").length : 0,
    );
}

export function insertCodeAndFocus(session: BlockSessionApi, id: string) {
  if (session.state.editingLocked) return;
  let target: string | null = null;
  flushSync(() => {
    target = session.insertAfter(id, { type: "code" });
    if (target) session.setActiveBlock(target);
  });
  if (target) focusSurface(target, true, 0);
}
