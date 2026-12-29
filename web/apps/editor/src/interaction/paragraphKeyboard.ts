import { scalarBoundaryAtOffset, scalarOffsetWithin, selectionText } from "../utils/blockSelection.js";
import { adjacentOffset } from "./adjacentOffset.js";

const surface = ".block-row__content[contenteditable]";
function host(node: Node | null) {
  return (node instanceof Element ? node : node?.parentElement)?.closest<HTMLElement>(surface);
}

/** Native Shift+Left/Right stops at the contenteditable boundary. Let the
 * browser handle movement within one host, and preserve the original anchor
 * when the moving end crosses, contracts or returns to that host. */
export function extendParagraphSelection(target: Element, backward: boolean): boolean {
  const selection = target.ownerDocument.getSelection();
  if (!selection?.anchorNode || !selection.focusNode) return false;
  const anchor = host(selection.anchorNode);
  const current = host(selection.focusNode);
  const stage = anchor?.closest(".block-editor__stage");
  if (!stage || !anchor || !current || !stage.contains(current) ||
      !anchor.contains(target) || !anchor.isContentEditable || !current.isContentEditable) return false;

  const offset = scalarOffsetWithin(current, selection.focusNode, selection.focusOffset);
  const length = scalarOffsetWithin(current, current, current.childNodes.length);
  let next = current;
  let end: number;
  if (backward ? offset === 0 : offset === length) {
    // Never jump an unmounted row or a protected/atomic editing surface.
    const rows = Array.from(stage.querySelectorAll<HTMLElement>(".block-row, [data-virtual-mounted='false']"));
    const row = current.closest<HTMLElement>(".block-row");
    if (!row) return false;
    const sibling = rows[rows.indexOf(row) + (backward ? -1 : 1)];
    const neighbour = sibling?.querySelector<HTMLElement>(surface);
    if (!neighbour?.isContentEditable || neighbour.hasAttribute("data-edit-grant") ||
        neighbour.closest(".block-row") !== sibling) return anchor !== current;
    next = neighbour;
    end = backward ? scalarOffsetWithin(next, next, next.childNodes.length) : 0;
  } else {
    if (anchor === current) return false;
    end = adjacentOffset(selectionText(current), offset, backward);
  }
  const focus = scalarBoundaryAtOffset(next, end);
  if (!focus) return false;
  selection.setBaseAndExtent(selection.anchorNode, selection.anchorOffset, focus.node, focus.offset);
  next.scrollIntoView({ block: "nearest", inline: "nearest" });
  return true;
}
