import type { BlockBehavior } from "../registry.js";
import { createObjectKeyboardBehavior } from "./objectKeyboardBehavior.js";

/**
 * Images and attachments share atomic object navigation and deletion.
 * The renderer only renders a selected frame; root keyboard routing invokes
 * this behavior for the active object selection.
 */
export const objectBehavior: BlockBehavior = {
  selection: "object",
  keyboard(event, context) {
    createObjectKeyboardBehavior(context.blockId, context.session)(event);
  },
};
