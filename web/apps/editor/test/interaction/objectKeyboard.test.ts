// @vitest-environment jsdom
import { afterEach, expect, it, vi } from "vitest";
import type { KeyboardEvent } from "react";
import type { DocumentBlock } from "@open-office/schema/artifact";
import type { BlockSessionApi } from "../../src/hooks/useBlockSession.js";
import type { BlockRegistry } from "../../src/blocks/registry.js";
import { objectBehavior } from "../../src/blocks/behaviors/objectBehavior.js";
import { InteractionStore } from "../../src/interaction/interactionStore.js";
import { routeEditorKeyDown } from "../../src/interaction/keyboardRouter.js";

afterEach(() => { document.body.replaceChildren(); });

function setup() {
  const row = document.createElement("div"); row.dataset.blockId = "image";
  const frame = document.createElement("figure"); row.append(frame); document.body.append(row);
  const block = { id: "image", kind: { type: "image" }, content: null } as DocumentBlock;
  const interaction = new InteractionStore(); interaction.select({ kind: "object", blockId: "image", objectType: "image" });
  const deleteBlock = vi.fn();
  const session = { state: { editingLocked: false }, projection: { getBlock: () => block }, deleteBlock } as unknown as BlockSessionApi;
  const registry = { resolve: () => ({ behavior: objectBehavior }) } as unknown as BlockRegistry;
  const press = (key: string, target: Element = frame, native: Partial<globalThis.KeyboardEvent> = {}) => {
    const event = { key, target, defaultPrevented: false, altKey: false, ctrlKey: false, metaKey: false, nativeEvent: { isComposing: false, keyCode: 0, ...native }, preventDefault: vi.fn() } as unknown as KeyboardEvent<HTMLElement>;
    routeEditorKeyDown(event, { interaction, registry, session });
    return event;
  };
  return { frame, interaction, session, deleteBlock, press };
}

for (const key of ["Delete", "Backspace"]) {
  it(`${key} deletes only an already selected object`, () => {
    const { interaction, deleteBlock, press } = setup();
    interaction.clear(); expect(press(key).preventDefault).not.toHaveBeenCalled(); expect(deleteBlock).not.toHaveBeenCalled();
    interaction.select({ kind: "object", blockId: "another", objectType: "image" });
    press(key); expect(deleteBlock).not.toHaveBeenCalled();
    interaction.select({ kind: "object", blockId: "image", objectType: "image" });
    expect(press(key).preventDefault).toHaveBeenCalledOnce(); expect(deleteBlock).toHaveBeenCalledWith("image");
  });
  it(`${key} preserves input fields, native editable content, IME and editing locks`, () => {
    const { frame, session, deleteBlock, press } = setup();
    for (const tag of ["input", "textarea", "select", "div"]) {
      const target = document.createElement(tag);
      if (tag === "div") target.setAttribute("contenteditable", "plaintext-only");
      frame.append(target);
      expect(press(key, target).preventDefault).not.toHaveBeenCalled();
    }
    expect(press(key, frame, { isComposing: true }).preventDefault).not.toHaveBeenCalled();
    expect(press(key, frame, { keyCode: 229 }).preventDefault).not.toHaveBeenCalled();
    session.state.editingLocked = true;
    expect(press(key).preventDefault).not.toHaveBeenCalled(); expect(deleteBlock).not.toHaveBeenCalled();
  });
}
