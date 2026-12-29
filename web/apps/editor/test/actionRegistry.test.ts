import { describe, expect, it } from "vitest";

import { validateToolbar } from "@open-office/toolbar-core";
import { action, resolveShortcut, shortcutLabels } from "../src/actions/registry.js";
import type { ActionId } from "../src/actions/registry.js";
import { blockToolbarItems } from "../src/toolbar/items.js";

describe("editor action registry", () => {
  it("toolbar items resolve to registered capabilities", () => {
    for (const item of blockToolbarItems) {
      if (item.kind === "button" || item.kind === "toggle") {
        expect(item.action).toBeDefined();
        const actionId = item.action as ActionId;
        expect(action(actionId).id).toBe(actionId);
      }
    }
  });

  it("keeps the document descriptor tree within the shared toolbar contract", () => {
    expect(validateToolbar(blockToolbarItems)).toEqual([]);
  });

  it("uses physical punctuation keys across macOS and Ctrl layouts", () => {
    for (const mac of [true, false]) {
      const mod = mac ? { metaKey: true } : { ctrlKey: true };
      const resolve = (event: Parameters<typeof resolveShortcut>[0]) => resolveShortcut(event, mac);
      expect(resolve({ ...mod, key: "X", shiftKey: true })).toBe("strike");
      expect(resolve({ ...mod, key: "x" })).toBeNull();
      expect(resolve({ ...mod, key: ">", code: "Period", shiftKey: true })).toBe("superscript");
      expect(resolve({ ...mod, key: "<", code: "Comma", shiftKey: true })).toBe("subscript");
      expect(resolve({ altKey: true, key: mac ? "≥" : ".", code: "Period" })).toBe("increaseFontSize");
      expect(resolve({ altKey: true, key: mac ? "≤" : ",", code: "Comma" })).toBe("decreaseFontSize");
    }
  });

  it("ignores composition, AltGraph and extra modifiers", () => {
    const event = { key: ".", code: "Period", altKey: true };
    for (const extra of [
      { isComposing: true },
      { keyCode: 229 },
      { ctrlKey: true },
      { metaKey: true },
      { shiftKey: true },
    ])
      expect(resolveShortcut({ ...event, ...extra }, false)).toBeNull();
    expect(
      resolveShortcut(
        {
          key: "X",
          metaKey: true,
          ctrlKey: true,
          shiftKey: true,
        },
        true,
      ),
    ).toBeNull();
  });

  it("distinguishes Control and Command when adjusting paragraph indentation", () => {
    expect(resolveShortcut({ key: "M", metaKey: true }, true)).toBeNull();
    expect(resolveShortcut({ key: "M", ctrlKey: true, shiftKey: true }, true)).toBe("indentIncrease");
    expect(resolveShortcut({ key: "M", metaKey: true, shiftKey: true }, true)).toBe("indentDecrease");
    expect(resolveShortcut({ key: "m", ctrlKey: true }, false)).toBe("indentIncrease");
    expect(resolveShortcut({ key: "M", ctrlKey: true, shiftKey: true }, false)).toBe("indentDecrease");
    expect(shortcutLabels(action("indentIncrease"), true).shortcuts).toBe("Control+Shift+M");
    expect(shortcutLabels(action("indentIncrease"), false).shortcuts).toBe("Control+M");
  });

  it("routes all five alignment keys and their physical Option alternatives", () => {
    for (const [id, key, shiftKey, backup] of [
      ["alignLeft", "l", true, "L"], ["alignCenter", "e", false, "E"], ["alignRight", "r", true, "R"],
      ["alignJustify", "j", false, "J"], ["alignDistribute", "j", true, "D"],
    ] as const) {
      for (const mac of [true, false]) {
        expect(resolveShortcut({ key, shiftKey, metaKey: mac, ctrlKey: !mac }, mac)).toBe(id);
        expect(resolveShortcut({ key: "Dead", code: "Key" + backup, shiftKey: true, altKey: true }, mac)).toBe(id);
      }
    }
  });

  it("distinguishes list actions from italic, underline, and input method composition", () => {
    for (const [id, key] of [["bulletList", "I"], ["orderedList", "U"], ["todo", "Y"]] as const) {
      for (const mac of [true, false]) {
        const main = { key, shiftKey: true, metaKey: mac, ctrlKey: !mac };
        expect(resolveShortcut(main, mac)).toBe(id);
        expect(resolveShortcut({ ...main, shiftKey: false }, mac)).not.toBe(id);
        expect(resolveShortcut({ ...main, isComposing: true }, mac)).toBeNull();
        expect(resolveShortcut({ key: "Dead", code: "Key" + key, shiftKey: true, altKey: true }, mac)).toBe(id);
        expect(shortcutLabels(action(id), mac).shortcuts).toBe(
          (mac ? "Meta" : "Control") + "+Shift+" + key + " Alt+Shift+" + key,
        );
      }
    }
  });

  it("every shortcut has a visible action title", () => {
    for (const item of blockToolbarItems) {
      if (item.kind === "button" || item.kind === "toggle") {
        const registered = action(item.action as ActionId);
        if (registered.shortcut) expect(registered.title).not.toBe("");
      }
    }
  });

  it("registers document-wide selection for both Mod+A and the control-key alias", () => {
    expect(action("selectAll").shortcut).toBe("Mod+A");
    expect(action("selectAll").title).toBe("全选");
  });
});
