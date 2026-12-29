import { test } from "@playwright/test";

/** Record only after the effect has been asserted. A failed test contributes no evidence. */
export function checkedControl(editor: string, area: string, label: string) {
  test.info().annotations.push({ type: "toolbar-check", description: JSON.stringify([editor, area, label]) });
}

/** A disabled control was exercised and the test verified the change was blocked. */
export function checkedGuard(editor: string, area: string, label: string) {
  test.info().annotations.push({ type: "toolbar-guard", description: JSON.stringify([editor, area, label]) });
}
