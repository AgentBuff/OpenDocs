// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it } from "vitest";

import type { DocumentSearchMatch } from "@open-office/document-engine";

import {
  SEARCH_CURRENT_HIGHLIGHT,
  SEARCH_HIT_HIGHLIGHT,
  clearSearchHighlights,
  paintSearchHighlights,
  resolveMatchElement,
} from "../src/chrome/documentSearchHighlight.js";

interface FakeHighlight {
  ranges: Range[];
}

/**
 * jsdom has no Custom Highlight API, so the module is exercised against a
 * recording stand-in. The point is that painting derives live ranges from the
 * rendered DOM and never mutates it.
 */
function installFakeRegistry(): { registered: Map<string, FakeHighlight> } {
  const registered = new Map<string, FakeHighlight>();
  class FakeHighlightCtor {
    ranges: Range[];
    constructor(...ranges: Range[]) { this.ranges = ranges; }
  }
  const store = {
    set(name: string, value: FakeHighlight) { registered.set(name, value); },
    delete(name: string) { registered.delete(name); },
  };
  if (!globalThis.CSS) Object.defineProperty(globalThis, "CSS", { value: {}, configurable: true });
  Object.defineProperty(CSS, "highlights", { value: store, configurable: true });
  Object.defineProperty(CSS, "escape", { value: (value: string) => value.replace(/["\\]/g, "\\$&"), configurable: true });
  Object.defineProperty(globalThis, "Highlight", { value: FakeHighlightCtor, configurable: true });
  return { registered };
}

function blockMatch(blockId: string, start: number, end: number): DocumentSearchMatch {
  return { target: { type: "block", blockId }, start, end };
}

describe("document search highlight painting", () => {
  beforeEach(() => { document.body.replaceChildren(); });

  afterEach(() => {
    clearSearchHighlights();
    Reflect.deleteProperty(globalThis as object, "Highlight");
  });

  it("resolves block and stable table-cell match targets", () => {
    document.body.innerHTML = `
      <section data-block-id="b1"><div class="block-row__content" contenteditable="true">路线图</div></section>
      <section data-block-id="t1"><table><tbody><tr><td contenteditable="true" data-table-row-id="r1" data-table-cell-id="c1">甲😀乙</td></tr></tbody></table></section>
    `;
    expect(resolveMatchElement(blockMatch("b1", 0, 3))?.textContent).toBe("路线图");
    expect(resolveMatchElement({
      target: { type: "tableCell", blockId: "t1", rowId: "r1", cellId: "c1" },
      start: 1,
      end: 2,
    })?.tagName).toBe("TD");
    expect(resolveMatchElement(blockMatch("missing", 0, 1))).toBeNull();
  });

  it("paints every match with the active one layered on top", () => {
    document.body.innerHTML = `
      <section data-block-id="b1"><div class="block-row__content" contenteditable="true">甲目标乙</div></section>
      <section data-block-id="b2"><div class="block-row__content" contenteditable="true">丙目标丁</div></section>
    `;
    const { registered } = installFakeRegistry();
    const before = document.body.innerHTML;

    paintSearchHighlights([blockMatch("b1", 1, 3), blockMatch("b2", 1, 3)], 1);

    expect(registered.get(SEARCH_HIT_HIGHLIGHT)?.ranges.map((range) => range.toString()))
      .toEqual(["目标", "目标"]);
    expect(registered.get(SEARCH_CURRENT_HIGHLIGHT)?.ranges.map((range) => range.toString()))
      .toEqual(["目标"]);
    // Painting must leave the editable DOM byte-for-byte identical.
    expect(document.body.innerHTML).toBe(before);
  });

  it("drops the current highlight when no match is active and clears on close", () => {
    document.body.innerHTML = `
      <section data-block-id="b1"><div class="block-row__content" contenteditable="true">甲目标乙</div></section>
    `;
    const { registered } = installFakeRegistry();

    paintSearchHighlights([blockMatch("b1", 1, 3)], -1);
    expect(registered.has(SEARCH_HIT_HIGHLIGHT)).toBe(true);
    expect(registered.has(SEARCH_CURRENT_HIGHLIGHT)).toBe(false);

    clearSearchHighlights();
    expect(registered.size).toBe(0);
  });

  it("stays inert when the browser has no Custom Highlight API", () => {
    document.body.innerHTML = `
      <section data-block-id="b1"><div class="block-row__content" contenteditable="true">甲目标乙</div></section>
    `;
    Object.defineProperty(CSS, "highlights", { value: undefined, configurable: true });
    Reflect.deleteProperty(globalThis as object, "Highlight");
    expect(() => paintSearchHighlights([blockMatch("b1", 1, 3)], 0)).not.toThrow();
  });
});
