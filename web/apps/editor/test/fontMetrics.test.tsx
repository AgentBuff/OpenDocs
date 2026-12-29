// @vitest-environment jsdom
import { act } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, expect, it, vi } from "vitest";
import { useFontMetrics } from "../src/chrome/fontMetrics.js";
import { EMPTY_TOOLBAR_SELECTION } from "../src/toolbar/selectionState.js";

function metrics(letterSpacing: number | null, charScale: number | null) {
  vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
  const root = createRoot(document.createElement("div"));
  let current!: ReturnType<typeof useFontMetrics>;
  function Draft() {
    current = useFontMetrics({
      ...EMPTY_TOOLBAR_SELECTION,
      letterSpacing,
      charScale,
    });
    return null;
  }
  act(() => root.render(<Draft />));
  return {
    get state() {
      return current;
    },
    unmount: () => act(() => root.unmount()),
  };
}

afterEach(() => vi.unstubAllGlobals());

it("uses the original value even if an inch display rounds to zero", () => {
  const draft = metrics(-2 / 15, 112);
  try {
    act(() => draft.state.changeUnit("英寸"));
    expect(draft.state.input).toBe("0");
    act(() => draft.state.changeMode("加宽"));
    expect(draft.state.changes).toEqual({ letterSpacing: 2 / 15 });
    act(() => draft.state.changeUnit("磅"));
    expect(draft.state.input).toBe("0.1");
    act(() => draft.state.changeMode("紧缩"));
    expect(draft.state.changes).toEqual({});
  } finally {
    draft.unmount();
  }
});

it("converts manual entries using the selected physical unit and validates model bounds", () => {
  const draft = metrics(0, 100);
  try {
    for (const [unit, amount] of [
      ["磅", "72"],
      ["毫米", "25.4"],
      ["厘米", "2.54"],
      ["英寸", "1"],
    ] as const) {
      act(() => draft.state.changeUnit(unit));
      act(() => draft.state.editSpacing(amount));
      expect(draft.state.changes.letterSpacing).toBeCloseTo(96, 8);
    }
    act(() => draft.state.changeUnit("磅"));
    act(() => draft.state.editSpacing("96"));
    expect(draft.state.changes).toEqual({ letterSpacing: 128 });
    act(() => draft.state.editSpacing("96.1"));
    expect(draft.state.invalidSpacing).toBe(true);
    expect(draft.state.changes).toEqual({});
  } finally {
    draft.unmount();
  }
});

it("clears only the requested property of a mixed selection", () => {
  const draft = metrics(null, null);
  try {
    act(() => draft.state.changeUnit("厘米"));
    expect(draft.state.input).toBe("");
    expect(draft.state.changes).toEqual({});
    act(() => draft.state.changeMode("标准"));
    expect(draft.state.changes).toEqual({ letterSpacing: null });
    act(() => draft.state.setScaleText("100"));
    expect(draft.state.changes).toEqual({
      letterSpacing: null,
      charScale: null,
    });
  } finally {
    draft.unmount();
  }
});
