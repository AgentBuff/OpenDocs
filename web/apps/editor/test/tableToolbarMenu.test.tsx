// @vitest-environment jsdom
import { act, useSyncExternalStore } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

import { TableSelectionToolbar } from "../src/blocks/table/TableSelectionToolbar.js";
import type { TableFormatState, TableGeometry, TableSelection } from "../src/blocks/table/model.js";
import { InteractionStore } from "../src/interaction/interactionStore.js";
import { routeEditorPointerDown } from "../src/interaction/pointerRouter.js";

declare global {
  // eslint-disable-next-line no-var
  var IS_REACT_ACT_ENVIRONMENT: boolean | undefined;
}

const geometry: TableGeometry = {
  tableTop: 120,
  tableLeft: 80,
  tableWidth: 600,
  rowBoundaries: [120, 160],
  columnBoundaries: [80, 280, 480],
  rows: [{ id: "r1", top: 120, height: 40 }],
  columns: [{ id: "c1", left: 80, width: 200 }],
};

const selection: TableSelection = { kind: "row", id: "r1" };

const formatState: TableFormatState = {
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  fontSize: null,
  textColor: null,
  shadingColor: null,
  fillColor: null,
  horizontalAlign: null,
  verticalAlign: null,
};

const TABLE_INTERACTION = {
  kind: "table",
  blockId: "1f0c9d2e-5b6a-4c8e-9a1d-2b3c4d5e6f70",
  selection,
  mode: "row",
} as const;

type FormatPatch = {
  textAttrs?: Record<string, unknown>;
  fillColor?: string | null;
  horizontalAlign?: "left" | "center" | "right";
  verticalAlign?: "top" | "middle" | "bottom";
};

/**
 * Mirrors the editor surface: every press is routed through
 * `routeEditorPointerDown`, and the floating toolbar is mounted only while a
 * table selection exists. The toolbar lives inside `.block-table-wrap`, but its
 * menus and colour palettes are portalled to the theme root, so a press on one
 * of them lands *outside* the wrapper in the DOM.
 */
function EditorSurface({ interaction, onFormat }: { interaction: InteractionStore; onFormat: (patch: FormatPatch) => void }) {
  const current = useSyncExternalStore(interaction.subscribe, interaction.getSnapshot, interaction.getSnapshot);
  return (
    <div data-testid="surface" onPointerDownCapture={(event) => routeEditorPointerDown(event, interaction)}>
      {current.kind === "table" ? (
        <div className="block-table-wrap">
          <TableSelectionToolbar
            selection={current.selection}
            geometry={geometry}
            onInsert={() => {}}
            onMerge={() => {}}
            onSplit={() => {}}
            canMerge={false}
            canSplit={false}
            formatState={formatState}
            onFormat={onFormat}
            onApplyBorderPreset={() => {}}
          />
        </div>
      ) : null}
    </div>
  );
}

describe("table selection toolbar menus", () => {
  let container: HTMLDivElement;
  let themeRoot: HTMLDivElement;
  let root: Root;
  let interaction: InteractionStore;

  beforeEach(() => {
    globalThis.IS_REACT_ACT_ENVIRONMENT = true;
    themeRoot = document.createElement("div");
    themeRoot.className = "oo-theme-root";
    document.body.append(themeRoot);
    container = document.createElement("div");
    themeRoot.append(container);
    root = createRoot(container);
    interaction = new InteractionStore();
    interaction.select(TABLE_INTERACTION);
  });

  afterEach(() => {
    act(() => root.unmount());
    themeRoot.remove();
  });

  const render = (onFormat: (patch: FormatPatch) => void) => {
    act(() => {
      root.render(<EditorSurface interaction={interaction} onFormat={onFormat} />);
    });
  };

  /** A real user press: pointerdown (what the router listens to) then click. */
  const pressAndClick = (target: Element) => {
    act(() => {
      target.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, composed: true }));
    });
    act(() => {
      target.dispatchEvent(new MouseEvent("click", { bubbles: true, composed: true }));
    });
  };

  const menuItem = (label: string) =>
    Array.from(themeRoot.querySelectorAll<HTMLElement>("[role='menuitem']"))
      .find((item) => item.textContent?.includes(label))
    ?? Array.from(themeRoot.querySelectorAll<HTMLElement>("button, li"))
      .find((item) => item.textContent?.trim() === label);

  const openMenu = (label: string) => {
    const trigger = container.querySelector<HTMLElement>(`[aria-label='${label}']`);
    expect(trigger, `toolbar button ${label}`).not.toBeNull();
    pressAndClick(trigger!);
    return trigger!;
  };

  it("keeps the table selection when a press lands on a portalled menu", () => {
    render(() => {});
    openMenu("水平对齐方式");
    const item = menuItem("居中对齐");
    expect(item, "居中对齐 menu item").toBeTruthy();

    act(() => {
      item!.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, composed: true }));
    });

    expect(interaction.getSnapshot().kind).toBe("table");
  });

  it("applies a horizontal alignment picked from the menu", () => {
    const onFormat = vi.fn();
    render(onFormat);

    openMenu("水平对齐方式");
    const item = menuItem("居中对齐");
    expect(item, "居中对齐 menu item").toBeTruthy();
    pressAndClick(item!);

    expect(onFormat).toHaveBeenCalledWith({ horizontalAlign: "center" });
  });

  it("applies a vertical alignment picked from the menu", () => {
    const onFormat = vi.fn();
    render(onFormat);

    openMenu("垂直对齐方式");
    const item = menuItem("垂直居中");
    expect(item, "垂直居中 menu item").toBeTruthy();
    pressAndClick(item!);

    expect(onFormat).toHaveBeenCalledWith({ verticalAlign: "middle" });
  });

  it("applies a cell fill colour picked from the palette", () => {
    const onFormat = vi.fn();
    render(onFormat);

    openMenu("单元格填充颜色更多选项");
    const swatch = themeRoot.querySelector<HTMLElement>(".toolbar-color-swatch");
    expect(swatch, "a colour swatch").not.toBeNull();
    expect(swatch!.getAttribute("aria-label")).toBe("主题色 1 #ffffff");
    const color = swatch!.getAttribute("title")!;
    expect(color).toBe("#ffffff");
    pressAndClick(swatch!);

    expect(onFormat).toHaveBeenCalledWith({ fillColor: color });
  });

  it("still clears the table selection when a press lands on the page", () => {
    render(() => {});
    const surface = container.querySelector<HTMLElement>("[data-testid='surface']")!;

    act(() => {
      surface.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, composed: true }));
    });

    expect(interaction.getSnapshot().kind).not.toBe("table");
  });
});
