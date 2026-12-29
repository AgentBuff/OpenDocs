// @vitest-environment jsdom
import { act } from "react";
import { createRoot } from "react-dom/client";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it, vi } from "vitest";
import { DEFAULT_PAGE_SETUP } from "../src/chrome/PageSetupPanel.js";
import {
  computeIndentFromDrag,
  computeMarginFromDrag,
  computeRulerTicks,
  DocumentHorizontalRuler,
} from "../src/chrome/DocumentRuler.js";

describe("DocumentHorizontalRuler & ruler calibration math", () => {
  it("anchors 0 cm at the left text boundary and calibrates ticks symmetrically into margins", () => {
    const pxPerCm = 40;
    const ticks = computeRulerTicks(120, 800, pxPerCm);
    const zeroTick = ticks.find((t) => t.key === "cm-0");
    expect(zeroTick).toEqual({ key: "cm-0", leftPx: 120, kind: "major", label: "0" });

    // Left margin ticks mirror as positive cm distances (1 cm left of 0 => 80px, label "1")
    const left1 = ticks.find((t) => t.key === "cm--4");
    expect(left1).toEqual({ key: "cm--4", leftPx: 80, kind: "major", label: "1" });

    // Rightward content ticks increment cleanly (2 cm right of 0 => 200px, label "2")
    const right2 = ticks.find((t) => t.key === "cm-8");
    expect(right2).toEqual({ key: "cm-8", leftPx: 200, kind: "major", label: "2" });

    // Half-cm and quarter-cm ticks exist between integer cm marks
    expect(ticks.some((t) => t.kind === "half" && t.leftPx === 140)).toBe(true);
    expect(ticks.some((t) => t.kind === "quarter" && t.leftPx === 130)).toBe(true);
  });

  it("computes schema-safe paragraph indents for first-line, hanging, left, and right handles", () => {
    const base = { indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0 };
    const metrics = { contentWidthPx: 600, emPx: 16, zoomScale: 1 };

    // Drag first-line indent +32px => +2 chars
    const firstLine = computeIndentFromDrag("firstLine", base, 32, metrics);
    expect(firstLine.firstLineIndent).toBe(2);
    expect(firstLine.hangingIndent).toBe(0);

    // Drag left indent +48px => integer level 2
    const leftIndented = computeIndentFromDrag("leftIndent", base, 48, metrics);
    expect(leftIndented.indentStart).toBe(2);
    expect(Number.isInteger(leftIndented.indentStart)).toBe(true);

    // Drag first-line handle -24px left of level-2 left indent => 1.5 char hanging indent
    const hanging = computeIndentFromDrag("firstLine", leftIndented, -24, metrics);
    expect(hanging.firstLineIndent).toBe(0);
    expect(hanging.hangingIndent).toBe(1.5);

    // Drag right indent -36px inward => 1.5 units right indent
    const rightIndented = computeIndentFromDrag("rightIndent", base, -36, metrics);
    expect(rightIndented.indentEnd).toBe(1.5);

    // Extreme drags never violate schema bounds or invert margins
    const clampedLeft = computeIndentFromDrag("leftIndent", base, 9999, metrics);
    expect(clampedLeft.indentStart).toBeLessThanOrEqual(20);
    expect(clampedLeft.indentStart).toBeGreaterThanOrEqual(0);
  });

  it("preserves fractional origins and allows negative indents within the paper at 150% zoom", () => {
    const base = { indentStart: -0.25, indentEnd: 0.25, firstLineIndent: 0, hangingIndent: 0 };
    const metrics = { contentWidthPx: 900, emPx: 24, zoomScale: 1.5, leftRoom: 72, rightRoom: 108 };
    expect(computeIndentFromDrag("leftIndent", base, 0, metrics)).toEqual(base);
    expect(computeIndentFromDrag("leftIndent", base, -9, metrics).indentStart).toBe(-0.5);
    expect(computeIndentFromDrag("rightIndent", base, 18, metrics).indentEnd).toBe(-0.25);
    expect(computeIndentFromDrag("leftIndent", base, -999, metrics).indentStart).toBe(-2);
    expect(computeIndentFromDrag("rightIndent", base, 999, metrics).indentEnd).toBe(-3);
  });

  it("computes clamped page margins snapped to 0.1 cm increments", () => {
    // +37.8px (~1.0 cm) on left margin starting at 72pt (~2.54 cm) => ~3.5 cm (~99.21pt)
    const nextLeft = computeMarginFromDrag("marginLeft", 72, 72, 595.28, 37.8, 1);
    expect(nextLeft).toBeGreaterThan(95);
    expect(nextLeft).toBeLessThan(105);

    // Clamps cleanly at minimum 18pt
    const minLeft = computeMarginFromDrag("marginLeft", 72, 72, 595.28, -500, 1);
    expect(minLeft).toBe(18);

    // Right margin dragging leftward (-37.8px) increases right margin
    const nextRight = computeMarginFromDrag("marginRight", 72, 72, 595.28, -37.8, 1);
    expect(nextRight).toBeGreaterThan(95);
  });

  it("renders interactive indent & margin controls in both page and wide modes", () => {
    const pageHtml = renderToStaticMarkup(
      <DocumentHorizontalRuler
        pageSetup={DEFAULT_PAGE_SETUP}
        layoutMode="page"
        zoom={100}
        onChangeIndent={() => undefined}
        onChangeMargins={() => undefined}
      />,
    );
    expect(pageHtml).toContain('aria-label="文档标尺"');
    expect(pageHtml).toContain('aria-label="首行缩进"');
    expect(pageHtml).toContain('aria-label="左缩进"');
    expect(pageHtml).toContain('aria-label="右缩进"');
    expect(pageHtml).toContain('aria-label="调整左页边距"');
    expect(pageHtml).toContain('aria-label="调整右页边距"');
    expect(pageHtml.match(/<button[^>]*aria-label="调整左页边距"[^>]*>/)?.[0]).not.toContain("disabled");

    const wideHtml = renderToStaticMarkup(
      <DocumentHorizontalRuler
        pageSetup={DEFAULT_PAGE_SETUP}
        layoutMode="wide"
        zoom={100}
        onChangeIndent={() => undefined}
        onChangeMargins={() => undefined}
      />,
    );
    expect(wideHtml.match(/<button[^>]*aria-label="调整左页边距"[^>]*>/)?.[0]).not.toContain("disabled");
    expect(wideHtml.match(/<button[^>]*aria-label="首行缩进"[^>]*>/)?.[0]).not.toContain("disabled");
  });

  it("tracks late-mounted pages with inline absolute positioning and updates immediately on window resize", async () => {
    const surface = document.createElement("main");
    document.body.appendChild(surface);
    const mount = document.createElement("div");
    surface.appendChild(mount);

    let rulerLeft = 252;
    let pageLeft = 550.25;
    let pageWidth = 832.5;

    const observed = new Set<Element>();
    class FakeResizeObserver {
      observe(target: Element) { observed.add(target); }
      unobserve(target: Element) { observed.delete(target); }
      disconnect() { observed.clear(); }
    }
    const prevRO = globalThis.ResizeObserver;
    const prevRAF = globalThis.requestAnimationFrame;
    globalThis.ResizeObserver = FakeResizeObserver as unknown as typeof ResizeObserver;
    globalThis.requestAnimationFrame = ((cb: FrameRequestCallback) => { cb(0); return 1; }) as typeof requestAnimationFrame;

    const root = createRoot(mount);
    try {
      await act(async () => {
        root.render(
          <DocumentHorizontalRuler
            pageSetup={DEFAULT_PAGE_SETUP}
            layoutMode="page"
            zoom={100}
            containerRef={{ current: surface }}
            onChangeIndent={() => undefined}
            onChangeMargins={() => undefined}
          />,
        );
      });

      const ruler = mount.querySelector<HTMLElement>(".doc-ruler")!;
      vi.spyOn(ruler, "getBoundingClientRect").mockImplementation(() => ({
        left: rulerLeft, right: rulerLeft + 1428, top: 0, bottom: 26, width: 1428, height: 26, x: rulerLeft, y: 0, toJSON: () => ({}),
      }));

      // Simulate async snapshot finish mounting stage + page + body after ruler mounted.
      const stage = document.createElement("div");
      stage.className = "block-editor__stage";
      const pageEl = document.createElement("article");
      pageEl.className = "block-editor__page";
      const bodyEl = document.createElement("div");
      bodyEl.className = "block-editor__page-body";
      pageEl.appendChild(bodyEl);
      stage.appendChild(pageEl);

      vi.spyOn(pageEl, "getBoundingClientRect").mockImplementation(() => ({
        left: pageLeft, right: pageLeft + pageWidth, top: 40, bottom: 900, width: pageWidth, height: 860, x: pageLeft, y: 40, toJSON: () => ({}),
      }));
      vi.spyOn(bodyEl, "getBoundingClientRect").mockImplementation(() => ({
        left: pageLeft + 88, right: pageLeft + pageWidth - 88, top: 112, bottom: 800, width: pageWidth - 176, height: 688, x: pageLeft + 88, y: 112, toJSON: () => ({}),
      }));

      await act(async () => {
        surface.appendChild(stage);
        await Promise.resolve();
      });

      const track = mount.querySelector<HTMLElement>(".doc-ruler__track")!;
      expect(ruler.dataset.rulerAligned).toBe("true");
      expect(track.style.position).toBe("absolute");
      expect(track.style.left).toBe("298.25px");
      expect(track.style.width).toBe("832.5px");
      expect(observed.has(pageEl)).toBe(true);
      expect(observed.has(bodyEl)).toBe(true);

      // Resize viewport / sidebar shift: ruler must re-align immediately without lag.
      rulerLeft = 0;
      pageLeft = 424;
      await act(async () => {
        window.dispatchEvent(new Event("resize"));
      });
      expect(track.style.left).toBe("424px");
    } finally {
      await act(async () => { root.unmount(); });
      surface.remove();
      globalThis.ResizeObserver = prevRO;
      globalThis.requestAnimationFrame = prevRAF;
    }
  });
});
