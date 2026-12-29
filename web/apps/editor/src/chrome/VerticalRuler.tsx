import { useDismissableLayer } from "@open-office/ui";
import { useLayoutEffect, useRef, useState, type PointerEvent } from "react";
import type { ArtifactPageSetup } from "@open-office/schema/artifact";
import { computeMarginFromDrag, computeRulerTicks } from "./rulerScale.js";

type Side = "marginTop" | "marginBottom";
type Sheet = {
  id: string;
  top: number;
  height: number;
  before: number;
  after: number;
};
type Drag = {
  id: string;
  side: Side;
  pointer: number;
  origin: number;
  value: number;
};
const edges: Side[] = ["marginTop", "marginBottom"];
const sideLabel = { marginTop: "上页边距", marginBottom: "下页边距" };

export function VerticalRuler({
  scale,
  pageSetup,
  change,
}: {
  scale: number;
  pageSetup: ArtifactPageSetup;
  change?: (patch: Partial<Pick<ArtifactPageSetup, Side>>) => void;
}) {
  const strip = useRef<HTMLDivElement>(null);
  const [sheets, setSheets] = useState<Sheet[]>([]);
  const [drag, setDrag] = useState<Drag | null>(null);
  const px = (scale * 96) / 72;
  useLayoutEffect(() => {
    const axis = strip.current;
    const bar = axis?.closest<HTMLElement>(".doc-ruler");
    const surface = bar?.closest<HTMLElement>(".editor__surface");
    if (!axis || !bar || !surface) return;
    let frame = 0;
    // The page renderer owns sheet heights including oversized blocks. Read
    // the sheet edges instead of estimating page numbers from scrollTop.
    let nodes: HTMLElement[] = [];
    function read() {
      frame = 0;
      const base = axis!.getBoundingClientRect().top;
      const height = surface!.getBoundingClientRect().bottom - base;
      axis!.style.height = Math.max(0, height) + "px";
      axis!.style.width = surface!.clientWidth + "px";
      let lo = 0,
        hi = nodes.length;
      while (lo < hi) {
        const mid = (lo + hi) >>> 1;
        if (nodes[mid]!.getBoundingClientRect().bottom < base) lo = mid + 1;
        else hi = mid;
      }
      const visible: Sheet[] = [];
      for (let i = lo; i < nodes.length; i++) {
        const node = nodes[i]!;
        const box = node.getBoundingClientRect();
        if (box.top >= base + height) break;
        const page = node.closest<HTMLElement>(".block-editor__page")!;
        const style = getComputedStyle(page);
        visible.push({
          id: node.dataset.label!,
          top: box.top - base,
          height: box.height,
          before: parseFloat(style.paddingTop) * scale,
          after: parseFloat(style.paddingBottom) * scale,
        });
      }
      setSheets((prev) =>
        JSON.stringify(prev) === JSON.stringify(visible) ? prev : visible,
      );
    }
    const schedule = () => {
      if (!frame) frame = requestAnimationFrame(read);
    };
    const sync = () => {
      nodes = Array.from(
        surface.querySelectorAll<HTMLElement>(".editable-pages > [data-label]"),
      );
      schedule();
    };
    const observer = new MutationObserver((records) => {
      if (
        records.some(
          (r) =>
            !bar.contains(r.target) &&
            r.target instanceof Element &&
            (r.target.closest(".editable-pages") ||
              r.target.matches(
                ".block-editor__page,.block-editor__stage,.editor__surface",
              )),
        )
      )
        sync();
    });
    observer.observe(surface, {
      subtree: true,
      childList: true,
      attributes: true,
      attributeFilter: ["style", "data-label"],
    });
    const resize =
      typeof ResizeObserver === "undefined"
        ? null
        : new ResizeObserver(schedule);
    resize?.observe(surface);
    surface.addEventListener("scroll", schedule);
    sync();
    return () => {
      observer.disconnect();
      resize?.disconnect();
      surface.removeEventListener("scroll", schedule);
      cancelAnimationFrame(frame);
    };
  }, [scale]);
  useDismissableLayer({
    enabled: drag !== null,
    rootRef: strip,
    onDismiss: () => setDrag(null),
  });
  const value = (side: Side, delta: number) => {
    const top = side === "marginTop";
    return computeMarginFromDrag(
      top ? "marginLeft" : "marginRight",
      pageSetup[side],
      top ? pageSetup.marginBottom : pageSetup.marginTop,
      pageSetup.height,
      delta,
      scale,
    );
  };
  function move(e: PointerEvent, finish: boolean) {
    if (!drag || drag.pointer !== e.pointerId) return;
    e.preventDefault();
    e.stopPropagation();
    const delta = e.clientY - drag.origin;
    const next = delta === 0 ? pageSetup[drag.side] : value(drag.side, delta);
    if (!finish) {
      setDrag({ ...drag, value: next });
      return;
    }
    setDrag(null);
    if (next !== pageSetup[drag.side]) change?.({ [drag.side]: next });
  }
  return (
    <div ref={strip} className="ruler-y" role="group" aria-label="垂直标尺">
      {sheets.map((sheet) => {
        const active = drag?.id === sheet.id ? drag : null;
        const top =
          active?.side === "marginTop" ? active.value * px : sheet.before;
        const bottom =
          sheet.height -
          (active?.side === "marginBottom" ? active.value * px : sheet.after);
        // A section with independent margins must not accidentally edit the base page.
        const linked =
          Math.abs(pageSetup.marginTop * px - sheet.before) < 1 &&
          Math.abs(pageSetup.marginBottom * px - sheet.after) < 1;
        return (
          <div
            key={sheet.id}
            data-sheet={sheet.id}
            className="ruler-y__sheet"
            style={{ top: sheet.top, height: sheet.height }}
          >
            <div
              className="ruler-y__band"
              style={{ top, height: bottom - top }}
            />
            {computeRulerTicks(top, sheet.height, (scale * 96) / 2.54).map(
              (t) => (
                <i
                  aria-hidden="true"
                  key={t.key}
                  data-kind={t.kind}
                  style={{ top: t.leftPx }}
                >
                  {t.label !== undefined && <small>{t.label}</small>}
                </i>
              ),
            )}
            {edges.map((side) => {
              const name = sideLabel[side];
              const y = side === "marginTop" ? top : bottom;
              const amount =
                active?.side === side ? active.value : pageSetup[side];
              return (
                <button
                  key={side}
                  type="button"
                  style={{ top: y }}
                  aria-label={"调整" + name}
                  disabled={!change || !linked}
                  title={
                    linked
                      ? name + " " + ((amount * 2.54) / 72).toFixed(1) + " 厘米"
                      : "本节使用独立页边距"
                  }
                  onPointerDown={(e) => {
                    if (e.button !== 0 || drag) return;
                    e.preventDefault();
                    e.stopPropagation();
                    e.currentTarget.setPointerCapture(e.pointerId);
                    setDrag({
                      id: sheet.id,
                      side,
                      pointer: e.pointerId,
                      origin: e.clientY,
                      value: amount,
                    });
                  }}
                  onPointerMove={(e) => move(e, false)}
                  onPointerUp={(e) => move(e, true)}
                  onPointerCancel={() => setDrag(null)}
                  onLostPointerCapture={() => setDrag(null)}
                  onKeyDown={(e) => {
                    if (!["ArrowUp", "ArrowDown"].includes(e.key)) return;
                    e.preventDefault();
                    e.stopPropagation();
                    change?.({
                      [side]: value(
                        side,
                        ((e.key === "ArrowUp" ? -1 : 1) * scale * 96) / 25.4,
                      ),
                    });
                  }}
                />
              );
            })}
            {active && (
              <div
                className="ruler-y__guide"
                style={{ top: active.side === "marginTop" ? top : bottom }}
              >
                <span role="status" className="doc-ruler__hud">
                  {sideLabel[active.side]}{" "}
                  {((active.value * 2.54) / 72).toFixed(1)} 厘米
                </span>
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}
