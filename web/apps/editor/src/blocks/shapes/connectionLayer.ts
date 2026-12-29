import {
  connections,
  anchor,
  nearestPort,
  route,
  type Connection,
  type Point,
  type Port,
} from "./connections.js";

import { watchPrintLayout } from "../../runtime/documentOutput.js";

const ns = "http://www.w3.org/2000/svg";
type Source = { links: Connection[]; color: string };
type Draft = {
  frame: HTMLElement;
  start: Port;
  point: Point;
  line: Connection["line"];
};
const layers = new WeakMap<Element, ReturnType<typeof makeLayer>>();

function frames(page: Element) {
  const result = new Map<string, Element>();
  for (const node of page.querySelectorAll<HTMLElement>("[data-shape-frame]")) {
    const el = node.matches(".shape-frame")
      ? node
      : node.querySelector("svg.document-shape");
    if (el && el.getBoundingClientRect().width)
      result.set(node.dataset.shapeFrame!, el);
  }
  return result;
}

export function snap(page: Element, draft: Draft) {
  let best: { target: string; end: Port; distance: number } | undefined;
  for (const [target, frame] of frames(page)) {
    if (draft.frame === frame) continue;
    const hit = nearestPort(frame.getBoundingClientRect(), draft.point, 18);
    if (hit && (!best || best.distance > hit.distance))
      best = { target, end: hit.port, distance: hit.distance };
  }
  return best;
}

// One overlay per section regardless of the number of linked objects. Never
// retain layout coordinates in the document, including during virtualisation.
function makeLayer(page: Element) {
  const svg = document.createElementNS(ns, "svg");
  svg.setAttribute("class", "shape-connections");
  svg.setAttribute("aria-hidden", "true");
  svg.setAttribute("stroke-width", "2");
  svg.setAttribute("stroke-linejoin", "round");
  svg.setAttribute("fill", "none");
  svg.setAttribute("width", "100");
  svg.setAttribute("height", "1");
  page.append(svg);
  const sources = new Map<Element, Source>();
  let draft: Draft | undefined;
  let raf = 0;
  function draw() {
    if (raf) cancelAnimationFrame(raf);
    raf = 0;
    const origin = svg.getBoundingClientRect(),
      zoom = origin.width / 100;
    if (!zoom) return;
    const pos = (p: Point) => ({
      x: (p.x - origin.left) / zoom,
      y: (p.y - origin.top) / zoom,
    });
    const rect = (frame: Element) => {
      const r = frame.getBoundingClientRect();
      const { x: left, y: top } = pos(r);
      return { left, top, width: r.width / zoom, height: r.height / zoom };
    };
    const targets = frames(page);
    const group = document.createDocumentFragment();
    function path(points: Point[], color: string, pending = false) {
      const line = document.createElementNS(ns, "polyline");
      line.setAttribute("points", points.map((p) => p.x + "," + p.y).join(" "));
      line.setAttribute("stroke", color);
      if (pending) line.setAttribute("stroke-dasharray", "5 3");
      group.append(line);
      const last = points.at(-1)!;
      const prev = points
        .slice()
        .reverse()
        .find((p) => p.x !== last.x || p.y !== last.y);
      if (!prev) return;
      const head = document.createElementNS(ns, "path");
      head.setAttribute("fill", color);
      head.setAttribute("d", "M0 0 L-9 4 L-9 -4 Z");
      head.setAttribute(
        "transform",
        "translate(" +
          last.x +
          " " +
          last.y +
          ") rotate(" +
          (Math.atan2(last.y - prev.y, last.x - prev.x) * 180) / Math.PI +
          ")",
      );
      group.append(head);
    }
    for (const [frame, { links, color }] of sources) {
      if (!frame.getBoundingClientRect().width) continue;
      const from = rect(frame);
      for (const link of links) {
        const target = targets.get(link.target);
        if (target) path(route(from, rect(target), link), color);
      }
    }
    if (draft) {
      const { frame, start, line, point } = draft,
        from = rect(frame);
      const hit = snap(page, draft);
      const points = hit
        ? route(from, rect(targets.get(hit.target)!), {
            source: frame.dataset.shapeFrame!,
            target: hit.target,
            start,
            end: hit.end,
            line,
          })
        : [anchor(from, start), pos(point)];
      path(points, "var(--oo-color-accent)", true);
      if (hit) {
        const circle = document.createElementNS(ns, "circle");
        circle.setAttribute("cx", String(points.at(-1)!.x));
        circle.setAttribute("cy", String(points.at(-1)!.y));
        circle.setAttribute("r", "5");
        circle.setAttribute("fill", "var(--oo-color-accent)");
        group.append(circle);
      }
    }
    svg.replaceChildren(group);
  }
  const refresh = () => {
    if (!raf) raf = requestAnimationFrame(draw);
  };
  const resize = new ResizeObserver(refresh);
  resize.observe(page);
  page
    .querySelectorAll(".block-editor__page-body")
    .forEach((el) => resize.observe(el));
  const mutations = new MutationObserver((records) => {
    if (records.some((r) => !svg.contains(r.target))) refresh();
  });
  mutations.observe(page, {
    subtree: true,
    childList: true,
    characterData: true,
    attributes: true,
    attributeFilter: ["style", "class", "data-shape-frame"],
  });
  const stopPrint = watchPrintLayout(draw, refresh);
  function update() {
    if (sources.size || draft) return refresh();
    if (raf) cancelAnimationFrame(raf);
    resize.disconnect();
    mutations.disconnect();
    stopPrint();
    svg.remove();
    layers.delete(page);
  }
  return {
    snapshot() {
      draw();
      return svg.cloneNode(true) as SVGSVGElement;
    },
    attach(frame: Element, data: Source) {
      sources.set(frame, data);
      refresh();
      return () => {
        sources.delete(frame);
        update();
      };
    },
    preview(value?: Draft) {
      draft = value;
      update();
    },
  };
}

export function layer(page: Element) {
  let value = layers.get(page);
  if (!value) layers.set(page, (value = makeLayer(page)));
  return value;
}

export function projectedConnections(page: HTMLElement) {
  const detach: (() => void)[] = [];
  for (const node of page.querySelectorAll<HTMLElement>("[data-frame-edges]")) {
    const frame = node.querySelector("svg.document-shape");
    if (!frame || !node.dataset.shapeFrame) continue;
    const links = connections(
      node.dataset.shapeFrame,
      JSON.parse(node.dataset.frameEdges!),
    );
    const color = node.dataset.frameStroke!;
    if (!links.length || !/^#[a-f0-9]{6}$/i.test(color)) continue;
    if (getComputedStyle(page).position === "static")
      page.style.position = "relative";
    detach.push(layer(page).attach(frame, { links, color }));
  }
  return () => detach.forEach((fn) => fn());
}

export function snapshotConnections(page: HTMLElement) {
  const detach = projectedConnections(page);
  try {
    return layers.get(page)?.snapshot();
  } finally {
    detach();
  }
}
