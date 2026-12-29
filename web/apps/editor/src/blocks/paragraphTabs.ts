import {
  createContext,
  useContext,
  useLayoutEffect,
  type RefObject,
} from "react";
import type {
  DocumentBlock,
  ParagraphTabStop,
} from "@open-office/schema/artifact";
import { replaceChildrenPreservingSelection } from "../utils/blockSelection.js";

import {
  DEFAULT_TAB_TWIPS,
  nextTabStop,
  tabGap,
} from "../runtime/paragraphTabLayout.js";
export { DEFAULT_TAB_TWIPS };
export const TabInterval = createContext(DEFAULT_TAB_TWIPS);
const rules = new WeakMap<HTMLElement, readonly ParagraphTabStop[]>();
const leaders: Record<ParagraphTabStop["leader"], string> = {
  none: "none",
  dot: "radial-gradient(circle, currentColor 0.8px, transparent 1px) 0 87% / 4px 3px repeat-x",
  middleDot:
    "radial-gradient(circle, currentColor 0.9px, transparent 1px) 0 55% / 5px 3px repeat-x",
  hyphen:
    "repeating-linear-gradient(to right, currentColor 0 5px, transparent 5px 8px) 0 55% / 100% 1px no-repeat",
  underscore:
    "linear-gradient(currentColor,currentColor) 0 92% / 100% 1px no-repeat",
  heavy:
    "linear-gradient(currentColor,currentColor) 0 92% / 100% 2px no-repeat",
};

// Leave the tab as one real character for selection offsets, IME and copying.
// The wrapper belongs to the view and is never parsed as an inline format.
function wrapTabs(root: HTMLElement) {
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const texts: Text[] = [];
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (n.nodeValue?.includes("\t")) texts.push(n as Text);
  }
  for (const text of texts) {
    const pieces = text.data.split("\t");
    const fragment = document.createDocumentFragment();
    pieces.forEach((piece, index) => {
      if (index) {
        const span = document.createElement("span");
        span.dataset.docTab = "";
        span.textContent = "\t";
        Object.assign(span.style, {
          display: "inline-block",
          whiteSpace: "pre",
          tabSize: "0",
          width: "0px",
        });
        fragment.append(span);
      }
      if (piece) fragment.append(piece);
    });
    text.replaceWith(fragment);
  }
}

function fieldWidth(
  tab: HTMLElement,
  align: ParagraphTabStop["align"],
  root: HTMLElement,
) {
  if (align === "left") return 0;
  const walker = document.createTreeWalker(
    root,
    NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT,
  );
  walker.currentNode = tab.firstChild!;
  const range = document.createRange();
  range.setStartAfter(tab);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (
      node instanceof HTMLElement &&
      (node.tagName === "BR" || node.hasAttribute("data-doc-tab"))
    )
      break;
    if (!(node instanceof Text)) continue;
    const end = node.data.search(align === "decimal" ? /[.．\n\t]/ : /[\n\t]/);
    range.setEnd(node, end === -1 ? node.length : end);
    if (end !== -1) break;
  }
  return range.getBoundingClientRect().width;
}

function positionTabs(root: HTMLElement, stops: readonly ParagraphTabStop[]) {
  const box = root.getBoundingClientRect();
  if (!box.width || !root.offsetWidth) return;
  const scale = box.width / root.offsetWidth;
  const start =
    box.left + (parseFloat(getComputedStyle(root).paddingLeft) || 0) * scale;
  for (const tab of root.querySelectorAll<HTMLElement>("[data-doc-tab]")) {
    if (!tab.firstChild) continue;
    tab.style.width = "0px";
    const current = (tab.getBoundingClientRect().left - start) / scale;
    const target = nextTabStop(stops, current);
    if (!target) {
      // Resume automatic stops at multiples of the document default.
      tab.style.display = "inline";
      tab.style.tabSize = "inherit";
      tab.style.background = "";
      delete tab.dataset.tabAlign;
      delete tab.dataset.tabLeader;
      continue;
    }
    tab.style.display = "inline-block";
    tab.style.tabSize = "0";
    const gap = tabGap(
      target,
      current,
      fieldWidth(tab, target.align, root) / scale,
    );
    tab.style.width =
      Math.min(gap, Math.max(0, root.offsetWidth - current)) + "px";
    tab.style.background = leaders[target.leader];
    tab.dataset.tabAlign = target.align;
    tab.dataset.tabLeader = target.leader;
  }
}

export function useParagraphTabs(
  ref: RefObject<HTMLElement | null>,
  composing: RefObject<boolean>,
  block: DocumentBlock | null | undefined,
) {
  const interval = useContext(TabInterval);
  useLayoutEffect(() => {
    const root = ref.current;
    if (!root || composing.current) return;
    const stops = block?.presentation.tabStops ?? [];
    root.style.tabSize = interval / 20 + "pt";
    if (
      !block?.content?.text.includes("\t") &&
      !root.querySelector("[data-doc-tab]")
    )
      return;
    replaceChildrenPreservingSelection(root, () => {
      for (const tab of root.querySelectorAll("[data-doc-tab]"))
        tab.replaceWith(...tab.childNodes);
      if (stops.length) wrapTabs(root);
    });
    if (!stops.length) return;
    let live = true;
    const refresh = () => {
      if (live && !composing.current) positionTabs(root, stops);
    };
    refresh();
    const observer =
      typeof ResizeObserver === "undefined"
        ? null
        : new ResizeObserver(refresh);
    observer?.observe(root);
    void document.fonts?.ready.then(refresh);
    return () => {
      live = false;
      observer?.disconnect();
    };
  }, [block, interval, composing, ref]);
}

export function prepareProjectedTabs(
  node: HTMLElement,
  stops: ParagraphTabStop[] | undefined,
  interval = DEFAULT_TAB_TWIPS,
) {
  node.style.tabSize = interval / 20 + "pt";
  if (!stops?.length) return;
  node.dataset.tabLayout = "";
  rules.set(node, stops);
  wrapTabs(node);
}

export function layoutProjectedTabs(container: HTMLElement) {
  for (const node of container.querySelectorAll<HTMLElement>(
    "[data-tab-layout]",
  )) {
    const stops = rules.get(node);
    if (stops) positionTabs(node, stops);
  }
}
