import { useRef } from "react";
import { isWhiteboardTopic, type SceneElement, type WhiteboardTopic } from "@open-office/schema/artifact";
import type { Transform } from "./whiteboardTypes.js";

export type TopicAction = "child" | "sibling";
export function topicParents(elements: readonly SceneElement[]) {
  const parents = new Map<string, WhiteboardTopic>();
  for (const item of elements) if (isWhiteboardTopic(item)) {
    for (const child of item.children) parents.set(child, item);
  }
  return parents;
}

// A branch is selected once, even if the marquee also enclosed its descendants.
export function withBranches(items: readonly SceneElement[], byId: ReadonlyMap<string, SceneElement>) {
  const all = new Map(items.map(el => [el.id, el]));
  for (const el of all.values()) if (isWhiteboardTopic(el)) {
    for (const id of el.children) {
      const child = byId.get(id);
      if (child && !all.has(id)) all.set(id, child);
    }
  }
  return [...all.values()];
}

export function branchRoots(items: readonly SceneElement[]) {
  const parents = topicParents(items);
  return items.filter(el => !parents.has(el.id));
}

export function TopicEdges({ elements, byId, previews }: {
  elements: readonly SceneElement[];
  byId: ReadonlyMap<string, SceneElement>;
  previews: ReadonlyMap<string, Transform>;
}) {
  const paths = [];
  for (const parent of elements) {
    if (!isWhiteboardTopic(parent)) continue;
    const a = previews.get(parent.id) ?? parent.transform;
    for (const id of parent.children) {
      const b = previews.get(id) ?? byId.get(id)?.transform;
      if (!b) continue;
      const [x1, x2] = a.x + a.width <= b.x ? [a.x + a.width, b.x]
        : b.x + b.width <= a.x ? [a.x, b.x + b.width]
          : [a.x + a.width / 2, b.x + b.width / 2];
      const y1 = a.y + a.height / 2, y2 = b.y + b.height / 2;
      const mid = (x1 + x2) / 2;
      paths.push(<path key={id} data-child={id} d={`M${x1} ${y1} C${mid} ${y1} ${mid} ${y2} ${x2} ${y2}`} />);
    }
  }
  return <g className="wb-topic-edges" pointerEvents="none" aria-hidden="true" stroke="#8199ed" strokeWidth="2" fill="none">{paths}</g>;
}

export function TopicEditor({ draft, change, commit, cancel, extend }: {
  draft: string;
  change: (text: string) => void;
  commit: () => void;
  cancel: () => void;
  extend: (action: TopicAction) => void;
}) {
  const composing = useRef(false);
  return <input aria-label="脑图节点文字" autoFocus value={draft} onFocus={event => event.target.select()}
    onCompositionStart={() => { composing.current = true; }} onCompositionEnd={() => { composing.current = false; }}
    onChange={event => change(event.target.value)} onBlur={commit}
    onKeyDown={event => {
      event.stopPropagation();
      if (composing.current || event.nativeEvent.isComposing || event.keyCode === 229) return;
      if (event.key === "Escape") { event.preventDefault(); cancel(); }
      if (event.key === "Enter" || (event.key === "Tab" && !event.shiftKey)) {
        event.preventDefault();
        if (event.repeat) return;
        if (event.ctrlKey || event.metaKey || event.shiftKey) commit();
        else extend(event.key === "Tab" ? "child" : "sibling");
      }
    }} />;
}
