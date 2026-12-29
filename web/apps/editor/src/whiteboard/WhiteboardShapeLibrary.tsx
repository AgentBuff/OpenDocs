import { useLayoutEffect, useRef, useState } from "react";
import { ShapeGeometrySvg } from "./WhiteboardElements.js";
import { beginPaletteDrag } from "./whiteboardPlacement.js";
import { SHAPE_PRESETS, type ShapePreset, type WhiteboardShapeKind } from "./whiteboardTypes.js";

const categories = { basic: "基本图形", flowchart: "流程图", arrow: "箭头", uml: "UML", er: "实体关系", network: "网络", bpmn: "业务流程 BPMN" };

export function WhiteboardShapeLibrary({ active, onChoose, onDragItem }: {
  active: WhiteboardShapeKind;
  onChoose: (preset: ShapePreset, draw: boolean) => void;
  onDragItem: (preset: ShapePreset | null) => void;
}) {
  const search = useRef<HTMLInputElement>(null);
  useLayoutEffect(() => {
    // Popover starts hidden until its position is measured.
    const previous = document.activeElement;
    const frame = requestAnimationFrame(() => {
      if (previous === document.activeElement) search.current?.focus({ preventScroll: true });
    });
    return () => cancelAnimationFrame(frame);
  }, []);
  const [query, setQuery] = useState("");
  const [dragging,setDragging] = useState(false);
  const [draw, setDraw] = useState(false);
  const [filter, setFilter] = useState("");
  const terms = query.normalize("NFKC").toLowerCase().trim().split(/\s+/);
  const matches = SHAPE_PRESETS.filter(({ label, kind, category }) => {
    if (filter && category !== filter) return false;
    const keywords = [label, kind, categories[category], category].join(" ").normalize("NFKC").toLowerCase();
    return terms.every(term => keywords.includes(term));
  });
  return (
    <div className="wb-popover-panel wb-popover-panel--shapes" aria-label="图形库" data-dragging={dragging}>
      <div className="wb-popover-title">点击添加，或拖到画布</div>
      <input
        type="search" ref={search} aria-label="搜索图形" placeholder="搜索图形名称或分类，如「流程图」"
        value={query} onChange={e => setQuery(e.target.value)}
        onKeyDown={e => {
          if (e.key !== "Enter" || e.nativeEvent.isComposing || e.keyCode === 229 || matches.length !== 1) return;
          e.preventDefault();
          onChoose(matches[0]!, draw);
        }}
      />
      <select aria-label="图形分类" value={filter} onChange={e => setFilter(e.target.value)}>
        <option value="">全部分类</option>
        {Object.entries(categories).map(([value,label]) => <option key={value} value={value}>{label}</option>)}
      </select>
      <label className="wb-draw-choice">
        <input type="checkbox" checked={draw} onChange={e => setDraw(e.target.checked)} />
        选好图形后在画布上绘制
      </label>
      <div className="wb-popover-grid wb-popover-grid--shapes">
        {matches.map(preset => (
          <button
            key={preset.kind}
            type="button"
            className={active === preset.kind ? "is-active" : ""}
            draggable
            onDrag={() => setDragging(true)}
            onDragStart={event => {
              onDragItem(preset);
              beginPaletteDrag(event, preset.label);
            }}
            onDragEnd={() => { setDragging(false); onDragItem(null); }}
            onClick={() => onChoose(preset, draw)}
          >
            <ShapeGeometrySvg shape={preset.kind} width={preset.defaultWidth} height={preset.defaultHeight}
              fill="transparent" stroke="currentColor" strokeWidth={10} strokeStyle="solid" />
            {preset.label}
          </button>
        ))}
      </div>
      {!matches.length && <div role="status" className="wb-popover-title">没有匹配的图形，请尝试其他名称</div>}
    </div>
  );
}
