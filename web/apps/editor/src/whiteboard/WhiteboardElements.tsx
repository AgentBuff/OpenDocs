import { AssetImage } from "../hooks/AssetImage.js";
import { TopicEdges, TopicEditor, type TopicAction } from "./WhiteboardTopics.js";
import type { CSSProperties, PointerEvent as ReactPointerEvent } from "react";
import { CardFace } from "./WhiteboardCards.js";
import { diagramFrame, isWhiteboardCard, type SceneElement } from "@open-office/schema/artifact";
import {
  EXTRA_SHAPE_PATHS,
  boolAttr,
  buildConnectorPath,
  buildSmoothStrokePath,
  isLocked,
  numAttr,
  resolveConnectorEndpoints,
  strAttr,
  textAlignment,
  type ConnectorRouting,
  type PathPoint,
  type Transform,
  type ResizeHandle,
  type WhiteboardShapeKind,
} from "./whiteboardTypes.js";

const HANDLES: readonly ResizeHandle[] = ["nw", "n", "ne", "e", "se", "s", "sw", "w"];

/** Render crisp vector SVG geometry for all 12+ Whiteboard shape presets. */
export function ShapeGeometrySvg({
  shape,
  width,
  height,
  fill,
  stroke,
  strokeWidth,
  strokeStyle,
}: {
  shape: WhiteboardShapeKind;
  width: number;
  height: number;
  fill: string;
  stroke: string;
  strokeWidth: number;
  strokeStyle: string;
}) {
  const w = Math.max(20, width);
  const h = Math.max(4, height);
  const pad = Math.max(2, strokeWidth);
  const iw = Math.max(4, w - pad * 2);
  const ih = Math.max(2, h - pad * 2);
  const dash =
    strokeStyle === "dashed" ? "8 5" : strokeStyle === "dotted" ? "2.5 4.5" : undefined;

  const common = {
    fill: fill === "transparent" ? "none" : fill,
    stroke,
    strokeWidth,
    strokeDasharray: dash,
    strokeLinejoin: "round" as const,
    strokeLinecap: "round" as const,
  };

  let body: React.ReactNode;
  switch (shape) {
    case "ellipse":
      body = <ellipse cx={w / 2} cy={h / 2} rx={iw / 2} ry={ih / 2} {...common} />;
      break;
    case "roundedRect":
      body = <rect x={pad} y={pad} width={iw} height={ih} rx={Math.min(18, ih * 0.35)} {...common} />;
      break;
    case "diamond":
      body = (
        <polygon
          points={`${w / 2},${pad} ${w - pad},${h / 2} ${w / 2},${h - pad} ${pad},${h / 2}`}
          {...common}
        />
      );
      break;
    case "triangle":
      body = (
        <polygon
          points={`${w / 2},${pad} ${w - pad},${h - pad} ${pad},${h - pad}`}
          {...common}
        />
      );
      break;
    case "parallelogram": {
      const skew = iw * 0.18;
      body = (
        <polygon
          points={`${pad + skew},${pad} ${w - pad},${pad} ${w - pad - skew},${h - pad} ${pad},${h - pad}`}
          {...common}
        />
      );
      break;
    }
    case "hexagon": {
      const dx = iw * 0.22;
      body = (
        <polygon
          points={`${pad + dx},${pad} ${w - pad - dx},${pad} ${w - pad},${h / 2} ${w - pad - dx},${h - pad} ${pad + dx},${h - pad} ${pad},${h / 2}`}
          {...common}
        />
      );
      break;
    }
    case "star": {
      const cx = w / 2;
      const cy = h / 2;
      const pts: string[] = [];
      for (let i = 0; i < 10; i += 1) {
        const angle = -Math.PI / 2 + (i * Math.PI) / 5;
        const r = i % 2 === 0 ? 0.5 : 0.22;
        pts.push(`${(cx + iw * r * Math.cos(angle)).toFixed(1)},${(cy + ih * r * Math.sin(angle)).toFixed(1)}`);
      }
      body = <polygon points={pts.join(" ")} {...common} />;
      break;
    }
    case "callout": {
      const tailH = Math.min(18, ih * 0.2);
      const boxH = Math.max(12, ih - tailH);
      body = (
        <path
          d={`M ${pad + 12} ${pad} H ${w - pad - 12} Q ${w - pad} ${pad} ${w - pad} ${pad + 12} V ${pad + boxH - 12} Q ${w - pad} ${pad + boxH} ${w - pad - 12} ${pad + boxH} H ${pad + iw * 0.36} L ${pad + iw * 0.22} ${h - pad} L ${pad + iw * 0.24} ${pad + boxH} H ${pad + 12} Q ${pad} ${pad + boxH} ${pad} ${pad + boxH - 12} V ${pad + 12} Q ${pad} ${pad} ${pad + 12} ${pad} Z`}
          {...common}
        />
      );
      break;
    }
    case "cylinder": {
      const ry = Math.min(18, ih * 0.16);
      body = (
        <>
          <path
            d={`M ${pad} ${pad + ry} V ${h - pad - ry} A ${iw / 2} ${ry} 0 0 0 ${w - pad} ${h - pad - ry} V ${pad + ry}`}
            {...common}
          />
          <ellipse cx={w / 2} cy={pad + ry} rx={iw / 2} ry={ry} {...common} />
        </>
      );
      break;
    }
    case "cloud":
      body = (
        <path
          d={`M ${pad + iw * 0.22} ${h - pad - ih * 0.14} H ${w - pad - iw * 0.18} C ${w - pad} ${h - pad - ih * 0.14} ${w - pad} ${pad + ih * 0.42} ${w - pad - iw * 0.18} ${pad + ih * 0.4} C ${w - pad - iw * 0.15} ${pad + ih * 0.08} ${pad + iw * 0.45} ${pad} ${pad + iw * 0.36} ${pad + ih * 0.22} C ${pad + iw * 0.12} ${pad + ih * 0.16} ${pad} ${pad + ih * 0.45} ${pad + iw * 0.12} ${pad + ih * 0.62} C ${pad} ${h - pad - ih * 0.22} ${pad + iw * 0.08} ${h - pad - ih * 0.14} ${pad + iw * 0.22} ${h - pad - ih * 0.14} Z`}
          {...common}
        />
      );
      break;
    case "arrowRight":
      body = (
        <polygon
          points={`${pad},${pad + ih * 0.26} ${pad + iw * 0.64},${pad + ih * 0.26} ${pad + iw * 0.64},${pad} ${w - pad},${h / 2} ${pad + iw * 0.64},${h - pad} ${pad + iw * 0.64},${pad + ih * 0.74} ${pad},${pad + ih * 0.74}`}
          {...common}
        />
      );
      break;
    case "line":
      body = <line x1={pad} y1={h / 2} x2={w - pad} y2={h / 2} stroke={stroke} strokeWidth={Math.max(2.5, strokeWidth)} strokeDasharray={dash} strokeLinecap="round" />;
      break;
    default:
      body = EXTRA_SHAPE_PATHS.has(shape) ? <path d={EXTRA_SHAPE_PATHS.get(shape)}
        transform={`translate(${pad} ${pad}) scale(${iw / 100} ${ih / 100})`} {...common} vectorEffect="non-scaling-stroke"
        strokeWidth={strokeWidth === 10 && stroke === "currentColor" ? 1.6 : strokeWidth} /> :
        <rect x={pad} y={pad} width={iw} height={ih} rx={6} {...common} />;
      break;
  }

  return (
    <svg className="wb-shape-svg" viewBox={`0 0 ${w} ${h}`} preserveAspectRatio="none" aria-hidden="true">
      {body}
    </svg>
  );
}

/** SVG overlay rendering all connectors, freehand paths, and live draft stroke/connector. */
export function WhiteboardVectorLayer({
  markerPrefix = "wb-live",
  elements,
  elementsById,
  previewMap,
  selectedIds,
  selectable = false,
  erasePreview,
  darkTheme = false,
  draftPath,
  draftConnector,
  onSelectConnector,
  onSelectPath,
}: {
  markerPrefix?: string;
  elements: readonly SceneElement[];
  elementsById: ReadonlyMap<string, SceneElement>;
  previewMap: ReadonlyMap<string, Transform>;
  selectedIds: ReadonlySet<string>;
  selectable?: boolean;
  erasePreview?: ReadonlySet<string>;
  darkTheme?: boolean;
  draftPath: { points: readonly PathPoint[]; stroke: string; strokeWidth: number; opacity: number } | null;
  draftConnector: { x1: number; y1: number; x2: number; y2: number; routing: ConnectorRouting; stroke: string } | null;
  onSelectConnector: (id: string, shift: boolean) => void;
  onSelectPath: (id: string, shift: boolean) => void;
}) {
  const connectors = elements.filter((el) => el.typeId === "whiteboard.connector");
  const paths = elements.filter((el) => el.typeId === "whiteboard.path");

  return (
    <svg className="wb-vector-layer" aria-hidden="false">
      <defs>
        <marker id={`${markerPrefix}-arrow-end`} viewBox="0 0 10 10" refX="8.5" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse">
          <path d="M 0 1.2 L 9 5 L 0 8.8 z" fill="context-stroke" />
        </marker>
        <marker id={`${markerPrefix}-arrow-start`} viewBox="0 0 10 10" refX="1.5" refY="5" markerWidth="7" markerHeight="7" orient="auto">
          <path d="M 10 1.2 L 1 5 L 10 8.8 z" fill="context-stroke" />
        </marker>
      </defs>
      <TopicEdges elements={elements} byId={elementsById} previews={previewMap} />

      {connectors.map((el) => {
        const { x1, y1, x2, y2 } = resolveConnectorEndpoints(el, elementsById, previewMap);
        const routing = (strAttr(el, "routing", "curved") as ConnectorRouting) || "curved";
        const rawStroke = strAttr(el, "stroke", "#4e5969");
        const stroke = darkTheme && (rawStroke === "#4e5969" || rawStroke === "#1d2129" || rawStroke === "#18181b") ? "#a1a1aa" : rawStroke;
        const strokeWidth = numAttr(el, "strokeWidth", 2);
        const strokeStyle = strAttr(el, "strokeStyle", "solid");
        const endArrow = strAttr(el, "endArrow", "arrow");
        const startArrow = strAttr(el, "startArrow", "none");
        const label = strAttr(el, "label", "");
        const selected = selectedIds.has(el.id);
        const { d, midX, midY } = buildConnectorPath(x1, y1, x2, y2, routing);
        const dash = strokeStyle === "dashed" ? "8 5" : strokeStyle === "dotted" ? "2.5 4.5" : undefined;
        return (
          <g key={el.id} data-element-id={el.id} className={`wb-connector-group${selected ? " is-selected" : ""}`}>
            <path
              d={d}
              fill="none"
              stroke="transparent"
              strokeWidth={16}
              className="wb-vector-hit"
              onPointerDown={(event) => {
                if (!selectable || event.button !== 0) return;
                event.stopPropagation();
                onSelectConnector(el.id, event.shiftKey);
              }}
            />
            <path
              d={d}
              fill="none"
              stroke={selected ? "var(--oo-color-accent)" : stroke}
              strokeWidth={selected ? strokeWidth + 1 : strokeWidth}
              strokeDasharray={dash}
              strokeLinecap="round"
              strokeLinejoin="round"
              markerStart={startArrow === "arrow" ? `url(#${markerPrefix}-arrow-start)` : undefined}
              markerEnd={endArrow !== "none" ? `url(#${markerPrefix}-arrow-end)` : undefined}
              pointerEvents="none"
            />
            {selected && (
              <>
                <circle cx={x1} cy={y1} r={4.5} fill="var(--oo-color-surface)" stroke="var(--oo-color-accent)" strokeWidth={2} pointerEvents="none" />
                <circle cx={x2} cy={y2} r={4.5} fill="var(--oo-color-surface)" stroke="var(--oo-color-accent)" strokeWidth={2} pointerEvents="none" />
              </>
            )}
            {label && (
              <g transform={`translate(${midX}, ${midY})`} pointerEvents="none">
                <rect
                  x={-44}
                  y={-12}
                  width={88}
                  height={24}
                  rx={6}
                  fill={darkTheme ? "#1c1c1f" : "var(--oo-color-surface, #ffffff)"}
                  stroke={selected ? "var(--oo-color-accent)" : darkTheme ? "rgba(255, 255, 255, 0.16)" : "var(--oo-color-border-strong, #c8c8d0)"}
                  strokeWidth={1.2}
                />
                <text x={0} y={4} textAnchor="middle" fontSize={12} fill={darkTheme ? "#f4f4f5" : "var(--oo-color-text, #18181b)"}>{label}</text>
              </g>
            )}
          </g>
        );
      })}

      {paths.map((el) => {
        const rawPoints = Array.isArray(el.attrs.points) ? (el.attrs.points as PathPoint[]) : [];
        if (rawPoints.length === 0) return null;
        const tr = previewMap.get(el.id) ?? el.transform;
        const d = buildSmoothStrokePath(rawPoints);
        const rawPathStroke = strAttr(el, "stroke", "#1d2129");
        const stroke = darkTheme && (rawPathStroke === "#1d2129" || rawPathStroke === "#18181b") ? "#f4f4f5" : rawPathStroke;
        const strokeWidth = numAttr(el, "strokeWidth", 3);
        const opacity = numAttr(el, "opacity", 1);
        const selected = selectedIds.has(el.id);
        return (
          <g
            key={el.id}
            data-element-id={el.id}
            transform={`translate(${tr.x}, ${tr.y})`}
            opacity={erasePreview?.has(el.id) ? 0.16 : 1}
            className={`wb-path-group${selected ? " is-selected" : ""}`}
          >
            <path
              d={d}
              fill="none"
              stroke="transparent"
              strokeWidth={Math.max(16, strokeWidth + 10)}
              strokeLinecap="round"
              className="wb-vector-hit"
              onPointerDown={(event) => {
                if (!selectable || event.button !== 0) return;
                event.stopPropagation();
                onSelectPath(el.id, event.shiftKey);
              }}
            />
            <path
              d={d}
              fill="none"
              stroke={stroke}
              strokeWidth={strokeWidth}
              opacity={opacity}
              strokeLinecap="round"
              strokeLinejoin="round"
              pointerEvents="none"
            />
            {selected && (
              <rect
                x={-4}
                y={-4}
                width={Math.max(16, tr.width + 8)}
                height={Math.max(16, tr.height + 8)}
                rx={6}
                fill="none"
                stroke="var(--oo-color-accent)"
                strokeWidth={1.5}
                strokeDasharray="5 4"
                pointerEvents="none"
              />
            )}
          </g>
        );
      })}

      {draftConnector && (() => {
        const { d } = buildConnectorPath(draftConnector.x1, draftConnector.y1, draftConnector.x2, draftConnector.y2, draftConnector.routing);
        return (
          <path
            d={d}
            fill="none"
            stroke={draftConnector.stroke}
            strokeWidth={2}
            strokeDasharray="6 4"
            markerEnd={`url(#${markerPrefix}-arrow-end)`}
            pointerEvents="none"
          />
        );
      })()}

      {draftPath && draftPath.points.length > 0 && (
        <path
          d={buildSmoothStrokePath(draftPath.points)}
          fill="none"
          stroke={draftPath.stroke}
          strokeWidth={draftPath.strokeWidth}
          opacity={draftPath.opacity}
          strokeLinecap="round"
          strokeLinejoin="round"
          pointerEvents="none"
        />
      )}
    </svg>
  );
}

/** Interactive HTML/SVG card for each non-vector scene element on the Whiteboard. */
export function WhiteboardElementItem({
  element,
  transform,
  selected,
  editing,
  darkTheme = false,
  softTheme = false,
  assetUrl,
  draftText,
  onDraftTextChange,
  onCommitText,
  onCancelText,
  onStartEdit,
  onTableCellChange,
  onPointerDown,
  onResizePointerDown,
  onContextMenu,
  onToggleCommentResolve,
  topicRoot = false,
  onExtendTopic,
  readOnly = false,
}: {
  topicRoot?: boolean;
  onExtendTopic?: (action: TopicAction) => void;
  readOnly?: boolean;
  element: SceneElement;
  transform: Transform;
  selected: boolean;
  editing: boolean;
  darkTheme?: boolean;
  softTheme?: boolean;
  assetUrl: (assetId: string) => string;
  draftText: string;
  onDraftTextChange: (value: string) => void;
  onCommitText: () => void;
  onCancelText: () => void;
  onStartEdit: () => void;
  onTableCellChange: (row: number, col: number, value: string) => void;
  onPointerDown: (event: ReactPointerEvent<HTMLDivElement>) => void;
  onResizePointerDown: (event: ReactPointerEvent<HTMLButtonElement>, handle: ResizeHandle) => void;
  onContextMenu: (event: React.MouseEvent<HTMLDivElement>) => void;
  onToggleCommentResolve: () => void;
}) {
  const locked = isLocked(element);
  const type = element.typeId;
  const opacity = numAttr(element, "opacity", 1);

  const rawTextColor = strAttr(element, "color", "#1d2129");
  const resolvedTextColor =
    darkTheme && type === "whiteboard.text" && (rawTextColor === "#1d2129" || rawTextColor === "#18181b" || rawTextColor === "#000000" || rawTextColor === "#333333")
      ? "#f4f4f5"
      : rawTextColor;

  const textStyle: CSSProperties = {
    fontFamily: strAttr(element, "fontFamily") || undefined,
    fontSize: `${numAttr(element, "fontSize", type === "whiteboard.text" ? 18 : 15)}px`,
    fontWeight: boolAttr(element, "bold") ? 700 : 400,
    fontStyle: boolAttr(element, "italic") ? "italic" : "normal",
    textDecoration: [
      boolAttr(element, "underline") ? "underline" : "",
      boolAttr(element, "strikethrough") ? "line-through" : "",
    ]
      .filter(Boolean)
      .join(" ") || undefined,
    color: resolvedTextColor,
    textAlign: textAlignment(element),
  };

  const wrapperStyle: CSSProperties = {
    left: transform.x,
    top: transform.y,
    width: Math.max(24, transform.width),
    ...(type === "whiteboard.text"
      ? { minHeight: Math.max(32, transform.height), height: "auto" }
      : { height: Math.max(24, transform.height) }),
    transform: transform.rotation ? `rotate(${transform.rotation}deg)` : undefined,
    opacity,
  };

  let inner: React.ReactNode = null;

  if (type === "whiteboard.topic") {
    const text = strAttr(element, "text");
    inner = <div className={topicRoot ? "wb-topic is-root" : "wb-topic"} title={text}>
      {editing && onExtendTopic ? <TopicEditor draft={draftText} change={onDraftTextChange} commit={onCommitText}
        cancel={onCancelText} extend={onExtendTopic} /> : <span>{text}</span>}
    </div>;
  } else if (isWhiteboardCard(element)) {
    inner = <CardFace item={element} assetUrl={assetUrl} />;
  } else if (type === "whiteboard.frame") {
    const title = strAttr(element, "title", "未命名分区");
    const diagram = diagramFrame(element);
    const rawFill = strAttr(element, "fill", "#ffffff");
    const rawStroke = strAttr(element, "stroke", "#d0d7e6");
    const isLightDefaultFrame = ["#ffffff", "#f8fafc", "#f0f7ff", "#f0fdf4"].includes(rawFill.toLowerCase());
    const fill = darkTheme && isLightDefaultFrame
      ? "#1c1c1f"
      : softTheme && isLightDefaultFrame
        ? "#fffdf9"
        : rawFill;
    const stroke = darkTheme && isLightDefaultFrame
      ? "rgba(255, 255, 255, 0.14)"
      : softTheme && isLightDefaultFrame
        ? "#e5dfd3"
        : rawStroke;
    inner = (
      <div className="wb-frame" data-grid={diagram?.kind === "page" ? diagram.grid : undefined} style={{ backgroundColor: diagram ? rawFill : fill, borderColor: diagram ? rawStroke : stroke, boxSizing: "border-box",
        borderWidth: Math.max(1, Math.min(8, numAttr(element, "strokeWidth", 1.5))) }}>
        {diagram?.kind === "pool" && <div className="wb-pool" data-vertical={diagram.vertical}>
          {diagram.lanes.map((name,i) => <div key={i}><span title={name}>{name}</span></div>)}
        </div>}
        <div className="wb-frame__label" onDoubleClick={(e) => { e.stopPropagation(); onStartEdit(); }}>
          {editing ? (
            <input
              aria-label="分区标题"
              autoFocus
              value={draftText}
              onChange={(e) => onDraftTextChange(e.target.value)}
              onBlur={onCommitText}
              onKeyDown={(e) => {
                if (e.key === "Enter") { e.preventDefault(); onCommitText(); }
                if (e.key === "Escape") { e.preventDefault(); onCancelText(); }
              }}
            />
          ) : (
            <span>{title}</span>
          )}
        </div>
      </div>
    );
  } else if (type === "whiteboard.sticky") {
    const fill = strAttr(element, "fill", "#fff3a8");
    const reaction = strAttr(element, "reaction", "");
    inner = (
      <div className="wb-sticky" style={{ background: fill }} onDoubleClick={(e) => { e.stopPropagation(); onStartEdit(); }}>
        {editing ? (
          <textarea
            aria-label="便签文字"
            autoFocus
            style={textStyle}
            value={draftText}
            onChange={(e) => onDraftTextChange(e.target.value)}
            onBlur={onCommitText}
            onKeyDown={(e) => {
              if (e.key === "Escape") { e.preventDefault(); onCancelText(); }
            }}
          />
        ) : (
          <div className="wb-sticky__body" style={textStyle}>
            {strAttr(element, "text", "") || <span className="wb-placeholder">双击输入便签…</span>}
          </div>
        )}
        {boolAttr(element, "showAuthor") && strAttr(element, "author") && (
          <span className="wb-sticky__author" aria-label="便签作者" title={strAttr(element, "author")}>{strAttr(element, "author")}</span>
        )}
        {reaction && <span className="wb-sticky__reaction" aria-label="表情反应">{reaction}</span>}
      </div>
    );
  } else if (type === "whiteboard.shape") {
    const shape = (strAttr(element, "shape", "rectangle") as WhiteboardShapeKind) || "rectangle";
    const fill = strAttr(element, "fill", "#e8f0ff");
    const stroke = strAttr(element, "stroke", "#2458d3");
    const strokeWidth = numAttr(element, "strokeWidth", 2);
    const strokeStyle = strAttr(element, "strokeStyle", "solid");
    inner = (
      <div className="wb-shape-box" onDoubleClick={(e) => { e.stopPropagation(); onStartEdit(); }}>
        <ShapeGeometrySvg
          shape={shape}
          width={transform.width}
          height={transform.height}
          fill={fill}
          stroke={stroke}
          strokeWidth={strokeWidth}
          strokeStyle={strokeStyle}
        />
        {shape !== "line" && (
          <div
            className="wb-shape-box__text"
            style={{
              padding: typeof element.attrs.textInset === "number" ? element.attrs.textInset : undefined,
              alignItems:
                strAttr(element, "verticalAlign", "center") === "top"
                  ? "flex-start"
                  : strAttr(element, "verticalAlign", "center") === "bottom"
                    ? "flex-end"
                    : "center",
              justifyContent:
                textAlignment(element) === "left"
                  ? "flex-start"
                  : textAlignment(element) === "right"
                    ? "flex-end"
                    : "center",
            }}
          >
            {editing ? (
              <textarea
                aria-label="图形文字"
                autoFocus
                style={textStyle}
                value={draftText}
                onChange={(e) => onDraftTextChange(e.target.value)}
                onBlur={onCommitText}
                onKeyDown={(e) => {
                  if (e.key === "Escape") { e.preventDefault(); onCancelText(); }
                }}
              />
            ) : (
              <span style={textStyle}>{strAttr(element, "text", "")}</span>
            )}
          </div>
        )}
      </div>
    );
  } else if (type === "whiteboard.text") {
    const highlight = strAttr(element, "highlight", "transparent");
    inner = (
      <div
        className="wb-text-box"
        style={{ background: highlight === "transparent" ? "transparent" : highlight }}
        onDoubleClick={(e) => { e.stopPropagation(); onStartEdit(); }}
      >
        {editing ? (
          <textarea
            aria-label="白板文字"
            autoFocus
            style={textStyle}
            value={draftText}
            onChange={(e) => onDraftTextChange(e.target.value)}
            onBlur={onCommitText}
            onKeyDown={(e) => {
              if (e.key === "Escape") { e.preventDefault(); onCancelText(); }
            }}
          />
        ) : (
          <div className="wb-text-box__body" style={textStyle}>
            {strAttr(element, "text", "") || <span className="wb-placeholder">双击编辑文字</span>}
          </div>
        )}
      </div>
    );
  } else if (type === "whiteboard.sticker") {
    const emoji = strAttr(element, "emoji", "⭐");
    const size = Math.max(28, Math.min(transform.width, transform.height) * 0.72);
    inner = (
      <div className="wb-sticker" style={{ fontSize: `${size}px` }} aria-label={`贴纸 ${emoji}`}>
        {emoji}
      </div>
    );
  } else if (type === "whiteboard.image") {
    const assetId = strAttr(element, "assetId");
    const alt = strAttr(element, "alt", "白板图片");
    const radius = numAttr(element, "borderRadius", 10);
    inner = (
      <div className="wb-image-card" style={{ borderRadius: `${radius}px` }}>
        {assetId ? (
          <AssetImage src={assetUrl(assetId)} alt={alt} draggable={false} />
        ) : (
          <div className="wb-image-card__fallback">{alt}</div>
        )}
      </div>
    );
  } else if (type === "whiteboard.comment") {
    const author = strAttr(element, "author", "我");
    const resolved = boolAttr(element, "resolved", false);
    inner = (
      <div className={`wb-comment-card${resolved ? " is-resolved" : ""}`} onDoubleClick={(e) => { e.stopPropagation(); onStartEdit(); }}>
        <div className="wb-comment-card__head">
          <span>💬 {author}</span>
          <button
            type="button"
            className="wb-comment-card__resolve"
            onMouseDown={(e) => {
              e.preventDefault();
              e.stopPropagation();
            }}
            onPointerDown={(e) => e.stopPropagation()}
            onClick={(e) => {
              e.stopPropagation();
              onToggleCommentResolve();
            }}
          >
            {resolved ? "已解决 ✓" : "标记解决"}
          </button>
        </div>
        {editing ? (
          <textarea
            aria-label="评论内容"
            autoFocus
            value={draftText}
            onChange={(e) => onDraftTextChange(e.target.value)}
            onBlur={onCommitText}
            onKeyDown={(e) => {
              if (e.key === "Escape") { e.preventDefault(); onCancelText(); }
            }}
          />
        ) : (
          <p className="wb-comment-card__body">
            {strAttr(element, "text", "") || <span className="wb-placeholder">双击输入评论内容…</span>}
          </p>
        )}
      </div>
    );
  } else if (type === "whiteboard.table") {
    const cells = Array.isArray(element.attrs.cells)
      ? (element.attrs.cells as string[][])
      : [["列 1", "列 2"], ["内容", "内容"]];
    const headerFill = strAttr(element, "headerFill", "#eef3ff");
    inner = (
      <div className="wb-table-card">
        <table>
          <tbody>
            {cells.map((row, rIdx) => (
              <tr key={rIdx} style={rIdx === 0 ? { background: headerFill } : undefined}>
                {row.map((val, cIdx) => (
                  <td key={cIdx}>
                    <input
                      key={`${element.id}:${rIdx}:${cIdx}:${val ?? ""}`}
                      aria-label={`表格第${rIdx + 1}行第${cIdx + 1}列`}
                      defaultValue={val ?? ""}
                      readOnly={locked}
                      onPointerDown={(e) => e.stopPropagation()}
                      onBlur={(e) => {
                        if (locked) return;
                        const next = e.currentTarget.value;
                        if (next !== (val ?? "")) onTableCellChange(rIdx, cIdx, next);
                      }}
                      onKeyDown={(e) => {
                        if (e.key === "Enter" && !e.nativeEvent.isComposing) {
                          e.preventDefault();
                          e.currentTarget.blur();
                        }
                      }}
                    />
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    );
  } else {
    inner = <div className="wb-generic-card">{type}</div>;
  }

  return (
    <div
      data-element-id={element.id}
      data-element-type={type}
      ref={readOnly ? node => { if (node) node.inert = !isWhiteboardCard(element); } : undefined}
      className={`wb-node wb-node--${type.replace("whiteboard.", "")}${selected ? " is-selected" : ""}${locked ? " is-locked" : ""}`}
      style={wrapperStyle}
      tabIndex={readOnly ? -1 : 0}
      role="group"
      aria-label={elementAriaLabel(element)}
      onPointerDown={onPointerDown}
      onDoubleClick={(e) => {
        e.stopPropagation();
        if (editing) return;
        if (
          type === "whiteboard.topic" ||
          type === "whiteboard.sticky" ||
          type === "whiteboard.shape" ||
          type === "whiteboard.text" ||
          type === "whiteboard.comment" ||
          type === "whiteboard.frame"
        ) {
          onStartEdit();
        }
      }}
      onContextMenu={onContextMenu}
    >
      {inner}
      {locked && selected && <span className="wb-lock-badge" title="已锁定">🔒</span>}
      {selected && !locked && !editing && (
        <div className="wb-handles" aria-hidden="true">
          {HANDLES.map((handle) => (
            <button
              key={handle}
              type="button"
              tabIndex={-1}
              className={`wb-handle wb-handle--${handle}`}
              onPointerDown={(event) => onResizePointerDown(event, handle)}
            />
          ))}
        </div>
      )}
    </div>
  );
}

function elementAriaLabel(el: SceneElement): string {
  switch (el.typeId) {
    case "whiteboard.frame": return `分区 ${strAttr(el, "title", "")}`.trim();
    case "whiteboard.sticky": return "便签";
    case "whiteboard.text": return "文字对象";
    case "whiteboard.shape": return `图形 ${strAttr(el, "shape", "rectangle")}`;
    case "whiteboard.sticker": return `贴纸 ${strAttr(el, "emoji", "")}`.trim();
    case "whiteboard.image": return `图片 ${strAttr(el, "alt", "")}`.trim();
    case "whiteboard.topic": return "脑图节点 " + strAttr(el, "text");
    case "whiteboard.link": return "链接卡片 " + strAttr(el, "title");
    case "whiteboard.artifact": return "在线文档卡片";
    case "whiteboard.attachment": return "附件 " + strAttr(el, "fileName");
    case "whiteboard.comment": return "评论便签";
    case "whiteboard.table": return "表格块";
    default: return el.typeId;
  }
}
