import { useAssetSource } from "../hooks/useAssetSource.js";
import { useState } from "react";
import { isWhiteboardCard, type WhiteboardCard, type SceneElement } from "@open-office/schema/artifact";
import { Popover, Select } from "@open-office/ui";
import { FontPicker } from "../typography/FontPicker.js";
import {
  boolAttr,
  FONT_SIZES,
  isLocked,
  numAttr,
  SHAPE_FILL_COLORS,
  SHAPE_PRESETS,
  STICKY_COLORS,
  strAttr,
  textAlignment,
  STROKE_COLORS,
  type ConnectorRouting,
  type LayerDirection,
  type LayerTargets,
  type StrokeStyle,
  type WhiteboardShapeKind,
} from "./whiteboardTypes.js";

export interface WhiteboardPropertyBarProps {
  selectedElements: readonly SceneElement[];
  screenPosition: { left: number; top: number };
  busy: boolean;
  layoutCount: number;
  branchLocked: boolean;
  parentLocked: boolean;
  onTopic: (action: "child" | "sibling" | "edit") => void;
  onEditLink: (item: SceneElement & WhiteboardCard) => void;
  onPatchAttrs: (patch: Record<string, unknown>) => void;
  reorderTargets: LayerTargets;
  onReorder: (dir: LayerDirection) => void;
  onDuplicate: () => void;
  onDelete: () => void;
  onToggleLock: () => void;
  onAlignMulti: (axis: "left" | "centerH" | "right" | "top" | "centerV" | "bottom") => void;
  onDistributeMulti: (axis: "horizontal" | "vertical") => void;
  onExportFrame: (frameId: string) => void;
  onPresentFrame?: (frameId: string) => void;
  onZoomToElement?: (elementId: string) => void;
  onSwapConnectorEnds?: () => void;
  assetUrl: (assetId: string) => string;
}

const REACTIONS = ["👍", "❤️", "🎉", "🔥", "💡", "✅", ""] as const;

export function WhiteboardPropertyBar({
  selectedElements,
  screenPosition,
  busy,
  onEditLink,
  layoutCount,
  branchLocked,
  parentLocked,
  onTopic,
  onPatchAttrs,
  reorderTargets,
  onReorder,
  onDuplicate,
  onDelete,
  onToggleLock,
  onAlignMulti,
  onDistributeMulti,
  onExportFrame,
  onPresentFrame,
  onZoomToElement,
  onSwapConnectorEnds,
  assetUrl,
}: WhiteboardPropertyBarProps) {
  const [fillOpen, setFillOpen] = useState(false);
  const [strokeOpen, setStrokeOpen] = useState(false);
  const [shapeOpen, setShapeOpen] = useState(false);
  const [textColorOpen, setTextColorOpen] = useState(false);
  const [moreOpen, setMoreOpen] = useState(false);

  const image = selectedElements.length === 1 && selectedElements[0]?.typeId === "whiteboard.image" ? selectedElements[0] : null;
  const original = useAssetSource(image ? assetUrl(strAttr(image, "assetId")) : "");
  if (selectedElements.length === 0) return null;

  const clampedLeft = Math.max(260, Math.min(window.innerWidth - 260, screenPosition.left));
  const clampedTop = Math.max(60, Math.min(window.innerHeight - 130, screenPosition.top));

  // Multi-selection bar
  if (selectedElements.length > 1) {
    const unlocked = selectedElements.filter(el => !isLocked(el)).length;
    return (
      <div
        className="wb-propbar"
        role="toolbar"
        aria-label="多选属性工具栏"
        style={{ left: clampedLeft, top: clampedTop }}
        onPointerDown={(e) => e.stopPropagation()}
      >
        <span className="wb-propbar__badge">已选 {selectedElements.length} 项</span>
        <span className="wb-propbar__sep" />
        <button type="button" title="左对齐" aria-label="左对齐" disabled={busy || layoutCount < 2} onClick={() => onAlignMulti("left")}>⫷</button>
        <button type="button" title="水平居中" aria-label="水平居中" disabled={busy || layoutCount < 2} onClick={() => onAlignMulti("centerH")}>⫶</button>
        <button type="button" title="右对齐" aria-label="右对齐" disabled={busy || layoutCount < 2} onClick={() => onAlignMulti("right")}>⫸</button>
        <button type="button" title="顶端对齐" aria-label="顶端对齐" disabled={busy || layoutCount < 2} onClick={() => onAlignMulti("top")}>⊤</button>
        <button type="button" title="垂直居中" aria-label="垂直居中" disabled={busy || layoutCount < 2} onClick={() => onAlignMulti("centerV")}>⊟</button>
        <button type="button" title="底端对齐" aria-label="底端对齐" disabled={busy || layoutCount < 2} onClick={() => onAlignMulti("bottom")}>⊥</button>
        {selectedElements.length >= 3 && (
          <>
            <span className="wb-propbar__sep" />
            <button type="button" title="水平等距分布" disabled={busy || layoutCount < 3} onClick={() => onDistributeMulti("horizontal")}>水平分布</button>
            <button type="button" title="垂直等距分布" disabled={busy || layoutCount < 3} onClick={() => onDistributeMulti("vertical")}>垂直分布</button>
          </>
        )}
        <span className="wb-propbar__sep" />
        <button type="button" title="复制副本 (⌘D)" disabled={busy} onClick={onDuplicate}>复制</button>
        <button type="button" className="is-danger" title="删除 (Delete)" disabled={busy || !unlocked || branchLocked} onClick={onDelete}>删除</button>
      </div>
    );
  }

  const el = selectedElements[0]!;
  const type = el.typeId;
  const locked = isLocked(el);
  const fontSize = numAttr(el, "fontSize", type === "whiteboard.text" ? 18 : 15);
  const supportsText = type === "whiteboard.text" || type === "whiteboard.sticky" || type === "whiteboard.shape";

  return (
    <div
      className="wb-propbar"
      role="toolbar"
      aria-label="对象属性浮窗"
      data-topic={type === "whiteboard.topic" || undefined}
      style={{ left: clampedLeft, top: clampedTop }}
      onPointerDown={(e) => e.stopPropagation()}
    >
      {/* Shape type switcher */}
      {type === "whiteboard.shape" && (
        <Popover
          open={shapeOpen}
          onOpenChange={setShapeOpen}
          placement="bottom-start"
          content={
            <div className="wb-popover-grid wb-popover-grid--shapes" role="menu" aria-label="切换图形类型">
              {SHAPE_PRESETS.map((preset) => (
                <button
                  key={preset.kind}
                  type="button"
                  role="menuitem"
                  className={strAttr(el, "shape") === preset.kind ? "is-active" : ""}
                  onClick={() => {
                    onPatchAttrs({ shape: preset.kind as WhiteboardShapeKind });
                    setShapeOpen(false);
                  }}
                >
                  {preset.label}
                </button>
              ))}
            </div>
          }
        >
          <button type="button" title="切换图形" disabled={busy || locked}>
            {SHAPE_PRESETS.find((p) => p.kind === strAttr(el, "shape"))?.label ?? "图形"} ▾
          </button>
        </Popover>
      )}

      {type === "whiteboard.shape" && strAttr(el, "shape") !== "line" && (
        <select aria-label="文字边距" title="文字边距" value={numAttr(el,"textInset",-1)} disabled={busy || locked}
          onChange={e => onPatchAttrs({textInset:Number(e.target.value)})}>
          <option value={-1} disabled>边距</option>
          {[0,4,8,12,16,24,32,48,64].map(n => <option key={n} value={n}>{n} px</option>)}
        </select>
      )}

      {/* Fill color for Sticky / Shape / Frame */}
      {(type === "whiteboard.sticky" || type === "whiteboard.shape" || type === "whiteboard.frame") && (
        <Popover
          open={fillOpen}
          onOpenChange={setFillOpen}
          placement="bottom-start"
          content={
            <div className="wb-swatch-row" role="listbox" aria-label="填充颜色">
              {(type === "whiteboard.sticky" ? STICKY_COLORS.map((c) => c.hex) : SHAPE_FILL_COLORS).map((hex) => (
                <button
                  key={hex}
                  type="button"
                  role="option"
                  aria-label={`填充 ${hex}`}
                  aria-selected={strAttr(el, "fill") === hex}
                  className={`wb-swatch${hex === "transparent" ? " is-transparent" : ""}`}
                  style={{ background: hex === "transparent" ? undefined : hex }}
                  onClick={() => {
                    onPatchAttrs({ fill: hex });
                    setFillOpen(false);
                  }}
                />
              ))}
            </div>
          }
        >
          <button type="button" title="填充颜色" aria-label="填充颜色" disabled={busy || locked} className="wb-propbar__color-btn">
            <span className="wb-color-dot" style={{ background: strAttr(el, "fill", "#fff3a8") }} />
          </button>
        </Popover>
      )}

      {/* Stroke color & width for Shape / Connector / Path / Frame */}
      {(type === "whiteboard.shape" || type === "whiteboard.connector" || type === "whiteboard.path" || type === "whiteboard.frame") && (
        <>
          <Popover
            open={strokeOpen}
            onOpenChange={setStrokeOpen}
            placement="bottom-start"
            content={
              <div className="wb-stroke-popover">
                <div className="wb-swatch-row" role="listbox" aria-label="描边颜色">
                  {STROKE_COLORS.map((hex) => (
                    <button
                      key={hex}
                      type="button"
                      role="option"
                      aria-label={`描边 ${hex}`}
                      className="wb-swatch"
                      style={{ background: hex }}
                      onClick={() => {
                        onPatchAttrs({ stroke: hex });
                        setStrokeOpen(false);
                      }}
                    />
                  ))}
                </div>
                <div className="wb-stroke-widths">
                  {[1, 2, 3, 5, 8].map((w) => (
                    <button
                      key={w}
                      type="button"
                      className={numAttr(el, "strokeWidth", type === "whiteboard.frame" ? 1.5 : 2) === w ? "is-active" : ""}
                      onClick={() => onPatchAttrs({ strokeWidth: w })}
                    >
                      {w}px
                    </button>
                  ))}
                </div>
                {type !== "whiteboard.path" && type !== "whiteboard.frame" && (
                  <div className="wb-stroke-widths">
                    {([["solid", "实线"], ["dashed", "虚线"], ["dotted", "点线"]] as Array<[StrokeStyle, string]>).map(([st, lbl]) => (
                      <button
                        key={st}
                        type="button"
                        className={strAttr(el, "strokeStyle", "solid") === st ? "is-active" : ""}
                        onClick={() => onPatchAttrs({ strokeStyle: st })}
                      >
                        {lbl}
                      </button>
                    ))}
                  </div>
                )}
              </div>
            }
          >
            <button type="button" title="边框/线条样式" aria-label="边框颜色" disabled={busy || locked} className="wb-propbar__color-btn">
              <span className="wb-color-ring" style={{ borderColor: strAttr(el, "stroke", "#2458d3") }} />
            </button>
          </Popover>
        </>
      )}

      {/* Connector-specific controls */}
      {type === "whiteboard.connector" && (
        <>
          <Select
            inline
            size="sm"
            aria-label="连线类型"
            disabled={busy || locked}
            value={strAttr(el, "routing", "curved")}
            onChange={(e) => onPatchAttrs({ routing: e.target.value as ConnectorRouting })}
          >
            <option value="straight">直线</option>
            <option value="elbow">折线</option>
            <option value="curved">曲线</option>
          </Select>
          <Select
            inline
            size="sm"
            aria-label="箭头样式"
            disabled={busy || locked}
            value={`${strAttr(el, "startArrow", "none")}:${strAttr(el, "endArrow", "arrow")}`}
            onChange={(e) => {
              const [startArrow, endArrow] = e.target.value.split(":");
              onPatchAttrs({ startArrow, endArrow });
            }}
          >
            <option value="none:arrow">单向箭头 →</option>
            <option value="arrow:arrow">双向箭头 ↔</option>
            <option value="none:none">无箭头 —</option>
          </Select>
          {onSwapConnectorEnds && (
            <button type="button" title="互换起点终点" aria-label="互换起终点" disabled={busy || locked} onClick={onSwapConnectorEnds}>
              ⇆
            </button>
          )}
          <input
            className="wb-propbar__inline-input"
            aria-label="连线标签"
            placeholder="连线文字…"
            disabled={busy || locked}
            value={strAttr(el, "label", "")}
            onChange={(e) => onPatchAttrs({ label: e.target.value })}
          />
        </>
      )}

      {type === "whiteboard.sticky" && strAttr(el, "author") && (
        <button type="button" disabled={busy || locked} aria-pressed={boolAttr(el, "showAuthor")}
          onClick={() => onPatchAttrs({ showAuthor: !boolAttr(el, "showAuthor") })}>
          {boolAttr(el, "showAuthor") ? "隐藏作者" : "显示作者"}
        </button>
      )}
      {/* Sticky reactions */}
      {type === "whiteboard.sticky" && (
        <Select
          inline
          size="sm"
          aria-label="表情反应"
          disabled={busy || locked}
          value={strAttr(el, "reaction", "")}
          onChange={(e) => onPatchAttrs({ reaction: e.target.value })}
        >
          <option value="">贴纸</option>
          {REACTIONS.filter(Boolean).map((emoji) => (
            <option key={emoji} value={emoji}>{emoji}</option>
          ))}
        </Select>
      )}

      {/* Text formatting controls */}
      {supportsText && (
        <>
          <span className="wb-propbar__sep" />
          {type === "whiteboard.text" && (
            <FontPicker
              value={strAttr(el, "fontFamily", "")}
              disabled={busy || locked}
              onChange={(fontFamily) => onPatchAttrs({ fontFamily })}
            />
          )}
          <Select
            inline
            size="sm"
            aria-label="字号"
            disabled={busy || locked}
            value={fontSize}
            onChange={(e) => onPatchAttrs({ fontSize: Number(e.target.value) })}
          >
            {[...new Set([...FONT_SIZES, fontSize])].sort((a, b) => a - b).map((sz) => (
              <option key={sz} value={sz}>{sz}</option>
            ))}
          </Select>
          <button
            type="button"
            aria-label="加粗"
            title="加粗"
            aria-pressed={boolAttr(el, "bold")}
            className={boolAttr(el, "bold") ? "is-active" : ""}
            disabled={busy || locked}
            onClick={() => onPatchAttrs({ bold: !boolAttr(el, "bold") })}
          >
            <b>B</b>
          </button>
          <button
            type="button"
            aria-label="斜体"
            title="斜体"
            aria-pressed={boolAttr(el, "italic")}
            className={boolAttr(el, "italic") ? "is-active" : ""}
            disabled={busy || locked}
            onClick={() => onPatchAttrs({ italic: !boolAttr(el, "italic") })}
          >
            <i>I</i>
          </button>
          <button
            type="button"
            aria-label="下划线"
            title="下划线"
            aria-pressed={boolAttr(el, "underline")}
            className={boolAttr(el, "underline") ? "is-active" : ""}
            disabled={busy || locked}
            onClick={() => onPatchAttrs({ underline: !boolAttr(el, "underline") })}
          >
            <u>U</u>
          </button>
          <button
            type="button"
            aria-label="删除线"
            title="删除线"
            aria-pressed={boolAttr(el, "strikethrough")}
            className={boolAttr(el, "strikethrough") ? "is-active" : ""}
            disabled={busy || locked}
            onClick={() => onPatchAttrs({ strikethrough: !boolAttr(el, "strikethrough") })}
          >
            <s>S</s>
          </button>
          <Popover
            open={textColorOpen}
            onOpenChange={setTextColorOpen}
            placement="bottom-start"
            content={
              <div className="wb-swatch-row" role="listbox" aria-label="文字颜色">
                {["#1d2129", "#4e5969", "#ffffff", "#2458d3", "#f53f3f", "#00b42a", "#ff7d00", "#722ed1"].map((hex) => (
                  <button
                    key={hex}
                    type="button"
                    role="option"
                    aria-label={`文字颜色 ${hex}`}
                    className="wb-swatch"
                    style={{ background: hex }}
                    onClick={() => {
                      onPatchAttrs({ color: hex });
                      setTextColorOpen(false);
                    }}
                  />
                ))}
              </div>
            }
          >
            <button type="button" aria-label="文字颜色" title="文字颜色" disabled={busy || locked}>
              <span style={{ borderBottom: `2.5px solid ${strAttr(el, "color", "#1d2129")}` }}>A</span>
            </button>
          </Popover>
          <button
            type="button"
            aria-label="切换对齐"
            title="切换水平对齐"
            disabled={busy || locked}
            onClick={() => {
              const cur = textAlignment(el);
              onPatchAttrs({ align: cur === "left" ? "center" : cur === "center" ? "right" : "left" });
            }}
          >
            {textAlignment(el) === "center" ? "居中" : textAlignment(el) === "right" ? "居右" : "居左"}
          </button>
        </>
      )}

      {/* Frame quick actions */}
      {type === "whiteboard.frame" && (
        <>
          <span className="wb-propbar__sep" />
          <button type="button" onClick={() => onExportFrame(el.id)}>生成分区图片</button>
          {onZoomToElement && (
            <button type="button" title="缩放至分区" onClick={() => onZoomToElement(el.id)}>聚焦</button>
          )}
          {onPresentFrame && (
            <button type="button" title="从本分区演示" onClick={() => onPresentFrame(el.id)}>▶ 演示</button>
          )}
        </>
      )}

      {type === "whiteboard.topic" && <>
        <button type="button" disabled={busy || locked} onMouseDown={e => e.preventDefault()} onClick={() => onTopic("child")}>子节点 <kbd>Tab</kbd></button>
        <button type="button" disabled={busy || locked || parentLocked} onMouseDown={e => e.preventDefault()} onClick={() => onTopic("sibling")}>同级节点 <kbd>Enter</kbd></button>
        <button type="button" disabled={busy || locked} onClick={() => onTopic("edit")}>编辑文字</button>
      </>}

      {isWhiteboardCard(el) && el.typeId === "whiteboard.link" && (
        <button type="button" disabled={busy || locked} onClick={() => onEditLink(el)}>编辑链接</button>
      )}

      {/* Image download link */}
      {type === "whiteboard.image" && strAttr(el, "assetId") && (
        <a
          className="wb-propbar__link"
          href={original || undefined}
          download={strAttr(el, "alt", "image")}
          title="下载原图"
        >
          原图
        </a>
      )}

      <span className="wb-propbar__sep" />
      <button type="button" title={locked ? "解除锁定 (⌘⇧L)" : "锁定 (⌘⇧L)"} aria-label={locked ? "解锁" : "锁定"} onClick={onToggleLock}>
        {locked ? "🔒" : "🔓"}
      </button>

      <Popover
        open={moreOpen}
        onOpenChange={setMoreOpen}
        placement="bottom-end"
        content={
          <div className="wb-menu-list" role="menu" aria-label="更多对象操作">
            <button type="button" role="menuitem" disabled={reorderTargets.front === undefined} onClick={() => { onReorder("front"); setMoreOpen(false); }}>移到顶层</button>
            <button type="button" role="menuitem" disabled={reorderTargets.forward === undefined} onClick={() => { onReorder("forward"); setMoreOpen(false); }}>上移一层</button>
            <button type="button" role="menuitem" disabled={reorderTargets.backward === undefined} onClick={() => { onReorder("backward"); setMoreOpen(false); }}>下移一层</button>
            <button type="button" role="menuitem" disabled={reorderTargets.back === undefined} onClick={() => { onReorder("back"); setMoreOpen(false); }}>移到底层</button>
            <hr />
            <button type="button" role="menuitem" disabled={busy} onClick={() => { onDuplicate(); setMoreOpen(false); }}>复制副本 (⌘D)</button>
            <button type="button" role="menuitem" className="is-danger" disabled={busy || locked || branchLocked} onClick={() => { onDelete(); setMoreOpen(false); }}>删除对象</button>
          </div>
        }
      >
        <button type="button" aria-label="更多操作" title="图层与更多操作">•••</button>
      </Popover>
      <button type="button" className="is-danger" aria-label="删除" title="删除 (Delete)" disabled={busy || locked || branchLocked} onClick={onDelete}>
        删除
      </button>
    </div>
  );
}
