import { MarkerPalette, parseMarkers } from "./MindmapSupplementDialog.js";
import { useState } from "react";
import { Select } from "@open-office/ui";
import type {
  MindmapConnectorShape,
  MindmapConnectorStyle,
  MindmapEdge,
  MindmapLayoutKind,
  MindmapModel,
  MindmapNode,
  MindmapNodeShape,
  MindmapNodeStyle,
  MindmapNodeSupplement,
  MindmapTextAlign,
  RichText,
} from "@open-office/schema/artifact";
import { FontPicker } from "../typography/FontPicker.js";
import { MindmapAdvancedInspector, type MindmapAdvancedSelection } from "./MindmapAdvancedLayer.js";
import {
  MINDMAP_CANVAS_BACKGROUNDS,
  MINDMAP_FONT_SIZES,
  MINDMAP_LAYOUT_CARDS,
  MINDMAP_QUICK_NODE_STYLES,
  MINDMAP_SWATCH_COLORS,
  MINDMAP_THEMES,
  mindmapTheme,
  quickStyleToNodePatch,
  type nodeThemeColors,
} from "./appearance.js";

const SHAPE_OPTIONS: Array<[MindmapNodeShape, string]> = [
  ["roundedRectangle", "圆角矩形"],
  ["rectangle", "直角矩形"],
  ["pill", "胶囊形"],
  ["underline", "下划线"],
  ["ellipse", "椭圆形"],
  ["diamond", "菱形"],
];

export interface MindmapInspectorProps {
  activeTab: "canvas" | "style";
  onTabChange: (tab: "canvas" | "style") => void;
  model: MindmapModel;
  selected: MindmapNode | null;
  selectedEdge: MindmapEdge | null;
  selectedAdvanced: MindmapAdvancedSelection | null;
  defaultColors: ReturnType<typeof nodeThemeColors>;
  capabilities: ReadonlySet<string>;
  disabled: boolean;
  canvasBg: string;
  rainbowBranches: boolean;
  onCanvasBgChange: (hex: string) => void;
  onRainbowBranchesChange: (enabled: boolean) => void;
  onLayout: (layout: MindmapLayoutKind) => void;
  onTheme: (themeId: string) => void;
  onConnectorStyle: (patch: Partial<MindmapConnectorStyle>) => void;
  onNodeStyle: (patch: Partial<MindmapNodeStyle>) => void;
  onApplyStyleToSiblings: () => void;
  onResetAllNodeStyles: () => void;
  onExpandAll: () => void;
  onCollapseToLevel: (level: number) => void;
  onSupplement: (patch: Partial<MindmapNodeSupplement>) => void;
  onToggleMarker: (marker: string) => void;
  onUploadImage: (file: File) => Promise<void>;
  onToggleTextStyle: (field: "bold" | "italic" | "underline" | "strikethrough") => void;
  onTextFontFamily: (fontFamily: string) => void;
  onTextFontSize: (fontSize: number) => void;
  onUpdateEdge: (patch: { sourceId?: string; targetId?: string; label?: RichText | null }) => void;
  onEdgeStyle: (patch: Partial<MindmapConnectorStyle>) => void;
  onDeleteEdge: () => void;
  onUpdateAdvanced: (patch: Record<string, unknown>) => void;
  onDeleteAdvanced: () => void;
  onClose: () => void;
}

/**
 * Exact Tencent Docs `格式设置` right sidebar with `画布` and `样式` tabs,
 * plus automatic contextual inspectors for edges, summaries, boundaries, and formulas.
 */
export function MindmapInspector(props: MindmapInspectorProps) {
  const {
    activeTab,
    onTabChange,
    model,
    selected,
    selectedEdge,
    selectedAdvanced,
    defaultColors,
    capabilities,
    disabled,
    canvasBg,
    rainbowBranches,
    onCanvasBgChange,
    onRainbowBranchesChange,
    onLayout,
    onTheme,
    onConnectorStyle,
    onNodeStyle,
    onApplyStyleToSiblings,
    onResetAllNodeStyles,
    onExpandAll,
    onCollapseToLevel,
    onSupplement,
    onToggleMarker,
    onUploadImage,
    onToggleTextStyle,
    onTextFontFamily,
    onTextFontSize,
    onUpdateEdge,
    onEdgeStyle,
    onDeleteEdge,
    onUpdateAdvanced,
    onDeleteAdvanced,
    onClose,
  } = props;

  const [quickPage, setQuickPage] = useState(0);

  if (selectedAdvanced) {
    return (
      <div className="mm-inspector-shell">
        <div className="mm-inspector-shell__head">
          <strong>格式设置</strong>
          <button type="button" aria-label="关闭格式面板" onClick={onClose}>×</button>
        </div>
        <MindmapAdvancedInspector
          model={model}
          selection={selectedAdvanced}
          capabilities={capabilities}
          disabled={disabled}
          onUpdate={onUpdateAdvanced}
          onDelete={onDeleteAdvanced}
        />
      </div>
    );
  }

  const edgeUpdateDisabled = disabled || !capabilities.has("mindmap.updateEdge");
  const edgeStyleDisabled = disabled || !capabilities.has("mindmap.setEdgeStyle");
  const nodeTextPatchDisabled = disabled || !capabilities.has("mindmap.patchNodeTextRange");

  const pagePresets = MINDMAP_QUICK_NODE_STYLES.slice(quickPage * 8, quickPage * 8 + 8);
  const activeRunStyle = selected?.content?.runs[0]?.style;

  return (
    <aside className="mm-inspector-shell" aria-label="格式设置">
      <div className="mm-inspector-shell__head">
        <strong>格式设置</strong>
        <button type="button" aria-label="关闭格式面板" onClick={onClose}>×</button>
      </div>

      {selectedEdge ? (
        <div className="mm-inspector-body">
          <div className="mm-insp-section">
            <h3>关联线设置</h3>
            <label className="mm-insp-row">
              <span>起点主题</span>
              <Select size="sm" aria-label="关联线起点" disabled={edgeUpdateDisabled} value={selectedEdge.sourceId} onChange={(e) => onUpdateEdge({ sourceId: e.target.value })}>
                {model.nodes.map((n) => (
                  <option key={n.id} value={n.id} disabled={n.id === selectedEdge.targetId}>{n.content?.text || "未命名主题"}</option>
                ))}
              </Select>
            </label>
            <label className="mm-insp-row">
              <span>终点主题</span>
              <Select size="sm" aria-label="关联线终点" disabled={edgeUpdateDisabled} value={selectedEdge.targetId} onChange={(e) => onUpdateEdge({ targetId: e.target.value })}>
                {model.nodes.map((n) => (
                  <option key={n.id} value={n.id} disabled={n.id === selectedEdge.sourceId}>{n.content?.text || "未命名主题"}</option>
                ))}
              </Select>
            </label>
            <label className="mm-insp-stack">
              <span>关系标签</span>
              <input
                aria-label="关联线标签"
                disabled={edgeUpdateDisabled}
                key={`${selectedEdge.id}:label`}
                defaultValue={selectedEdge.label?.text ?? ""}
                placeholder="输入关联说明…"
                onBlur={(e) => onUpdateEdge({ label: e.currentTarget.value.trim() ? { text: e.currentTarget.value.trim(), runs: [] } : null })}
              />
            </label>
            <label className="mm-insp-row">
              <span>线条形状</span>
              <Select size="sm" aria-label="关联线线型" disabled={edgeStyleDisabled} value={selectedEdge.style.shape} onChange={(e) => onEdgeStyle({ shape: e.target.value as MindmapConnectorShape })}>
                <option value="curve">曲线</option>
                <option value="orthogonal">折线</option>
                <option value="straight">直线</option>
              </Select>
            </label>
            <label className="mm-insp-row">
              <span>线条颜色</span>
              <input aria-label="关联线颜色" disabled={edgeStyleDisabled} type="color" value={selectedEdge.style.color ?? "#9a57d5"} onChange={(e) => onEdgeStyle({ color: e.target.value })} />
            </label>
            <label className="mm-insp-row">
              <span>线条粗细</span>
              <input aria-label="关联线宽度" disabled={edgeStyleDisabled} type="number" min={1} max={10} step={0.5} value={selectedEdge.style.width} onChange={(e) => onEdgeStyle({ width: Number(e.target.value) })} />
            </label>
            <label className="mm-insp-check">
              <input aria-label="关联线虚线" disabled={edgeStyleDisabled} type="checkbox" checked={selectedEdge.style.dashed} onChange={(e) => onEdgeStyle({ dashed: e.target.checked })} />
              <span>使用虚线样式</span>
            </label>
            <button type="button" className="mm-insp-btn mm-insp-btn--danger" disabled={disabled || !capabilities.has("mindmap.deleteEdge")} onClick={onDeleteEdge}>
              删除关联线
            </button>
          </div>
        </div>
      ) : (
        <>
          <div className="mm-inspector-tabs" role="tablist" aria-label="格式设置分页">
            <button
              type="button"
              role="tab"
              aria-selected={activeTab === "canvas"}
              className={activeTab === "canvas" ? "is-active" : ""}
              onClick={() => onTabChange("canvas")}
            >
              画布
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={activeTab === "style"}
              className={activeTab === "style" ? "is-active" : ""}
              onClick={() => onTabChange("style")}
            >
              样式
            </button>
          </div>

          <div className="mm-inspector-body">
            {activeTab === "canvas" ? (
              <>
                <section className="mm-insp-section">
                  <h3>导图结构</h3>
                  <div className="mm-layout-grid" role="radiogroup" aria-label="导图结构选择">
                    {MINDMAP_LAYOUT_CARDS.map((card) => (
                      <button
                        key={card.kind}
                        type="button"
                        role="radio"
                        aria-checked={model.settings.layout === card.kind}
                        className={`mm-layout-card${model.settings.layout === card.kind ? " is-active" : ""}`}
                        disabled={disabled}
                        onClick={() => onLayout(card.kind)}
                      >
                        <LayoutMiniSvg kind={card.kind} />
                        <span>{card.label}</span>
                      </button>
                    ))}
                  </div>
                </section>

                <section className="mm-insp-section">
                  <h3>主题风格</h3>
                  <Select
                    size="sm"
                    aria-label="主题风格选择"
                    disabled={disabled}
                    value={mindmapTheme(model.settings.themeId).id}
                    onChange={(e) => onTheme(e.target.value)}
                  >
                    {MINDMAP_THEMES.map((t) => (
                      <option key={t.id} value={t.id}>{t.name}</option>
                    ))}
                  </Select>
                </section>

                <section className="mm-insp-section">
                  <h3>画布背景</h3>
                  <div className="mm-swatch-grid" role="group" aria-label="画布背景">
                    {MINDMAP_CANVAS_BACKGROUNDS.map((bg) => (
                      <button
                        key={bg.id}
                        type="button"
                        title={bg.label}
                        aria-label={`画布背景 ${bg.label}`}
                        aria-pressed={canvasBg === bg.value}
                        className={`mm-swatch${canvasBg === bg.value ? " is-active" : ""}`}
                        style={{ background: bg.value }}
                        onClick={() => onCanvasBgChange(bg.value)}
                      />
                    ))}
                  </div>
                </section>

                <section className="mm-insp-section">
                  <h3>分支连线</h3>
                  <label className="mm-insp-row">
                    <span>分支形状</span>
                    <Select
                      size="sm"
                      aria-label="连线"
                      disabled={disabled}
                      value={model.settings.connector.shape}
                      onChange={(e) => onConnectorStyle({ shape: e.target.value as MindmapConnectorShape })}
                    >
                      <option value="curve">平滑曲线</option>
                      <option value="orthogonal">直角折线</option>
                      <option value="straight">极简直线</option>
                    </Select>
                  </label>
                  <label className="mm-insp-row">
                    <span>连线粗细</span>
                    <Select
                      size="sm"
                      aria-label="连线粗细"
                      disabled={disabled}
                      value={model.settings.connector.width}
                      onChange={(e) => onConnectorStyle({ width: Number(e.target.value) })}
                    >
                      {[1, 1.5, 2, 3, 4].map((w) => (
                        <option key={w} value={w}>{w}px</option>
                      ))}
                    </Select>
                  </label>
                  <label className="mm-insp-check">
                    <input
                      type="checkbox"
                      aria-label="分支虚线"
                      disabled={disabled}
                      checked={model.settings.connector.dashed}
                      onChange={(e) => onConnectorStyle({ dashed: e.target.checked })}
                    />
                    <span>虚线分支连线</span>
                  </label>
                  <label className="mm-insp-check">
                    <input
                      type="checkbox"
                      aria-label="彩虹配色"
                      checked={rainbowBranches}
                      onChange={(e) => onRainbowBranchesChange(e.target.checked)}
                    />
                    <span>彩虹分支配色</span>
                  </label>
                </section>

                <section className="mm-insp-section">
                  <h3>快捷操作</h3>
                  <div className="mm-insp-btn-row">
                    <button type="button" className="mm-insp-btn" disabled={disabled} onClick={onExpandAll}>全部展开</button>
                    <button type="button" className="mm-insp-btn" disabled={disabled} onClick={() => onCollapseToLevel(1)}>收起到一级</button>
                  </div>
                  <button type="button" className="mm-insp-btn" disabled={disabled} onClick={onResetAllNodeStyles}>
                    重置全部自定义节点样式
                  </button>
                </section>
              </>
            ) : selected ? (
              <>
                <section className="mm-insp-section">
                  <div className="mm-insp-section__head">
                    <h3>快速节点样式</h3>
                    <div className="mm-pager">
                      <button type="button" aria-label="上一页快速样式" disabled={quickPage === 0} onClick={() => setQuickPage(0)}>‹</button>
                      <button type="button" aria-label="下一页快速样式" disabled={quickPage === 1} onClick={() => setQuickPage(1)}>›</button>
                    </div>
                  </div>
                  <div className="mm-quick-style-grid">
                    {pagePresets.map((preset) => (
                      <button
                        key={preset.id}
                        type="button"
                        title={preset.label}
                        disabled={disabled}
                        className="mm-quick-style-card"
                        style={{
                          background: preset.fillColor === "transparent" ? "#ffffff" : preset.fillColor,
                          color: preset.textColor,
                          borderColor: preset.borderColor,
                          borderWidth: preset.shape === "underline" ? "0 0 2px 0" : `${preset.borderWidth}px`,
                          borderRadius: preset.shape === "pill" ? "999px" : preset.shape === "underline" ? "0" : "6px",
                        }}
                        onClick={() => onNodeStyle(quickStyleToNodePatch(preset))}
                      >
                        主题
                      </button>
                    ))}
                  </div>
                </section>

                <section className="mm-insp-section">
                  <h3>形状与外观</h3>
                  <label className="mm-insp-row">
                    <span>节点形状</span>
                    <Select
                      size="sm"
                      aria-label="形状"
                      disabled={disabled}
                      value={selected.style.shape}
                      onChange={(e) => onNodeStyle({ shape: e.target.value as MindmapNodeShape })}
                    >
                      {SHAPE_OPTIONS.map(([val, lbl]) => (
                        <option key={val} value={val}>{lbl}</option>
                      ))}
                    </Select>
                  </label>
                  <div className="mm-insp-stack">
                    <span>填充颜色</span>
                    <div className="mm-swatch-grid">
                      {MINDMAP_SWATCH_COLORS.map((hex) => (
                        <button
                          key={hex}
                          type="button"
                          aria-label={`填充颜色 ${hex}`}
                          className={`mm-swatch${selected.style.fillColor === hex ? " is-active" : ""}`}
                          style={{ background: hex }}
                          disabled={disabled}
                          onClick={() => onNodeStyle({ fillColor: hex })}
                        />
                      ))}
                      <input
                        aria-label="填充"
                        className="mm-color-input"
                        type="color"
                        disabled={disabled}
                        value={asHexColor(selected.style.fillColor, defaultColors.fillColor)}
                        onChange={(e) => onNodeStyle({ fillColor: e.target.value })}
                      />
                    </div>
                  </div>
                  <label className="mm-insp-row">
                    <span>边框与粗细</span>
                    <div className="mm-insp-inline">
                      <input
                        aria-label="边框"
                        className="mm-color-input"
                        type="color"
                        disabled={disabled}
                        value={asHexColor(selected.style.borderColor, defaultColors.borderColor)}
                        onChange={(e) => onNodeStyle({ borderColor: e.target.value })}
                      />
                      <Select
                        size="sm"
                        aria-label="边框宽度"
                        disabled={disabled}
                        value={selected.style.borderWidth}
                        onChange={(e) => onNodeStyle({ borderWidth: Number(e.target.value) })}
                      >
                        <option value={0}>无边框</option>
                        <option value={1}>1px 细线</option>
                        <option value={2}>2px 常规</option>
                        <option value={3}>3px 粗线</option>
                      </Select>
                    </div>
                  </label>
                  <label className="mm-insp-row">
                    <span>最大宽度</span>
                    <div className="mm-insp-inline">
                      <input
                        aria-label="节点最大宽度"
                        type="number"
                        min={100}
                        max={640}
                        step={20}
                        disabled={disabled}
                        value={Math.round(selected.style.maxWidth)}
                        onChange={(e) => onNodeStyle({ maxWidth: Math.max(100, Math.min(640, Number(e.target.value) || 320)) })}
                      />
                      <button type="button" className="mm-insp-mini-btn" disabled={disabled} onClick={() => onNodeStyle({ minWidth: 96, maxWidth: 320 })}>
                        适应文字
                      </button>
                    </div>
                  </label>
                </section>

                <section className="mm-insp-section">
                  <h3>文字格式</h3>
                  <div className="mm-insp-inline">
                    <FontPicker
                      value={activeRunStyle?.fontFamily ?? ""}
                      disabled={nodeTextPatchDisabled}
                      onChange={onTextFontFamily}
                    />
                    <Select
                      inline
                      size="sm"
                      aria-label="主题字号"
                      disabled={nodeTextPatchDisabled}
                      value={activeRunStyle?.fontSize ?? 14}
                      onChange={(e) => onTextFontSize(Number(e.target.value))}
                    >
                      {MINDMAP_FONT_SIZES.map((sz) => (
                        <option key={sz} value={sz}>{sz}px</option>
                      ))}
                    </Select>
                  </div>
                  <div className="mm-insp-rich-bar">
                    <button type="button" aria-label="粗体" aria-pressed={activeRunStyle?.bold === true} className={activeRunStyle?.bold ? "is-active" : ""} disabled={nodeTextPatchDisabled} onClick={() => onToggleTextStyle("bold")}><b>B</b></button>
                    <button type="button" aria-label="斜体" aria-pressed={activeRunStyle?.italic === true} className={activeRunStyle?.italic ? "is-active" : ""} disabled={nodeTextPatchDisabled} onClick={() => onToggleTextStyle("italic")}><i>I</i></button>
                    <button type="button" aria-label="下划线" aria-pressed={activeRunStyle?.underline === true} className={activeRunStyle?.underline ? "is-active" : ""} disabled={nodeTextPatchDisabled} onClick={() => onToggleTextStyle("underline")}><u>U</u></button>
                    <button type="button" aria-label="删除线" aria-pressed={activeRunStyle?.strikethrough === true} className={activeRunStyle?.strikethrough ? "is-active" : ""} disabled={nodeTextPatchDisabled} onClick={() => onToggleTextStyle("strikethrough")}><s>S</s></button>
                    <input
                      aria-label="文字"
                      className="mm-color-input"
                      type="color"
                      disabled={disabled}
                      value={asHexColor(selected.style.textColor, defaultColors.textColor)}
                      onChange={(e) => onNodeStyle({ textColor: e.target.value })}
                    />
                    <Select
                      inline
                      size="sm"
                      aria-label="文字对齐"
                      disabled={disabled}
                      value={selected.style.textAlign}
                      onChange={(e) => onNodeStyle({ textAlign: e.target.value as MindmapTextAlign })}
                    >
                      <option value="start">左对齐</option>
                      <option value="center">居中</option>
                      <option value="end">右对齐</option>
                    </Select>
                  </div>
                </section>

                <section className="mm-insp-section">
                  <h3>图标与标记</h3>
                  <MarkerPalette markers={selected.supplement.markers} disabled={disabled || !capabilities.has("mindmap.setNodeSupplement")} onToggle={onToggleMarker} />
                  <label className="mm-insp-stack">
                    <span>自定义标签（逗号分隔）</span>
                    <input
                      aria-label="标记"
                      disabled={disabled}
                      key={`${selected.id}:markers:${selected.supplement.markers.join(",")}`}
                      defaultValue={selected.supplement.markers.join(", ")}
                      placeholder="重点, 待办"
                      onBlur={(e) =>
                        onSupplement({
                          markers: parseMarkers(e.currentTarget.value),
                        })
                      }
                    />
                  </label>
                </section>

                <section className="mm-insp-section">
                  <h3>补充内容</h3>
                  <label className="mm-insp-stack">
                    <span>备注</span>
                    <textarea
                      aria-label="备注"
                      rows={3}
                      disabled={disabled}
                      key={`${selected.id}:note:${selected.supplement.note?.text ?? ""}`}
                      defaultValue={selected.supplement.note?.text ?? ""}
                      placeholder="添加详细说明或会议要点…"
                      onBlur={(e) =>
                        onSupplement({
                          note: e.currentTarget.value.trim() ? { text: e.currentTarget.value.trim(), runs: [] } : null,
                        })
                      }
                    />
                  </label>
                  <label className="mm-insp-stack">
                    <span>超链接</span>
                    <input
                      aria-label="链接"
                      type="url"
                      disabled={disabled}
                      key={`${selected.id}:link:${selected.supplement.hyperlink ?? ""}`}
                      defaultValue={selected.supplement.hyperlink ?? ""}
                      placeholder="https://example.com"
                      onBlur={(e) => onSupplement({ hyperlink: e.currentTarget.value.trim() || null })}
                    />
                  </label>
                  <div className="mm-insp-stack">
                    <span>节点配图</span>
                    <div className="mm-insp-inline">
                      <label className="mm-file-upload-btn">
                        <span>上传图片…</span>
                        <input
                          aria-label="图片"
                          type="file"
                          accept="image/*"
                          className="sr-only"
                          disabled={disabled}
                          onChange={(e) => {
                            const file = e.target.files?.[0];
                            if (file) void onUploadImage(file);
                            e.currentTarget.value = "";
                          }}
                        />
                      </label>
                      {selected.supplement.image && (
                        <button type="button" className="mm-insp-mini-btn" disabled={disabled} onClick={() => onSupplement({ image: null })}>
                          移除图片
                        </button>
                      )}
                    </div>
                  </div>
                </section>
              </>
            ) : (
              <div className="mm-insp-empty">
                <p>请先在画布中选择一个主题，即可编辑快速样式、形状、字体、图标与备注。</p>
                <button type="button" className="mm-insp-btn" onClick={() => onTabChange("canvas")}>
                  查看画布设置
                </button>
              </div>
            )}
          </div>
          {activeTab === "style" && selected && (
            <div className="mm-inspector-footer">
              <button type="button" className="mm-insp-btn" disabled={disabled || !selected.parentId} onClick={onApplyStyleToSiblings}>
                应用到同级
              </button>
              <button
                type="button"
                className="mm-insp-btn"
                disabled={disabled || (!selected.style.fillColor && !selected.style.borderColor && !selected.style.textColor)}
                onClick={() => onNodeStyle({ fillColor: null, borderColor: null, textColor: null, borderWidth: 1, shape: "roundedRectangle" })}
              >
                重置样式
              </button>
            </div>
          )}
        </>
      )}
    </aside>
  );
}

export function LayoutMiniSvg({ kind }: { kind: MindmapLayoutKind }) {
  if (kind === "mindMap") {
    return (
      <svg viewBox="0 0 48 28" aria-hidden="true">
        <path d="M18 14H12V8H8M12 14V20H8M30 14H36V8H40M36 14V20H40" fill="none" stroke="currentColor" strokeWidth="1.4" />
        <rect x="18" y="10" width="12" height="8" rx="2.5" fill="currentColor" />
        <rect x="3" y="6" width="5" height="4" rx="1" fill="currentColor" opacity="0.55" />
        <rect x="3" y="18" width="5" height="4" rx="1" fill="currentColor" opacity="0.55" />
        <rect x="40" y="6" width="5" height="4" rx="1" fill="currentColor" opacity="0.55" />
        <rect x="40" y="18" width="5" height="4" rx="1" fill="currentColor" opacity="0.55" />
      </svg>
    );
  }
  if (kind === "logicalLeft") {
    return (
      <svg viewBox="0 0 48 28" aria-hidden="true">
        <path d="M31 14H22V7H12M22 14V21H12" fill="none" stroke="currentColor" strokeWidth="1.4" />
        <rect x="31" y="10" width="12" height="8" rx="2.5" fill="currentColor" />
        <rect x="5" y="5" width="8" height="4" rx="1" fill="currentColor" opacity="0.55" />
        <rect x="5" y="19" width="8" height="4" rx="1" fill="currentColor" opacity="0.55" />
      </svg>
    );
  }
  if (kind === "organization") {
    return (
      <svg viewBox="0 0 48 28" aria-hidden="true">
        <path d="M24 10V15M10 15H38M10 15V19M24 15V19M38 15V19" fill="none" stroke="currentColor" strokeWidth="1.4" />
        <rect x="17" y="3" width="14" height="7" rx="2" fill="currentColor" />
        <rect x="5" y="19" width="10" height="5" rx="1.2" fill="currentColor" opacity="0.55" />
        <rect x="19" y="19" width="10" height="5" rx="1.2" fill="currentColor" opacity="0.55" />
        <rect x="33" y="19" width="10" height="5" rx="1.2" fill="currentColor" opacity="0.55" />
      </svg>
    );
  }
  if (kind === "catalog") {
    return (
      <svg viewBox="0 0 48 28" aria-hidden="true">
        <path d="M12 10V23M12 15H18M12 22H18" fill="none" stroke="currentColor" strokeWidth="1.4" />
        <rect x="6" y="4" width="18" height="6" rx="2" fill="currentColor" />
        <rect x="18" y="13" width="20" height="4" rx="1" fill="currentColor" opacity="0.55" />
        <rect x="18" y="20" width="16" height="4" rx="1" fill="currentColor" opacity="0.55" />
      </svg>
    );
  }
  if (kind === "timelineHorizontal") {
    return (
      <svg viewBox="0 0 48 28" aria-hidden="true">
        <path d="M4 14H44M14 14V8M26 14V20M38 14V8" fill="none" stroke="currentColor" strokeWidth="1.5" />
        <rect x="9" y="4" width="10" height="4" rx="1" fill="currentColor" opacity="0.7" />
        <rect x="21" y="20" width="10" height="4" rx="1" fill="currentColor" opacity="0.7" />
        <rect x="33" y="4" width="10" height="4" rx="1" fill="currentColor" opacity="0.7" />
      </svg>
    );
  }
  if (kind === "timelineVertical") {
    return (
      <svg viewBox="0 0 48 28" aria-hidden="true">
        <path d="M24 3V25M24 8H33M24 15H15M24 22H33" fill="none" stroke="currentColor" strokeWidth="1.5" />
        <rect x="33" y="6" width="10" height="4" rx="1" fill="currentColor" opacity="0.7" />
        <rect x="5" y="13" width="10" height="4" rx="1" fill="currentColor" opacity="0.7" />
        <rect x="33" y="20" width="10" height="4" rx="1" fill="currentColor" opacity="0.7" />
      </svg>
    );
  }
  if (kind === "fishbone") {
    return (
      <svg viewBox="0 0 48 28" aria-hidden="true">
        <path d="M6 14H34M16 14L10 6M26 14L20 6M16 14L10 22M26 14L20 22" fill="none" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
        <polygon points="34,9 44,14 34,19" fill="currentColor" />
      </svg>
    );
  }
  // logicalRight default
  return (
    <svg viewBox="0 0 48 28" aria-hidden="true">
      <path d="M17 14H26V7H35M26 14V21H35" fill="none" stroke="currentColor" strokeWidth="1.4" />
      <rect x="5" y="10" width="12" height="8" rx="2.5" fill="currentColor" />
      <rect x="35" y="5" width="8" height="4" rx="1" fill="currentColor" opacity="0.55" />
      <rect x="35" y="19" width="8" height="4" rx="1" fill="currentColor" opacity="0.55" />
    </svg>
  );
}

function asHexColor(value: string | null, fallback: string): string {
  return value?.startsWith("#") && (value.length === 4 || value.length === 7) ? value : fallback;
}
