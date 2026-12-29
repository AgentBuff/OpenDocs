import { startFileDownload } from "../interaction/fileDownload.js";
import { useEffect, useRef, useState } from "react";
import { parseRangeRef, rangeRef } from "@open-office/spreadsheet-ui";
import {
  CHART_PALETTE,
  CHART_TYPES,
  projectChartDataset,
  type ChartProjection,
  type ChartDataset,
  type ChartType,
  type SpreadsheetChartSpec,
} from "./chartEngine.js";

export interface SpreadsheetChartPanelProps {
  charts: readonly SpreadsheetChartSpec[];
  activeChartId: string | null;
  sheetId: string;
  projectWindow: ChartProjection;
  canEdit: boolean;
  canDelete: boolean;
  onSelectChart: (id: string) => void;
  onUpdateChart: (id: string, patch: Partial<Omit<SpreadsheetChartSpec, "id">>) => void;
  onDeleteChart: (id: string) => void;
  onCreateFromSelection: (type: ChartType) => void;
  onClose: () => void;
}

function formatAxisNumber(val: number): string {
  const abs = Math.abs(val);
  if (abs >= 1_000_000) return `${(val / 1_000_000).toFixed(1)}M`;
  if (abs >= 10_000) return `${(val / 10_000).toFixed(1)}万`;
  if (Number.isInteger(val)) return String(val);
  return val.toFixed(1);
}

function exportChartXml(svg: SVGSVGElement) {
  // External SVG readers and PNG rasterization do not inherit editor CSS.
  const copy = svg.cloneNode(true) as SVGSVGElement;
  copy.setAttribute("width", "1040");
  copy.setAttribute("height", "640");
  const nodes = copy.querySelectorAll<SVGElement>("[class]");
  svg.querySelectorAll<SVGElement>("[class]").forEach((node, index) => {
    const style = getComputedStyle(node);
    for (const prop of ["fill", "stroke", "stroke-width", "stroke-dasharray", "font-size", "font-weight", "font-family"]) {
      nodes[index].style.setProperty(prop, style.getPropertyValue(prop));
    }
  });
  return new XMLSerializer().serializeToString(copy);
}

function ChartField({ label, value, disabled, commit }: {
  label: string; value: string; disabled: boolean; commit: (input: string) => void;
}) {
  const [error, setError] = useState("");
  const [draft, setDraft] = useState<{ base: string; text: string } | null>(null);
  // A live revision may arrive between the first keystroke and blur.
  // Keep the user's text until they explicitly resolve a same-field edit.
  const conflict = draft && draft.base !== value && draft.text !== value;
  function discard() {
    setDraft(null);
    setError("");
  }
  function save() {
    if (!draft || disabled) return;
    try {
      if (draft.text !== value) commit(draft.text);
      discard();
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : "输入有误");
    }
  }
  return <div className="ss-chart-panel__input-group">
    <label className="ss-chart-panel__field">
      <span>{label}</span>
      <input type="text" aria-label={label} value={draft?.text ?? value} disabled={disabled}
        aria-invalid={!!error}
        onChange={event => {
          const text = event.currentTarget.value;
          setDraft(text === value ? null : { base: draft?.base ?? value, text });
          setError("");
        }}
        onKeyDown={event => {
          if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
          if (event.key === "Escape") {
            event.preventDefault();
            discard();
          } else if (event.key === "Enter") {
            event.preventDefault();
            if (!conflict) event.currentTarget.blur();
          }
        }}
        onBlur={() => { if (!conflict) save(); }}
      />
      {error && <span role="alert">{error}</span>}
    </label>
    {conflict && <div className="ss-chart-panel__conflict" role="alert">
      <span>{label}已更新为“{value || "空白"}”</span>
      <button type="button" className="ss-btn ss-btn--sm" onClick={discard}>采用新值</button>
      <button type="button" className="ss-btn ss-btn--sm" disabled={disabled} onClick={save}>保留输入</button>
    </div>}
  </div>;
}

// The side panel and the in-grid chart share a single projection per immutable
// snapshot. Drop the cached dataset when the last viewer leaves the viewport.
type ChartResult = { dataset?: ChartDataset; error?: string };
type ChartRead = { controller: AbortController; readers: number; result: Promise<ChartResult> };
const reads = new WeakMap<ChartProjection, WeakMap<SpreadsheetChartSpec, ChartRead>>();

export function useChartData(chart: SpreadsheetChartSpec | null, sheetId: string, project: ChartProjection) {
  const [projection, setProjection] = useState<{
    chart: SpreadsheetChartSpec; project: ChartProjection; result: ChartResult;
  } | null>(null);
  useEffect(() => {
    if (!chart) return;
    const cache = reads.get(project) ?? new WeakMap<SpreadsheetChartSpec, ChartRead>();
    reads.set(project, cache);
    let read = cache.get(chart);
    if (!read) {
      const controller = new AbortController();
      const result = projectChartDataset(sheetId, chart.range, chart.seriesInRows, project, controller.signal)
        .then(dataset => ({ dataset }))
        .catch(reason => ({ error: reason instanceof Error ? reason.message : "读取图表数据失败" }));
      read = { controller, readers: 0, result };
      cache.set(chart, read);
    }
    let subscribed = true;
    read.readers++;
    void read.result.then(result => { if (subscribed) setProjection({ chart, project, result }); });
    return () => {
      subscribed = false;
      if (--read.readers === 0) {
        cache.delete(chart);
        read.controller.abort();
      }
    };
  }, [chart, sheetId, project]);
  return projection?.chart === chart && projection.project === project ? projection.result : null;
}

export function SpreadsheetChartPanel({
  charts,
  activeChartId,
  sheetId,
  projectWindow,
  canEdit,
  canDelete,
  onSelectChart,
  onUpdateChart,
  onDeleteChart,
  onCreateFromSelection,
  onClose,
}: SpreadsheetChartPanelProps) {
  const svgRef = useRef<SVGSVGElement>(null);
  const activeChart = charts.find((c) => c.id === activeChartId) ?? charts[0] ?? null;

  const result = useChartData(activeChart, sheetId, projectWindow);

  const exportSvg = () => {
    const svg = svgRef.current;
    if (!svg || !activeChart) return;
    const xml = exportChartXml(svg);
    const blob = new Blob([xml], { type: "image/svg+xml;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${activeChart.title || "chart"}.svg`;
    document.body.appendChild(a);
    startFileDownload(a);
    a.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 2000);
  };

  const exportPng = () => {
    const svg = svgRef.current;
    if (!svg || !activeChart) return;
    const xml = exportChartXml(svg);
    const svgBlob = new Blob([xml], { type: "image/svg+xml;charset=utf-8" });
    const url = URL.createObjectURL(svgBlob);
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement("canvas");
      canvas.width = 1040;
      canvas.height = 640;
      const ctx = canvas.getContext("2d");
      if (ctx) {
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        canvas.toBlob((pngBlob) => {
          if (!pngBlob) return;
          const pngUrl = URL.createObjectURL(pngBlob);
          const a = document.createElement("a");
          a.href = pngUrl;
          a.download = `${activeChart.title || "chart"}.png`;
          document.body.appendChild(a);
          startFileDownload(a);
          a.remove();
          window.setTimeout(() => URL.revokeObjectURL(pngUrl), 2000);
        }, "image/png");
      }
      URL.revokeObjectURL(url);
    };
    img.src = url;
  };

  return (
    <aside className="ss-chart-panel" aria-label="图表面板">
      <header className="ss-chart-panel__header">
        <div className="ss-chart-panel__title-row">
          <strong>数据图表</strong>
          <span className="ss-chart-panel__count">{charts.length} 个图表</span>
        </div>
        <div className="ss-chart-panel__head-actions">
          <button type="button" className="ss-btn ss-btn--sm" disabled={!canEdit} onClick={() => onCreateFromSelection("column")}>
            ＋ 从选区新建
          </button>
          <button type="button" className="ss-modal__close" aria-label="关闭图表面板" onClick={onClose}>
            ×
          </button>
        </div>
      </header>

      {charts.length > 1 && (
        <div className="ss-chart-panel__tabs">
          {charts.map((chart) => (
            <button
              key={chart.id}
              type="button"
              className={`ss-chart-panel__tab${chart.id === activeChart?.id ? " is-active" : ""}`}
              onClick={() => onSelectChart(chart.id)}
            >
              {chart.title || "未命名图表"}
            </button>
          ))}
        </div>
      )}

      {!activeChart ? (
        <div className="ss-chart-panel__empty">
          <p>请先选中包含数据的单元格区域，点击下方按钮生成交互式图表。</p>
          <button type="button" className="ss-btn ss-btn--primary" disabled={!canEdit} onClick={() => onCreateFromSelection("column")}>
            生成柱状图
          </button>
        </div>
      ) : (
        <div className="ss-chart-panel__body">
          <div className="ss-chart-panel__canvas">
            <button type="button" className="ss-chart-panel__locate" onClick={() => onSelectChart(activeChart.id)}
              title="定位到工作表中的图表">定位</button>
            {result?.dataset ? <ChartSvg svgRef={svgRef} chart={activeChart} dataset={result.dataset} />
              : result?.error ? <p role="alert">{result.error}</p> : <p role="status">正在计算图表…</p>}
          </div>

          <div className="ss-chart-panel__controls">
            <ChartField key={`title:${activeChart.id}`} label="图表标题" value={activeChart.title}
              disabled={!canEdit} commit={title => onUpdateChart(activeChart.id, { title })} />
            <ChartField key={`range:${activeChart.id}`} label="数据范围" value={rangeRef(activeChart.range)}
              disabled={!canEdit} commit={input => {
                const ref = input.trim();
                if (!/^\$?[a-z]{1,3}\$?[1-9]\d{0,6}(?::\$?[a-z]{1,3}\$?[1-9]\d{0,6})?$/i.test(ref)) throw new Error("请输入有效范围，例如 A1:B6");
                const range = parseRangeRef(ref.replaceAll("$", ""));
                if (range.endRow >= 1_048_576 || range.endColumn >= 16_384) throw new Error("数据范围超出工作表边界");
                if (rangeRef(range) !== rangeRef(activeChart.range)) onUpdateChart(activeChart.id, { range });
              }} />

            <div className="ss-chart-panel__field">
              <span>图表类型</span>
              <div className="ss-chart-panel__types" role="radiogroup" aria-label="图表类型">
                {CHART_TYPES.map((item) => (
                  <button
                    key={item.id}
                    type="button"
                    disabled={!canEdit}
                    aria-pressed={activeChart.type === item.id}
                    className={`ss-chart-panel__type-btn${activeChart.type === item.id ? " is-active" : ""}`}
                    onClick={() => onUpdateChart(activeChart.id, { type: item.id })}
                  >
                    {item.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="ss-chart-panel__toggles">
              <label>
                <input
                  type="checkbox"
                  disabled={!canEdit}
                  checked={activeChart.seriesInRows}
                  onChange={(event) => onUpdateChart(activeChart.id, { seriesInRows: event.target.checked })}
                />
                <span>切换行/列系列</span>
              </label>
              <label>
                <input
                  type="checkbox"
                  disabled={!canEdit}
                  checked={activeChart.showLegend}
                  onChange={(event) => onUpdateChart(activeChart.id, { showLegend: event.target.checked })}
                />
                <span>显示图例</span>
              </label>
              <label>
                <input
                  type="checkbox"
                  disabled={!canEdit}
                  checked={activeChart.showDataLabels}
                  onChange={(event) => onUpdateChart(activeChart.id, { showDataLabels: event.target.checked })}
                />
                <span>显示数值标签</span>
              </label>
            </div>

            <div className="ss-chart-panel__footer-actions">
              <button type="button" className="ss-btn ss-btn--sm" disabled={!result?.dataset} onClick={exportSvg}>
                导出 SVG
              </button>
              <button type="button" className="ss-btn ss-btn--sm" disabled={!result?.dataset} onClick={exportPng}>
                导出 PNG
              </button>
              <button
                type="button"
                className="ss-btn ss-btn--sm ss-btn--danger"
                disabled={!canDelete}
                onClick={() => onDeleteChart(activeChart.id)}
              >
                删除图表
              </button>
            </div>
          </div>
        </div>
      )}
    </aside>
  );
}

export function ChartSvg({
  svgRef,
  aspect,
  chart,
  dataset,
}: {
  svgRef?: React.RefObject<SVGSVGElement>;
  aspect?: number;
  chart: SpreadsheetChartSpec;
  dataset: ChartDataset;
}) {
  const W = aspect ? Math.max(340, 320 * aspect) : 520;
  const H = aspect ? W / aspect : 320;
  const padTop = 36;
  const padBottom = chart.showLegend ? 54 : 34;
  const padLeft = 56;
  const padRight = 22;
  const plotW = W - padLeft - padRight;
  const plotH = H - padTop - padBottom;

  const { categories, series } = dataset;
  const hasData = categories.length > 0 && series.length > 0;
  const allValues = series.flatMap((s) => s.values);
  const rawMax = allValues.length > 0 ? Math.max(...allValues, 0) : 10;
  const rawMin = allValues.length > 0 ? Math.min(...allValues, 0) : 0;
  const maxVal = rawMax === rawMin ? rawMax + 10 : rawMax * 1.12;
  const minVal = rawMin < 0 ? rawMin * 1.12 : 0;
  const span = Math.max(1e-6, maxVal - minVal);
  const yOf = (v: number) => padTop + plotH - ((v - minVal) / span) * plotH;
  const zeroY = yOf(0);
  const xValues = categories.map(Number);
  const scaledX = chart.type === "scatter" && xValues.length > 0 && xValues.every(Number.isFinite);
  const minX = scaledX ? Math.min(...xValues) : 0;
  const maxX = scaledX ? Math.max(...xValues) : 0;
  const xOf = (index: number) => scaledX && minX < maxX
    ? padLeft + 6 + (plotW - 12) * (xValues[index] - minX) / (maxX - minX)
    : padLeft + (plotW / Math.max(1, categories.length)) * (index + 0.5);

  return (
    <svg
      ref={svgRef}
      className="ss-chart-svg"
      viewBox={`0 0 ${W} ${H}`}
      role="img"
      aria-label={chart.title || "数据图表"}
    >
      <rect x="0" y="0" width={W} height={H} rx="10" className="ss-chart-svg__bg" />
      <text x={W / 2} y="22" textAnchor="middle" className="ss-chart-svg__title">
        {chart.title || "数据图表"}
      </text>

      {!hasData ? (
        <text x={W / 2} y={H / 2} textAnchor="middle" className="ss-chart-svg__empty">
          选区内暂无可绘制的数值数据
        </text>
      ) : chart.type === "pie" || chart.type === "donut" ? (
        <PieChartLayer
          W={W}
          H={H}
          padTop={padTop}
          padBottom={padBottom}
          categories={categories}
          values={series[0]!.values}
          donut={chart.type === "donut"}
          showDataLabels={chart.showDataLabels}
        />
      ) : chart.type === "bar" ? (
        <HorizontalBarLayer
          padLeft={padLeft + 24}
          padTop={padTop}
          plotW={plotW - 24}
          plotH={plotH}
          categories={categories}
          series={series}
          minVal={minVal}
          maxVal={maxVal}
          showDataLabels={chart.showDataLabels}
        />
      ) : (
        <>
          {/* Horizontal grid lines & Y axis */}
          {[0, 0.25, 0.5, 0.75, 1].map((t) => {
            const val = minVal + span * t;
            const y = yOf(val);
            return (
              <g key={t}>
                <line x1={padLeft} x2={W - padRight} y1={y} y2={y} className="ss-chart-svg__gridline" />
                <text x={padLeft - 8} y={y + 4} textAnchor="end" className="ss-chart-svg__tick">
                  {formatAxisNumber(val)}
                </text>
              </g>
            );
          })}
          <line x1={padLeft} x2={W - padRight} y1={zeroY} y2={zeroY} className="ss-chart-svg__axis" />
          <line x1={padLeft} x2={padLeft} y1={padTop} y2={padTop + plotH} className="ss-chart-svg__axis" />

          {/* Category labels */}
          {categories.map((cat, idx) => {
            const cx = xOf(idx);
            return (
              <text key={`${cat}-${idx}`} x={cx} y={padTop + plotH + 16} textAnchor="middle" className="ss-chart-svg__tick">
                {cat.length > 8 ? `${cat.slice(0, 7)}…` : cat}
              </text>
            );
          })}

          {chart.type === "column" && (
            <g>
              {categories.map((_, catIdx) => {
                const groupW = plotW / Math.max(1, categories.length);
                const innerW = groupW * 0.72;
                const barW = Math.max(6, innerW / Math.max(1, series.length) - 2);
                const groupStart = padLeft + catIdx * groupW + (groupW - innerW) / 2;
                return series.map((s, sIdx) => {
                  const val = s.values[catIdx] ?? 0;
                  const yVal = yOf(val);
                  const top = Math.min(yVal, zeroY);
                  const h = Math.max(1, Math.abs(zeroY - yVal));
                  const x = groupStart + sIdx * (barW + 2);
                  return (
                    <g key={`${catIdx}-${sIdx}`}>
                      <rect x={x} y={top} width={barW} height={h} rx="3" fill={s.color}>
                        <title>{`${categories[catIdx]} · ${s.name}: ${val}`}</title>
                      </rect>
                      {chart.showDataLabels && (
                        <text x={x + barW / 2} y={top - 4} textAnchor="middle" className="ss-chart-svg__datalabel">
                          {formatAxisNumber(val)}
                        </text>
                      )}
                    </g>
                  );
                });
              })}
            </g>
          )}

          {(chart.type === "line" || chart.type === "area") && (
            <g>
              {series.map((s, sIdx) => {
                const step = plotW / Math.max(1, categories.length);
                const pts = categories.map((_, idx) => ({
                  x: padLeft + step * (idx + 0.5),
                  y: yOf(s.values[idx] ?? 0),
                  val: s.values[idx] ?? 0,
                  cat: categories[idx]!,
                }));
                const linePath = pts.map((p, i) => `${i === 0 ? "M" : "L"}${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" ");
                const areaPath =
                  pts.length > 0
                    ? `${linePath} L${pts[pts.length - 1]!.x.toFixed(1)},${zeroY.toFixed(1)} L${pts[0]!.x.toFixed(1)},${zeroY.toFixed(1)} Z`
                    : "";
                return (
                  <g key={sIdx}>
                    {chart.type === "area" && areaPath && (
                      <path d={areaPath} fill={s.color} fillOpacity="0.18" />
                    )}
                    <path d={linePath} fill="none" stroke={s.color} strokeWidth="2.4" strokeLinecap="round" strokeLinejoin="round" />
                    {pts.map((p, idx) => (
                      <g key={idx}>
                        <circle cx={p.x} cy={p.y} r="3.8" fill={s.color} stroke="#ffffff" strokeWidth="1.5">
                          <title>{`${p.cat} · ${s.name}: ${p.val}`}</title>
                        </circle>
                        {chart.showDataLabels && (
                          <text x={p.x} y={p.y - 7} textAnchor="middle" className="ss-chart-svg__datalabel">
                            {formatAxisNumber(p.val)}
                          </text>
                        )}
                      </g>
                    ))}
                  </g>
                );
              })}
            </g>
          )}

          {chart.type === "scatter" && (
            <g>
              {series.map((s, sIdx) => {
                return categories.map((cat, idx) => {
                  const val = s.values[idx] ?? 0;
                  const cx = xOf(idx);
                  const cy = yOf(val);
                  return (
                    <g key={`${sIdx}-${idx}`}>
                      <circle cx={cx} cy={cy} r="5" fill={s.color} fillOpacity="0.82" stroke="#ffffff" strokeWidth="1.2">
                        <title>{`${cat} · ${s.name}: ${val}`}</title>
                      </circle>
                      {chart.showDataLabels && (
                        <text x={cx} y={cy - 8} textAnchor="middle" className="ss-chart-svg__datalabel">
                          {formatAxisNumber(val)}
                        </text>
                      )}
                    </g>
                  );
                });
              })}
            </g>
          )}
        </>
      )}

      {/* Legend */}
      {hasData && chart.showLegend && (
        <g transform={`translate(${padLeft}, ${H - 14})`}>
          {(chart.type === "pie" || chart.type === "donut"
            ? categories.slice(0, Math.min(6, Math.floor((W - padLeft) / 78))).map((cat, idx) => ({ name: cat, color: CHART_PALETTE[idx % CHART_PALETTE.length] }))
            : series.slice(0, Math.min(6, Math.floor((W - padLeft) / 78))).map((s) => ({ name: s.name, color: s.color }))
          ).map((item, idx) => (
            <g key={`${item.name}-${idx}`} transform={`translate(${idx * 78}, 0)`}>
              <rect x="0" y="-8" width="9" height="9" rx="2" fill={item.color} />
              <text x="13" y="0" className="ss-chart-svg__legend">
                {item.name.length > 7 ? `${item.name.slice(0, 6)}…` : item.name}
              </text>
            </g>
          ))}
        </g>
      )}
    </svg>
  );
}

function HorizontalBarLayer({
  padLeft,
  padTop,
  plotW,
  plotH,
  categories,
  series,
  minVal,
  maxVal,
  showDataLabels,
}: {
  padLeft: number;
  padTop: number;
  plotW: number;
  plotH: number;
  categories: string[];
  series: ChartDataset["series"];
  minVal: number;
  maxVal: number;
  showDataLabels: boolean;
}) {
  const xOf = (value: number) => padLeft + plotW * (value - minVal) / Math.max(1e-6, maxVal - minVal);
  const zeroX = xOf(0);
  const groupH = plotH / Math.max(1, categories.length);
  return (
    <g>
      <line x1={zeroX} x2={zeroX} y1={padTop} y2={padTop + plotH} className="ss-chart-svg__axis" />
      {categories.map((cat, cIdx) => {
        const innerH = groupH * 0.72;
        const barH = Math.max(6, innerH / Math.max(1, series.length) - 2);
        const startY = padTop + cIdx * groupH + (groupH - innerH) / 2;
        return (
          <g key={`${cat}-${cIdx}`}>
            <text x={padLeft - 8} y={padTop + cIdx * groupH + groupH / 2 + 4} textAnchor="end" className="ss-chart-svg__tick">
              {cat.length > 8 ? `${cat.slice(0, 7)}…` : cat}
            </text>
            {series.map((s, sIdx) => {
              const val = s.values[cIdx] ?? 0;
              const w = Math.abs(xOf(val) - zeroX);
              const y = startY + sIdx * (barH + 2);
              const label = formatAxisNumber(val);
              const labelWidth = label.length * 9 + 10;
              const inside = w >= labelWidth;
              const right = inside ? val < 0 : xOf(val) + labelWidth <= padLeft + plotW;
              return (
                <g key={`${cIdx}-${sIdx}`}>
                  <rect x={Math.min(xOf(val), zeroX)} y={y} width={w} height={barH} rx="3" fill={s.color}>
                    <title>{`${cat} · ${s.name}: ${val}`}</title>
                  </rect>
                  {showDataLabels && (
                    <text x={inside ? xOf(val) + (right ? 6 : -6) : right ? Math.max(zeroX, xOf(val)) + 5 : Math.min(zeroX, xOf(val)) - 5}
                      textAnchor={right ? "start" : "end"} y={y + barH / 2 + 4} className="ss-chart-svg__datalabel"
                      style={inside ? { fill: "#fff" } : undefined}>
                      {label}
                    </text>
                  )}
                </g>
              );
            })}
          </g>
        );
      })}
    </g>
  );
}

function PieChartLayer({
  W,
  H,
  padTop,
  padBottom,
  categories,
  values,
  donut,
  showDataLabels,
}: {
  W: number;
  H: number;
  padTop: number;
  padBottom: number;
  categories: string[];
  values: number[];
  donut: boolean;
  showDataLabels: boolean;
}) {
  const cx = W / 2;
  const cy = padTop + (H - padTop - padBottom) / 2;
  const r = Math.min(W, H - padTop - padBottom) * 0.39;
  const innerR = donut ? r * 0.54 : 0;
  const positive = values.map((v) => Math.max(0, v));
  const total = positive.reduce((a, b) => a + b, 0);
  if (total <= 0) {
    return (
      <text x={cx} y={cy} textAnchor="middle" className="ss-chart-svg__empty">
        饼图需要正数值数据
      </text>
    );
  }
  let angle = -Math.PI / 2;
  return (
    <g>
      {positive.map((val, idx) => {
        const slice = (val / total) * Math.PI * 2;
        if (slice <= 0) return null;
        const start = angle;
        // A single 360° SVG arc has coincident endpoints and disappears.
        const end = angle + Math.min(slice, 2 * Math.PI - 1e-6);
        angle = end;
        const largeArc = slice > Math.PI ? 1 : 0;
        const x1 = cx + r * Math.cos(start);
        const y1 = cy + r * Math.sin(start);
        const x2 = cx + r * Math.cos(end);
        const y2 = cy + r * Math.sin(end);
        let d: string;
        if (donut) {
          const ix1 = cx + innerR * Math.cos(end);
          const iy1 = cy + innerR * Math.sin(end);
          const ix2 = cx + innerR * Math.cos(start);
          const iy2 = cy + innerR * Math.sin(start);
          d = `M${x1},${y1} A${r},${r} 0 ${largeArc} 1 ${x2},${y2} L${ix1},${iy1} A${innerR},${innerR} 0 ${largeArc} 0 ${ix2},${iy2} Z`;
        } else {
          d = `M${cx},${cy} L${x1},${y1} A${r},${r} 0 ${largeArc} 1 ${x2},${y2} Z`;
        }
        const mid = (start + end) / 2;
        const lx = cx + (r + 18) * Math.cos(mid);
        const ly = cy + (r + 18) * Math.sin(mid);
        const pct = `${Math.round((val / total) * 100)}%`;
        return (
          <g key={idx}>
            <path d={d} fill={CHART_PALETTE[idx % CHART_PALETTE.length]} stroke="#ffffff" strokeWidth="1.5">
              <title>{`${categories[idx] ?? `项 ${idx + 1}`}: ${val} (${pct})`}</title>
            </path>
            {showDataLabels && slice > 0.22 && (
              <text x={lx} y={ly} textAnchor={lx >= cx ? "start" : "end"} className="ss-chart-svg__datalabel">
                {`${categories[idx] ?? ""} ${pct}`}
              </text>
            )}
          </g>
        );
      })}
      {donut && (
        <text x={cx} y={cy + 4} textAnchor="middle" className="ss-chart-svg__donut-total">
          {formatAxisNumber(total)}
        </text>
      )}
    </g>
  );
}
