import { useCallback, useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { projectSpreadsheet } from "@open-office/artifact-engine";
import type { SceneElement, SheetModel, SnapshotEnvelope } from "@open-office/schema/artifact";
import type { SpreadsheetGridProjection } from "@open-office/schema/api";
import { cellRef, columnToLetters, formatDisplayValue } from "@open-office/spreadsheet-ui";

import { api, type ArtifactKind } from "../api.js";
import { PlaybackNode } from "../presentation/PresentationPlayback.js";
import { slideBackgroundCss } from "../presentation/presentationGeometry.js";
import { projectOfflinePresentation } from "../presentation/projectOfflinePresentation.js";
import { ChartSvg, useChartData } from "../spreadsheet/SpreadsheetChartPanel.js";
import { cellContent } from "../spreadsheet/SpreadsheetGrid.js";
import type { ChartProjection } from "../spreadsheet/chartEngine.js";
import { StaticWhiteboardScene } from "../whiteboard/StaticWhiteboardScene.js";
import { computeElementsBounds } from "../whiteboard/whiteboardTypes.js";
import "./revision-preview.css";

function Expanded({ version, close, children }: { version: number; close: () => void; children: ReactNode }) {
  const dialog = useRef<HTMLDialogElement>(null);
  useEffect(() => {
    const node = dialog.current!;
    node.showModal();
    return () => node.close();
  }, []);
  return <dialog ref={dialog} aria-label={`放大预览版本 ${version}`} className="revision-dialog"
    onCancel={e => { e.preventDefault(); close(); }} onKeyDown={e => e.stopPropagation()}>
    <div className="revision-caption"><strong>版本 {version} · 只读预览</strong>
      <button type="button" className="btn btn--secondary btn--sm" onClick={close}>关闭预览</button>
    </div>
    {children}
  </dialog>;
}

export default function RevisionPreview({ id, kind, version }: { id: string; kind: ArtifactKind; version: number }) {
  const [snapshot, setSnapshot] = useState<SnapshotEnvelope | null>(null);
  const [error, setError] = useState("");
  const [attempt, setAttempt] = useState(0);
  const [expanded, setExpanded] = useState(false);
  const [index, setIndex] = useState(0);
  const [part, setPart] = useState("0");
  useEffect(() => {
    let active = true;
    setError("");
    setSnapshot(null);
    void api.getSnapshot(id, version).then(result => {
      if (!active) return;
      const { artifact } = result;
      if (artifact.artifactId !== id || artifact.revision !== version || artifact.payload.kind !== kind) {
        throw new Error("版本内容与所选文件不一致。");
      }
      setSnapshot(result);
    }).catch(reason => {
      if (active) setError(reason instanceof Error ? reason.message : "无法读取版本");
    });
    return () => { active = false; };
  }, [id, kind, version, attempt]);

  if (error) return <p role="alert">{error} <button type="button" onClick={() => setAttempt(n => n + 1)}>重试预览</button></p>;
  if (!snapshot) return <p role="status">正在读取版本…</p>;
  const { payload } = snapshot.artifact;
  let view: ReactNode;
  switch (payload.kind) {
    case "spreadsheet": {
      const { sheets } = payload.data;
      const sheet = sheets[index];
      view = sheet ? <>
        <select aria-label="预览工作表" value={index} onChange={e => { setIndex(Number(e.target.value)); setPart("0"); }}>
          {sheets.map((item, i) => <option key={item.id} value={i}>{item.name}</option>)}
        </select>
        <SheetPreview key={sheet.id} sheet={sheet} snapshot={snapshot} part={part} onPart={setPart} />
      </> : <p>空白工作簿</p>;
      break;
    }
    case "presentation":
      view = <SlidePreview snapshot={snapshot} index={index} onIndex={setIndex} />;
      break;
    case "mindmap": {
      const nodes = payload.data.nodes;
      view = nodes.length ? <MapPreview id={id} version={version} text={nodes.map(n => n.content?.text).filter(Boolean).join(" · ")} /> : <p>空白思维导图</p>;
      break;
    }
    case "whiteboard":
      view = <BoardPreview id={id} elements={payload.data.elements} expanded={expanded} />;
      break;
    default:
      return null;
  }
  const content = <article className="revision-preview" aria-label={`版本 ${version} 预览`}
    onKeyDown={e => e.stopPropagation()} onPointerDown={e => e.stopPropagation()}>{view}</article>;
  return expanded ? <Expanded version={version} close={() => setExpanded(false)}>{content}</Expanded>
    : <div className="revision-inline">
      <div className="revision-caption">只读预览
        <button type="button" className="btn btn--ghost btn--sm" onClick={() => setExpanded(true)}>放大预览</button>
      </div>
      {content}
    </div>;
}

function SlidePreview({ snapshot, index, onIndex }: { snapshot: SnapshotEnvelope; index: number; onIndex: (i: number) => void }) {
  const { deck, thumbnailSlides: slides } = useMemo(() =>
    projectOfflinePresentation(snapshot, { canUndo: false, canRedo: false }, undefined, null), [snapshot]);
  const slide = slides[index];
  if (!slide) return <p>空白演示文稿</p>;
  const { width, height } = deck.pageSpec;
  const nodes = slide.nodes ?? [];
  return <>
    <div className="revision-caption">
      <button type="button" className="btn btn--ghost btn--sm" disabled={!index} onClick={() => onIndex(index - 1)}>上一张</button>
      <span>第 {index + 1} / {slides.length} 张</span>
      <button type="button" className="btn btn--ghost btn--sm" disabled={index + 1 === slides.length} onClick={() => onIndex(index + 1)}>下一张</button>
    </div>
    <div className="presentation-playback__slide" style={{ aspectRatio: width / height, background: slideBackgroundCss(slide.background) ?? "#fff" }}>
      {nodes.filter(n => n.visible).map(node => <PlaybackNode key={node.id} node={node} allNodes={nodes} artifactId={snapshot.artifact.artifactId}
        pageWidth={width} pageHeight={height} frame={{ visible: true, preset: null, progress: 1 }} reducedMotion />)}
    </div>
    {slide.name && <strong>{slide.name}</strong>}
    {slide.notes && <p>备注　{slide.notes}</p>}
  </>;
}

// Page only occupied regions. An isolated value near the last row never
// expands to a million empty DOM rows, and formula results come from WASM.
const rows = 24;
const columns = 12;
function SheetPreview({ sheet, snapshot, part, onPart }: {
  sheet: SheetModel; snapshot: SnapshotEnvelope; part: string; onPart: (value: string) => void;
}) {
  const pages = useMemo(() => {
    const regions = new Map<string, { startRow: number; startColumn: number }>();
    for (const cell of sheet.cells) {
      const startRow = cell.row - cell.row % rows;
      const startColumn = cell.column - cell.column % columns;
      regions.set(`${startRow}:${startColumn}`, { startRow, startColumn });
    }
    return [...regions.values()].sort((a, b) => a.startRow - b.startRow || a.startColumn - b.startColumn);
  }, [sheet]);
  const charts = sheet.metadata.charts ?? [];
  const chart = charts.find(item => part === `chart:${item.id}`) ?? (pages.length ? null : charts[0] ?? null);
  const project = useCallback<ChartProjection>(async request => ({ data: await projectSpreadsheet(snapshot, request) }), [snapshot]);
  const data = useChartData(chart, sheet.id, project);
  const region = pages[Number(part)];
  if (!pages.length && !charts.length) return <p>空白工作表</p>;
  return <>
    {(pages.length > 1 || charts.length > 0) && <select aria-label="预览区域或图表" value={chart ? `chart:${chart.id}` : part} onChange={e => onPart(e.target.value)}>
      {pages.map((page, i) => <option key={i} value={i}>区域 {cellRef(page.startRow, page.startColumn)}</option>)}
      {charts.map(item => <option key={item.id} value={`chart:${item.id}`}>图表 · {item.title || "未命名"}</option>)}
    </select>}
    {chart ? data?.dataset ? <ChartSvg chart={chart} dataset={data.dataset} /> : <p>{data?.error ?? "正在读取图表…"}</p>
      : region && <Cells key={part} sheetId={sheet.id} project={project} {...region} />}
  </>;
}

function Cells({ project, sheetId, startRow, startColumn }: {
  project: ChartProjection; sheetId: string; startRow: number; startColumn: number;
}) {
  const [grid, setGrid] = useState<SpreadsheetGridProjection | null>(null);
  const [error, setError] = useState("");
  useEffect(() => {
    let active = true;
    void project({ sheetId, startRow, startColumn, endRow: startRow + rows, endColumn: startColumn + columns })
      .then(({ data }) => { if (active) setGrid(data); })
      .catch(reason => { if (active) setError(reason instanceof Error ? reason.message : "读取单元格失败"); });
    return () => { active = false; };
  }, [project, sheetId, startRow, startColumn]);
  if (error) return <p role="alert">{error}</p>;
  if (!grid) return <p role="status">正在计算单元格…</p>;
  const cells = new Map(grid.cells.map(c => [`${c.address.row}:${c.address.column}`, c]));
  const cols = Array.from({ length: Math.max(1, ...grid.cells.map(c => c.address.column - startColumn + 1)) }, (_, i) => startColumn + i);
  const lines = Array.from({ length: Math.max(1, ...grid.cells.map(c => c.address.row - startRow + 1)) }, (_, i) => startRow + i);
  return <div className="revision-grid">
    <table><thead><tr><th />{cols.map(col => <th key={col}>{columnToLetters(col)}</th>)}</tr></thead>
      <tbody>{lines.map(row => <tr key={row}><th>{row + 1}</th>{cols.map(col => {
        const key = `${row}:${col}`;
        const cell = cells.get(key);
        const text = formatDisplayValue(cellContent(cell, grid.values[key]), cell?.style?.numberFormat);
        const font = cell?.style?.font;
        return <td key={col} title={cell?.formula ?? text} style={{ fontWeight: font?.bold ? 700 : 400,
          fontStyle: font?.italic ? "italic" : undefined, color: font?.color ?? undefined, backgroundColor: cell?.style?.fill?.foreground ?? undefined }}>{text}</td>;
      })}</tr>)}</tbody>
    </table>
  </div>;
}

function MapPreview({ id, version, text }: { id: string; version: number; text: string }) {
  const [failed, setFailed] = useState(false);
  return <>
    {!failed ? <img className="revision-map" src={`${api.exportMindmap(id, "svg")}?version=${version}`}
      alt="思维导图预览" onError={() => setFailed(true)} /> : <p role="alert">图形预览不可用，以下为主题内容。</p>}
    <p>{text}</p>
  </>;
}

function BoardPreview({ id, elements, expanded }: { id: string; elements: SceneElement[]; expanded: boolean }) {
  const root = useRef<HTMLDivElement>(null);
  const [width, setWidth] = useState(240);
  useEffect(() => {
    if (!root.current) return;
    root.current.inert = true;
    const observer = new ResizeObserver(([entry]) => setWidth(entry.contentRect.width));
    observer.observe(root.current);
    return () => observer.disconnect();
  }, []);
  const bounds = computeElementsBounds(elements);
  if (!bounds) return <p>空白画布</p>;
  const scale = Math.min((width - 16) / bounds.width, (expanded ? 520 : 215) / bounds.height, expanded ? 2 : 1);
  return <>
    <div ref={root} className="revision-board" style={{ height: bounds.height * scale + 24 }}>
      <div className="wb-scene" style={{ transform: `translate(${width / 2 - (bounds.minX + bounds.width / 2) * scale}px, ${12 - bounds.minY * scale}px) scale(${scale})` }}>
        <StaticWhiteboardScene id={id} elements={elements} />
      </div>
    </div>
    <span>{elements.length} 个画布对象</span>
  </>;
}
