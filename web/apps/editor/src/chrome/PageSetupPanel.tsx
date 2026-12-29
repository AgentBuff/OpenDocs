import { bandDraft } from "../runtime/sectionBands.js";
import { pageSetupCommands, patchPaper, type PageSetupDraft } from "../runtime/pageSetupDraft.js";
import { DocumentSectionSettings, type LayoutDraft } from "./DocumentSectionSettings.js";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { useState } from "react";
import type { ArtifactPageSetup } from "@open-office/schema/artifact";
import { ToolbarSelect } from "@open-office/ui";

export const DEFAULT_PAGE_SETUP: ArtifactPageSetup = {
  width: 595.28,
  height: 841.89,
  marginTop: 72,
  marginRight: 72,
  marginBottom: 72,
  marginLeft: 72,
};

export const marginCm = (pt: number) => (Math.round(pt * 254 / 72) / 100).toFixed(2);
const toPoints = (mm: number) => Number((mm * 72 / 25.4).toFixed(2));
const toMillimeters = (pt: number) => Number((pt * 25.4 / 72).toFixed(2));
function paper(id: string, title: string, width: number, height: number) {
  return { id, label: title + " (" + width + "×" + height + "mm)", width: toPoints(width), height: toPoints(height) };
}

// 同一份规格供功能区和简约工具栏使用，保留原有 B5、Letter。
export const PAPER_SIZES = [
  paper("a4", "A4", 210, 297),
  paper("envelope6", "6号信封", 120, 230),
  paper("envelope7", "7号信封", 162, 229),
  paper("envelope9", "9号信封", 229, 324),
  paper("a3", "A3", 297, 420),
  paper("8k", "8开", 260, 368),
  paper("16k", "16开", 184, 260),
  paper("large16k", "大16开", 210, 285),
  paper("32k", "32开", 130, 184),
  paper("large32k", "大32开", 140, 203),
  paper("envelope3", "3号信封", 125, 176),
  paper("envelope5", "5号信封", 110, 220),
  paper("b5", "B5", 176, 250),
  { id: "letter", label: "Letter (8.5×11in)", width: 612, height: 792 },
] as const;

export const MARGIN_PRESETS = [
  { id: "normal", label: "常规", top: 72, right: 90, bottom: 72, left: 90 },
  { id: "narrow", label: "窄", top: 36, right: 36, bottom: 36, left: 36 },
  { id: "moderate", label: "适中", top: 72, right: 54, bottom: 72, left: 54 },
  { id: "wide", label: "宽", top: 72, right: 144, bottom: 72, left: 144 },
] as const;

export function detectPaperId(width: number, height: number): string {
  const shortSide = Math.min(width, height);
  const longSide = Math.max(width, height);
  for (const preset of PAPER_SIZES) {
    if (Math.abs(shortSide - preset.width) < 0.1 && Math.abs(longSide - preset.height) < 0.1) {
      return preset.id;
    }
  }
  return "custom";
}

export function PageSetupPanel({
  value: documentSetup, onChange: apply, session, onShowPages,
}: {
  value: ArtifactPageSetup;
  onChange: (patch: Partial<ArtifactPageSetup>, sectionId?: string) => void;
  session: BlockSessionApi;
  onShowPages?: () => void;
}) {
  const [layout, setLayout] = useState(false);
  const [scope, setScope] = useState("");
  const sections = session.readDocumentModel()?.pageSemantics.sections ?? [];
  const selected = sections.find(section => section.id === scope);
  const [batch, setBatch] = useState<PageSetupDraft>();
  const [message, report] = useState("");
  const index = sections.findIndex(section => section.id === scope);
  const value = { ...(selected?.pageSetup ?? documentSetup), ...batch?.paper, ...batch?.sections[index]?.paper };
  const onChange = (patch: Partial<ArtifactPageSetup>) => {
    if (!batch) return apply(patch, selected?.id);
    report("");
    setBatch(patchPaper(batch, index, patch));
  };
  const staged: LayoutDraft | undefined = batch && {
    sections: batch.sections,
    copyBands(source, targets) {
      const next = { ...batch.sections };
      targets.forEach((section, i) => {
        const previous = next[i]?.bands ?? bandDraft(section);
        next[i] = { ...next[i], bands: { ...source, start: previous.start, format: previous.format } };
      });
      report("");
      setBatch({ ...batch, sections: next });
    },
    change(i, next) {
      report("");
      setBatch({ ...batch, sections: { ...batch.sections, [i]: next } });
    },
  };
  function finish() {
    if (!batch || session.state.editingLocked) return;
    try {
      const current = session.readDocumentModel();
      if (!current) return;
      const commands = pageSetupCommands(batch, documentSetup, current.pageSemantics.sections,
        session.printProjection()?.sections[0]?.rootBlockIds[0], session.state.revision);
      if (commands.length && !session.insertCommandBatch(commands)) {
        report("未能应用页面设置，请检查分节与版式。");
        return;
      }
      report("");
      setBatch(undefined);
    } catch (error) {
      report(error instanceof Error ? error.message : "未能应用页面设置。");
    }
  }
  const landscape = value.width > value.height;
  const [inPoints, setInPoints] = useState(false);
  const paperId = detectPaperId(value.width, value.height);

  return (
    <div className="page-setup-panel" aria-label="页面设置">
      <div className="page-setup-panel__head">
        <strong>页面设置</strong>
        {onShowPages && <button type="button" className="doc-side-drawer__ghost-btn" onClick={onShowPages}>切换到分页视图</button>}
      </div>
      <div className="doc-side-drawer__actions">
        {batch ? <>
          <button className="doc-side-drawer__primary-btn" type="button" disabled={session.state.editingLocked}
            onClick={finish}>确认全部设置</button>
          <button className="doc-side-drawer__ghost-btn" type="button"
            onClick={() => {setBatch(undefined); report("");}}>取消全部设置</button>
        </> : <button className="doc-side-drawer__ghost-btn" type="button" disabled={session.state.editingLocked}
          onClick={() => setBatch({revision: session.state.revision, sections:{}})}>批量设置</button>}
      </div>
      {batch && <p className="doc-side-drawer__hint">选择预设或应用自定义尺寸后，所有更改将在确认时一起保存。关闭面板会放弃更改。</p>}
      {message && <p role="alert">{message}</p>}
      <div className="doc-side-drawer__subtabs" role="group" aria-label="页面设置选项">
        <button type="button" aria-pressed={!layout} className={!layout ? "is-active" : ""} onClick={() => setLayout(false)}>纸张和页边距</button>
        <button type="button" aria-pressed={layout} className={layout ? "is-active" : ""} onClick={() => setLayout(true)}>布局和页码</button>
      </div>
      {layout ? <PageLayout key={batch ? "batch" : "direct"} session={session} batch={staged} /> : <div className="page-setup-panel__paper" key={(batch ? "batch" : "direct") + (selected?.id ?? "")}>
      {sections.length > 0 && <label>应用范围
        <ToolbarSelect aria-label="页面设置应用范围" value={selected?.id ?? "all"} onValueChange={setScope}
          options={[{ value: "all", label: "整篇文档" }, ...sections.map((section, i) => ({
            value: section.id, label: "第 " + (i + 1) + " 节",
          }))]} />
      </label>}
      <label>纸张规格
        <ToolbarSelect
          aria-label="纸张规格"
          className="page-setup-panel__select"
          value={paperId}
          placeholder="自定义"
          options={PAPER_SIZES.map((item) => ({ value: item.id, label: item.label }))}
          onValueChange={(nextId) => {
            const found = PAPER_SIZES.find((item) => item.id === nextId);
            if (!found) return;
            onChange(landscape
              ? { width: found.height, height: found.width }
              : { width: found.width, height: found.height });
          }}
        />
      </label>
      <PaperDimensions key={value.width + "x" + value.height} value={value} onChange={onChange} />
      <label>纸张方向
        <ToolbarSelect
          aria-label="纸张方向"
          className="page-setup-panel__select"
          value={landscape ? "landscape" : "portrait"}
          options={[
            { value: "portrait", label: "纵向" },
            { value: "landscape", label: "横向" },
          ]}
          onValueChange={(nextValue) => {
            const nextLandscape = nextValue === "landscape";
            if (nextLandscape !== landscape) onChange({ width: value.height, height: value.width });
          }}
        />
      </label>
      <div className="page-setup-panel__preset-row" role="group" aria-label="页边距预设">
        {MARGIN_PRESETS.map((preset) => {
          const active = Math.round(value.marginTop) === preset.top
            && Math.round(value.marginRight) === preset.right
            && Math.round(value.marginBottom) === preset.bottom
            && Math.round(value.marginLeft) === preset.left;
          return (
            <button
              key={preset.id}
              type="button"
              className={`page-setup-panel__preset-btn${active ? " is-active" : ""}`}
              onClick={() => onChange({
                marginTop: preset.top,
                marginRight: preset.right,
                marginBottom: preset.bottom,
                marginLeft: preset.left,
              })}
            >
              {preset.label}
            </button>
          );
        })}
      </div>
      <MarginSettings inPoints={inPoints} setInPoints={setInPoints}
        key={[value.marginTop, value.marginRight, value.marginBottom, value.marginLeft].join(":")}
        value={value} onChange={onChange}
      />
      <GridSettings key={JSON.stringify(value.grid)} grid={value.grid} onChange={onChange} />
      </div>}
    </div>
  );
}

function PageLayout({ session, batch }: { session: BlockSessionApi; batch?: LayoutDraft }) {
  const sections = session.printProjection()?.sections ?? [];
  const [target, setTarget] = useState(session.state.activeBlockId);
  let root = target;
  while (root) {
    const parent = session.projection.findLocation(root)?.parentId;
    if (!parent) break;
    root = parent;
  }
  const index = Math.max(0, sections.findIndex(item => item.rootBlockIds.includes(root ?? "")));
  const section = sections[index];
  if (!section) return null;
  return <DocumentSectionSettings batch={batch} key={section.sectionId} session={session} sections={sections} index={index}
    activeRoot={root && section.rootBlockIds.includes(root) ? root : section.rootBlockIds[0]}
    locate={id => { session.setActiveBlock(id); setTarget(id); }} />;
}

function PaperDimensions({ value, onChange }: {
  value: ArtifactPageSetup;
  onChange: (patch: Partial<ArtifactPageSetup>) => void;
}) {
  const [width, setWidth] = useState(String(toMillimeters(value.width)));
  const [height, setHeight] = useState(String(toMillimeters(value.height)));
  const changedWidth = Number(width) !== toMillimeters(value.width);
  const changedHeight = Number(height) !== toMillimeters(value.height);
  const w = changedWidth ? toPoints(Number(width)) : value.width;
  const h = changedHeight ? toPoints(Number(height)) : value.height;
  const oversized = (changedWidth && w > 1584) || (changedHeight && h > 1584);
  const invalid = oversized || !Number.isFinite(w) || !Number.isFinite(h) || w <= value.marginLeft + value.marginRight ||
    h <= value.marginTop + value.marginBottom;
  return (
    <fieldset className="page-setup-panel__grid">
      <legend>自定义页面大小</legend>
      <div className="page-setup-panel__margins">
        <label>宽度（毫米）
          <input type="number" min="0" max="558.8" step="any" value={width} onChange={event => setWidth(event.target.value)} />
        </label>
        <label>高度（毫米）
          <input type="number" min="0" max="558.8" step="any" value={height} onChange={event => setHeight(event.target.value)} />
        </label>
      </div>
      {invalid && <small role="alert">{oversized ? "纸张尺寸最大为 558.8 毫米（22 英寸）" : "宽高须大于对应两侧的页边距之和"}</small>}
      <button type="button" className="grid-apply" disabled={invalid || (!changedWidth && !changedHeight)}
        onClick={() => onChange({ width: w, height: h })}>应用尺寸</button>
    </fieldset>
  );
}

const marginLabels = { marginTop: "上", marginRight: "右", marginBottom: "下", marginLeft: "左" };
type MarginKey = keyof typeof marginLabels;
const marginKeys = Object.keys(marginLabels) as MarginKey[];

function MarginSettings({ value, onChange, inPoints, setInPoints }: {
  inPoints: boolean;
  setInPoints: (value: boolean) => void;
  value: ArtifactPageSetup;
  onChange: (patch: Partial<ArtifactPageSetup>) => void;
}) {
  // Keep the original points until that particular side is edited. Repeated unit
  // switches must not turn e.g. a 90 pt margin into 90.14 pt via rounded cm.
  const [draft, setDraft] = useState<Partial<Record<MarginKey, { text: string; points: number; inPoints: boolean }>>>({});
  const format = (pt: number) => String(Number(inPoints ? pt.toFixed(2) : marginCm(pt)));
  const points = (key: MarginKey) => draft[key]?.points ?? value[key];
  const invalid = marginKeys.some(key => !Number.isFinite(points(key)) || points(key) < 0)
    || points("marginTop") + points("marginBottom") >= value.height
    || points("marginLeft") + points("marginRight") >= value.width;
  const changed = marginKeys.some(key => points(key) !== value[key]);
  return (
    <fieldset className="page-setup-panel__grid">
      <legend>自定义页边距</legend>
      <label>边距单位
        <ToolbarSelect aria-label="边距单位" value={inPoints ? "pt" : "cm"}
          options={[{ value: "cm", label: "厘米" }, { value: "pt", label: "磅" }]}
          onValueChange={unit => setInPoints(unit === "pt")} />
      </label>
      <div className="page-setup-panel__margins">
        {marginKeys.map(key => (
          <label key={key}>{marginLabels[key]}
            <input type="number" min="0" step="any"
              value={draft[key]?.inPoints === inPoints ? draft[key].text : Number.isFinite(points(key)) ? format(points(key)) : ""}
              onChange={event => {
                const text = event.target.value;
                const next = event.target.valueAsNumber;
                const pt = next === Number(format(value[key])) ? value[key] : inPoints ? next : toPoints(next * 10);
                setDraft({ ...draft, [key]: { text, points: pt, inPoints } });
              }}
            />
          </label>
        ))}
      </div>
      {invalid && <small role="alert">请输入非负边距，两侧边距之和须小于纸张尺寸</small>}
      <button type="button" className="grid-apply" disabled={invalid || !changed}
        onClick={() => onChange(Object.fromEntries(marginKeys.map(key => [key, points(key)])))}>应用页边距</button>
    </fieldset>
  );
}

function GridSettings({ grid, onChange }: {
  grid: ArtifactPageSetup["grid"];
  onChange: (patch: Partial<ArtifactPageSetup>) => void;
}) {
  const [mode, setMode] = useState(grid?.linePitchTwips
    ? grid.charSpace == null ? "lines" : "linesAndChars"
    : grid?.charSpace == null ? "none" : "snapToChars");
  const [pitch, setPitch] = useState(String((grid?.linePitchTwips ?? 400) / 20));
  const [spacing, setSpacing] = useState(String((grid?.charSpace ?? 4096) / 4096));
  const lines = mode === "lines" || mode === "linesAndChars";
  const chars = mode === "snapToChars" || mode === "linesAndChars";
  const invalidPitch = lines && !(Number(pitch) >= 0.05 && Number(pitch) <= 1584);
  const invalidSpace = chars && (!spacing || !(Number(spacing) >= -10 && Number(spacing) <= 96));
  const next = {
    ...(lines ? { linePitchTwips: Math.round(Number(pitch) * 20) } : {}),
    ...(chars ? { charSpace: Math.round(Number(spacing) * 4096) } : {}),
  };
  return (
    <fieldset className="page-setup-panel__grid">
      <legend>文档网格</legend>
      <label>网格类型
        <ToolbarSelect
          aria-label="网格类型"
          className="page-setup-panel__select"
          value={mode}
          onValueChange={setMode}
          options={[
            { value: "none", label: "无网格" },
            { value: "lines", label: "只指定行网格" },
            { value: "linesAndChars", label: "指定行和字符网格" },
            { value: "snapToChars", label: "只指定字符网格" },
          ]}
        />
      </label>
      {lines && <label>行跨度（磅）
        <input type="number" min="0.05" max="1584" step="0.05" value={pitch}
          aria-invalid={invalidPitch} onChange={event => setPitch(event.target.value)} />
      </label>}
      {chars && <label>字符附加间距（磅）
        <input type="number" min="-10" max="96" step="any" value={spacing}
          aria-invalid={invalidSpace} onChange={event => setSpacing(event.target.value)} />
      </label>}
      {invalidPitch && <small role="alert">行跨度应为 0.05 至 1584 磅</small>}
      {invalidSpace && <small role="alert">附加间距应为 -10 至 96 磅</small>}
      <small>应用到整篇文档，保留各节纸张和边距。</small>
      <button className="grid-apply" type="button" disabled={invalidPitch || invalidSpace}
        onClick={() => onChange({ grid: mode === "none" ? undefined : next })}>应用网格</button>
    </fieldset>
  );
}
