import type { SectionDraft } from "../runtime/pageSetupDraft.js";
import { CustomColumnsDialog } from "./CustomColumnsDialog.js";
import { COLUMN_OPTIONS } from "../runtime/pageAppearance.js";
import { breaks } from "../runtime/sectionLayout.js";
import { useEffect, useRef, useState } from "react";
import type { DocumentPrintSection } from "@open-office/document-engine";
import type { DocumentCommand, DocumentSection, HeaderFooterContent, PageNumberFormat } from "@open-office/schema/artifact";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import {
  bandDraft, bandSignature, formats, formatPreviewPageNumber, materializeBand, setBandText, toggleBandField, toggleVariant,
  type BandDraft, type BandKind, type BandVariant,
} from "../runtime/sectionBands.js";

export type BandFocus = { field: BandKind | "number" };

function BandInputs({ kind, content, change }: {
  kind: BandKind; content: HeaderFooterContent; change(next: HeaderFooterContent): void;
}) {
  const name = kind === "header" ? "页眉" : "页脚";
  const first = content.segments[0];
  return <>
    <label className="doc-side-drawer__field">
      {name}内容
      <input data-band={kind} value={first?.type === "text" ? first.content.text : ""}
        placeholder={kind === "header" ? "输入页眉文字，如文档名称或章节名" : "输入页脚说明或机密等级"}
        onChange={event => change(setBandText(content, event.target.value))} />
    </label>
    {content.segments.map((item, i) => i > 0 && item.type === "text" && item.content.text !== " / "
      ? <label key={i} className="doc-side-drawer__field">{name}字段后文字 {i}
        <input value={item.content.text} onChange={e => change(setBandText(content, e.target.value, i))} />
      </label> : null)}
    <div className="section-settings__pair">
      {(["pageNumber", "pageCount"] as const).map(field => <label className="doc-side-drawer__check" key={field}>
        <input type="checkbox" checked={content.segments.some(s => s.type === field)}
          onChange={() => change(toggleBandField(content, field))} />
        {field === "pageCount" ? name + "总页数" : kind === "header" ? "页眉插入页码" : "在页脚显示页码"}
      </label>)}
    </div>
  </>;
}

export interface LayoutDraft {
  sections: Record<number, SectionDraft>;
  change(index: number, next: SectionDraft): void;
  copyBands(source: BandDraft, targets: DocumentPrintSection[]): void;
}

interface Props {
  batch?: LayoutDraft;
  session: BlockSessionApi;
  sections: DocumentPrintSection[];
  index: number;
  activeRoot: string;
  focus?: BandFocus;
  locate(id: string): void;
}

export function DocumentSectionSettings({ session, sections, index, activeRoot, focus, locate, batch }: Props) {
  const root = useRef<HTMLDivElement>(null);
  const section = sections[index];
  const [customSection,setCustomSection] = useState<number>();
  const [edit, setEdit] = useState<{ original: string; draft: BandDraft } | null>(null);
  const [view, setView] = useState<BandVariant>("default");
  const [message, setMessage] = useState("");
  const staged = batch?.sections[index];
  const draft = staged?.bands ?? edit?.draft ?? bandDraft(section);
  const stale = edit !== null && edit.original !== bandSignature(section);
  const variant = view === "default" || draft[view] ? view : "default";
  const locked = session.state.editingLocked;
  const start = Number(draft.start);
  const valid = !draft.start || (Number.isInteger(start) && start > 0 && start <= 1_000_000);
  const splitAllowed = !locked && !edit && section.rootBlockIds[0] !== activeRoot;
  const mergeAllowed = !locked && !edit && index > 0 && section.sectionId !== null;
  const change = (next: BandDraft) => {
    setMessage("");
    if (batch) { batch.change(index, { ...staged, bands: next }); return; }
    setEdit({ original: edit?.original ?? bandSignature(section), draft: next });
  };
  const reset = () => { setEdit(null); setView("default"); setMessage(""); };
  useEffect(() => { setMessage(""); setView("default"); }, [section.sectionId]);
  useEffect(() => {
    if (focus) root.current?.querySelector<HTMLInputElement>('[data-band="' + focus.field + '"]')?.focus();
  }, [focus]);

  const apply = () => {
    if (!valid || stale || locked || !edit) return;
    const model = session.readDocumentModel();
    const current = session.printProjection()?.sections[index];
    if (!model || !current || edit.original !== bandSignature(current)) return;
    const previous = model.pageSemantics.sections[index];
    const next: DocumentSection = {
      ...previous,
      id: section.sectionId ?? "section-" + crypto.randomUUID(),
      startBlockId: section.rootBlockIds[0], pageSetup: previous?.pageSetup ?? null,
      header: materializeBand(draft, "header"), footer: materializeBand(draft, "footer"),
      pageNumbering: draft.start || draft.format !== "decimal" ? { startAt: start || 1, format: draft.format } : null,
    };
    const settings = (item: DocumentSection | undefined) =>
      JSON.stringify([item?.header ?? null, item?.footer ?? null, item?.pageNumbering ?? null]);
    if (settings(previous) === settings(next)) { reset(); return; }
    if (session.insertCommandBatch([{ type: "upsertSection", section: next, index }])) {
      setEdit(null);
      setMessage("已应用页眉、页脚与页码设置");
    } else setMessage("设置未保存，请检查当前节。");
  };

  const split = () => {
    if (!splitAllowed) return;
    const model = session.readDocumentModel();
    if (!model) return;
    const previous = model.pageSemantics.sections[index];
    const commands: DocumentCommand[] = [];
    const base = previous ?? {
      id: "section-" + crypto.randomUUID(), startBlockId: section.rootBlockIds[0], pageSetup: null,
      header: null, footer: null, pageNumbering: null,
    };
    // A document without explicit sections needs both starts in one transaction.
    if (!previous) commands.push({ type: "upsertSection", section: base, index: 0 });
    commands.push({ type: "upsertSection", index: index + 1, section: {
      ...base, breakType: undefined, id: "section-" + crypto.randomUUID(), startBlockId: activeRoot, pageNumbering: null,
    } });
    if (session.insertCommandBatch(commands)) reset();
  };

  const stored = { ...session.readDocumentModel()?.pageSemantics.sections[index], ...staged?.layout };
  function updateLayout(patch: Pick<DocumentSection, "breakType" | "columns">) {
    const current = session.readDocumentModel()?.pageSemantics.sections[index];
    if (edit || locked || (current?.id ?? null) !== section.sectionId) return;
    if (batch) {
      batch.change(index, { ...staged, layout: { ...staged?.layout, ...patch } });
      return;
    }
    const base = current ?? { id: "section-" + crypto.randomUUID(), startBlockId: section.rootBlockIds[0],
      pageSetup: null, header: null, footer: null, pageNumbering: null };
    if (session.insertCommandBatch([{ type: "upsertSection", index, section: { ...base, ...patch } }])) reset();
  }
  return <div className="doc-side-drawer__card section-settings" ref={root}>
    {customSection === index && !edit && !locked && <CustomColumnsDialog scope={"第 "+(index+1)+" 节"}
      initial={stored.columns ?? section.appearance?.columns ?? "single"}
      apply={columns=>updateLayout({columns})} close={()=>setCustomSection(undefined)}/>}
    <label className="doc-side-drawer__field">当前节
      <select aria-label="当前节" value={index} disabled={!!edit} onChange={e => locate(sections[Number(e.target.value)].rootBlockIds[0])}>
        {sections.map((item, i) => <option key={item.sectionId ?? "default"} value={i}>第 {i + 1} 节 · {item.rootBlockIds.length} 个块</option>)}
      </select>
    </label>
    {!batch && <div className="section-settings__pair">
      <button type="button" className="doc-side-drawer__ghost-btn" disabled={!splitAllowed} onClick={split}>从当前段分节</button>
      <button type="button" className="doc-side-drawer__ghost-btn" disabled={!mergeAllowed} onClick={() => {
        if (mergeAllowed && session.insertCommandBatch([{ type: "deleteSection", sectionId: section.sectionId! }])) reset();
      }}>合并到上一节</button>
    </div>}
    <div className="section-settings__pair">
      <label className="doc-side-drawer__field">本节分栏
        <select aria-label="本节分栏" disabled={locked || !!edit} value={typeof stored.columns === "object" ? "custom" : stored.columns ?? ""}
          onChange={event => event.target.value === "configure" ? setCustomSection(index) : updateLayout({ columns: (event.target.value || undefined) as DocumentSection["columns"] })}>
          <option value="">跟随全文</option>
          {typeof stored.columns === "object" && <option value="custom" disabled>已自定义</option>}
          <option value="configure">自定义分栏…</option>
          {Object.entries(COLUMN_OPTIONS).map(([key, name]) => <option key={key} value={key}>{name}</option>)}
        </select>
      </label>
      {index > 0 && <label className="doc-side-drawer__field">节的起始位置
        <select aria-label="节的起始位置" disabled={locked || !!edit} value={stored?.breakType ?? "nextPage"}
          onChange={event => updateLayout({ breakType: event.target.value as DocumentSection["breakType"] })}>
          {Object.entries(breaks).map(([key, name]) => <option key={key} value={key}>{name}</option>)}
        </select>
      </label>}
    </div>
    <p className="doc-side-drawer__hint">连续分节需保持相同的版式、页眉页脚和连续页码。合并后沿用上一节设置。</p>
    <fieldset disabled={locked} className="section-settings__form">
      <div className="section-settings__pair">
        {(["firstPage","evenPages"] as const).map(key => <label className="doc-side-drawer__check" key={key}>
          <input type="checkbox" checked={draft[key]} onChange={event => {
            change(toggleVariant(draft, key, event.target.checked));
            setView(event.target.checked ? key : "default");
          }} />
          {key === "firstPage" ? "首页不同" : "奇偶页不同"}
        </label>)}
      </div>
      <div className="doc-side-drawer__subtabs section-settings__variants" role="group" aria-label="编辑页面">
        {(["default","firstPage","evenPages"] as const).map(key => (
          <button type="button" key={key} disabled={key !== "default" && !draft[key]}
            className={variant === key ? "is-active" : ""} aria-pressed={variant === key} onClick={() => setView(key)}>
            {key === "default" ? "默认页" : key === "firstPage" ? "首页" : "偶数页"}
          </button>
        ))}
      </div>
      {(["header","footer"] as const).map(kind => <BandInputs key={kind} kind={kind}
        content={draft[kind][variant] ?? draft[kind].default}
        change={content => change({ ...draft, [kind]: { ...draft[kind], [variant]: content } })} />)}
      <div className="section-settings__pair">
        <label className="doc-side-drawer__field">页码格式
          <select aria-label="页码格式" value={draft.format} onChange={e => change({ ...draft, format: e.target.value as PageNumberFormat })}>
            {Object.entries(formats).map(([key, label]) => <option key={key} value={key}>{label}</option>)}
          </select>
        </label>
        <label className="doc-side-drawer__field">起始页码
          <input type="number" min={1} max={1000000} data-band="number" value={draft.start}
            placeholder={index && draft.format === "decimal" ? "续前节" : "1"}
            onChange={event => change({ ...draft, start: event.target.value })} />
        </label>
      </div>
      {!valid && <p role="alert">起始页码应为 1 到 1000000 的整数。</p>}
      <p className="doc-side-drawer__hint">本节起始编号 {valid && (start || !index || draft.format !== "decimal")
        ? formatPreviewPageNumber(start || 1, draft.format) : "续前节"}，实际页数见分页预览。</p>
    </fieldset>
    {batch && sections.length > 1 && <button type="button" className="doc-side-drawer__ghost-btn" disabled={locked}
      onClick={() => { batch.copyBands(draft, sections); setMessage("已复制到各节草稿，各节起始页码保持不变。"); }}>
      将本节页眉页脚复制到各节
    </button>}
    {stale && <p role="alert">当前节或页眉页脚已更改。草稿尚未保存，请重新载入后编辑。</p>}
    {!batch && <div className="doc-side-drawer__actions">
      <button type="button" className="doc-side-drawer__primary-btn" disabled={!edit || stale || !valid || locked} onClick={apply}>应用到当前节</button>
      <button type="button" className="doc-side-drawer__ghost-btn" disabled={!edit} onClick={reset}>重新载入</button>
    </div>}
    {message && <p role="status" className="doc-side-drawer__status">{message}</p>}
  </div>;
}
