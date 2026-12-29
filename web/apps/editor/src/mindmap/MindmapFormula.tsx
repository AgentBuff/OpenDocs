import { useEffect, useMemo, useRef, useState } from "react";
import type { MindmapModel } from "@open-office/schema/artifact";
import { FORMULA_PRESETS, renderLatexToHtml } from "../blocks/extension/latexRenderer.js";

type Formula = MindmapModel["formulas"][number];
export function formulasByNode(formulas: readonly Formula[]) {
  const groups = new Map<string, Formula[]>();
  for (const formula of formulas) {
    const list = groups.get(formula.nodeId) ?? [];
    list.push(formula);
    groups.set(formula.nodeId, list);
  }
  return groups;
}

export function mathMarkup(source: string) {
  try { return renderLatexToHtml(source); } catch { return ""; }
}

function Preview({ source }: { source: string }) {
  const html = useMemo(() => mathMarkup(source), [source]);
  return html ? <span className="oo-math" dangerouslySetInnerHTML={{ __html: html }} /> : <span>{source}</span>;
}

export function TopicFormula({ formula, selected, onSelect }: {
  formula: Formula;
  selected: boolean;
  onSelect: () => void;
}) {
  return <button type="button" aria-label={"公式：" + formula.source} title={formula.source}
    className={"mm-topic-formula " + formula.display} aria-pressed={selected}
    onDoubleClick={e => e.stopPropagation()} onClick={e => { e.stopPropagation(); onSelect(); }}>
    <Preview source={formula.source} />
  </button>;
}

export function MindmapFormulaDialog({ busy, onAdd, onClose }: {
  busy: boolean;
  onAdd: (source: string, display: Formula["display"]) => Promise<boolean>;
  onClose: () => void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  const [source, setSource] = useState("");
  const [display, setDisplay] = useState<Formula["display"]>("inline");
  const [failed, setFailed] = useState(false);
  const valid = !!source.trim() && [...source.trim()].length <= 4096;
  useEffect(() => {
    const dialog = ref.current!;
    dialog.showModal();
    dialog.querySelector("textarea")?.focus();
    return () => dialog.close();
  }, []);
  return <dialog className="mm-supplement" ref={ref} aria-label="插入 LaTeX 公式"
    onCancel={e => { e.preventDefault(); if (!busy) onClose(); }} onKeyDown={e => e.stopPropagation()}>
    <form className="mm-modal mm-modal--sm" onSubmit={async e => {
      e.preventDefault();
      if (!busy && valid && !(await onAdd(source.trim(), display))) setFailed(true);
    }}>
      <header className="mm-modal__head"><h2>插入 LaTeX 公式</h2>
        <button type="button" aria-label="关闭公式" disabled={busy} onClick={onClose}>×</button>
      </header>
      <div className="mm-supplement__body">
        <div className="mm-marker-tabs">{FORMULA_PRESETS.slice(0, 3).map(preset =>
          <button type="button" key={preset.id} disabled={busy} onClick={() => setSource(preset.latex)}>{preset.label}</button>)}</div>
        <textarea rows={3} value={source} placeholder="输入公式，如 E = mc^2" aria-label="公式源码" disabled={busy} onChange={e => setSource(e.target.value)} />
        <div className="mm-formula-preview" aria-label="公式预览">{valid && <Preview source={source} />}</div>
        <div className="mm-marker-tabs">{(["inline", "block"] as const).map(mode =>
          <button type="button" key={mode} disabled={busy} className={mode === display ? "is-active" : ""} aria-pressed={mode === display}
            onClick={() => setDisplay(mode)}>{mode === "inline" ? "行内" : "块级"}</button>)}</div>
        {!valid && source.trim() && <span role="alert">公式最多 4096 个字符</span>}
        {failed && <span role="alert">无法保存公式，请检查主题是否存在。</span>}
      </div>
      <footer className="mm-modal__footer">
        <button type="button" disabled={busy} onClick={onClose}>取消</button>
        <button type="submit" disabled={!valid || busy} className="mm-btn--primary">插入公式</button>
      </footer>
    </form>
  </dialog>;
}

