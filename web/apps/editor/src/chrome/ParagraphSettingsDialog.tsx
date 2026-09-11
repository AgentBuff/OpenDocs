import { Button, Icon, Input, Portal, Select } from "@open-office/ui";
import { useEffect, useState } from "react";

export interface ParagraphSettingsValue {
  align: "left" | "center" | "right" | "justify";
  indentLevel: number;
  indentRight: number;
  firstLineIndent: number;
  hangingIndent: number;
  spacingBefore: number;
  spacingAfter: number;
  lineHeight: number;
  pageBreakBefore: boolean;
  keepLines: boolean;
  wordBreak: boolean;
}

interface ParagraphSettingsDialogProps {
  open: boolean;
  value: ParagraphSettingsValue;
  onClose: () => void;
  onApply: (value: ParagraphSettingsValue) => void;
}

const numberValue = (value: string, fallback: number) => {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? Math.max(0, parsed) : fallback;
};

type ParagraphSettingsTab = "indent" | "break" | "cjk";

const TAB_LABELS: Array<{ id: ParagraphSettingsTab; label: string }> = [
  { id: "indent", label: "缩进和间距" },
  { id: "break", label: "换行和分页" },
  { id: "cjk", label: "中文版式" },
];

/** Paragraph formatting is a document attribute editor, not a visual-only modal. */
export function ParagraphSettingsDialog({ open, value, onClose, onApply }: ParagraphSettingsDialogProps) {
  const [draft, setDraft] = useState(value);
  const [activeTab, setActiveTab] = useState<ParagraphSettingsTab>("indent");

  useEffect(() => { if (open) setDraft(value); }, [open, value]);
  useEffect(() => { if (open) setActiveTab("indent"); }, [open]);
  if (!open) return null;

  const updateNumber = (key: keyof Pick<ParagraphSettingsValue, "indentLevel" | "indentRight" | "firstLineIndent" | "hangingIndent" | "spacingBefore" | "spacingAfter" | "lineHeight">, raw: string) => {
    setDraft((current) => ({ ...current, [key]: numberValue(raw, current[key]) }));
  };
  const toggleBoolean = (key: keyof Pick<ParagraphSettingsValue, "pageBreakBefore" | "keepLines" | "wordBreak">) => {
    setDraft((current) => ({ ...current, [key]: !current[key] }));
  };

  return (
    <Portal>
      <div className="paragraph-settings__scrim" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) onClose(); }}>
        <section className="paragraph-settings" role="dialog" aria-modal="true" aria-labelledby="paragraph-settings-title">
          <header className="paragraph-settings__header">
            <h2 id="paragraph-settings-title">段落</h2>
            <button type="button" className="paragraph-settings__close" aria-label="关闭段落设置" onClick={onClose}><Icon name="close" /></button>
          </header>
          <div className="paragraph-settings__tabs" role="tablist" aria-label="段落设置分类">
            {TAB_LABELS.map((tab) => (
              <button
                key={tab.id}
                type="button"
                role="tab"
                aria-selected={activeTab === tab.id}
                onClick={() => setActiveTab(tab.id)}
              >
                {tab.label}
              </button>
            ))}
          </div>
          <div className="paragraph-settings__body">
            {activeTab === "indent" && (
              <>
                <fieldset>
                  <legend>常规</legend>
                  <label><span>对齐方式</span><Select value={draft.align} onChange={(event) => setDraft((current) => ({ ...current, align: event.target.value as ParagraphSettingsValue["align"] }))}>
                    <option value="left">左对齐</option><option value="center">居中对齐</option><option value="right">右对齐</option><option value="justify">两端对齐</option>
                  </Select></label>
                </fieldset>
                <fieldset>
                  <legend>缩进</legend>
                  <div className="paragraph-settings__grid">
                    <label><span>左侧</span><Input type="number" min="0" step="1" value={draft.indentLevel} onChange={(event) => updateNumber("indentLevel", event.target.value)} suffix="字符" /></label>
                    <label><span>右侧</span><Input type="number" min="0" step="1" value={draft.indentRight} onChange={(event) => updateNumber("indentRight", event.target.value)} suffix="字符" /></label>
                    <label><span>首行</span><Input type="number" min="0" step="1" value={draft.firstLineIndent} onChange={(event) => updateNumber("firstLineIndent", event.target.value)} suffix="字符" /></label>
                    <label><span>悬挂</span><Input type="number" min="0" step="1" value={draft.hangingIndent} onChange={(event) => updateNumber("hangingIndent", event.target.value)} suffix="字符" /></label>
                  </div>
                </fieldset>
                <fieldset>
                  <legend>间距</legend>
                  <div className="paragraph-settings__grid">
                    <label><span>段前</span><Input type="number" min="0" step="1" value={draft.spacingBefore} onChange={(event) => updateNumber("spacingBefore", event.target.value)} suffix="px" /></label>
                    <label><span>段后</span><Input type="number" min="0" step="1" value={draft.spacingAfter} onChange={(event) => updateNumber("spacingAfter", event.target.value)} suffix="px" /></label>
                    <label><span>行距</span><Select value={String(draft.lineHeight)} onChange={(event) => updateNumber("lineHeight", event.target.value)}>{[1, 1.15, 1.3, 1.5, 2, 3].map((lineHeight) => <option key={lineHeight} value={lineHeight}>{lineHeight} 倍</option>)}</Select></label>
                  </div>
                </fieldset>
              </>
            )}
            {activeTab === "break" && (
              <fieldset>
                <legend>分页</legend>
                <div className="paragraph-settings__checklist">
                  <label className="paragraph-settings__check">
                    <input type="checkbox" checked={draft.pageBreakBefore} onChange={() => toggleBoolean("pageBreakBefore")} />
                    <span>段前分页</span>
                    <small>在此段落之前强制换到下一页。</small>
                  </label>
                  <label className="paragraph-settings__check">
                    <input type="checkbox" checked={draft.keepLines} onChange={() => toggleBoolean("keepLines")} />
                    <span>段中不分页</span>
                    <small>尽量把整段保持在同一页，避免孤行。</small>
                  </label>
                </div>
              </fieldset>
            )}
            {activeTab === "cjk" && (
              <fieldset>
                <legend>中文版式</legend>
                <div className="paragraph-settings__checklist">
                  <label className="paragraph-settings__check">
                    <input type="checkbox" checked={draft.wordBreak} onChange={() => toggleBoolean("wordBreak")} />
                    <span>中文断行</span>
                    <small>允许中文标点和长英文片段在行尾换行。</small>
                  </label>
                </div>
              </fieldset>
            )}
          </div>
          <footer className="paragraph-settings__footer"><Button onClick={onClose}>取消</Button><Button variant="primary" onClick={() => { onApply(draft); onClose(); }}>确定</Button></footer>
        </section>
      </div>
    </Portal>
  );
}