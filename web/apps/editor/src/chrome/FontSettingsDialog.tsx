import { Button, Icon, Input, Portal } from "@open-office/ui";
import { useState } from "react";
import { FontPicker } from "../typography/FontPicker.js";
import type { ToolbarSelectionState } from "../toolbar/selectionState.js";
import "./font-settings.css";

/** Drafts contain only changed attributes; mixed selections keep their other marks. */
export function FontSettingsDialog({ value, onClose, onApply }: {
  value: ToolbarSelectionState;
  onClose: () => void;
  onApply: (patch: Record<string, unknown | null>) => void;
}) {
  const [patch, setPatch] = useState<Record<string, unknown | null>>({});
  const [size, setSize] = useState(value.fontSize === null ? "" : String(value.fontSize));
  const update = (key: string, next: unknown) => setPatch((current) => ({ ...current, [key]: next }));
  const validSize = size === "" || (Number.isFinite(Number(size)) && Number(size) > 0 && Number(size) <= 512);
  return <Portal>
    <div className="paragraph-settings__scrim" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) onClose(); }}>
      <section className="paragraph-settings" role="dialog" aria-modal="true" aria-labelledby="font-settings-title" onKeyDown={(event) => { if (event.key === "Escape") { event.stopPropagation(); onClose(); } }}>
        <header className="paragraph-settings__header"><h2 id="font-settings-title">字体设置</h2><button type="button" className="paragraph-settings__close" aria-label="关闭字体设置" onClick={onClose}><Icon name="close" /></button></header>
        <div className="paragraph-settings__body">
          <fieldset><legend>字体</legend>
            <FontPicker popupClassName="font-settings-popup" value={typeof patch.fontFamily === "string" ? patch.fontFamily : value.fontFamily ?? ""} onChange={(fontFamily) => update("fontFamily", fontFamily)} />
            <label><span>字号</span><Input type="number" min="1" max="512" value={size} onChange={(event) => { setSize(event.target.value); update("fontSize", event.target.value === "" ? null : Number(event.target.value)); }} /></label>
          </fieldset>
          <fieldset><legend>字形</legend><div className="paragraph-settings__checklist">
            {([["bold", "加粗"], ["italic", "斜体"], ["underline", "下划线"], ["strikethrough", "删除线"]] as const).map(([key, label]) => <label key={key} className="paragraph-settings__check"><input type="checkbox" checked={typeof patch[key] === "boolean" ? patch[key] as boolean : value.marks[key]} onChange={(event) => update(key, event.target.checked)} /><span>{label}</span></label>)}
          </div></fieldset>
          {!validSize && <p role="alert">字号必须大于 0 且不超过 512。</p>}
        </div>
        <footer className="paragraph-settings__footer"><Button onClick={onClose}>取消</Button><Button variant="primary" disabled={!validSize} onClick={() => onApply(patch)}>确定</Button></footer>
      </section>
    </div>
  </Portal>;
}
