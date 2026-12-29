import { useRef, useState } from "react";
import { Portal, Select } from "@open-office/ui";
import type { TableBlock, TableBorder, TableBorderPreset } from "@open-office/schema/artifact";
import { useManagedOverlay } from "../../interaction/OverlayCoordinator.js";
import type { TableSelection } from "./model.js";
import { tablePropertyCommands, type TablePropertiesPatch } from "./tableProperties.js";
import type { DocumentCommand } from "@open-office/schema/artifact";

export function TablePropertiesDialog({ blockId, table, selection, onClose, onApply }: {
  blockId: string; table: TableBlock; selection: TableSelection; onClose: () => void;
  onApply: (commands: DocumentCommand[]) => boolean;
}) {
  const rootRef = useRef<HTMLDivElement>(null);
  const [patch, setPatch] = useState<TablePropertiesPatch>({});
  const [border, setBorder] = useState<TableBorder>({ style: "solid", color: "#000000", width: 1 });
  const [error, setError] = useState<string | null>(null);
  useManagedOverlay({ id: `table-properties:${blockId}`, kind: "dialog", priority: 120, rootRef, onDismiss: onClose });
  return <Portal><div className="paragraph-settings__scrim" onPointerDown={event => { if (event.target === event.currentTarget) onClose(); }}>
    <div ref={rootRef} className="paragraph-settings" role="dialog" aria-modal="true" aria-label="表格属性" onKeyDown={event => {
      event.stopPropagation();
      if (event.key === "Escape") { event.preventDefault(); onClose(); }
      if (event.key === "Tab") {
        const fields = Array.from(event.currentTarget.querySelectorAll<HTMLElement>("input, select, button"));
        const index = fields.indexOf(document.activeElement as HTMLElement);
        if (event.shiftKey && index === 0 || !event.shiftKey && index === fields.length - 1) { event.preventDefault(); fields[event.shiftKey ? fields.length - 1 : 0]?.focus(); }
      }
    }}>
      <form onSubmit={event => {
        event.preventDefault();
        try { if (onApply(tablePropertyCommands(blockId, table, selection, { ...patch, border }))) onClose(); else setError("表格内容已变化，未应用过期设置。请关闭后重新选择。"); }
        catch (reason) { setError(reason instanceof Error ? reason.message : String(reason)); }
      }}>
        <header className="paragraph-settings__header"><h2>表格属性</h2><button type="button" aria-label="关闭表格属性" onClick={onClose}>×</button></header>
        <div className="paragraph-settings__body">
          <p>应用到当前选中的单元格、行和列。未修改的字段保持原值。</p>
          <fieldset><legend>行和列</legend><div className="paragraph-settings__grid">
            <label>行高（px）<input autoFocus type="number" min="1" step="1" placeholder="保持原值" value={patch.rowHeight ?? ""} onChange={event => setPatch(current => ({ ...current, rowHeight: event.target.value ? Number(event.target.value) : undefined }))} /></label>
            <label>列宽（px）<input type="number" min="1" step="1" placeholder="保持原值" value={patch.columnWidth ?? ""} onChange={event => setPatch(current => ({ ...current, columnWidth: event.target.value ? Number(event.target.value) : undefined }))} /></label>
          </div></fieldset>
          <fieldset><legend>单元格</legend><div className="paragraph-settings__grid">
            <label>水平对齐<Select aria-label="水平对齐" value={patch.horizontalAlign ?? ""} onChange={event => setPatch(current => ({ ...current, horizontalAlign: event.target.value as TablePropertiesPatch["horizontalAlign"] || undefined }))}><option value="">保持原值</option><option value="left">左对齐</option><option value="center">居中</option><option value="right">右对齐</option></Select></label>
            <label>垂直对齐<Select aria-label="垂直对齐" value={patch.verticalAlign ?? ""} onChange={event => setPatch(current => ({ ...current, verticalAlign: event.target.value as TablePropertiesPatch["verticalAlign"] || undefined }))}><option value="">保持原值</option><option value="top">顶端</option><option value="middle">居中</option><option value="bottom">底端</option></Select></label>
            <label>背景颜色<input type="color" value={patch.fillColor ?? "#ffffff"} onChange={event => setPatch(current => ({ ...current, fillColor: event.target.value }))} /></label>
            <button type="button" onClick={() => setPatch(current => ({ ...current, fillColor: null }))}>清除背景</button>
          </div></fieldset>
          <fieldset><legend>边框</legend><div className="paragraph-settings__grid">
            <label>边框范围<Select aria-label="边框范围" value={patch.borderPreset ?? ""} onChange={event => setPatch(current => ({ ...current, borderPreset: event.target.value as TableBorderPreset || undefined }))}>
              <option value="">保持原值</option><option value="none">无边框</option><option value="all">全部边框</option><option value="outer">外侧边框</option><option value="inner">内部边框</option><option value="innerHorizontal">内部横线</option><option value="innerVertical">内部竖线</option><option value="top">上边框</option><option value="bottom">下边框</option><option value="left">左边框</option><option value="right">右边框</option><option value="diagonalDown">右下斜线</option><option value="diagonalUp">右上斜线</option>
            </Select></label>
            <label>线型<Select aria-label="线型" value={border.style} onChange={event => setBorder(current => ({ ...current, style: event.target.value as TableBorder["style"] }))}><option value="solid">实线</option><option value="dashed">虚线</option><option value="dotted">点线</option><option value="double">双线</option></Select></label>
            <label>线宽（px）<input type="number" min="0.25" max="12" step="0.25" value={border.width} onChange={event => setBorder(current => ({ ...current, width: Number(event.target.value) }))} /></label>
            <label>边框颜色<input type="color" value={border.color} onChange={event => setBorder(current => ({ ...current, color: event.target.value }))} /></label>
          </div></fieldset>
          {error && <p role="alert">{error}</p>}
        </div>
        <footer className="paragraph-settings__footer"><button type="button" onClick={onClose}>取消</button><button type="submit">应用</button></footer>
      </form>
    </div>
  </div></Portal>;
}
