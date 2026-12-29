import { useMemo, useState } from "react";
import type { CellModel, GridRange, SpreadsheetModel } from "@open-office/schema/artifact";
import { RevisionList, type RevisionListProps } from "../chrome/RevisionList.js";
import { columnToLetters, rangeRef } from "@open-office/spreadsheet-ui";
import { SPREADSHEET_TEMPLATES, type SpreadsheetTemplateDescriptor } from "./spreadsheetDataTools.js";

/* ======================== Split Text to Columns (分列) ======================== */

export function SplitColumnDialog({
  range,
  cellsByKey,
  busy,
  onApply,
  onClose,
}: {
  range: GridRange;
  cellsByKey: ReadonlyMap<string, CellModel>;
  busy: boolean;
  onApply: (delimiter: string) => void;
  onClose: () => void;
}) {
  const [delimiter, setDelimiter] = useState(",");
  const [custom, setCustom] = useState("");
  const activeDelimiter = delimiter === "custom" ? custom : delimiter;

  const previewRows = useMemo(() => {
    const eff = activeDelimiter === "\\t" ? "\t" : activeDelimiter;
    const rows: string[][] = [];
    const maxRow = Math.min(range.endRow, range.startRow + 5);
    for (let r = range.startRow; r <= maxRow; r += 1) {
      const val = cellsByKey.get(`${r}:${range.startColumn}`)?.value;
      const text = val == null ? "" : String(val);
      rows.push(eff ? text.split(eff) : [text]);
    }
    return rows;
  }, [activeDelimiter, cellsByKey, range]);

  return (
    <div className="ss-modal__backdrop" onPointerDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="ss-modal" role="dialog" aria-modal="true" aria-label="分列" onKeyDown={(e) => { e.stopPropagation(); if (e.key === "Escape") onClose(); }}>
        <header className="ss-modal__header">
          <div>
            <h2>分列</h2>
            <p>按分隔符号将第 {columnToLetters(range.startColumn)} 列（{rangeRef(range)}）拆分到右侧列</p>
          </div>
          <button type="button" className="ss-modal__close" aria-label="关闭分列" onClick={onClose}>×</button>
        </header>

        <div className="ss-modal__body">
          <div className="ss-modal__radio-grid">
            {([
              [",", "逗号 ( , )"],
              [" ", "空格"],
              ["\\t", "制表符 (Tab)"],
              [";", "分号 ( ; )"],
              ["|", "竖线 ( | )"],
              ["-", "连字符 ( - )"],
              ["custom", "自定义"],
            ] as const).map(([val, label]) => (
              <label key={val} className="ss-modal__radio">
                <input type="radio" name="delimiter" checked={delimiter === val} onChange={() => setDelimiter(val)} />
                <span>{label}</span>
              </label>
            ))}
          </div>
          {delimiter === "custom" && (
            <input
              type="text"
              className="ss-modal__input"
              placeholder="输入自定义分隔符"
              value={custom}
              onChange={(e) => setCustom(e.target.value)}
            />
          )}

          <div className="ss-modal__preview">
            <strong>拆分预览（前 6 行）</strong>
            <table className="ss-pivot__table">
              <tbody>
                {previewRows.map((parts, idx) => (
                  <tr key={idx}>
                    {parts.map((part, pIdx) => (
                      <td key={pIdx}>{part || "（空）"}</td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>

        <footer className="ss-modal__footer">
          <button type="button" className="ss-btn" onClick={onClose}>取消</button>
          <button
            type="button"
            className="ss-btn ss-btn--primary"
            disabled={busy || !activeDelimiter}
            onClick={() => { onApply(activeDelimiter); onClose(); }}
          >
            执行分列
          </button>
        </footer>
      </div>
    </div>
  );
}

/* ======================== Remove Duplicates (删除重复项) ======================== */

export function RemoveDuplicatesDialog({
  range,
  cellsByKey,
  busy,
  onApply,
  onClose,
}: {
  range: GridRange;
  cellsByKey: ReadonlyMap<string, CellModel>;
  busy: boolean;
  onApply: (keyColumns: number[], hasHeader: boolean) => void;
  onClose: () => void;
}) {
  const columns = useMemo(() => {
    const list: Array<{ col: number; label: string }> = [];
    for (let c = range.startColumn; c <= range.endColumn; c += 1) {
      const header = cellsByKey.get(`${range.startRow}:${c}`)?.value;
      list.push({
        col: c,
        label: header ? `${columnToLetters(c)} 列 · ${String(header)}` : `第 ${columnToLetters(c)} 列`,
      });
    }
    return list;
  }, [cellsByKey, range]);

  const [selectedCols, setSelectedCols] = useState<Set<number>>(() => new Set(columns.map((c) => c.col)));
  const [hasHeader, setHasHeader] = useState(true);

  return (
    <div className="ss-modal__backdrop" onPointerDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="ss-modal" role="dialog" aria-modal="true" aria-label="删除重复项" onKeyDown={(e) => { e.stopPropagation(); if (e.key === "Escape") onClose(); }}>
        <header className="ss-modal__header">
          <div>
            <h2>删除重复项</h2>
            <p>检查范围：{rangeRef(range)}，保留每组重复数据的首条记录</p>
          </div>
          <button type="button" className="ss-modal__close" aria-label="关闭删除重复项" onClick={onClose}>×</button>
        </header>

        <div className="ss-modal__body">
          <label className="ss-modal__checkbox">
            <input type="checkbox" checked={hasHeader} onChange={(e) => setHasHeader(e.target.checked)} />
            <span>首行包含列标题</span>
          </label>
          <div className="ss-modal__checklist">
            <strong>选择用于判重的列</strong>
            {columns.map((item) => (
              <label key={item.col} className="ss-modal__checkbox">
                <input
                  type="checkbox"
                  checked={selectedCols.has(item.col)}
                  onChange={(e) => {
                    setSelectedCols((prev) => {
                      const next = new Set(prev);
                      if (e.target.checked) next.add(item.col);
                      else next.delete(item.col);
                      return next;
                    });
                  }}
                />
                <span>{item.label}</span>
              </label>
            ))}
          </div>
        </div>

        <footer className="ss-modal__footer">
          <button type="button" className="ss-btn" onClick={onClose}>取消</button>
          <button
            type="button"
            className="ss-btn ss-btn--primary"
            disabled={busy || selectedCols.size === 0}
            onClick={() => {
              onApply([...selectedCols].sort((a, b) => a - b), hasHeader);
              onClose();
            }}
          >
            删除重复行
          </button>
        </footer>
      </div>
    </div>
  );
}

/* ======================== Free Templates Gallery (免费模板库) ======================== */

export function SpreadsheetTemplatesDialog({
  newSheet,
  busy,
  onApplyTemplate,
  onClose,
}: {
  busy: boolean;
  newSheet: boolean;
  onApplyTemplate: (templateId: SpreadsheetTemplateDescriptor["id"]) => void;
  onClose: () => void;
}) {
  return (
    <div className="ss-modal__backdrop" onPointerDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="ss-modal ss-modal--wide" role="dialog" aria-modal="true" aria-label="免费表格模板" onKeyDown={(e) => { e.stopPropagation(); if (e.key === "Escape") onClose(); }}>
        <header className="ss-modal__header">
          <div>
            <h2>免费表格模板库</h2>
            <p>{newSheet ? "当前表已有内容，模板将在新工作表中创建。" : "模板将填入当前空白工作表。"}</p>
          </div>
          <button type="button" className="ss-modal__close" aria-label="关闭模板库" onClick={onClose}>×</button>
        </header>
        <div className="ss-templates__grid">
          {SPREADSHEET_TEMPLATES.map((tpl) => (
            <button
              key={tpl.id}
              aria-label={tpl.title}
              type="button"
              className="ss-templates__card"
              disabled={busy}
              onClick={() => {
                onApplyTemplate(tpl.id);
                onClose();
              }}
            >
              <strong>{tpl.title}</strong>
              <span>{tpl.subtitle}</span>
              <em>点击应用 →</em>
            </button>
          ))}
        </div>
        <footer className="ss-modal__footer">
          <button type="button" className="ss-btn" onClick={onClose}>关闭</button>
        </footer>
      </div>
    </div>
  );
}

/* ======================== Workbook Info & Shortcuts ======================== */

export function SpreadsheetInfoDialog({
  title,
  revision,
  model,
  activeSheetId,
  onClose,
}: {
  title: string;
  revision: number;
  model: SpreadsheetModel;
  activeSheetId: string | null;
  onClose: () => void;
}) {
  const activeSheet = model.sheets.find((s) => s.id === activeSheetId) ?? model.sheets[0];
  const totalCells = model.sheets.reduce((sum, s) => sum + s.cells.length, 0);
  const formulaCells = model.sheets.reduce((sum, s) => sum + s.cells.filter((c) => Boolean(c.formula)).length, 0);

  return (
    <div className="ss-modal__backdrop" onPointerDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="ss-modal" role="dialog" aria-modal="true" aria-label="工作簿信息" onKeyDown={(e) => { e.stopPropagation(); if (e.key === "Escape") onClose(); }}>
        <header className="ss-modal__header">
          <div><h2>工作簿信息</h2></div>
          <button type="button" className="ss-modal__close" aria-label="关闭工作簿信息" onClick={onClose}>×</button>
        </header>
        <div className="ss-modal__body ss-info-list">
          <div><span>工作簿名称</span><strong>{title || "未命名表格"}</strong></div>
          <div><span>当前版本</span><strong>revision {revision}</strong></div>
          <div><span>工作表数量</span><strong>{model.sheets.length} 个</strong></div>
          <div><span>当前工作表</span><strong>{activeSheet?.name ?? "—"}</strong></div>
          <div><span>非空单元格总数</span><strong>{totalCells}</strong></div>
          <div><span>公式单元格总数</span><strong>{formulaCells}</strong></div>
          <div><span>计算模式</span><strong>{model.metadata.calculationMode === "manual" ? "手动计算" : "自动计算"}</strong></div>
        </div>
        <footer className="ss-modal__footer">
          <button type="button" className="ss-btn ss-btn--primary" onClick={onClose}>知道了</button>
        </footer>
      </div>
    </div>
  );
}

export function SpreadsheetShortcutsDialog({ onClose }: { onClose: () => void }) {
  const shortcuts: ReadonlyArray<[string, string]> = [
    ["方向键 / Tab / Shift+Tab", "移动选定单元格"],
    ["Shift + 点击单元格", "扩展连续选区"],
    ["直接输入字符 / 双击", "进入单元格编辑"],
    ["Enter / Escape", "提交或取消当前编辑"],
    ["⌘/Ctrl + C / X / V", "复制 / 剪切 / 粘贴"],
    ["⌘/Ctrl + Z / Y", "撤销 / 重做"],
    ["⌘/Ctrl + B / I / U", "加粗 / 斜体 / 下划线"],
    ["⌘/Ctrl + K", "插入或编辑链接"],
    ["Ctrl + Alt + M / ⌘ + Option + M", "插入单元格批注"],
    ["⌘/Ctrl + F", "打开查找与替换"],
    ["Delete / Backspace", "清除选区内容"],
    ["拖动选区右下角填充柄", "自动填充序列或相对公式"],
    ["双击列头右边界", "列宽自适应内容"],
    ["方向键 / Shift + 方向键", "移动选中图表或浮动图片 / 调整大小"],
    ["双击图表 / Enter", "打开图表设置"],
    ["Escape", "取消图表拖动或返回网格"],
  ];
  return (
    <div className="ss-modal__backdrop" onPointerDown={(e) => { if (e.target === e.currentTarget) onClose(); }}>
      <div className="ss-modal" role="dialog" aria-modal="true" aria-label="快捷键指南" onKeyDown={(e) => { e.stopPropagation(); if (e.key === "Escape") onClose(); }}>
        <header className="ss-modal__header">
          <div><h2>电子表格快捷键</h2></div>
          <button type="button" className="ss-modal__close" aria-label="关闭快捷键指南" onClick={onClose}>×</button>
        </header>
        <div className="ss-modal__body ss-shortcuts-list">
          {shortcuts.map(([key, desc]) => (
            <div key={key} className="ss-shortcuts-row">
              <span>{desc}</span>
              <kbd>{key}</kbd>
            </div>
          ))}
        </div>
        <footer className="ss-modal__footer">
          <button type="button" className="ss-btn ss-btn--primary" onClick={onClose}>关闭</button>
        </footer>
      </div>
    </div>
  );
}

/* ======================== Version History Drawer (历史版本) ======================== */

export function SpreadsheetHistoryDrawer({ onClose, ...props }: RevisionListProps & { onClose: () => void }) {
  return (
    <aside className="ss-history-drawer" role="dialog" aria-label="历史版本">
      <header className="ss-chart-panel__header">
        <strong>历史版本</strong>
        <button type="button" className="ss-modal__close" aria-label="关闭历史版本" onClick={onClose}>×</button>
      </header>
      <div className="ss-history-drawer__list">
        <RevisionList {...props} />
      </div>
    </aside>
  );
}
