import type { SpreadsheetModel } from "@open-office/schema/artifact";
import { RevisionList, type RevisionListProps } from "../chrome/RevisionList.js";
import { SPREADSHEET_TEMPLATES, type SpreadsheetTemplateDescriptor } from "./spreadsheetDataTools.js";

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
    ["Shift + 方向键或点击", "从起点扩展或收缩选区"],
    ["Ctrl / ⌘ + 方向键", "跳至连续数据边缘或下一段数据，写公式时可移动引用"],
    ["Ctrl / ⌘ + Shift + 方向键", "扩展至数据边缘，写公式时可扩展引用"],
    ["Ctrl / ⌘ + Home 或 End", "跳到表格开头或使用区域右下角，按住 Shift 扩选"],
    ["Ctrl / ⌘ + PageUp 或 PageDown", "切到相邻工作表，点选公式引用时只切换来源表"],
    ["Ctrl / ⌘ + A", "选择当前数据区域，再按一次选择全表"],
    ["Shift + 空格 / Ctrl + 空格", "选择整行或整列"],
    ["Ctrl + Shift + 空格", "选择全表"],
    ["直接输入字符 / 双击", "进入单元格编辑"],
    ["F2", "从内容末尾继续编辑当前格，写公式时切换方向键移动光标或选择引用"],
    ["Ctrl + ;", "插入当前日期，回车保存"],
    ["Ctrl + Shift + ; 或 ⌘ + ;", "插入当前时间。日期后加空格可同时录入时间"],
    ["Enter / Escape", "提交或取消当前编辑"],
    ["Tab / Enter", "选区内按行或按列连续录入，按住 Shift 反向移动"],
    ["= 后点击或拖选", "插入引用，可先切换工作表"],
    ["Ctrl / ⌘ + 点击或拖选", "在函数中追加不相邻的引用"],
    ["拖动彩色引用框", "拖边移动引用，拖角调整范围"],
    ["F4", "切换公式引用的行列锁定方式"],
    ["⌘/Ctrl + [ 或 ]", "追踪引用或从属单元格，再按展开一级，Esc 移去箭头"],
    ["⌘/Ctrl + C / X / V", "复制 / 剪切 / 粘贴"],
    ["⌘/Ctrl + Shift + V", "仅粘贴数值"],
    ["⌘/Ctrl + Alt + V", "选择性粘贴与运算"],
    ["⌘/Ctrl + Z / Y", "撤销 / 重做"],
    ["⌘/Ctrl + 1", "设置单元格格式"],
    ["⌘/Ctrl + B / I / U", "加粗 / 斜体 / 下划线"],
    ["⌘/Ctrl + K", "插入或编辑链接"],
    ["Ctrl + Alt + M / ⌘ + Option + M", "插入单元格批注"],
    ["⌘/Ctrl + F", "查找可见单元格、公式与结果"],
    ["⌘/Ctrl + G 或 F5", "按地址或条件定位空值、常量、公式等"],
    ["Alt + ;", "仅选中当前范围中的可见单元格"],
    ["Ctrl + H / ⌘ + Shift + H", "打开替换面板"],
    ["⌘/Ctrl + P", "打印预览和另存 PDF"],
    ["Delete / Backspace", "清除选区内容"],
    ["拖动选区右下角填充柄", "延续序列或调整公式引用，按住 Ctrl / ⌘ 拖动可复制"],
    ["双击填充柄", "沿相邻列连续数据向下填充空白区域"],
    ["Ctrl / ⌘ + D 或 R", "向下或向右填充"],
    ["Alt / ⌥ + =", "自动求和，优先汇总上方或左侧的连续数字"],
    ["Ctrl / ⌘ + Enter", "将当前输入填入所有选区，公式按位置调整"],
    ["拖动列头 / Shift 点列头", "连续选择多列"],
    ["Ctrl / ⌘ 点列头", "追加不相邻的列"],
    ["双击列头右边界", "按各列内容分别调整宽度"],
    ["列头之间的双箭头", "恢复隐藏列，保留原列宽"],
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
