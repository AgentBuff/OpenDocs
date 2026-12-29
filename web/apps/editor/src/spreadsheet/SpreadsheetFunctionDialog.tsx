import { useMemo, useState } from "react";
import {
  FORMULA_CATALOG,
  FORMULA_CATEGORIES,
  type FormulaCategoryId,
  type FormulaEntry,
} from "./formulaCatalog.js";

export interface SpreadsheetFunctionDialogProps {
  onInsert: (entry: FormulaEntry) => void;
  onClose: () => void;
}

export function SpreadsheetFunctionDialog({ onInsert, onClose }: SpreadsheetFunctionDialogProps) {
  const [category, setCategory] = useState<FormulaCategoryId | "all">("all");
  const [query, setQuery] = useState("");
  const [selected, setSelected] = useState<FormulaEntry | null>(FORMULA_CATALOG[0] ?? null);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    const seen = new Set<string>();
    return FORMULA_CATALOG.filter((item) => {
      if (category !== "all" && item.category !== category) return false;
      if (seen.has(item.name)) return false;
      seen.add(item.name);
      if (!q) return true;
      return (
        item.name.toLowerCase().includes(q) ||
        item.signature.toLowerCase().includes(q) ||
        item.summary.toLowerCase().includes(q)
      );
    });
  }, [category, query]);

  const current = selected && filtered.some((f) => f.name === selected.name) ? selected : (filtered[0] ?? null);

  return (
    <div
      className="ss-modal__backdrop"
      onPointerDown={(event) => {
        if (event.target === event.currentTarget) onClose();
      }}
    >
      <div
        className="ss-modal ss-modal--wide"
        role="dialog"
        aria-modal="true"
        aria-label="插入函数"
        onKeyDown={(event) => {
          event.stopPropagation();
          if (event.key === "Escape") {
            event.preventDefault();
            onClose();
          }
        }}
      >
        <header className="ss-modal__header">
          <div>
            <h2>插入函数</h2>
            <p>支持 {FORMULA_CATALOG.length} 个标准电子表格函数，实时由引擎求值</p>
          </div>
          <button type="button" className="ss-modal__close" aria-label="关闭插入函数" onClick={onClose}>
            ×
          </button>
        </header>

        <div className="ss-fn-dialog__toolbar">
          <input
            type="search"
            autoFocus
            className="ss-modal__input"
            placeholder="搜索函数名或用途（如 SUMIFS、VLOOKUP、日期）…"
            value={query}
            onChange={(event) => setQuery(event.target.value)}
          />
          <div className="ss-fn-dialog__cats" role="tablist" aria-label="函数分类">
            <button
              type="button"
              role="tab"
              aria-selected={category === "all"}
              className={category === "all" ? "is-active" : ""}
              onClick={() => setCategory("all")}
            >
              全部
            </button>
            {FORMULA_CATEGORIES.map((cat) => (
              <button
                key={cat.id}
                type="button"
                role="tab"
                aria-selected={category === cat.id}
                className={category === cat.id ? "is-active" : ""}
                onClick={() => setCategory(cat.id)}
              >
                {cat.label}
              </button>
            ))}
          </div>
        </div>

        <div className="ss-fn-dialog__body">
          <div className="ss-fn-dialog__list" role="listbox" aria-label="函数列表">
            {filtered.map((entry) => (
              <button
                key={entry.name}
                type="button"
                role="option"
                aria-selected={current?.name === entry.name}
                className={`ss-fn-dialog__item${current?.name === entry.name ? " is-active" : ""}`}
                onClick={() => setSelected(entry)}
                onDoubleClick={() => {
                  onInsert(entry);
                  onClose();
                }}
              >
                <strong>{entry.name}</strong>
                <span>{entry.summary}</span>
              </button>
            ))}
            {filtered.length === 0 && <div className="ss-fn-dialog__empty">未找到匹配的函数</div>}
          </div>

          <aside className="ss-fn-dialog__detail">
            {current ? (
              <>
                <span className="ss-fn-dialog__badge">
                  {FORMULA_CATEGORIES.find((c) => c.id === current.category)?.label ?? current.category}
                </span>
                <h3>{current.name}</h3>
                <code className="ss-fn-dialog__sig">{current.signature}</code>
                <p>{current.summary}</p>
                <div className="ss-fn-dialog__hint">插入后可直接补全单元格引用并按 Enter 求值。</div>
              </>
            ) : (
              <p>选择左侧函数查看参数说明</p>
            )}
          </aside>
        </div>

        <footer className="ss-modal__footer">
          <button type="button" className="ss-btn" onClick={onClose}>
            取消
          </button>
          <button
            type="button"
            className="ss-btn ss-btn--primary"
            disabled={!current}
            onClick={() => {
              if (!current) return;
              onInsert(current);
              onClose();
            }}
          >
            插入 {current?.name ?? "函数"}
          </button>
        </footer>
      </div>
    </div>
  );
}
