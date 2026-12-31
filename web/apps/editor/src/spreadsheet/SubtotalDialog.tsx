import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { CellStyle, GridRange, SheetModel } from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import type { SemanticCommandInput } from "@open-office/sdk";
import {
  cellRef,
  columnToLetters,
  deleteRowsCommand,
  formatRangeCommand,
  groupAxisCommand,
  insertRowsCommand,
  rangeRef,
  setCellCommand,
  setCellFormulaCommand,
  ungroupAxisCommand,
} from "@open-office/spreadsheet-ui";
import { calculated } from "./spreadsheetCalculated.js";
import { resolveCellScalar, resolveDuplicatesScope } from "./spreadsheetDataTools.js";
import type { ProjectWindow } from "./spreadsheetFilterView.js";
import "./spreadsheet-split.css";

export type SubtotalFunctionKey = "sum" | "count" | "counta" | "average" | "max" | "min";

export interface SubtotalFunctionSpec {
  key: SubtotalFunctionKey;
  label: string;
  suffix: string;
  code: number;
  ignoreHiddenCode: number;
}

export const SUBTOTAL_FUNCTIONS: readonly SubtotalFunctionSpec[] = [
  { key: "sum", label: "求和", suffix: "汇总", code: 9, ignoreHiddenCode: 109 },
  { key: "count", label: "计数", suffix: "计数", code: 2, ignoreHiddenCode: 102 },
  { key: "counta", label: "计数(非空)", suffix: "非空计数", code: 3, ignoreHiddenCode: 103 },
  { key: "average", label: "平均值", suffix: "平均值", code: 1, ignoreHiddenCode: 101 },
  { key: "max", label: "最大值", suffix: "最大值", code: 4, ignoreHiddenCode: 104 },
  { key: "min", label: "最小值", suffix: "最小值", code: 5, ignoreHiddenCode: 105 },
];

export interface SubtotalOptions {
  groupColumn: number;
  fn: SubtotalFunctionKey;
  summaryColumns: number[];
  replaceExisting: boolean;
  summaryBelow: boolean;
  ignoreHidden?: boolean;
  hasHeader?: boolean;
}

export interface SubtotalPlan {
  commands: SemanticCommandInput[];
  groupCount: number;
  insertedRows: number;
  removedRows: number;
  grandTotalRow: number;
}

export interface SubtotalDialogProps {
  sheet: SheetModel;
  range: GridRange;
  busy: boolean;
  project?: ProjectWindow;
  revision?: number;
  onApply: (commands: SemanticCommandInput[], summary: string) => Promise<boolean>;
  onClose: () => void;
}

const SUBTOTAL_ROW_STYLE: CellStyle = {
  numberFormat: null,
  font: { family: null, size: null, bold: true, italic: false, strikethrough: false, underline: false, color: "#1d2129" },
  fill: { foreground: null, background: "#f2f5ff" },
  alignment: null,
  borders: {
    top: { style: "thin", color: "#c9d4f5" },
    bottom: null,
    left: null,
    right: null,
  },
};

const GRAND_TOTAL_STYLE: CellStyle = {
  numberFormat: null,
  font: { family: null, size: null, bold: true, italic: false, strikethrough: false, underline: false, color: "#1d2129" },
  fill: { foreground: null, background: "#e8f0ff" },
  alignment: null,
  borders: {
    top: { style: "medium", color: "#3b5bdb" },
    bottom: { style: "double", color: "#3b5bdb" },
    left: null,
    right: null,
  },
};

function isSubtotalFormula(formula: string | null | undefined): boolean {
  return typeof formula === "string" && /^=\s*SUBTOTAL\s*\(/i.test(formula.trim());
}

function toSemanticCommand(cmd: { typeId: string; payload: object }): SemanticCommandInput {
  return { typeId: cmd.typeId, payload: { ...cmd.payload } };
}

/** Finds all rows inside `range` that contain a `=SUBTOTAL(...)` formula. */
export function findExistingSubtotalRows(sheet: SheetModel, range: GridRange): number[] {
  const rows = new Set<number>();
  for (const cell of sheet.cells) {
    if (
      cell.row >= range.startRow
      && cell.row <= range.endRow
      && cell.column >= range.startColumn
      && cell.column <= range.endColumn
      && isSubtotalFormula(cell.formula)
    ) {
      rows.add(cell.row);
    }
  }
  return [...rows].sort((a, b) => a - b);
}

/**
 * Builds an atomic command batch that ungroups row outline groups overlapping
 * `range` and deletes existing `=SUBTOTAL(...)` summary rows in descending order.
 */
export function buildRemoveSubtotalsCommands(
  sheet: SheetModel,
  range: GridRange,
): { commands: SemanticCommandInput[]; removedRows: number; removedGroups: number } {
  const commands: SemanticCommandInput[] = [];
  const overlappingGroups = (sheet.metadata.rowGroups ?? []).filter(
    (g) => !(g.end < range.startRow || g.start > range.endRow),
  );
  // Remove exact matching groups (innermost first for clean determinism).
  const orderedGroups = [...overlappingGroups].sort(
    (a, b) => (a.end - a.start) - (b.end - b.start) || a.start - b.start,
  );
  for (const group of orderedGroups) {
    commands.push(toSemanticCommand(ungroupAxisCommand(sheet.id, "row", group.start, group.end)));
  }
  const subtotalRows = findExistingSubtotalRows(sheet, range);
  for (let i = subtotalRows.length - 1; i >= 0; i -= 1) {
    commands.push(deleteRowsCommand(sheet.id, subtotalRows[i]!, 1));
  }
  return {
    commands,
    removedRows: subtotalRows.length,
    removedGroups: orderedGroups.length,
  };
}

/**
 * Plans an atomic, undoable classification subtotal transaction:
 * optionally clears existing subtotals, inserts bold `=SUBTOTAL(...)` summary
 * rows per contiguous group + grand total row, and creates nested row outline
 * groups (`groupAxisCommand`).
 */
export function buildSubtotalCommands(
  sheet: SheetModel,
  range: GridRange,
  options: SubtotalOptions,
  computed?: ReadonlyMap<string, SpreadsheetCalculatedValue>,
): SubtotalPlan {
  const spec = SUBTOTAL_FUNCTIONS.find((entry) => entry.key === options.fn) ?? SUBTOTAL_FUNCTIONS[0]!;
  const hasHeader = options.hasHeader ?? true;
  const summaryColumns = [...new Set(options.summaryColumns)]
    .filter((c) => c >= range.startColumn && c <= range.endColumn)
    .sort((a, b) => a - b);
  if (!summaryColumns.length) {
    throw Error("请至少选择一个汇总项列。");
  }
  if (options.groupColumn < range.startColumn || options.groupColumn > range.endColumn) {
    throw Error("分类字段列不在选定区域内。");
  }

  const cellsByKey = new Map(sheet.cells.map((c) => [`${c.row}:${c.column}`, c]));
  const commands: SemanticCommandInput[] = [];
  let removedRows = 0;
  const removedRowSet = new Set<number>();

  if (options.replaceExisting) {
    const existing = findExistingSubtotalRows(sheet, range);
    if (existing.length > 0 || (sheet.metadata.rowGroups ?? []).some((g) => !(g.end < range.startRow || g.start > range.endRow))) {
      const cleanup = buildRemoveSubtotalsCommands(sheet, range);
      commands.push(...cleanup.commands);
      removedRows = cleanup.removedRows;
      for (const r of existing) removedRowSet.add(r);
    }
  }

  const dataStartRow = hasHeader ? range.startRow + 1 : range.startRow;
  const survivingRows: number[] = [];
  for (let r = dataStartRow; r <= range.endRow; r += 1) {
    if (!removedRowSet.has(r)) survivingRows.push(r);
  }
  if (!survivingRows.length) {
    throw Error("选区内没有可汇总的数据行。");
  }

  const groups: Array<{ label: string; startOffset: number; endOffset: number }> = [];
  for (let offset = 0; offset < survivingRows.length; offset += 1) {
    const origRow = survivingRows[offset]!;
    const key = `${origRow}:${options.groupColumn}`;
    const raw = resolveCellScalar(cellsByKey.get(key), computed?.get(key));
    const label = raw === null || raw === undefined ? "" : String(raw).trim();
    const prev = groups[groups.length - 1];
    if (prev && prev.label === label) {
      prev.endOffset = offset;
    } else {
      groups.push({ label, startOffset: offset, endOffset: offset });
    }
  }

  const fnCode = options.ignoreHidden ? spec.ignoreHiddenCode : spec.code;
  const summarySet = new Set(summaryColumns);
  let labelColumn: number | null = options.groupColumn;
  if (summarySet.has(options.groupColumn)) {
    labelColumn = null;
    for (let c = range.startColumn; c <= range.endColumn; c += 1) {
      if (!summarySet.has(c)) {
        labelColumn = c;
        break;
      }
    }
  }

  const groupSpans: Array<{ start: number; end: number }> = [];
  let grandTotalRow = dataStartRow;

  if (options.summaryBelow) {
    let inserted = 0;
    for (const g of groups) {
      const gStart = dataStartRow + g.startOffset + inserted;
      const gEnd = dataStartRow + g.endOffset + inserted;
      const summaryRow = gEnd + 1;
      commands.push(insertRowsCommand(sheet.id, summaryRow, 1));
      if (labelColumn !== null) {
        commands.push(setCellCommand(sheet.id, summaryRow, labelColumn, `${g.label || "(空白)"} ${spec.suffix}`));
      }
      for (const col of summaryColumns) {
        const formula = `=SUBTOTAL(${fnCode},${cellRef(gStart, col)}:${cellRef(gEnd, col)})`;
        commands.push(setCellFormulaCommand(sheet.id, summaryRow, col, formula));
      }
      commands.push(
        formatRangeCommand(
          sheet.id,
          { startRow: summaryRow, endRow: summaryRow, startColumn: range.startColumn, endColumn: range.endColumn },
          SUBTOTAL_ROW_STYLE,
          ["fontBold", "fontColor", "fillBackground", "borderTop"],
        ),
      );
      groupSpans.push({ start: gStart, end: gEnd });
      inserted += 1;
    }

    grandTotalRow = dataStartRow + survivingRows.length + inserted;
    commands.push(insertRowsCommand(sheet.id, grandTotalRow, 1));
    if (labelColumn !== null) {
      commands.push(setCellCommand(sheet.id, grandTotalRow, labelColumn, "总计"));
    }
    for (const col of summaryColumns) {
      const formula = `=SUBTOTAL(${fnCode},${cellRef(dataStartRow, col)}:${cellRef(grandTotalRow - 1, col)})`;
      commands.push(setCellFormulaCommand(sheet.id, grandTotalRow, col, formula));
    }
    commands.push(
      formatRangeCommand(
        sheet.id,
        { startRow: grandTotalRow, endRow: grandTotalRow, startColumn: range.startColumn, endColumn: range.endColumn },
        GRAND_TOTAL_STYLE,
        ["fontBold", "fontColor", "fillBackground", "borderTop", "borderBottom"],
      ),
    );

    // Emit outline groups after all row insertions so coordinates are final.
    if (grandTotalRow - 1 >= dataStartRow) {
      commands.push(toSemanticCommand(groupAxisCommand(sheet.id, "row", dataStartRow, grandTotalRow - 1)));
    }
    for (const span of groupSpans) {
      if (span.start <= span.end && !(span.start === dataStartRow && span.end === grandTotalRow - 1)) {
        commands.push(toSemanticCommand(groupAxisCommand(sheet.id, "row", span.start, span.end)));
      }
    }
  } else {
    // Summary above data: grand total at top, then each group's summary before its rows.
    grandTotalRow = dataStartRow;
    const finalLastRow = dataStartRow + groups.length + survivingRows.length;
    commands.push(insertRowsCommand(sheet.id, grandTotalRow, 1));
    if (labelColumn !== null) {
      commands.push(setCellCommand(sheet.id, grandTotalRow, labelColumn, "总计"));
    }
    for (const col of summaryColumns) {
      const formula = `=SUBTOTAL(${fnCode},${cellRef(grandTotalRow + 1, col)}:${cellRef(finalLastRow, col)})`;
      commands.push(setCellFormulaCommand(sheet.id, grandTotalRow, col, formula));
    }
    commands.push(
      formatRangeCommand(
        sheet.id,
        { startRow: grandTotalRow, endRow: grandTotalRow, startColumn: range.startColumn, endColumn: range.endColumn },
        GRAND_TOTAL_STYLE,
        ["fontBold", "fontColor", "fillBackground", "borderTop", "borderBottom"],
      ),
    );

    let inserted = 1;
    for (const g of groups) {
      const summaryRow = dataStartRow + g.startOffset + inserted;
      commands.push(insertRowsCommand(sheet.id, summaryRow, 1));
      inserted += 1;
      const gStart = summaryRow + 1;
      const gEnd = gStart + (g.endOffset - g.startOffset);
      if (labelColumn !== null) {
        commands.push(setCellCommand(sheet.id, summaryRow, labelColumn, `${g.label || "(空白)"} ${spec.suffix}`));
      }
      for (const col of summaryColumns) {
        const formula = `=SUBTOTAL(${fnCode},${cellRef(gStart, col)}:${cellRef(gEnd, col)})`;
        commands.push(setCellFormulaCommand(sheet.id, summaryRow, col, formula));
      }
      commands.push(
        formatRangeCommand(
          sheet.id,
          { startRow: summaryRow, endRow: summaryRow, startColumn: range.startColumn, endColumn: range.endColumn },
          SUBTOTAL_ROW_STYLE,
          ["fontBold", "fontColor", "fillBackground", "borderTop"],
        ),
      );
      groupSpans.push({ start: gStart, end: gEnd });
    }

    if (finalLastRow >= grandTotalRow + 1) {
      commands.push(toSemanticCommand(groupAxisCommand(sheet.id, "row", grandTotalRow + 1, finalLastRow)));
    }
    for (const span of groupSpans) {
      if (span.start <= span.end && !(span.start === grandTotalRow + 1 && span.end === finalLastRow)) {
        commands.push(toSemanticCommand(groupAxisCommand(sheet.id, "row", span.start, span.end)));
      }
    }
  }

  return {
    commands,
    groupCount: groups.length,
    insertedRows: groups.length + 1,
    removedRows,
    grandTotalRow,
  };
}

export function SubtotalDialog({
  sheet,
  range,
  busy,
  project,
  revision,
  onApply,
  onClose,
}: SubtotalDialogProps) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [computed, setComputed] = useState<ReadonlyMap<string, SpreadsheetCalculatedValue> | undefined>(() =>
    project && revision !== undefined ? undefined : new Map(),
  );
  const [loadingError, setLoadingError] = useState("");
  const [posting, setPosting] = useState(false);
  const [error, setError] = useState("");

  useEffect(() => {
    if (!project || revision === undefined) {
      setComputed(new Map());
      setLoadingError("");
      return;
    }
    const controller = new AbortController();
    setComputed(undefined);
    setLoadingError("");
    void calculated(sheet, { project, revision }, controller.signal)
      .then((values) => {
        if (!controller.signal.aborted) setComputed(values);
      })
      .catch((reason) => {
        if (!controller.signal.aborted) setLoadingError(reason instanceof Error ? reason.message : "计算预览失败");
      });
    return () => controller.abort();
  }, [sheet, project, revision]);

  const effectiveRange = useMemo(
    () => resolveDuplicatesScope(range, sheet.cells, sheet.metadata.autoFilter?.range),
    [range, sheet],
  );
  const cellsByKey = useMemo(() => new Map(sheet.cells.map((c) => [`${c.row}:${c.column}`, c])), [sheet]);
  const columns = useMemo(
    () => Array.from({ length: effectiveRange.endColumn - effectiveRange.startColumn + 1 }, (_, i) => effectiveRange.startColumn + i),
    [effectiveRange],
  );

  const [hasHeader, setHasHeader] = useState(true);
  const [groupColumn, setGroupColumn] = useState<number>(() => effectiveRange.startColumn);
  const [fn, setFn] = useState<SubtotalFunctionKey>("sum");
  const [summaryColumns, setSummaryColumns] = useState<Set<number>>(() => {
    // Default to the last numeric column in the range, else the last column.
    for (let i = columns.length - 1; i >= 0; i -= 1) {
      const col = columns[i]!;
      const hasNumeric = sheet.cells.some(
        (c) => c.column === col && c.row > effectiveRange.startRow && c.row <= effectiveRange.endRow && typeof c.value === "number",
      );
      if (hasNumeric) return new Set([col]);
    }
    const fallback = columns[columns.length - 1];
    return fallback !== undefined ? new Set([fallback]) : new Set();
  });
  const [replaceExisting, setReplaceExisting] = useState(true);
  const [summaryBelow, setSummaryBelow] = useState(true);
  const [ignoreHidden, setIgnoreHidden] = useState(false);

  const locked = busy || posting;
  const existingSubtotalRows = useMemo(
    () => findExistingSubtotalRows(sheet, effectiveRange),
    [sheet, effectiveRange],
  );
  const canRemoveExisting =
    existingSubtotalRows.length > 0
    || (sheet.metadata.rowGroups ?? []).some((g) => !(g.end < effectiveRange.startRow || g.start > effectiveRange.endRow));

  const colLabel = (col: number) => {
    const key = `${effectiveRange.startRow}:${col}`;
    const cell = cellsByKey.get(key);
    const title = hasHeader && (!cell?.formula || computed?.has(key))
      ? resolveCellScalar(cell, computed?.get(key))
      : null;
    return `${columnToLetters(col)} 列${title != null && String(title).trim() ? ` · ${title}` : ""}`;
  };

  const preview = useMemo(() => {
    if (!computed) return undefined;
    try {
      return {
        plan: buildSubtotalCommands(
          sheet,
          effectiveRange,
          {
            groupColumn,
            fn,
            summaryColumns: [...summaryColumns],
            replaceExisting,
            summaryBelow,
            ignoreHidden,
            hasHeader,
          },
          computed,
        ),
      };
    } catch (reason) {
      return { error: reason instanceof Error ? reason.message : "分类汇总配置无效" };
    }
  }, [sheet, effectiveRange, groupColumn, fn, summaryColumns, replaceExisting, summaryBelow, ignoreHidden, hasHeader, computed]);

  const plan = preview?.plan;
  const issue = loadingError || preview?.error || error;

  useLayoutEffect(() => {
    const node = dialog.current!;
    node.showModal();
    return () => node.close();
  }, []);

  const handleRemoveAll = async () => {
    if (locked || !canRemoveExisting) return;
    const removal = buildRemoveSubtotalsCommands(sheet, effectiveRange);
    if (!removal.commands.length) return;
    setPosting(true);
    setError("");
    try {
      const ok = await onApply(removal.commands, `已删除 ${removal.removedRows} 行分类汇总`);
      if (ok) onClose();
      else setError("未能删除分类汇总，请核对工作表权限与版本。");
    } finally {
      setPosting(false);
    }
  };

  return (
    <dialog
      ref={dialog}
      className="ss-split ss-dedupe"
      aria-label="分类汇总"
      onCancel={(e) => {
        e.preventDefault();
        if (!locked) onClose();
      }}
      onKeyDown={(e) => e.stopPropagation()}
    >
      <form
        onSubmit={async (event) => {
          event.preventDefault();
          if (!plan || locked) return;
          setPosting(true);
          setError("");
          try {
            const ok = await onApply(
              plan.commands,
              `已按「${colLabel(groupColumn)}」创建 ${plan.groupCount} 组分类汇总及总计行`,
            );
            if (ok) onClose();
            else setError("未应用分类汇总，请核对工作表权限和版本。");
          } finally {
            setPosting(false);
          }
        }}
      >
        <header>
          <strong>分类汇总</strong>
          <button type="button" aria-label="关闭分类汇总" disabled={locked} onClick={onClose}>
            ×
          </button>
        </header>

        <fieldset disabled={locked} onChange={() => setError("")}>
          <div className="ss-split__row">
            <strong>数据区域 {rangeRef(effectiveRange)}</strong>
            <label>
              <input type="checkbox" checked={hasHeader} onChange={(e) => setHasHeader(e.target.checked)} />
              首行包含列标题
            </label>
          </div>

          <div className="ss-split__row">
            <label>
              分类字段
              <select
                aria-label="分类字段"
                value={groupColumn}
                onChange={(e) => setGroupColumn(Number(e.target.value))}
              >
                {columns.map((col) => (
                  <option key={col} value={col}>
                    {colLabel(col)}
                  </option>
                ))}
              </select>
            </label>

            <label>
              汇总方式
              <select
                aria-label="汇总方式"
                value={fn}
                onChange={(e) => setFn(e.target.value as SubtotalFunctionKey)}
              >
                {SUBTOTAL_FUNCTIONS.map((item) => (
                  <option key={item.key} value={item.key}>
                    {item.label}
                  </option>
                ))}
              </select>
            </label>
          </div>

          <div>
            <div className="ss-split__row" style={{ marginBottom: 6 }}>
              <strong>选定汇总项（{summaryColumns.size}/{columns.length}）</strong>
              <button type="button" onClick={() => setSummaryColumns(new Set(columns))}>
                全选
              </button>
              <button type="button" onClick={() => setSummaryColumns(new Set())}>
                清空
              </button>
            </div>
            <div className="ss-dedupe__columns">
              {columns.map((col) => (
                <label key={col}>
                  <input
                    type="checkbox"
                    checked={summaryColumns.has(col)}
                    onChange={(e) => {
                      const next = new Set(summaryColumns);
                      if (e.target.checked) next.add(col);
                      else next.delete(col);
                      setSummaryColumns(next);
                    }}
                  />
                  <span title={colLabel(col)}>{colLabel(col)}</span>
                </label>
              ))}
            </div>
          </div>

          <div className="ss-split__row">
            <label>
              <input
                type="checkbox"
                checked={replaceExisting}
                onChange={(e) => setReplaceExisting(e.target.checked)}
              />
              替换当前分类汇总
            </label>
            <label>
              <input
                type="checkbox"
                checked={summaryBelow}
                onChange={(e) => setSummaryBelow(e.target.checked)}
              />
              汇总结果显示在数据下方
            </label>
            <label>
              <input
                type="checkbox"
                checked={ignoreHidden}
                onChange={(e) => setIgnoreHidden(e.target.checked)}
              />
              忽略手动隐藏行 (101–111)
            </label>
          </div>

          {issue && <p role="alert">{issue}</p>}
          {!issue && (
            <div role="status" className="ss-split__muted">
              {!computed
                ? "正在分析数据…"
                : plan
                  ? `将插入 ${plan.groupCount} 组分类汇总行和 1 行总计（使用 SUBTOTAL 公式），并自动生成行大纲分组。`
                  : "请选择汇总项"}
            </div>
          )}
        </fieldset>

        <footer>
          <button
            type="button"
            className="ss-btn"
            style={{ marginRight: "auto" }}
            disabled={locked || !canRemoveExisting}
            onClick={handleRemoveAll}
          >
            全部删除
          </button>
          <button type="button" className="ss-btn" disabled={locked} onClick={onClose}>
            取消
          </button>
          <button type="submit" className="ss-btn ss-btn--primary" disabled={locked || !plan}>
            确定
          </button>
        </footer>
      </form>
    </dialog>
  );
}
