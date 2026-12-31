import { useLayoutEffect, useMemo, useRef, useState } from "react";
import type { SheetModel } from "@open-office/schema/artifact";
import type { SemanticCommandInput } from "@open-office/sdk";
import {
  cellRef,
  columnToLetters,
  createSheetCommand,
  pasteRangeCommand,
  setColumnDimensionsCommand,
  setRowDimensionsCommand,
} from "@open-office/spreadsheet-ui";
import { MAX_COLUMNS, MAX_ROWS } from "./sheetDimensions.js";
import "./spreadsheet-split.css";

export type ImportEncoding = "auto" | "utf-8" | "gb18030";
export type ImportDelimiter = "auto" | "comma" | "tab" | "semicolon" | "pipe";
export type ImportTargetMode = "currentCell" | "newSheet";

const DELIMITER_CHAR: Record<Exclude<ImportDelimiter, "auto">, string> = {
  comma: ",",
  tab: "\t",
  semicolon: ";",
  pipe: "|",
};

const DELIMITER_LABELS: Record<Exclude<ImportDelimiter, "auto">, string> = {
  comma: "逗号 (,)",
  tab: "制表符 (Tab)",
  semicolon: "分号 (;)",
  pipe: "竖线 (|)",
};

const MAX_IMPORT_CELLS = 100_000;

/**
 * Decodes raw file bytes into text using UTF-8 or GB18030/GBK.
 * In `"auto"` mode, checks UTF-8 BOM first, then strict UTF-8 (`fatal: true`),
 * falling back to `gb18030` for Chinese legacy CSV files.
 */
export function decodeImportBytes(
  bytes: Uint8Array,
  encoding: ImportEncoding,
): { text: string; detectedEncoding: "utf-8" | "gb18030" } {
  const hasUtf8Bom = bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf;
  const payload = hasUtf8Bom ? bytes.subarray(3) : bytes;

  if (encoding === "utf-8") {
    return { text: new TextDecoder("utf-8").decode(payload), detectedEncoding: "utf-8" };
  }
  if (encoding === "gb18030") {
    return { text: new TextDecoder("gb18030").decode(payload), detectedEncoding: "gb18030" };
  }
  if (hasUtf8Bom) {
    return { text: new TextDecoder("utf-8").decode(payload), detectedEncoding: "utf-8" };
  }
  try {
    return { text: new TextDecoder("utf-8", { fatal: true }).decode(payload), detectedEncoding: "utf-8" };
  } catch {
    return { text: new TextDecoder("gb18030").decode(payload), detectedEncoding: "gb18030" };
  }
}

function countDelimiterOutsideQuotes(line: string, sep: string): number {
  let count = 0;
  let quoted = false;
  for (let i = 0; i < line.length; i += 1) {
    const ch = line[i]!;
    if (ch === '"') {
      if (quoted && line[i + 1] === '"') {
        i += 1;
        continue;
      }
      quoted = !quoted;
    } else if (!quoted && ch === sep) {
      count += 1;
    }
  }
  return count;
}

/** Auto-detects the most consistent delimiter across up to 20 sample lines. */
export function detectImportDelimiter(text: string): Exclude<ImportDelimiter, "auto"> {
  const lines = text.split(/\r\n|\n|\r/).filter((line) => line.trim().length > 0).slice(0, 20);
  if (!lines.length) return "comma";

  let best: Exclude<ImportDelimiter, "auto"> = "comma";
  let bestScore = 0;
  for (const key of ["tab", "comma", "semicolon", "pipe"] as const) {
    const sep = DELIMITER_CHAR[key];
    const counts = new Map<number, number>();
    let matched = 0;
    let peak = 0;
    for (const line of lines) {
      const c = countDelimiterOutsideQuotes(line, sep);
      if (c <= 0) continue;
      matched += 1;
      const freq = (counts.get(c) ?? 0) + 1;
      counts.set(c, freq);
      if (freq > peak) peak = freq;
    }
    const score = matched * 2 + peak;
    if (score > bestScore) {
      bestScore = score;
      best = key;
    }
  }
  return best;
}

/**
 * RFC 4180 delimited text parser supporting quoted fields, escaped quotes
 * (`""`), and embedded newlines inside quoted fields.
 */
export function parseDelimitedText(
  text: string,
  delimiter: ImportDelimiter,
): { rows: string[][]; delimiter: Exclude<ImportDelimiter, "auto">; maxColumns: number } {
  const normalized = text.replace(/^\uFEFF/, "");
  const resolvedDelimiter = delimiter === "auto" ? detectImportDelimiter(normalized) : delimiter;
  const sep = DELIMITER_CHAR[resolvedDelimiter];

  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let quoted = false;
  let fieldStart = true;

  for (let i = 0; i < normalized.length; i += 1) {
    const ch = normalized[i]!;
    if (quoted) {
      if (ch === '"') {
        if (normalized[i + 1] === '"') {
          field += '"';
          i += 1;
        } else {
          quoted = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (fieldStart && ch === '"') {
      quoted = true;
      fieldStart = false;
      continue;
    }

    if (ch === sep) {
      row.push(field);
      field = "";
      fieldStart = true;
      continue;
    }

    if (ch === "\r" || ch === "\n") {
      if (ch === "\r" && normalized[i + 1] === "\n") i += 1;
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
      fieldStart = true;
      continue;
    }

    field += ch;
    fieldStart = false;
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  // Drop trailing blank lines produced by trailing newlines.
  while (rows.length > 0 && rows[rows.length - 1]!.length === 1 && rows[rows.length - 1]![0] === "") {
    rows.pop();
  }

  let maxColumns = 0;
  for (const r of rows) {
    if (r.length > maxColumns) maxColumns = r.length;
  }

  return { rows, delimiter: resolvedDelimiter, maxColumns };
}

/**
 * Converts a parsed string cell to a scalar value while preserving leading
 * zeros, long numeric identifiers (>15 digits), and avoiding formula injection.
 */
export function parseImportCellValue(raw: string, parseTypes: boolean): unknown {
  if (raw === "") return null;
  if (!parseTypes) return raw;
  const trimmed = raw.trim();
  if (!trimmed) return raw;
  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(trimmed) && trimmed.replace(/[-.]/g, "").length <= 15) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) return num;
  }
  if (trimmed === "TRUE" || trimmed === "FALSE") return trimmed === "TRUE";
  return raw;
}

function uniqueSheetName(base: string, existingNames: readonly string[]): string {
  const sanitized = base
    .replace(/\.[^.]+$/, "")
    .replace(/[\\/?*[\]:]/g, " ")
    .trim()
    .slice(0, 28) || "导入数据";
  const taken = new Set(existingNames.map((n) => n.toLowerCase()));
  if (!taken.has(sanitized.toLowerCase())) return sanitized;
  let index = 2;
  while (taken.has(`${sanitized} ${index}`.toLowerCase())) index += 1;
  return `${sanitized} ${index}`;
}

export interface ImportPlan {
  commands: SemanticCommandInput[];
  targetSheetId: string;
  targetSheetName: string;
  rowCount: number;
  columnCount: number;
}

/**
 * Builds an atomic command batch to write parsed delimited rows either into the
 * current sheet starting at `(startRow, startColumn)` or into a newly created
 * worksheet, expanding sheet dimensions when required.
 */
export function buildImportDataCommands(input: {
  targetMode: ImportTargetMode;
  sheet: SheetModel;
  allSheetNames: readonly string[];
  startRow: number;
  startColumn: number;
  newSheetName?: string;
  newSheetId?: string;
  rows: readonly (readonly string[])[];
  parseTypes?: boolean;
}): ImportPlan {
  const { targetMode, sheet, allSheetNames, rows } = input;
  const parseTypes = input.parseTypes ?? true;
  const rowCount = rows.length;
  const columnCount = rows.reduce((max, r) => Math.max(max, r.length), 0);
  if (rowCount === 0 || columnCount === 0) {
    throw Error("没有可导入的数据内容。");
  }
  if (rowCount * columnCount > MAX_IMPORT_CELLS) {
    throw Error(`单次最多导入 ${MAX_IMPORT_CELLS.toLocaleString()} 个单元格，请分批导入。`);
  }

  const startRow = targetMode === "newSheet" ? 0 : input.startRow;
  const startColumn = targetMode === "newSheet" ? 0 : input.startColumn;
  const endRow = startRow + rowCount - 1;
  const endColumn = startColumn + columnCount - 1;
  if (endRow >= MAX_ROWS || endColumn >= MAX_COLUMNS) {
    throw Error("导入内容超出工作表行列上限。");
  }

  const commands: SemanticCommandInput[] = [];
  let targetSheetId = sheet.id;
  let targetSheetName = sheet.name;

  if (targetMode === "newSheet") {
    targetSheetId = input.newSheetId ?? `sheet-import-${crypto.randomUUID()}`;
    targetSheetName = uniqueSheetName(input.newSheetName ?? "导入数据", allSheetNames);
    commands.push(createSheetCommand(targetSheetId, targetSheetName));
    if (rowCount > 200) commands.push(setRowDimensionsCommand(targetSheetId, rowCount));
    if (columnCount > 26) commands.push(setColumnDimensionsCommand(targetSheetId, columnCount));
  } else {
    if (sheet.metadata.rowCount != null && endRow >= sheet.metadata.rowCount) {
      commands.push(setRowDimensionsCommand(sheet.id, endRow + 1));
    }
    if (sheet.metadata.columnCount != null && endColumn >= sheet.metadata.columnCount) {
      commands.push(setColumnDimensionsCommand(sheet.id, endColumn + 1));
    }
  }

  const cells: Array<{ rowOffset: number; columnOffset: number; value: unknown; attrs: Record<string, unknown> }> = [];
  for (let r = 0; r < rowCount; r += 1) {
    const current = rows[r]!;
    for (let c = 0; c < columnCount; c += 1) {
      const value = parseImportCellValue(current[c] ?? "", parseTypes);
      cells.push({ rowOffset: r, columnOffset: c, value, attrs: {} });
    }
  }

  commands.push(
    pasteRangeCommand(
      targetSheetId,
      startRow,
      startColumn,
      { rowCount, columnCount, cells },
      "values",
    ),
  );

  return { commands, targetSheetId, targetSheetName, rowCount, columnCount };
}

export interface ImportDataDialogProps {
  sheet: SheetModel;
  sheets: readonly SheetModel[];
  activeCell: { row: number; column: number };
  busy: boolean;
  onImport: (result: {
    commands: SemanticCommandInput[];
    targetSheetId: string;
    switchToSheetId?: string;
    rowCount: number;
    columnCount: number;
  }) => Promise<boolean>;
  onClose: () => void;
}

export function ImportDataDialog({
  sheet,
  sheets,
  activeCell,
  busy,
  onImport,
  onClose,
}: ImportDataDialogProps) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [rawBytes, setRawBytes] = useState<Uint8Array | null>(null);
  const [fileName, setFileName] = useState("");
  const [pastedText, setPastedText] = useState("");
  const [encoding, setEncoding] = useState<ImportEncoding>("auto");
  const [delimiter, setDelimiter] = useState<ImportDelimiter>("auto");
  const [targetMode, setTargetMode] = useState<ImportTargetMode>("currentCell");
  const [newSheetName, setNewSheetName] = useState("导入数据");
  const [parseTypes, setParseTypes] = useState(true);
  const [posting, setPosting] = useState(false);
  const [error, setError] = useState("");

  const locked = busy || posting;

  const decoded = useMemo(() => {
    if (rawBytes) return decodeImportBytes(rawBytes, encoding);
    return { text: pastedText, detectedEncoding: "utf-8" as const };
  }, [rawBytes, encoding, pastedText]);

  const parsed = useMemo(() => {
    if (!decoded.text.trim()) return null;
    return parseDelimitedText(decoded.text, delimiter);
  }, [decoded.text, delimiter]);

  const planResult = useMemo(() => {
    if (!parsed || !parsed.rows.length) return null;
    try {
      return {
        plan: buildImportDataCommands({
          targetMode,
          sheet,
          allSheetNames: sheets.map((s) => s.name),
          startRow: activeCell.row,
          startColumn: activeCell.column,
          newSheetName,
          rows: parsed.rows,
          parseTypes,
        }),
      };
    } catch (reason) {
      return { error: reason instanceof Error ? reason.message : "导入配置无效" };
    }
  }, [parsed, targetMode, sheet, sheets, activeCell, newSheetName, parseTypes]);

  const plan = planResult?.plan;
  const issue = planResult?.error || error;
  const previewRows = parsed ? parsed.rows.slice(0, 10) : [];
  const previewCols = parsed ? Math.min(parsed.maxColumns, 12) : 0;

  useLayoutEffect(() => {
    const node = dialog.current!;
    node.showModal();
    return () => node.close();
  }, []);

  const handleFileChange = async (file: File | undefined) => {
    setError("");
    if (!file) return;
    try {
      const buffer = await file.arrayBuffer();
      setRawBytes(new Uint8Array(buffer));
      setFileName(file.name);
      setPastedText("");
      setNewSheetName(file.name.replace(/\.[^.]+$/, "") || "导入数据");
    } catch {
      setError("读取文件失败，请重试。");
    }
  };

  return (
    <dialog
      ref={dialog}
      className="ss-split"
      aria-label="导入数据 (CSV/TSV)"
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
            const ok = await onImport({
              commands: plan.commands,
              targetSheetId: plan.targetSheetId,
              switchToSheetId: targetMode === "newSheet" ? plan.targetSheetId : undefined,
              rowCount: plan.rowCount,
              columnCount: plan.columnCount,
            });
            if (ok) onClose();
            else setError("未完成数据导入，请核对工作表权限与版本。");
          } finally {
            setPosting(false);
          }
        }}
      >
        <header>
          <strong>导入数据 (CSV / TSV)</strong>
          <button type="button" aria-label="关闭导入数据" disabled={locked} onClick={onClose}>
            ×
          </button>
        </header>

        <fieldset disabled={locked}>
          <div className="ss-split__row">
            <label>
              选择文件
              <input
                type="file"
                accept=".csv,.tsv,.txt,text/csv,text/tab-separated-values,text/plain"
                aria-label="选择 CSV 或 TSV 文件"
                onChange={(e) => void handleFileChange(e.target.files?.[0])}
              />
            </label>
            {fileName && (
              <span className="ss-split__muted">
                已选择：{fileName}（{decoded.detectedEncoding.toUpperCase()}）
              </span>
            )}
          </div>

          <label style={{ display: "grid", gap: 4 }}>
            <span className="ss-split__muted">或直接粘贴 CSV / TSV 文本：</span>
            <textarea
              aria-label="粘贴 CSV 或 TSV 文本"
              rows={3}
              value={rawBytes ? decoded.text.slice(0, 4000) : pastedText}
              readOnly={Boolean(rawBytes)}
              placeholder={"例如：\n姓名,部门,金额\n林晓,华东,12800"}
              style={{
                width: "100%",
                boxSizing: "border-box",
                padding: "6px 8px",
                borderRadius: 6,
                border: "1px solid var(--oo-color-border)",
                background: "var(--oo-color-surface)",
                color: "inherit",
                font: "12px/1.5 ui-monospace, SFMono-Regular, Menlo, monospace",
              }}
              onChange={(e) => {
                setRawBytes(null);
                setFileName("");
                setPastedText(e.target.value);
                setError("");
              }}
            />
          </label>

          <div className="ss-split__row">
            <label>
              文件编码
              <select
                aria-label="文件编码"
                value={encoding}
                onChange={(e) => setEncoding(e.target.value as ImportEncoding)}
              >
                <option value="auto">自动识别 (UTF-8 / GBK)</option>
                <option value="utf-8">UTF-8</option>
                <option value="gb18030">GBK / GB18030</option>
              </select>
            </label>

            <label>
              分隔符
              <select
                aria-label="分隔符"
                value={delimiter}
                onChange={(e) => setDelimiter(e.target.value as ImportDelimiter)}
              >
                <option value="auto">自动识别</option>
                <option value="comma">逗号 (,)</option>
                <option value="tab">制表符 (Tab)</option>
                <option value="semicolon">分号 (;)</option>
                <option value="pipe">竖线 (|)</option>
              </select>
            </label>

            {parsed && (
              <span className="ss-split__muted">
                当前识别：{DELIMITER_LABELS[parsed.delimiter]}
              </span>
            )}
          </div>

          <div className="ss-split__row">
            <label>
              <input
                type="radio"
                name="ss-import-target"
                checked={targetMode === "currentCell"}
                onChange={() => setTargetMode("currentCell")}
              />
              从当前单元格写入（{cellRef(activeCell.row, activeCell.column)}）
            </label>
            <label>
              <input
                type="radio"
                name="ss-import-target"
                checked={targetMode === "newSheet"}
                onChange={() => setTargetMode("newSheet")}
              />
              导入到新工作表
            </label>
            {targetMode === "newSheet" && (
              <input
                type="text"
                aria-label="新工作表名称"
                value={newSheetName}
                placeholder="工作表名称"
                style={{ width: 150 }}
                onChange={(e) => setNewSheetName(e.target.value)}
              />
            )}
            <label>
              <input
                type="checkbox"
                checked={parseTypes}
                onChange={(e) => setParseTypes(e.target.checked)}
              />
              自动识别数字与布尔值
            </label>
          </div>

          {parsed && parsed.rows.length > 0 && (
            <section>
              <div className="ss-split__row">
                <strong>数据预览（前 {previewRows.length} 行）</strong>
                <span className="ss-split__muted">
                  共 {parsed.rows.length} 行 × {parsed.maxColumns} 列
                  {parsed.maxColumns > previewCols ? `（预览前 ${previewCols} 列）` : ""}
                </span>
              </div>
              <div className="ss-split__scroll">
                <table aria-label="导入预览">
                  <thead>
                    <tr>
                      <th>#</th>
                      {Array.from({ length: previewCols }, (_, col) => (
                        <th key={col}>
                          {columnToLetters((targetMode === "newSheet" ? 0 : activeCell.column) + col)}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {previewRows.map((row, rowIndex) => (
                      <tr key={rowIndex}>
                        <th>{(targetMode === "newSheet" ? 0 : activeCell.row) + rowIndex + 1}</th>
                        {Array.from({ length: previewCols }, (_, col) => {
                          const raw = row[col] ?? "";
                          const val = parseImportCellValue(raw, parseTypes);
                          return (
                            <td key={col} title={raw}>
                              {val === null ? "" : String(val)}
                            </td>
                          );
                        })}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          )}

          {issue && <p role="alert">{issue}</p>}
        </fieldset>

        <footer>
          <button type="button" className="ss-btn" disabled={locked} onClick={onClose}>
            取消
          </button>
          <button type="submit" className="ss-btn ss-btn--primary" disabled={locked || !plan}>
            开始导入
          </button>
        </footer>
      </form>
    </dialog>
  );
}
