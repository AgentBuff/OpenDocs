import { useEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import type { ArtifactApiClient, SpreadsheetGridProjection } from "@open-office/schema/api";
import { cellRef, columnToLetters, parseRangeRef, rangeRef } from "@open-office/spreadsheet-ui";
import { openAuthenticatedEventStream } from "../auth/index.js";
import { readSpreadsheetAccess } from "../runtime/fileAccessUpdates.js";
import { rangeVisible } from "./SpreadsheetProtection.js";
import { api, type SpreadsheetPolicy } from "../api.js";
import { ViewerSecurity } from "../chrome/ViewerSecurity.js";
import { cellContent } from "./SpreadsheetGrid.js";
import { DEFAULT_COLUMNS, DEFAULT_ROWS, MAX_COLUMNS, MAX_ROWS } from "./sheetDimensions.js";
import styles from "./range-window.css?inline";

const rows = 20, columns = 10;
type Whole = "rows" | "columns" | null;
type Point = { row: number; column: number };
type Access = Awaited<ReturnType<typeof api.documentAccess>>;
type Scope = { access: Access; policy?: SpreadsheetPolicy };
type Preview = Scope & { revision: number; grid: SpreadsheetGridProjection };
type Props = {
  popup: Window;
  client: ArtifactApiClient;
  source: string;
  sheet: { id: string; name: string };
  initial: string;
  close: (address?: string) => void;
};

export async function checkRangeAccess(source: string) {
  const access = await api.documentAccess(source);
  if (access.kind !== "spreadsheet" || (access.role === "viewer" && !access.security.allowCopy)) {
    throw new Error("此表格禁止复制，无法跨文件引用。");
  }
  return access;
}

export async function checkSourceScope(source: string): Promise<Scope> {
  const access = await checkRangeAccess(source);
  const policy = access.role === "owner" ? undefined : await api.spreadsheetProtections(source);
  return { access, policy };
}

export function sameScope(a: Scope, b: Scope) {
  return a.access.role === b.access.role && a.access.security.version === b.access.security.version &&
    a.access.watermark === b.access.watermark && a.policy?.version === b.policy?.version;
}

export function canReference(scope: Scope, sheetId: string, address: string) {
  const { whole, anchor, end } = initialSelection(address);
  return rangeVisible(scope.policy, sheetId, { startRow: anchor.row, endRow: whole === "columns" ? MAX_ROWS - 1 : end.row,
    startColumn: anchor.column, endColumn: whole === "rows" ? MAX_COLUMNS - 1 : end.column });
}

function sameValues(a: SpreadsheetGridProjection, b: SpreadsheetGridProjection) {
  return Object.keys(a.values).length === Object.keys(b.values).length &&
    Object.entries(a.values).every(([key,value]) => JSON.stringify(value) === JSON.stringify(b.values[key]));
}

function initialSelection(input: string) {
  const whole: Whole = !/\d/.test(input) ? "columns" : !/[a-z]/i.test(input) ? "rows" : null;
  const range = parseRangeRef(input.replaceAll("$", "").split(":").map(c =>
    whole === "columns" ? c + "1" : whole === "rows" ? "A" + c : c).join(":"));
  return { whole, anchor: { row: range.startRow, column: range.startColumn }, end: { row: range.endRow, column: range.endColumn } };
}

export function RangeWindow({ popup, client, source, sheet, initial, close }: Props) {
  const [initialRange] = useState(() => initialSelection(initial));
  const [selection, select] = useState(initialRange);
  const [bounds, setBounds] = useState({rows: DEFAULT_ROWS, columns: DEFAULT_COLUMNS});
  // An explicitly entered address can point beyond today's used area.
  const maxRows = Math.min(MAX_ROWS, Math.max(bounds.rows, initialRange.end.row + 1));
  const maxColumns = Math.min(MAX_COLUMNS, Math.max(bounds.columns, initialRange.end.column + 1));
  const { anchor, end, whole } = selection;
  const [origin, move] = useState(anchor);
  const [preview, show] = useState<Preview>();
  const [problem, report] = useState("");
  const [busy, setBusy] = useState(true);
  const drag = useRef(false);
  const serial = useRef(0);
  const firstRow = Math.min(anchor.row, end.row), lastRow = Math.max(anchor.row, end.row);
  const firstColumn = Math.min(anchor.column, end.column), lastColumn = Math.max(anchor.column, end.column);
  const address = whole === "rows" ? (firstRow + 1) + ":" + (lastRow + 1)
    : whole === "columns" ? columnToLetters(firstColumn) + ":" + columnToLetters(lastColumn)
    : rangeRef({startRow: firstRow, endRow: lastRow, startColumn: firstColumn, endColumn: lastColumn});
  const tooLarge = (whole === "columns" ? 1 : lastRow - firstRow + 1)
    * (whole === "rows" ? 1 : lastColumn - firstColumn + 1) > 10000;
  const startRow = Math.min(origin.row, maxRows - 1), startColumn = Math.min(origin.column, maxColumns - 1);
  const endRow = Math.min(startRow + rows, maxRows), endColumn = Math.min(startColumn + columns, maxColumns);

  const blocked = !!preview && !canReference(preview, sheet.id, address);
  const latestScope = useRef<Scope>();
  async function load(confirm?: Preview) {
    const request = ++serial.current;
    setBusy(true);
    report("");
    if (!confirm) show(undefined);
    try {
      const before = await checkSourceScope(source);
      const [structure, projection] = await Promise.all([
        client.spreadsheetStructure(source),
        client.spreadsheet(source, { sheetId: sheet.id, startRow, endRow: Math.min(startRow + rows, MAX_ROWS),
          startColumn, endColumn: Math.min(startColumn + columns, MAX_COLUMNS) }),
      ]);
      const scope = await checkSourceScope(source);
      if (serial.current !== request || popup.closed) return;
      if (!sameScope(before, scope)) throw new Error("权限已更新");
      latestScope.current = scope;
      const current = structure.data.sheets.find(s => s.id === sheet.id && s.name === sheet.name);
      if (!current) {
        show(undefined);
        report("工作表已改名或移除，请关闭窗口并重新选择源表。");
        return;
      }
      if (structure.revision !== projection.revision) throw new Error("工作表正在更新");
      const grid = projection.data;
      const metadata = current.metadata;
      let height = Math.max(DEFAULT_ROWS, metadata.rowCount ?? 0, grid.spillExtent?.rows ?? 0);
      let width = Math.max(DEFAULT_COLUMNS, metadata.columnCount ?? 0, grid.spillExtent?.columns ?? 0);
      for (const range of [...metadata.mergedRanges, ...metadata.media.map(m => m.anchor)]) {
        height = Math.max(height, range.endRow + 1);
        width = Math.max(width, range.endColumn + 1);
      }
      setBounds({ rows: height, columns: width });
      if (confirm) {
        if (confirm.revision === projection.revision && sameScope(confirm, scope)
          && canReference(scope, sheet.id, address) && sameValues(confirm.grid, grid)) {
          close(address);
          return;
        }
        report("源表内容或权限已更新，请核对预览后重新确认。");
      }
      show({ grid, ...scope, revision: projection.revision });
    } catch {
      if (request === serial.current) {
        show(undefined);
        report("无法读取源表格，请检查网络和复制权限后刷新。");
      }
    } finally {
      if (request === serial.current) setBusy(false);
    }
  }

  useEffect(() => {
    popup.document.title = sheet.name + " · 选择引用区域";
    const stop = () => { drag.current = false; };
    const leave = () => close();
    popup.addEventListener("pointerup", stop);
    popup.addEventListener("blur", stop);
    popup.addEventListener("pagehide", leave);
    return () => {
      popup.removeEventListener("pointerup", stop);
      popup.removeEventListener("blur", stop);
      popup.removeEventListener("pagehide", leave);
    };
  }, [popup, sheet.name, close]);

  useEffect(() => {
    const stream = openAuthenticatedEventStream("/api/artifacts/" + encodeURIComponent(source) + "/event-stream");
    let disposed = false;
    const revalidate = () => {
      if (disposed || popup.closed) return;
      drag.current = false;
      void load();
    };
    stream.addEventListener("spreadsheet-access", event => {
      const notice = readSpreadsheetAccess(source, event), current = latestScope.current;
      if (notice && current && (notice.role !== current.access.role ||
          notice.securityVersion > current.access.security.version ||
          (current.policy && notice.protectionVersion > current.policy.version))) revalidate();
    });
    stream.addEventListener("error", revalidate);
    window.addEventListener("offline", revalidate);
    window.addEventListener("online", revalidate);
    void load();
    const refresh = () => { if (popup.document.visibilityState === "visible") void load(); };
    const timer = window.setInterval(refresh, 15000);
    popup.document.addEventListener("visibilitychange", refresh);
    return () => {
      disposed = true;
      stream.close();
      window.removeEventListener("offline", revalidate);
      window.removeEventListener("online", revalidate);
      serial.current++;
      clearInterval(timer);
      popup.document.removeEventListener("visibilitychange", refresh);
    };
  }, [popup, source, sheet.id, startRow, startColumn]);

  const cells = new Map(preview?.grid.cells.map(cell => [cellRef(cell.address.row, cell.address.column), cell]));
  function pick(point: Point, entire: Whole, extend: boolean) {
    if (!busy) select(s => ({ anchor: extend && s.whole === entire ? s.anchor : point, end: point, whole: entire }));
  }
  function jump(row: number, column: number) {
    move({ row: Math.max(0, row), column: Math.max(0, column) });
  }
  return createPortal(<main onKeyDown={event => {
    event.stopPropagation();
    if (event.key === "Escape") close();
    if (!preview || busy || !event.key.startsWith("Arrow")) return;
    event.preventDefault();
    const row = Math.min(maxRows - 1, Math.max(0, end.row + Number(event.key === "ArrowDown") - Number(event.key === "ArrowUp")));
    const column = Math.min(maxColumns - 1, Math.max(0, end.column + Number(event.key === "ArrowRight") - Number(event.key === "ArrowLeft")));
    pick({row, column}, whole, event.shiftKey);
    if (row < startRow || row >= endRow || column < startColumn || column >= endColumn)
      jump(Math.floor(row/rows)*rows, Math.floor(column/columns)*columns);
  }} onCopy={e => e.preventDefault()} onDragStart={e => e.preventDefault()}>
    <style>{styles}</style>
    <header>
      <strong>{sheet.name}</strong>
      <button disabled={busy || !startColumn} onClick={() => jump(startRow, startColumn-columns)}>向左</button>
      <button disabled={busy || endColumn === maxColumns} onClick={() => jump(startRow, endColumn)}>向右</button>
      <button disabled={busy || !startRow} onClick={() => jump(startRow-rows, startColumn)}>上一页</button>
      <button disabled={busy || endRow === maxRows} onClick={() => jump(endRow, startColumn)}>下一页</button>
      <button disabled={busy} onClick={() => void load()}>刷新</button>
    </header>
    {problem && <p role="alert">{problem}</p>}
    <section>
      {preview && <table aria-label="源表预览">
        <thead><tr><th/>{Array.from({length: endColumn-startColumn}, (_, i) => {
          const column = startColumn+i;
          return <th key={column} aria-selected={whole === "columns" && column >= firstColumn && column <= lastColumn}
            onPointerDown={e => { if (!e.button) { drag.current = true; pick({row:startRow, column}, "columns", e.shiftKey); } }}
            onPointerEnter={e => { if (e.buttons === 1 && drag.current && whole === "columns") pick({row:startRow,column}, "columns", true); }}>
            {columnToLetters(column)}
          </th>;
        })}</tr></thead>
        <tbody>{Array.from({length: endRow-startRow}, (_, i) => {
          const row = startRow+i;
          return <tr key={row}><th scope="row" aria-selected={whole === "rows" && row >= firstRow && row <= lastRow}
            onPointerDown={e => { if (!e.button) { drag.current = true; pick({row, column:startColumn}, "rows", e.shiftKey); } }}
            onPointerEnter={e => { if (e.buttons === 1 && drag.current && whole === "rows") pick({row, column:startColumn}, "rows", true); }}>
            {row+1}
          </th>{Array.from({length:endColumn-startColumn}, (_, j) => {
            const column = startColumn+j, ref = cellRef(row, column);
            const content = cellContent(cells.get(ref), preview.grid.values[row + ":" + column]);
            const hidden = !rangeVisible(preview.policy, sheet.id, {
              startRow: row, endRow: row, startColumn: column, endColumn: column
            });
            return <td key={column} aria-label={ref} data-hidden={hidden || undefined} title={hidden ? "无权查看" : undefined}
              aria-selected={(whole === "rows" || (column >= firstColumn && column <= lastColumn))
                && (whole === "columns" || (row >= firstRow && row <= lastRow))}
              onPointerDown={e => { if (!e.button) {drag.current = true; pick({row,column}, null, e.shiftKey);} }}
              onPointerEnter={e => {if (e.buttons === 1 && drag.current && !whole) pick({row,column}, null, true);}}>
              {hidden ? "" : String(content ?? "").slice(0, 200)}
            </td>;
          })}</tr>;
        })}</tbody>
      </table>}
      {preview && <ViewerSecurity policy={preview.access.security} account={preview.access.watermark} notice={false}/>}
    </section>
    <footer>
      <output>{address}</output>
      <span>{blocked ? "选区包含不可见单元格，请重新选择" : tooLarge ? "选区不能超过 10,000 格" : busy ? "正在核对源表…" : "拖选单元格、行号或列标，按 Shift 跨页扩选"}</span>
      <button onClick={() => close()}>取消</button>
      <button autoFocus className="apply" disabled={!preview || busy || tooLarge || blocked} onClick={() => void load(preview)}>使用选区</button>
    </footer>
  </main>, popup.document.body);
}
