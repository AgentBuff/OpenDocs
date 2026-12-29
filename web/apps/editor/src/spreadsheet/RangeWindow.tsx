import { useEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import type { ArtifactApiClient, SpreadsheetGridProjection } from "@open-office/schema/api";
import { cellRef, columnToLetters, parseRangeRef, rangeRef } from "@open-office/spreadsheet-ui";
import { api } from "../api.js";
import { ViewerSecurity } from "../chrome/ViewerSecurity.js";
import { cellContent } from "./SpreadsheetGrid.js";
import styles from "./range-window.css?inline";

const rows = 20, columns = 10, maxRows = 1048576, maxColumns = 16384;
type Point = { row: number; column: number };
type Access = Awaited<ReturnType<typeof api.documentAccess>>;
type Preview = { access: Access; revision: number; grid: SpreadsheetGridProjection };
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

function sameValues(a: SpreadsheetGridProjection, b: SpreadsheetGridProjection) {
  return Object.keys(a.values).length === Object.keys(b.values).length &&
    Object.entries(a.values).every(([key,value]) => JSON.stringify(value) === JSON.stringify(b.values[key]));
}

function initialSelection(input: string) {
  const whole = !/\d/.test(input);
  const range = parseRangeRef(input.replaceAll("$", "").split(":").map(c => whole ? c + "1" : c).join(":"));
  return { whole, anchor: { row: range.startRow, column: range.startColumn }, end: { row: range.endRow, column: range.endColumn } };
}

export function RangeWindow({ popup, client, source, sheet, initial, close }: Props) {
  const [selection, select] = useState(() => initialSelection(initial));
  const { anchor, end, whole } = selection;
  const [origin, move] = useState(anchor);
  const [preview, show] = useState<Preview>();
  const [problem, report] = useState("");
  const [busy, setBusy] = useState(true);
  const drag = useRef(false);
  const serial = useRef(0);
  const firstRow = Math.min(anchor.row, end.row), lastRow = Math.max(anchor.row, end.row);
  const firstColumn = Math.min(anchor.column, end.column), lastColumn = Math.max(anchor.column, end.column);
  const address = whole ? columnToLetters(firstColumn) + ":" + columnToLetters(lastColumn)
    : rangeRef({startRow: firstRow, endRow: lastRow, startColumn: firstColumn, endColumn: lastColumn});
  const tooLarge = (whole ? 1 : lastRow - firstRow + 1) * (lastColumn - firstColumn + 1) > 10000;
  const { row: startRow, column: startColumn } = origin;
  const endRow = Math.min(startRow + rows, maxRows), endColumn = Math.min(startColumn + columns, maxColumns);

  async function load(confirm?: Preview) {
    const request = ++serial.current;
    setBusy(true);
    report("");
    if (!confirm) show(undefined);
    try {
      await checkRangeAccess(source);
      const [structure, projection] = await Promise.all([
        client.spreadsheetStructure(source),
        client.spreadsheet(source, {sheetId: sheet.id, startRow, endRow, startColumn, endColumn}),
      ]);
      const access = await checkRangeAccess(source);
      if (serial.current !== request || popup.closed) return;
      if (!structure.data.sheets.some(s => s.id === sheet.id && s.name === sheet.name)) {
        show(undefined);
        report("工作表已改名或移除，请关闭窗口并重新选择源表。");
        return;
      }
      if (structure.revision !== projection.revision) throw new Error("工作表正在更新");
      const grid = projection.data;
      if (confirm) {
        if (confirm.revision === projection.revision && confirm.access.security.version === access.security.version
          && confirm.access.role === access.role && confirm.access.watermark === access.watermark
          && sameValues(confirm.grid, grid)) {
          close(address);
          return;
        }
        report("源表内容或权限已更新，请核对预览后重新确认。");
      }
      show({ grid, access, revision: projection.revision });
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
    void load();
    const refresh = () => { if (popup.document.visibilityState === "visible") void load(); };
    const timer = window.setInterval(refresh, 15000);
    popup.document.addEventListener("visibilitychange", refresh);
    return () => {
      serial.current++;
      clearInterval(timer);
      popup.document.removeEventListener("visibilitychange", refresh);
    };
  }, [popup, source, sheet.id, startRow, startColumn]);

  const cells = new Map(preview?.grid.cells.map(cell => [cellRef(cell.address.row, cell.address.column), cell]));
  function pick(point: Point, entire: boolean, extend: boolean) {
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
          return <th key={column} aria-selected={whole && column >= firstColumn && column <= lastColumn}
            onPointerDown={e => { if (!e.button) { drag.current = true; pick({row:startRow, column}, true, e.shiftKey); } }}
            onPointerEnter={e => { if (e.buttons === 1 && drag.current && whole) pick({row:startRow,column}, true, true); }}>
            {columnToLetters(column)}
          </th>;
        })}</tr></thead>
        <tbody>{Array.from({length: endRow-startRow}, (_, i) => {
          const row = startRow+i;
          return <tr key={row}><th>{row+1}</th>{Array.from({length:endColumn-startColumn}, (_, j) => {
            const column = startColumn+j, ref = cellRef(row, column);
            const content = cellContent(cells.get(ref), preview.grid.values[row + ":" + column]);
            return <td key={column} aria-label={ref}
              aria-selected={column >= firstColumn && column <= lastColumn && (whole || (row >= firstRow && row <= lastRow))}
              onPointerDown={e => { if (!e.button) {drag.current = true; pick({row,column}, false, e.shiftKey);} }}
              onPointerEnter={e => {if (e.buttons === 1 && drag.current && !whole) pick({row,column}, false, true);}}>
              {String(content ?? "").slice(0, 200)}
            </td>;
          })}</tr>;
        })}</tbody>
      </table>}
      {preview && <ViewerSecurity policy={preview.access.security} account={preview.access.watermark} notice={false}/>}
    </section>
    <footer>
      <output>{address}</output>
      <span>{tooLarge ? "选区不能超过 10,000 格" : busy ? "正在核对源表…" : "拖选单元格或列标，按 Shift 跨页扩选"}</span>
      <button onClick={() => close()}>取消</button>
      <button autoFocus className="apply" disabled={!preview || busy || tooLarge} onClick={() => void load(preview)}>使用选区</button>
    </footer>
  </main>, popup.document.body);
}
