import { useEffect, useMemo, useState } from "react";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import type { CellModel, GridRange } from "@open-office/schema/artifact";
import { computeSelectionStats, type SelectionStats } from "./spreadsheetDataTools.js";
import type { useSpreadsheetSession } from "./useSpreadsheetSession.js";

type Session = ReturnType<typeof useSpreadsheetSession>;
type Values = ReadonlyMap<string, SpreadsheetCalculatedValue>;
type Result = { stats: SelectionStats; values: Values; notice?: undefined } |
  { stats?: undefined; values?: undefined; notice: string };

// Keep requests within the same 1000 × 200 windows as the grid. Tighten
// sparse tiles to the formulas actually missing, even on whole-column selects.
export function selectionWindows() {
  const tiles = new Map<string, GridRange>();
  const include = (top: number, left: number, bottom = top, right = left) => {
    for (let r = top; r <= bottom; ) {
      const y = Math.floor(r / 1000);
      const endRow = Math.min(bottom, (y + 1) * 1000 - 1);
      for (let c = left; c <= right; ) {
        if (tiles.size > 32) return;
        const x = Math.floor(c / 200);
        const endColumn = Math.min(right, (x + 1) * 200 - 1);
        const key = y + ":" + x;
        const old = tiles.get(key);
        tiles.set(key, old ? {
          startRow: Math.min(old.startRow, r), endRow: Math.max(old.endRow, endRow),
          startColumn: Math.min(old.startColumn, c), endColumn: Math.max(old.endColumn, endColumn),
        } : { startRow: r, startColumn: c, endRow, endColumn });
        c = endColumn + 1;
      }
      r = endRow + 1;
    }
  };
  return { include, tiles };
}

export function useSelectionStats(session: Pick<Session, "activeSheetId" | "projectWindow" | "spillExtent">,
  areas: readonly GridRange[], cells: ReadonlyMap<string, CellModel>, values: Values,
  readable: (row: number, column: number) => boolean): Result {
  const { activeSheetId, projectWindow, spillExtent } = session;
  const plan = useMemo(() => {
    const { include, tiles } = selectionWindows();
    const stats = computeSelectionStats(cells, values, areas, readable, include);
    // Array results can exist outside the viewport without a stored cell.
    if (spillExtent) for (const a of areas) {
      if (a.startRow === a.endRow && a.startColumn === a.endColumn) continue;
      const bottom = Math.min(a.endRow, spillExtent.rows - 1);
      const right = Math.min(a.endColumn, spillExtent.columns - 1);
      if (a.startColumn <= right && a.startRow <= bottom) include(a.startRow, a.startColumn, bottom, right);
    }
    return { stats, windows: Array.from(tiles.values()), sheetId: activeSheetId, projectWindow };
  }, [areas, cells, values, readable, spillExtent, activeSheetId, projectWindow]);
  const [resolved, setResolved] = useState<{ plan: typeof plan; result: Result }>();
  useEffect(() => {
    const { sheetId, windows } = plan;
    setResolved(undefined);
    if (!sheetId || !windows.length || windows.length > 32) return;
    let current = true;
    const load = async () => {
      const all = new Map(values);
      for (const window of windows) {
        const { data } = await plan.projectWindow({ sheetId, ...window,
          endRow: window.endRow + 1, endColumn: window.endColumn + 1 });
        if (!current) return;
        for (const [key, value] of Object.entries(data.values)) all.set(key, value);
      }
      const stats = computeSelectionStats(cells, all, areas, readable);
      setResolved({ plan, result: { stats, values: all } });
    };
    const timer = window.setTimeout(() => {
      void load().catch(() => {
        if (current) setResolved({ plan, result: { notice: "选区统计暂不可用" } });
      });
    }, 100);
    return () => { current = false; window.clearTimeout(timer); };
  }, [plan, values, cells, areas, readable]);
  if (!plan.windows.length) return { stats: plan.stats, values };
  if (plan.windows.length > 32) return { notice: "选区计算范围过大，请缩小选区" };
  return resolved?.plan === plan ? resolved.result : { notice: "正在计算选区…" };
}
