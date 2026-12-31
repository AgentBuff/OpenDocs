import { useEffect, useMemo, useState } from "react";
import { request } from "../api.js";

// Hints are a separate display layer. Never pass them to the formula engine,
// workbook model, clipboard, offline cache, validation lists or filter options.
export function readPrivacyHints(data: unknown, rows: number[]): Map<string, string> {
  if (!Array.isArray(data)) throw new Error("脱敏显示数据无效");
  const visible = new Set(rows);
  const values = new Map<string, string>();
  for (const item of data) {
    if (!item || !visible.has(item.row) || !Number.isInteger(item.column) || item.column < 0 || item.column >= 16384 ||
        typeof item.suffix !== "string" || !/^\d{3}[\dX]$/.test(item.suffix)) throw new Error("脱敏显示数据无效");
    const key = `${item.row}:${item.column}`;
    if (values.has(key)) throw new Error("脱敏坐标重复");
    values.set(key, item.suffix);
  }
  return values;
}

export function usePrivacyHints(id: string, sheetId: string, revision: number, version: number | undefined,
  rows: number[], frozen: number[]) {
  const visible = version === undefined ? "" : frozen.concat(rows).join(",");
  const scope = useMemo(() => ({ id, sheetId, revision, version, visible }), [id, sheetId, revision, version, visible]);
  const [state, set] = useState<{ scope: typeof scope; values: Map<string,string> }>();
  useEffect(() => {
    set(undefined);
    if (scope.version === undefined || !scope.visible || scope.revision < 1) return;
    const controller = new AbortController();
    const load = async () => {
      const values = new Map<string,string>();
      const requested = scope.visible.split(",").map(Number);
      for (let offset = 0; offset < requested.length; offset += 512) {
        const part = requested.slice(offset, offset + 512);
        const result = await request<unknown>(`/api/artifacts/${encodeURIComponent(scope.id)}/spreadsheet-privacy-preview`, {
          method: "POST", cache: "no-store", signal: controller.signal, headers: { "content-type": "application/json" },
          body: JSON.stringify({ sheetId: scope.sheetId, rows: part, expectedVersion: scope.version, expectedRevision: scope.revision }),
        });
        if (controller.signal.aborted) return;
        for (const [key, tail] of readPrivacyHints(result, part)) values.set(key, tail);
      }
      set({ scope, values });
    };
    const timer = window.setTimeout(() => { void load().catch(() => {
      // Any failed check keeps the underlying cells fully hidden.
      if (!controller.signal.aborted) set(undefined);
    }); }, 90);
    return () => { window.clearTimeout(timer); controller.abort(); };
  }, [scope]);
  return state?.scope === scope ? state.values : undefined;
}
