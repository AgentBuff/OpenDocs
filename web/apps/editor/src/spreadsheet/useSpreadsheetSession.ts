import { maySpill } from "./arrayFormula.js";
import { DEFAULT_ROWS, DEFAULT_COLUMNS } from "./sheetDimensions.js";
import { authFetch } from "../auth/index.js";
import { useCallback, useEffect, useLayoutEffect, useMemo, useState } from "react";
import { createManualSpreadsheetProjector, projectSpreadsheet } from "@open-office/artifact-engine";
import type { SnapshotEnvelope, SpreadsheetModel } from "@open-office/schema/artifact";
import { ArtifactApiClient, parseSpreadsheetPresencePage, type SpreadsheetPresencePage, type SpreadsheetProjectionRequest } from "@open-office/schema/api";
import { useArtifactCapabilities } from "../hooks/useArtifactCapabilities.js";
import { useOfflineArtifactSession } from "../hooks/useOfflineArtifactSession.js";

const liveGrid = new ArtifactApiClient({fetcher:(url,init)=>authFetch(url,{...init,cache:"no-store",signal:AbortSignal.timeout(2800)})});

export type SpreadsheetTransactionOrigin = "local" | "undo" | "redo";
export interface SpreadsheetViewport { startRow: number; endRow: number; startColumn: number; endColumn: number }
export function message(reason: unknown): string { return reason instanceof Error ? reason.message : String(reason); }
export function isNoChanges(reason: unknown): boolean { return message(reason).includes("没有产生 Spreadsheet 变更"); }

/** Canonical snapshots and Rust command execution remain the only grid state, online or offline. */
export function useSpreadsheetSession(id: string, onlineOnly = false, accessScope = "", protectionVersion?: number, cellWrites = false) {
  const [presence, setPresence] = useState<SpreadsheetPresencePage>();
  const onPresence = useCallback((data: string | null) => {
    try {
      const next = data ? parseSpreadsheetPresencePage(JSON.parse(data)) : undefined;
      setPresence(next?.artifactId === id ? next : undefined);
    } catch { setPresence(undefined); }
  }, [id]);
  const { session, state } = useOfflineArtifactSession(id, "spreadsheet", "spreadsheet-web", onlineOnly, onPresence, protectionVersion, cellWrites);
  const [activeSheetId, setActiveSheetId] = useState<string | null>(null);
  const [viewError, setViewError] = useState<string | null>(null);
  const { availableCapabilities, capabilitiesLoaded, capabilitiesError } = useArtifactCapabilities("spreadsheet");
  const fullModel = state.snapshot?.artifact.payload.kind === "spreadsheet" ? state.snapshot.artifact.payload.data : null;
  // Keep the existing bounded renderer contract: cells enter the Grid only through a viewport projection.
  const model: SpreadsheetModel | null = useMemo(() => fullModel ? { ...fullModel, sheets: fullModel.sheets.map(sheet => ({ ...sheet, cells: [] })) } : null, [fullModel]);
  // A sparse workbook can omit rowCount/columnCount. A local insertion
  // beyond the former viewport must still be reachable in editor and reader.
  // Compute sparse destination extents once per snapshot, including remote
  // blank ranges. Switching tabs never needs to rescan the other worksheets.
  const linkBounds = useMemo(() => {
    const result = new Map<string, { rows: number; columns: number }>();
    for (const source of fullModel?.sheets ?? []) {
      for (const { attrs } of source.cells) {
        const link = attrs.internalLink;
        if (!link) continue;
        const current = result.get(link.sheetId);
        result.set(link.sheetId, {
          rows: Math.max(current?.rows ?? 0, link.range.endRow + 1),
          columns: Math.max(current?.columns ?? 0, link.range.endColumn + 1),
        });
      }
    }
    return result;
  }, [fullModel]);
  const [spill, setSpill] = useState<{ id: string; sheetId: string; revision: number; rows: number; columns: number }>();
  const revision = state.snapshot?.artifact.revision ?? 0;
  const boundsFor = useCallback((sheetId: string | null) => {
    const sheet = fullModel?.sheets.find(candidate => candidate.id === sheetId);
    let rows = Math.max(DEFAULT_ROWS, sheet?.metadata.rowCount ?? 0);
    let columns = Math.max(DEFAULT_COLUMNS, sheet?.metadata.columnCount ?? 0);
    for (const entry of sheet?.metadata.columnLayout ?? []) columns = Math.max(columns, entry.column + 1);
    for (const cell of sheet?.cells ?? []) {
      rows = Math.max(rows, cell.row + 1);
      columns = Math.max(columns, cell.column + 1);
    }
    if (spill && spill.id === id && spill.sheetId === sheetId && spill.revision === revision) {
      rows = Math.max(rows, spill.rows);
      columns = Math.max(columns, spill.columns);
    }
    const extent = sheet && linkBounds.get(sheet.id);
    rows = Math.max(rows, extent?.rows ?? 0);
    columns = Math.max(columns, extent?.columns ?? 0);
    for (const { anchor } of sheet?.metadata.media ?? []) {
      rows = Math.max(rows, anchor.endRow + 1);
      columns = Math.max(columns, anchor.endColumn + 1);
    }
    for (const named of fullModel?.metadata.namedRanges ?? []) {
      if (named.sheetId !== sheetId) continue;
      rows = Math.max(rows, named.range.endRow + 1);
      columns = Math.max(columns, named.range.endColumn + 1);
    }
    for (const merged of sheet?.metadata.mergedRanges ?? []) {
      rows = Math.max(rows, merged.endRow + 1);
      columns = Math.max(columns, merged.endColumn + 1);
    }
    return { rows: Math.min(rows, 1_048_576), columns: Math.min(columns, 16_384) };
  }, [fullModel, linkBounds, id, spill, revision]);
  const bounds = useMemo(() => boundsFor(activeSheetId), [boundsFor, activeSheetId]);
  useEffect(() => {
    if (!model) return;
    const target = new URLSearchParams(window.location.search).get("smartSheet");
    const linked = model.sheets.find(sheet => sheet.id === target && sheet.metadata.smartTable);
    setActiveSheetId(current => current && model.sheets.some(sheet => sheet.id === current) ? current : linked?.id ?? model.metadata.activeSheetId ?? model.sheets[0]?.id ?? null);
  }, [model]);

  const submit = useCallback(async (commands: Array<{ typeId: string; payload: Record<string, unknown> }>, origin: SpreadsheetTransactionOrigin = "local", options?: { mentions?: readonly string[]; serverValidated?: boolean; retryOnConflict?: boolean; expectedSnapshot?: SnapshotEnvelope["artifact"] }): Promise<boolean> => {
    setViewError(null);
    return session.submit(commands, origin, options?.expectedSnapshot, options?.serverValidated, options?.mentions);
  }, [session]);
  const submitHistory = useCallback(async (action: "undo" | "redo") => {
    const current = session.readState();
    // The grid displays a local result before its network acknowledgement. A
    // shortcut during that window belongs only to that exact pending edit.
    if (action === "undo" && current.saving && current.pendingCount && current.snapshot) {
      const visible = current.snapshot;
      await session.retry();
      const synced = session.readState();
      if (synced.pendingCount || synced.error || synced.conflicts || !synced.canUndo
        || synced.snapshot?.artifact.revision !== visible.artifact.revision) return false;
    }
    return session.submitHistory(action);
  }, [session]);
  const [calculationEpoch, setCalculationEpoch] = useState(0);
  const recalculate = useCallback(() => setCalculationEpoch(epoch => epoch + 1), []);
  // Source revisions and grants can change independently of the destination.
  // Never persist an authorized result or reuse it after a failed refresh.
  const linked = useMemo(() => !!fullModel?.sheets.some(sheet => sheet.cells.some(cell =>
    cell.formula && /\bIMPORTRANGE\s*\(/i.test(cell.formula))), [fullModel]);
  useEffect(() => {
    if (!linked) return;
    const timer = window.setInterval(recalculate, 3500);
    window.addEventListener("online", recalculate);
    window.addEventListener("offline", recalculate);
    window.addEventListener("focus", recalculate);
    return () => {
      clearInterval(timer);
      window.removeEventListener("online", recalculate);
      window.removeEventListener("offline", recalculate);
      window.removeEventListener("focus", recalculate);
    };
  }, [linked, recalculate]);
  // A protected destination also needs the server's visibility check
  // before a local array can expand into adjacent coordinates.
  const protectedArray = useMemo(() => onlineOnly && fullModel?.sheets.some(sheet =>
    sheet.cells.some(cell => maySpill(cell.formula))), [onlineOnly,fullModel]);
  const syncedLinks = (linked || protectedArray) && !state.pendingCount && !state.conflicts;
  const manual = !linked && !protectedArray && fullModel?.metadata.calculationMode === "manual";
  // A manual session starts at workbook open, on entering manual mode, or
  // when the user requests a recalculation. Do not share it across permissions.
  const projector = useMemo(() => manual ? createManualSpreadsheetProjector() : null,
    [session, manual, calculationEpoch, accessScope, state.ownerId, state.conflicts]);
  useLayoutEffect(() => {
    const snapshot = state.snapshot;
    if (!snapshot || !projector) return;
    let current = true;
    void projector.prepare(snapshot).catch(reason => {
      if (current) setViewError(message(reason));
    });
    return () => { current = false; };
  }, [projector, state.snapshot]);
  const projectWindow = useCallback(async (request: SpreadsheetProjectionRequest) => {
    const snapshot = state.snapshot;
    if (!snapshot) throw new Error("表格尚未加载");
    const revision = snapshot.artifact.revision;
    let live: Awaited<ReturnType<typeof liveGrid.spreadsheet>> | undefined;
    if (syncedLinks && navigator.onLine) {
      try {
        const result = await liveGrid.spreadsheet(id, request);
        if (result.revision === revision) live = result;
      } catch {
        // Offline WASM has no source bindings and evaluates these calls as #REF!.
      }
    }
    if (!live && protectedArray) throw new Error("请等待联网同步并确认展开区域的查看权限。");
    const data = live?.data ?? await (projector ? projector.project(snapshot, request) : projectSpreadsheet(snapshot, request));
    if (request.sheetId === activeSheetId) {
      const extent = data.spillExtent;
      setSpill(current => {
        if (!extent) return undefined;
        if (current?.id === id && current.sheetId === request.sheetId && current.revision === revision &&
          current.rows === extent.rows && current.columns === extent.columns) return current;
        return { id, sheetId: request.sheetId, revision, ...extent };
      });
    }
    return { revision, data };
  }, [id, activeSheetId, state.snapshot, projector, calculationEpoch, syncedLinks, protectedArray]);
  const projectRange = useCallback(async (sheetId: string, viewport: SpreadsheetViewport) => {
    const requests = [];
    for (let startRow = viewport.startRow; startRow <= viewport.endRow; startRow += 1_000) {
      for (let startColumn = viewport.startColumn; startColumn <= viewport.endColumn; startColumn += 200) {
        requests.push(projectWindow({ sheetId, startRow, endRow: Math.min(viewport.endRow + 1, startRow + 1_000), startColumn, endColumn: Math.min(viewport.endColumn + 1, startColumn + 200) }));
      }
    }
    return (await Promise.all(requests)).map(projection => projection.data);
  }, [projectWindow]);
  return {
    presence: presence?.artifactId === id ? presence : undefined,
    spillExtent: spill && spill.id === id && spill.sheetId === activeSheetId && spill.revision === revision ? spill : undefined,
    model, fullModel, bounds, boundsFor, revision, recalculate, loading: state.loading, saving: state.saving,
    error: viewError ?? state.error ?? capabilitiesError, reportError: setViewError,
    activeSheetId, setActiveSheetId, refresh: () => session.refresh(), submit, submitHistory, projectRange, projectWindow,
    canUndo: state.canUndoPending || state.canUndo, canRedo: state.canRedoPending || state.canRedo,
    availableCapabilities, capabilitiesLoaded, offlineSession: session, offlineState: state,
  };
}
