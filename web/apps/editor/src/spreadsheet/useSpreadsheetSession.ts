import { useCallback, useEffect, useMemo, useState } from "react";
import { projectSpreadsheet } from "@open-office/artifact-engine";
import type { SpreadsheetModel } from "@open-office/schema/artifact";
import type { SpreadsheetProjectionRequest } from "@open-office/schema/api";
import { useArtifactCapabilities } from "../hooks/useArtifactCapabilities.js";
import { useOfflineArtifactSession } from "../hooks/useOfflineArtifactSession.js";

export type SpreadsheetTransactionOrigin = "local" | "undo" | "redo";
export interface SpreadsheetViewport { startRow: number; endRow: number; startColumn: number; endColumn: number }
export function message(reason: unknown): string { return reason instanceof Error ? reason.message : String(reason); }
export function isNoChanges(reason: unknown): boolean { return message(reason).includes("没有产生 Spreadsheet 变更"); }

/** Canonical snapshots and Rust command execution remain the only grid state, online or offline. */
export function useSpreadsheetSession(id: string) {
  const { session, state } = useOfflineArtifactSession(id, "spreadsheet", "spreadsheet-web");
  const [activeSheetId, setActiveSheetId] = useState<string | null>(null);
  const [viewError, setViewError] = useState<string | null>(null);
  const { availableCapabilities, capabilitiesLoaded, capabilitiesError } = useArtifactCapabilities("spreadsheet");
  const fullModel = state.snapshot?.artifact.payload.kind === "spreadsheet" ? state.snapshot.artifact.payload.data : null;
  // Keep the existing bounded renderer contract: cells enter the Grid only through a viewport projection.
  const model: SpreadsheetModel | null = useMemo(() => fullModel ? { ...fullModel, sheets: fullModel.sheets.map(sheet => ({ ...sheet, cells: [] })) } : null, [fullModel]);
  const revision = state.snapshot?.artifact.revision ?? 0;
  useEffect(() => {
    if (!model) return;
    setActiveSheetId(current => current && model.sheets.some(sheet => sheet.id === current) ? current : model.metadata.activeSheetId ?? model.sheets[0]?.id ?? null);
  }, [model]);

  const submit = useCallback(async (commands: Array<{ typeId: string; payload: Record<string, unknown> }>, origin: SpreadsheetTransactionOrigin = "local", _options?: { retryOnConflict?: boolean }): Promise<boolean> => {
    setViewError(null);
    return session.submit(commands, origin);
  }, [session]);
  const submitHistory = useCallback((action: "undo" | "redo") => session.submitHistory(action), [session]);
  const projectWindow = useCallback(async (request: SpreadsheetProjectionRequest) => {
    const snapshot = state.snapshot;
    if (!snapshot) throw new Error("表格尚未加载");
    return { revision: snapshot.artifact.revision, data: await projectSpreadsheet(snapshot, request) };
  }, [state.snapshot]);
  const projectRange = useCallback(async (sheetId: string, viewport: SpreadsheetViewport) => {
    const requests = [];
    for (let startRow = viewport.startRow; startRow <= viewport.endRow; startRow += 1_000) {
      for (let startColumn = viewport.startColumn; startColumn <= viewport.endColumn; startColumn += 200) {
        requests.push(projectWindow({ sheetId, startRow, endRow: Math.min(viewport.endRow + 1, startRow + 1_000), startColumn, endColumn: Math.min(viewport.endColumn + 1, startColumn + 200) }));
      }
    }
    return (await Promise.all(requests)).flatMap(projection => projection.data.cells);
  }, [projectWindow]);
  return {
    model, fullModel, revision, loading: state.loading, saving: state.saving,
    error: viewError ?? state.error ?? capabilitiesError, reportError: setViewError,
    activeSheetId, setActiveSheetId, refresh: () => session.refresh(), submit, submitHistory, projectRange, projectWindow,
    canUndo: state.canUndoPending || state.canUndo, canRedo: state.canRedoPending || state.canRedo,
    availableCapabilities, capabilitiesLoaded, offlineSession: session, offlineState: state,
  };
}
