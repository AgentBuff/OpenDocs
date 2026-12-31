import { useEffect, useState } from "react";
import type { SheetModel } from "@open-office/schema/artifact";
import type { SpreadsheetCalculatedValue } from "@open-office/schema/api";
import { calculated } from "./spreadsheetCalculated.js";
import type { ProjectWindow } from "./spreadsheetFilterView.js";

export function useDataPreview(sheet: SheetModel, project: ProjectWindow, revision: number) {
  const [computed, setComputed] = useState<Map<string,SpreadsheetCalculatedValue>>();
  const [loadingError, setLoadingError] = useState("");
  useEffect(()=>{
    const controller = new AbortController();
    setComputed(undefined);
    setLoadingError("");
    void calculated(sheet,{project,revision},controller.signal).then(values=>{
      if (!controller.signal.aborted) setComputed(values);
    }).catch(e=>{ if (!controller.signal.aborted) setLoadingError(e.message); });
    return ()=>controller.abort();
  },[sheet,project,revision]);
  return {computed,loadingError};
}
