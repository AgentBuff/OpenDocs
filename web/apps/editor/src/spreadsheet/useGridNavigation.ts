import { useEffect, useMemo, useState } from "react";
import type { SheetModel } from "@open-office/schema/artifact";
import type { CellCoordinate, GridBounds } from "@open-office/spreadsheet-ui";
import type { SpreadsheetPolicy } from "../api.js";
import { cellAccess } from "./SpreadsheetProtection.js";
import { mayExpandGrid } from "./arrayFormula.js";
import { gridNavigation } from "./gridNavigation.js";
import { calculated } from "./spreadsheetCalculated.js";
import type { ProjectWindow, useFilterView } from "./spreadsheetFilterView.js";

export function useGridNavigation(sheet: SheetModel | undefined, bounds: GridBounds,
  {rows,order,spec}: ReturnType<typeof useFilterView>, policy: SpreadsheetPolicy | undefined,
  project: ProjectWindow, revision: number) {
  // Virtual results do not have stored cells. Keep only their coordinates
  // for this authorized projection, never values or a previous user's index.
  const context = useMemo(() => ({sheet,project,revision,policy}), [sheet,project,revision,policy]);
  const [spills, setSpills] = useState<{context: typeof context; points: CellCoordinate[]}>();
  useEffect(() => {
    const {sheet,project,revision} = context;
    if (!sheet?.cells.some(cell => mayExpandGrid(cell.formula))) return;
    const controller = new AbortController();
    void calculated(sheet,{project,revision,spillsOnly:true},controller.signal).then(values => {
      if (controller.signal.aborted) return;
      const points: CellCoordinate[] = [];
      for (const [key,value] of values) {
        if (value.type === "blank") continue;
        const [row,column] = key.split(":").map(Number);
        points.push({row,column});
      }
      setSpills({context,points});
    }).catch(() => {
      // Without an authorized projection, navigate stored cells only.
    });
    return () => controller.abort();
  }, [context]);
  const derived = spills?.context === context ? spills.points : undefined;
  return useMemo(() => gridNavigation({
    sheet,bounds,order,filtered:rows,filterRange:spec?.range,derived,
    readable:(row,column) => cellAccess(policy,sheet?.id ?? "",row,column) !== "hidden",
  }),[sheet,bounds,order,rows,spec,policy,derived]);
}
