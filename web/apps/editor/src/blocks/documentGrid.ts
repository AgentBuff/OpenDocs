import { createContext, type CSSProperties } from "react";
import type { DocumentGrid, LineHeight } from "@open-office/schema/artifact";

export const GridContext = createContext<DocumentGrid | undefined>(undefined);

// Keep the layout adjustment separate from the editable run and paragraph values.
export function gridStyle(grid: DocumentGrid | undefined, height: LineHeight, snap?: boolean) {
  const result: CSSProperties & { "--doc-grid-spacing"?: string } = {};
  if (grid?.charSpace !== undefined) {
    result["--doc-grid-spacing"] = grid.charSpace / 4096 + "pt";
    result.letterSpacing = "var(--doc-grid-spacing)";
  }
  if (grid?.linePitchTwips && snap !== false) {
    const step = grid.linePitchTwips / 20 + "pt";
    if (typeof height === "number") {
      result.lineHeight = "calc(round(up, 1em, " + step + ") * " + height + ")";
    } else if (height.rule === "atLeast") {
      result.lineHeight = "round(up, max(1.2em, " + height.twips / 20 + "pt), " + step + ")";
    }
  }
  return result;
}
