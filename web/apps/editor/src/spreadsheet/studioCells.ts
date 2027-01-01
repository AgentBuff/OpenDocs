import { cellRef } from "@open-office/spreadsheet-ui";
import type { GridRange } from "@open-office/schema/artifact";

// Keep the actual coordinates, including visible blanks. Never shift a later
// value into an earlier row or split a literal at the handoff size limit.
export function studioCells(area: GridRange,
  read: (row: number, column: number) => { formula?: string | null; value?: unknown } | null,
  hidden: (row: number, column: number) => boolean) {
  const reviewCells: string[] = [];
  const lines: string[] = [];
  const single = area.startRow === area.endRow && area.startColumn === area.endColumn;
  let length = 0;
  outer: for (let r = area.startRow; r <= Math.min(area.startRow + 15, area.endRow); r++) {
    for (let c = area.startColumn; c <= Math.min(area.startColumn + 10, area.endColumn); c++) {
      if (hidden(r, c)) continue;
      const key = cellRef(r, c);
      const cell = read(r,c);
      const value = cell?.formula || (cell?.value ?? null);
      const line = single ? String(value ?? "") : key + " " + JSON.stringify(value);
      const size = Array.from(line).length + Number(lines.length > 0);
      if (length + size > 1200) {
        // A long single cell may be analyzed, but its partial content must
        // not be used as the basis for an executable replacement.
        if (single) lines.push(Array.from(line).slice(0, 1200).join(""));
        break outer;
      }
      reviewCells.push(key);
      lines.push(line);
      length += size;
    }
  }
  return {
    reviewCells,
    selectionText: lines.join("\n") || undefined,
    partialSelection: reviewCells.length !==
      (area.endRow - area.startRow + 1) * (area.endColumn - area.startColumn + 1),
  };
}
