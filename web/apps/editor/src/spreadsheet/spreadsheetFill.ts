import type { CellModel, GridRange } from "@open-office/schema/artifact";

type Bounds = { rows: number; columns: number };
export type FillDirection = "down" | "right" | "up" | "left";
export type FillPlan = { source: GridRange; destination: GridRange };

export function fillSize(r: GridRange) {
  return (r.endRow - r.startRow + 1) * (r.endColumn - r.startColumn + 1);
}

// The preview includes the seed, the write must exclude it even on a reverse drag.
export function fillExtension(source: GridRange, preview: GridRange): GridRange | undefined {
  if (preview.startRow < source.startRow) return { ...source, startRow: preview.startRow, endRow: source.startRow - 1 };
  if (preview.endRow > source.endRow) return { ...source, startRow: source.endRow + 1, endRow: preview.endRow };
  if (preview.startColumn < source.startColumn) return { ...source, startColumn: preview.startColumn, endColumn: source.startColumn - 1 };
  if (preview.endColumn > source.endColumn) return { ...source, startColumn: source.endColumn + 1, endColumn: preview.endColumn };
}

export function directionalFill(area: GridRange, direction: FillDirection, bounds: Bounds): FillPlan | undefined {
  const vertical = direction === "down" || direction === "up";
  const forward = direction === "down" || direction === "right";
  const start = vertical ? "startRow" : "startColumn";
  const end = vertical ? "endRow" : "endColumn";
  const single = area[start] === area[end];
  const index = forward ? area[start] - Number(single) : area[end] + Number(single);
  if (index < 0 || index >= (vertical ? bounds.rows : bounds.columns)) return;
  const source = { ...area, [start]: index, [end]: index };
  const destination = single ? area : fillExtension(source, area);
  if (destination) return { source, destination };
}

// Extend only along a contiguous neighbouring run. A formula returning "" or
// an attached object is occupied, while formatting alone is still fillable.
export function quickFillPreview(source: GridRange, bounds: Bounds, find: (r: number, c: number) => CellModel | null) {
  const occupied = (row: number, column: number) => {
    const cell = find(row, column);
    return !!cell && (cell.formula != null || cell.value != null || Object.keys(cell.attrs).length > 0);
  };
  let row = source.endRow + 1;
  if (row >= bounds.rows) return;
  const guide = [source.startColumn - 1, source.endColumn + 1]
    .find(c => c >= 0 && c < bounds.columns && occupied(row, c));
  if (guide == null) return;
  outer: while (row < bounds.rows && occupied(row, guide)) {
    for (let c = source.startColumn; c <= source.endColumn; c++) if (occupied(row, c)) break outer;
    row++;
    if ((row - 1 - source.endRow) * (source.endColumn - source.startColumn + 1) > 100_000) break;
  }
  if (row > source.endRow + 1) return { ...source, endRow: row - 1 };
}
