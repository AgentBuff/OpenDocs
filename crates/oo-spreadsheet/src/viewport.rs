//! Bounded, sparse Grid projections for spreadsheet renderers.
//!
//! A viewport is a read-only request, not part of the persisted snapshot. The projection only
//! returns materialized cells in a half-open range, so a million-row sheet does not create a
//! million DOM/React nodes. Frozen panes are metadata and should be projected as separate ranges
//! by a renderer; this module intentionally never stores scroll position.

use oo_schema::{CellModel, CellStyle, SpreadsheetModel};
use serde::{Deserialize, Serialize};
use serde_json::{Map, Value};

use crate::CellAddress;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GridViewport {
    pub start_row: u32,
    pub end_row: u32,
    pub start_column: u32,
    pub end_column: u32,
}

impl GridViewport {
    /// Builds a half-open viewport `[start, end)`. Empty windows are rejected so a renderer cannot
    /// accidentally treat an invalid scroll measurement as the whole sheet.
    pub fn new(
        start_row: u32,
        end_row: u32,
        start_column: u32,
        end_column: u32,
    ) -> Result<Self, ViewportError> {
        if start_row >= end_row || start_column >= end_column {
            return Err(ViewportError::EmptyRange);
        }
        Ok(Self {
            start_row,
            end_row,
            start_column,
            end_column,
        })
    }

    pub fn contains(&self, row: u32, column: u32) -> bool {
        row >= self.start_row
            && row < self.end_row
            && column >= self.start_column
            && column < self.end_column
    }

    pub fn cell_count(&self) -> u64 {
        u64::from(self.end_row - self.start_row) * u64::from(self.end_column - self.start_column)
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ViewportCell {
    pub address: CellAddress,
    #[serde(default)]
    pub value: Option<Value>,
    #[serde(default)]
    pub formula: Option<String>,
    #[serde(default)]
    pub attrs: Map<String, Value>,
    #[serde(default)]
    pub style: Option<CellStyle>,
}

impl ViewportCell {
    fn from_cell(sheet_id: &str, cell: &CellModel) -> Self {
        Self {
            address: CellAddress {
                sheet_id: sheet_id.into(),
                row: cell.row,
                column: cell.column,
            },
            value: cell.value.clone(),
            formula: cell.formula.clone(),
            attrs: cell.attrs.clone(),
            style: cell.style.clone(),
        }
    }
}

#[derive(Debug, Clone, PartialEq)]
pub struct SparseGridViewport {
    pub sheet_id: String,
    pub viewport: GridViewport,
    pub cells: Vec<ViewportCell>,
    pub materialized_cell_count: usize,
}

// A row-major sheet can be read in O(window) without scanning every row
// before the viewport. The last cell suggests a stride, never proves it.
// Verify every requested coordinate before using the candidate offsets.
fn dense_window(cells: &[CellModel], viewport: GridViewport) -> Option<Vec<&CellModel>> {
    let last = cells.last()?;
    let width = last.column.checked_add(1)? as usize;
    let height = last.row.checked_add(1)? as usize;
    if width.checked_mul(height)? != cells.len()
        || viewport.end_column as usize > width
        || viewport.end_row as usize > height
    {
        return None;
    }
    let mut window = Vec::with_capacity(viewport.cell_count().min(4096) as usize);
    for row in viewport.start_row..viewport.end_row {
        let start = row as usize * width;
        let slice =
            &cells[start + viewport.start_column as usize..start + viewport.end_column as usize];
        for (col, cell) in (viewport.start_column..viewport.end_column).zip(slice) {
            if (cell.row, cell.column) != (row, col) {
                return None;
            }
            window.push(cell);
        }
    }
    Some(window)
}

impl SparseGridViewport {
    pub fn project(
        model: &SpreadsheetModel,
        sheet_id: &str,
        viewport: GridViewport,
    ) -> Result<Self, ViewportError> {
        if viewport.start_row >= viewport.end_row || viewport.start_column >= viewport.end_column {
            return Err(ViewportError::EmptyRange);
        }
        let sheet = model
            .sheets
            .iter()
            .find(|sheet| sheet.id == sheet_id)
            .ok_or_else(|| ViewportError::MissingSheet(sheet_id.into()))?;
        let matches = dense_window(&sheet.cells, viewport).unwrap_or_else(|| {
            // Coordinates are unique in a validated sheet. Stop once every
            // requested position has been found, even if more rows follow. Sparse
            // and imported sheets may be unordered, so never stop on row alone.
            let area = viewport.cell_count();
            let reserve = area.min(4096).min(sheet.cells.len() as u64) as usize;
            let mut matches = Vec::with_capacity(reserve);
            for cell in &sheet.cells {
                if viewport.contains(cell.row, cell.column) {
                    matches.push(cell);
                    if matches.len() as u64 == area {
                        break;
                    }
                }
            }
            // Sort references, not cloned values and styles. The exact length
            // avoids reallocating the much larger projected cell array.
            matches.sort_unstable_by_key(|cell| (cell.row, cell.column));
            matches
        });
        let cells = matches
            .into_iter()
            .map(|cell| ViewportCell::from_cell(sheet_id, cell))
            .collect::<Vec<_>>();
        let materialized_cell_count = cells.len();
        Ok(Self {
            sheet_id: sheet_id.into(),
            viewport,
            cells,
            materialized_cell_count,
        })
    }

    pub fn is_sparse(&self) -> bool {
        (self.materialized_cell_count as u64) < self.viewport.cell_count()
    }
}

#[derive(Debug, thiserror::Error, Clone, PartialEq, Eq)]
pub enum ViewportError {
    #[error("viewport 不能是空范围")]
    EmptyRange,
    #[error("worksheet {0} 不存在")]
    MissingSheet(String),
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::{CellModel, SheetModel, SpreadsheetModel};

    #[test]
    fn projects_only_materialized_cells_in_a_bounded_window() {
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![
                    CellModel {
                        row: 2,
                        column: 3,
                        value: Some(42.into()),
                        ..CellModel::default()
                    },
                    CellModel {
                        row: 100,
                        column: 100,
                        value: Some(7.into()),
                        ..CellModel::default()
                    },
                ],
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        let viewport = GridViewport::new(0, 10, 0, 10).unwrap();
        let projection = SparseGridViewport::project(&model, "sheet-1", viewport).unwrap();
        assert_eq!(projection.cells.len(), 1);
        assert_eq!(projection.cells[0].address.row, 2);
        assert!(projection.is_sparse());
    }

    #[test]
    fn imported_cells_after_out_of_window_rows_still_project_in_grid_order() {
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: [(3, 1), (6, 1), (2, 1), (2, 0), (3, 0), (8, 0)]
                    .into_iter()
                    .map(|(row, column)| CellModel {
                        row,
                        column,
                        ..Default::default()
                    })
                    .collect(),
                ..Default::default()
            }],
            ..Default::default()
        };
        for end in [2, 3] {
            let grid = GridViewport::new(2, 4, 0, end).unwrap();
            let projection = SparseGridViewport::project(&model, "sheet-1", grid).unwrap();
            assert_eq!(projection.is_sparse(), end == 3);
            assert_eq!(
                projection
                    .cells
                    .iter()
                    .map(|c| (c.address.row, c.address.column))
                    .collect::<Vec<_>>(),
                [(2, 0), (2, 1), (3, 0), (3, 1)]
            );
        }
    }

    #[test]
    fn rejects_empty_window_and_unknown_sheet() {
        assert_eq!(
            GridViewport::new(0, 0, 0, 1),
            Err(ViewportError::EmptyRange)
        );
        let viewport = GridViewport::new(0, 1, 0, 1).unwrap();
        assert_eq!(
            SparseGridViewport::project(&SpreadsheetModel::default(), "missing", viewport),
            Err(ViewportError::MissingSheet("missing".into()))
        );
    }
}

#[cfg(test)]
mod perf_bench {
    use super::*;
    use oo_schema::{CellModel, SheetModel};
    use std::time::Instant;

    fn dense_model(rows: u32, cols: u32) -> SpreadsheetModel {
        let mut cells = Vec::with_capacity((rows * cols) as usize);
        for row in 0..rows {
            for col in 0..cols {
                cells.push(CellModel {
                    row,
                    column: col,
                    value: Some(((row * cols + col) as i64).into()),
                    style: None,
                    ..CellModel::default()
                });
            }
        }
        SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells,
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        }
    }

    #[test]
    fn local_shifts_and_import_order_cannot_fake_dense_offsets() {
        let mut model = dense_model(4, 5);
        let view = GridViewport::new(1, 3, 1, 4).unwrap();
        let expected = SparseGridViewport::project(&model, "sheet-1", view).unwrap();
        assert_eq!(expected.cells.len(), 6);
        assert_eq!(expected.cells[0].value, Some(6.into()));
        assert_eq!(expected.cells[5].value, Some(13.into()));
        // Same last coordinate and length, but one of the window's cells is
        // now before the first candidate row.
        model.sheets[0].cells.swap(0, 13);
        assert!(dense_window(&model.sheets[0].cells, view).is_none());
        assert_eq!(
            SparseGridViewport::project(&model, "sheet-1", view).unwrap(),
            expected
        );
        model.sheets[0].cells[0].column += 2;
        let sparse = SparseGridViewport::project(&model, "sheet-1", view).unwrap();
        assert!(sparse.is_sparse());
        assert_eq!(sparse.cells.len(), 5);
    }

    /// R7 budget: 100k cells with a 50x50 viewport must project only the
    /// in-window materialized cells (no DOM/JSON for empty regions).
    /// Runs in the regular test suite so the budget is enforced in CI.
    #[test]
    fn perf_viewport_projects_bounded_window() {
        let model = dense_model(200, 500); // 100k materialized cells
        let viewport = GridViewport::new(40, 90, 20, 70).unwrap(); // 50x50 window

        let started = Instant::now();
        let projection = SparseGridViewport::project(&model, "sheet-1", viewport).unwrap();
        let elapsed_ms = started.elapsed().as_secs_f64() * 1000.0;

        eprintln!(
            "perf_viewport project_ms={elapsed_ms:.3} projected_cells={} is_sparse={}",
            projection.cells.len(),
            projection.is_sparse()
        );
        // The projection must not materialize the 100k cell sheet; only the window.
        assert_eq!(projection.cells.len(), 50 * 50); // 40..90 x 20..70 window
        assert!(
            elapsed_ms < 10.0,
            "viewport projection took {elapsed_ms:.3}ms"
        );
    }
}
