//! A local shift is the same coordinate transform as a row/column edit,
//! restricted to an inclusive band on the perpendicular axis.
use super::*;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum CellShift {
    Right,
    Down,
    Left,
    Up,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct StructuralEdit {
    pub axis: SheetAxis,
    pub op: RemapOp,
    pub band: Option<(u32, u32)>,
}

impl StructuralEdit {
    pub fn whole(axis: SheetAxis, op: RemapOp) -> Self {
        Self {
            axis,
            op,
            band: None,
        }
    }

    pub fn local(range: GridRange, direction: CellShift) -> Result<Self, SpreadsheetEngineError> {
        validate_grid_range(range, "移动单元格区域")?;
        if range.end_row >= 1_048_576 || range.end_column >= 16_384 {
            return Err(SpreadsheetEngineError::InvalidMutation(
                "选区超出工作表边界".into(),
            ));
        }
        let (axis, start, end, band) = match direction {
            CellShift::Right | CellShift::Left => (
                SheetAxis::Column,
                range.start_column,
                range.end_column,
                (range.start_row, range.end_row),
            ),
            CellShift::Down | CellShift::Up => (
                SheetAxis::Row,
                range.start_row,
                range.end_row,
                (range.start_column, range.end_column),
            ),
        };
        let count = end - start + 1;
        let op = match direction {
            CellShift::Right | CellShift::Down => RemapOp::Insert(start, count),
            CellShift::Left | CellShift::Up => RemapOp::Delete(start, count),
        };
        Ok(Self {
            axis,
            op,
            band: Some(band),
        })
    }

    fn coordinates(self, row: u32, column: u32) -> (u32, u32) {
        match self.axis {
            SheetAxis::Row => (row, column),
            SheetAxis::Column => (column, row),
        }
    }

    pub fn position(self, cell: &CellModel) -> Option<u32> {
        let (position, cross) = self.coordinates(cell.row, cell.column);
        if self.band.is_some_and(|(lo, hi)| cross < lo || cross > hi) {
            return Some(position);
        }
        remap_position(position, self.op)
    }

    // A rectangular reference spanning both shifted and stationary cells
    // keeps its original footprint. A merge may not straddle that boundary.
    pub fn covers(self, range: GridRange) -> bool {
        let (_, start) = self.coordinates(range.start_row, range.start_column);
        let (_, end) = self.coordinates(range.end_row, range.end_column);
        self.band.is_none_or(|(lo, hi)| lo <= start && end <= hi)
    }

    pub fn range(self, range: GridRange) -> Option<GridRange> {
        if self.covers(range) {
            remap_grid_range(range, self.axis, self.op)
        } else {
            Some(range)
        }
    }

    pub fn validate(
        self,
        sheet: &SheetModel,
        names: &[SpreadsheetNamedRange],
    ) -> Result<(), SpreadsheetEngineError> {
        let (lo, hi) = self.band.unwrap_or((0, u32::MAX));
        let (at, count) = match self.op {
            RemapOp::Insert(at, count) | RemapOp::Delete(at, count) => (at, count),
        };
        let limit = match self.axis {
            SheetAxis::Row => MAX_SHEET_ROWS,
            SheetAxis::Column => MAX_SHEET_COLUMNS,
        };
        if at >= limit || count > limit - at {
            return Err(SpreadsheetEngineError::InvalidMutation(
                "操作范围超出工作表边界".into(),
            ));
        }
        let m = &sheet.metadata;
        for &range in &m.merged_ranges {
            let (_, start) = self.coordinates(range.start_row, range.start_column);
            let (last, end) = self.coordinates(range.end_row, range.end_column);
            if last >= at && start <= hi && end >= lo && !self.covers(range) {
                return Err(SpreadsheetEngineError::InvalidMutation(
                    "移动会拆分合并单元格，请先取消合并或扩大选区".into(),
                ));
            }
        }
        let RemapOp::Insert(_, count) = self.op else {
            return Ok(());
        };
        if self.band.is_none() {
            let (size, frozen) = match self.axis {
                SheetAxis::Row => (m.row_count, m.freeze.rows),
                SheetAxis::Column => (m.column_count, m.freeze.columns),
            };
            if size.is_some_and(|n| n > limit - count)
                || (at < frozen && frozen > limit - count)
                || (matches!(self.axis, SheetAxis::Column)
                    && m.column_layout
                        .iter()
                        .any(|c| c.column >= at && c.column >= limit - count))
                || (matches!(self.axis, SheetAxis::Row)
                    && m.row_layout
                        .iter()
                        .any(|r| r.row >= at && r.row >= limit - count))
                || (match self.axis {
                    SheetAxis::Row => &m.row_groups,
                    SheetAxis::Column => &m.column_groups,
                }
                .iter()
                .any(|g| g.end >= at && g.end >= limit - count))
            {
                return Err(SpreadsheetEngineError::InvalidMutation(
                    "插入后行列数、行布局或分组会超出工作表边界".into(),
                ));
            }
        }
        let overflow = |row, column| {
            let (p, cross) = self.coordinates(row, column);
            lo <= cross && cross <= hi && p >= at && p >= limit - count
        };
        let mut ranges = m
            .merged_ranges
            .iter()
            .copied()
            .chain(m.conditional_formats.iter().map(|r| r.range))
            .chain(m.data_validations.iter().map(|r| r.range))
            .chain(m.charts.iter().map(|c| c.range))
            .chain(m.media.iter().map(|a| a.anchor))
            .chain(m.sort.iter().map(|s| s.range))
            .chain(m.auto_filter.iter().map(|s| s.range))
            .chain(
                names
                    .iter()
                    .filter(|n| n.sheet_id == sheet.id)
                    .map(|n| n.range),
            );
        if sheet.cells.iter().any(|c| overflow(c.row, c.column))
            || ranges.any(|r| self.covers(r) && overflow(r.end_row, r.end_column))
        {
            return Err(SpreadsheetEngineError::InvalidMutation(
                "移动会将单元格或区域移出工作表边界".into(),
            ));
        }
        Ok(())
    }

    pub fn rewrite(
        self,
        formula: &str,
        current: &str,
        edited: &str,
        lookup: &std::collections::HashMap<String, String>,
    ) -> Option<String> {
        let axis = match self.axis {
            SheetAxis::Row => RewriteAxis::Row,
            SheetAxis::Column => RewriteAxis::Column,
        };
        let op = match self.op {
            RemapOp::Insert(at, count) => RewriteOp::Insert { at, count },
            RemapOp::Delete(at, count) => RewriteOp::Delete { at, count },
        };
        formula::rewrite_in_band(formula, current, edited, lookup, axis, op, self.band)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn grid(r: u32, c: u32, bottom: u32, right: u32) -> GridRange {
        GridRange {
            start_row: r,
            start_column: c,
            end_row: bottom,
            end_column: right,
        }
    }
    fn command(range: GridRange, direction: CellShift) -> SpreadsheetCommand {
        SpreadsheetCommand::ShiftCells {
            sheet_id: "data".into(),
            range,
            direction,
        }
    }
    fn execute(
        e: &mut SpreadsheetEngine,
        cmd: SpreadsheetCommand,
    ) -> Result<SpreadsheetChangeSet, SpreadsheetEngineError> {
        e.execute(SpreadsheetCommandBatch {
            base_revision: e.revision(),
            commands: vec![cmd],
        })
    }
    fn value(row: u32, column: u32) -> CellModel {
        CellModel {
            row,
            column,
            value: Some((row * 10 + column).into()),
            ..Default::default()
        }
    }
    fn book(cells: Vec<CellModel>) -> SpreadsheetModel {
        SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "data".into(),
                name: "数据 表".into(),
                cells,
                ..Default::default()
            }],
            ..Default::default()
        }
    }

    #[test]
    fn whole_axes_reject_overflow_before_any_coordinate_changes() {
        use SpreadsheetCommand::*;
        let mut model = book(vec![value(MAX_SHEET_ROWS - 1, 0)]);
        model.sheets[0].metadata.column_count = Some(MAX_SHEET_COLUMNS);
        let mut engine = SpreadsheetEngine::new(model.clone(), 0).unwrap();
        for cmd in [
            InsertRows {
                sheet_id: "data".into(),
                at: 1,
                count: 1,
            },
            InsertColumns {
                sheet_id: "data".into(),
                at: 0,
                count: 1,
            },
            DeleteColumns {
                sheet_id: "data".into(),
                at: MAX_SHEET_COLUMNS - 1,
                count: 2,
            },
            DeleteRows {
                sheet_id: "data".into(),
                at: u32::MAX,
                count: 1,
            },
            InsertRows {
                sheet_id: "data".into(),
                at: 1,
                count: u32::MAX,
            },
            SetRowDimensions {
                sheet_id: "data".into(),
                rows: Some(MAX_SHEET_ROWS + 1),
            },
            SetColumnDimensions {
                sheet_id: "data".into(),
                columns: Some(MAX_SHEET_COLUMNS + 1),
            },
        ] {
            assert!(execute(&mut engine, cmd).is_err());
            assert_eq!(engine.model(), &model);
            assert_eq!(engine.revision(), 0);
        }
    }

    #[test]
    fn all_four_directions_move_only_the_selected_band_and_are_reversible() {
        for direction in [
            CellShift::Right,
            CellShift::Down,
            CellShift::Left,
            CellShift::Up,
        ] {
            let mut model = book(
                (0..6)
                    .flat_map(|row| (0..6).map(move |col| value(row, col)))
                    .collect(),
            );
            let s = &mut model.sheets[0];
            s.metadata.freeze = FreezePane {
                rows: 2,
                columns: 2,
            };
            s.metadata.row_count = Some(6);
            s.metadata.column_count = Some(6);
            s.cells[16]
                .attrs
                .insert("hyperlink".into(), "https://example.org/a".into());
            s.cells[16].style = Some(CellStyle::default());
            let mut e = SpreadsheetEngine::new(model.clone(), 0).unwrap();
            let changes = execute(&mut e, command(grid(1, 1, 3, 2), direction)).unwrap();
            assert_eq!(changes.mutations.len(), 1);
            let after = e.model().clone();
            let sheet = &after.sheets[0];
            let mut expected = vec![];
            for mut c in model.sheets[0].cells.clone() {
                match direction {
                    CellShift::Right if (1..=3).contains(&c.row) && c.column >= 1 => c.column += 2,
                    CellShift::Down if (1..=2).contains(&c.column) && c.row >= 1 => c.row += 3,
                    CellShift::Left if (1..=3).contains(&c.row) && c.column >= 1 => {
                        if c.column <= 2 {
                            continue;
                        }
                        c.column -= 2;
                    }
                    CellShift::Up if (1..=2).contains(&c.column) && c.row >= 1 => {
                        if c.row <= 3 {
                            continue;
                        }
                        c.row -= 3;
                    }
                    _ => {}
                }
                expected.push(c);
            }
            expected.sort_by_key(|c| (c.row, c.column));
            assert_eq!(sheet.cells, expected);
            assert_eq!(sheet.metadata.freeze, model.sheets[0].metadata.freeze);
            assert_eq!(
                sheet.metadata.row_count,
                Some(if direction == CellShift::Down { 9 } else { 6 })
            );
            assert_eq!(
                sheet.metadata.column_count,
                Some(if direction == CellShift::Right { 8 } else { 6 })
            );
            e.undo().unwrap();
            assert_eq!(e.model(), &model);
            e.redo().unwrap();
            assert_eq!(e.model(), &after);
        }
    }

    #[test]
    fn local_and_foreign_references_keep_independent_absolute_markers_and_literals() {
        let mut model = book(vec![CellModel {
            row: 1,
            column: 2,
            formula: Some(r#"=B2+$B$3+A2+B1+SUM($B2:B$4)+SUM(A2:B4)+LEN("B2")"#.into()),
            ..Default::default()
        }]);
        model.sheets.push(SheetModel {
            id: "summary".into(),
            name: "汇总".into(),
            cells: vec![CellModel {
                formula: Some("='数据 表'!B2+B2+'数据 表'!$C$3".into()),
                ..Default::default()
            }],
            ..Default::default()
        });
        let mut e = SpreadsheetEngine::new(model.clone(), 0).unwrap();
        execute(&mut e, command(grid(1, 1, 2, 2), CellShift::Down)).unwrap();
        let cell = &e.model().sheets[0].cells[0];
        assert_eq!(cell.row, 3);
        assert_eq!(
            cell.formula.as_deref(),
            Some(r#"=B4+$B$5+A2+B1+SUM($B4:B$6)+SUM(A2:B4)+LEN("B2")"#)
        );
        assert_eq!(
            e.model().sheets[1].cells[0].formula.as_deref(),
            Some("='数据 表'!B4+B2+'数据 表'!$C$5")
        );
        e.undo().unwrap();
        assert_eq!(e.model(), &model);
        execute(&mut e, command(grid(1, 1, 2, 2), CellShift::Up)).unwrap();
        assert!(e.model().sheets[0].cells.is_empty());
        assert_eq!(
            e.model().sheets[1].cells[0].formula.as_deref(),
            Some("=#REF!+B2+#REF!")
        );
    }

    #[test]
    fn shifts_covered_rules_names_and_charts_and_leaves_spanning_ranges_fixed() {
        let mut model = book(vec![value(1, 3)]);
        let m = &mut model.sheets[0].metadata;
        let range = grid(1, 3, 2, 4);
        m.merged_ranges = vec![range];
        m.charts = vec![oo_schema::SpreadsheetChart {
            id: "chart".into(),
            title: "图".into(),
            range,
            chart_type: oo_schema::SpreadsheetChartType::Column,
            series_in_rows: false,
            show_legend: false,
            frame: None,
            show_data_labels: false,
        }];
        m.data_validations=vec![serde_json::from_value(serde_json::json!({"id":"v","range":range,"kind":{"type":"list","value":["A","B"]},"allowBlank":true})).unwrap()];
        model.metadata.named_ranges = vec![
            SpreadsheetNamedRange {
                sheet_id: "data".into(),
                scope_sheet_id: None,
                name: "Cost".into(),
                range,
            },
            SpreadsheetNamedRange {
                sheet_id: "data".into(),
                scope_sheet_id: None,
                name: "Whole".into(),
                range: grid(0, 3, 4, 4),
            },
        ];
        let mut e = SpreadsheetEngine::new(model.clone(), 0).unwrap();
        execute(&mut e, command(grid(1, 2, 2, 3), CellShift::Right)).unwrap();
        let shifted = grid(1, 5, 2, 6);
        let m = &e.model().sheets[0].metadata;
        assert_eq!(m.merged_ranges, [shifted]);
        assert_eq!(m.data_validations[0].range, shifted);
        assert_eq!(m.charts[0].range, shifted);
        assert_eq!(e.model().metadata.named_ranges[0].range, shifted);
        assert_eq!(e.model().metadata.named_ranges[1].range, grid(0, 3, 4, 4));
        execute(&mut e, command(shifted, CellShift::Left)).unwrap();
        let m = &e.model().sheets[0].metadata;
        assert!(m.merged_ranges.is_empty() && m.charts.is_empty() && m.data_validations.is_empty());
        assert_eq!(e.model().metadata.named_ranges.len(), 1);
        e.undo().unwrap();
        e.undo().unwrap();
        assert_eq!(e.model(), &model);
    }

    #[test]
    fn invalid_or_lossy_shift_rejects_the_batch_and_preserves_revision() {
        let mut model = book(vec![value(0, 0), value(1, 16383), value(1048575, 2)]);
        model.sheets[0]
            .metadata
            .merged_ranges
            .push(grid(4, 3, 5, 4));
        let mut e = SpreadsheetEngine::new(model.clone(), 7).unwrap();
        for (range, direction) in [
            (grid(2, 1, 1, 1), CellShift::Down),
            (grid(0, 0, 0, 16384), CellShift::Left),
            (grid(1, 0, 1, 0), CellShift::Right),
            (grid(0, 2, 0, 2), CellShift::Down),
            (grid(4, 0, 4, 0), CellShift::Left),
            (grid(0, 3, 0, 3), CellShift::Up),
        ] {
            let result = e.execute(SpreadsheetCommandBatch {
                base_revision: 7,
                commands: vec![
                    SpreadsheetCommand::ClearCell {
                        sheet_id: "data".into(),
                        row: 0,
                        column: 0,
                    },
                    command(range, direction),
                ],
            });
            assert!(result.is_err());
            assert_eq!(e.model(), &model);
            assert_eq!(e.revision(), 7);
        }
    }
}
