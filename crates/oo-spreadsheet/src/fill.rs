//! Pattern recognition belongs to the grid, so local, offline and server
//! executions translate the same source cells, including backward drags.
use super::*;
use std::collections::HashMap;

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum FillPattern {
    /// Tile a source rectangle starting at the first destination cell.
    #[default]
    Repeat,
    /// Repeat aligned to the original cells (including up and left).
    Copy,
    /// Extrapolate unambiguous series independently per row or column.
    Auto,
    /// Ctrl+Enter uses the active cell's input but keeps destination formats.
    Entry,
}

impl FillPattern {
    pub(super) fn is_repeat(&self) -> bool {
        *self == Self::Repeat
    }
}

enum Series {
    Number {
        start: f64,
        step: f64,
        scale: f64,
    },
    Label {
        prefix: String,
        start: i64,
        step: i64,
        width: usize,
    },
}

fn numbered(text: &str) -> Option<(&str, i64, usize)> {
    let prefix = text.trim_end_matches(|c: char| c.is_ascii_digit());
    let tail = &text[prefix.len()..];
    if tail.is_empty() || tail.len() > 15 {
        return None;
    }
    Some((
        prefix,
        tail.parse().ok()?,
        if tail.starts_with('0') { tail.len() } else { 0 },
    ))
}

impl Series {
    fn detect<'a>(length: u32, cell: impl Fn(u32) -> Option<&'a CellModel>) -> Option<Self> {
        let value = |i| {
            let c = cell(i)?;
            if c.formula.is_some() || !c.attrs.is_empty() {
                return None;
            }
            c.value.as_ref()
        };
        if let Some(start) = value(0)?.as_f64() {
            if length == 1 {
                let fmt = cell(0)?.style.as_ref()?.number_format.as_deref()?;
                return matches!(fmt, "yyyy-mm-dd" | "mm-dd-yy").then_some(Self::Number {
                    start,
                    step: 1.,
                    scale: 1.,
                });
            }
            let second = value(1)?.as_f64()?;
            // Prefer scaled integer arithmetic for common decimal steps, e.g. 0.1, 0.2.
            let scale = (0..=12).map(|n| 10_f64.powi(n)).find(|s| {
                [start, second].iter().all(|n| {
                    let scaled = n * s;
                    scaled.abs() < 9e15 && scaled.round() / s == *n
                })
            });
            let (start, step, scale) = match scale {
                Some(s) => (
                    (start * s).round(),
                    (second * s).round() - (start * s).round(),
                    s,
                ),
                None => (start, second - start, 1.0),
            };
            if !step.is_finite() {
                return None;
            }
            for i in 2..length {
                let expected = start + step * f64::from(i);
                let actual = value(i)?.as_f64()? * scale;
                if !actual.is_finite()
                    || !expected.is_finite()
                    || (actual - expected).abs()
                        > f64::EPSILON * 4. * actual.abs().max(expected.abs())
                {
                    return None;
                }
            }
            return Some(Self::Number { start, step, scale });
        }
        let (prefix, start, width) = numbered(value(0)?.as_str()?)?;
        // A lone text-only code (e.g. a phone number) is literal data.
        if length == 1 && prefix.is_empty() {
            return None;
        }
        let mut step = 1;
        for i in 1..length {
            let (p, n, _) = numbered(value(i)?.as_str()?)?;
            if i == 1 {
                step = n - start;
            }
            if prefix != p
                || i128::from(start) + i128::from(i) * i128::from(step) != i128::from(n)
                || format!("{prefix}{n:0width$}") != value(i)?.as_str()?
            {
                return None;
            }
        }
        Some(Self::Label {
            prefix: prefix.into(),
            start,
            step,
            width,
        })
    }

    fn at(&self, index: i64) -> Result<Value, SpreadsheetEngineError> {
        let invalid = || {
            SpreadsheetEngineError::InvalidMutation(
                "填充序列超出有效范围，请按住 Ctrl 拖动以复制".into(),
            )
        };
        match self {
            Self::Number { start, step, scale } => {
                let result = (start + step * index as f64) / scale;
                if !result.is_finite() {
                    return Err(invalid());
                }
                Ok(if result.fract() == 0. && result.abs() < 9e15 {
                    Value::from(result as i64)
                } else {
                    Value::from(result)
                })
            }
            Self::Label {
                prefix,
                start,
                step,
                width,
            } => {
                let next = i128::from(*start) + i128::from(*step) * i128::from(index);
                if next < 0 {
                    return Err(invalid());
                }
                Ok(Value::String(format!("{prefix}{next:0width$}")))
            }
        }
    }
}

type Prepared = (SpreadsheetClipboardCell, Option<SpreadsheetClipboardOrigin>);

pub(super) fn prepare(
    source_sheet: &SheetModel,
    source: GridRange,
    dest_sheet: &SheetModel,
    dest: GridRange,
    mode: SpreadsheetPasteMode,
    pattern: FillPattern,
) -> Result<Vec<Prepared>, SpreadsheetEngineError> {
    let rows = source.end_row - source.start_row + 1;
    let columns = source.end_column - source.start_column + 1;
    let vertical = source.start_column == dest.start_column
        && source.end_column == dest.end_column
        && (source.end_row < dest.start_row || dest.end_row < source.start_row);
    let horizontal = source.start_row == dest.start_row
        && source.end_row == dest.end_row
        && (source.end_column < dest.start_column || dest.end_column < source.start_column);
    if pattern != FillPattern::Repeat
        && (mode != SpreadsheetPasteMode::All
            || source_sheet.id != dest_sheet.id
            || range_cell_count(source) > MAX_PASTE_CELLS
            || (if pattern == FillPattern::Entry {
                rows != 1 || columns != 1
            } else {
                !vertical && !horizontal
            })
            || source_sheet
                .metadata
                .merged_ranges
                .iter()
                .any(|r| overlaps(*r, source) || overlaps(*r, dest)))
    {
        return Err(SpreadsheetEngineError::InvalidMutation(
            "请检查填充区域、方向及合并单元格".into(),
        ));
    }
    let input: HashMap<_, _> = range_cells(source_sheet, source)
        .into_iter()
        .map(|c| {
            (
                (c.row - source.start_row, c.column - source.start_column),
                c,
            )
        })
        .collect();
    let mut series = HashMap::new();
    if pattern == FillPattern::Auto {
        let (lanes, length) = if vertical {
            (columns, rows)
        } else {
            (rows, columns)
        };
        for lane in 0..lanes {
            if let Some(rule) = Series::detect(length, |i| {
                input.get(&if vertical { (i, lane) } else { (lane, i) })
            }) {
                series.insert(lane, rule);
            }
        }
    }
    let entry = pattern == FillPattern::Entry;
    let mut existing: HashMap<_, _> = HashMap::new();
    if entry {
        existing.extend(
            range_cells(dest_sheet, dest)
                .into_iter()
                .map(|c| ((c.row, c.column), c)),
        );
    }
    let mut prepared = Vec::new();
    for row in dest.start_row..=dest.end_row {
        for column in dest.start_column..=dest.end_column {
            let row_offset = row - dest.start_row;
            let column_offset = column - dest.start_column;
            let dr = i64::from(row) - i64::from(source.start_row);
            let dc = i64::from(column) - i64::from(source.start_column);
            let offset = if pattern == FillPattern::Repeat {
                (row_offset % rows, column_offset % columns)
            } else {
                (
                    dr.rem_euclid(i64::from(rows)) as u32,
                    dc.rem_euclid(i64::from(columns)) as u32,
                )
            };
            let origin = input.get(&offset);
            if origin.is_none() && !entry {
                continue;
            }
            let prior = existing.remove(&(row, column));
            let (lane, index) = if vertical {
                (offset.1, dr)
            } else {
                (offset.0, dc)
            };
            let value = if let Some(rule) = series.get(&lane) {
                Some(rule.at(index)?)
            } else {
                origin.and_then(|c| c.value.clone())
            };
            let mut attrs = if entry { prior.as_ref() } else { origin }
                .map(|c| c.attrs.clone())
                .unwrap_or_default();
            if entry {
                attrs.retain(|k, _| {
                    matches!(
                        k.as_str(),
                        oo_schema::CELL_HYPERLINK
                            | oo_schema::CELL_INTERNAL_LINK
                            | oo_schema::CELL_LINK_TOOLTIP
                    )
                });
            }
            prepared.push((
                SpreadsheetClipboardCell {
                    row_offset,
                    column_offset,
                    value,
                    formula: origin.and_then(|c| c.formula.clone()),
                    attrs,
                    style: if entry {
                        prior.and_then(|c| c.style)
                    } else {
                        origin.and_then(|c| c.style.clone())
                    },
                },
                origin.map(|cell| SpreadsheetClipboardOrigin {
                    row: cell.row,
                    column: cell.column,
                }),
            ));
        }
    }
    Ok(prepared)
}

fn overlaps(a: GridRange, b: GridRange) -> bool {
    a.start_row <= b.end_row
        && a.end_row >= b.start_row
        && a.start_column <= b.end_column
        && a.end_column >= b.start_column
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    fn area(a: u32, b: u32, c: u32, d: u32) -> GridRange {
        GridRange {
            start_row: a,
            start_column: b,
            end_row: c,
            end_column: d,
        }
    }
    fn cell(row: u32, column: u32, value: Value) -> CellModel {
        CellModel {
            row,
            column,
            value: Some(value),
            ..Default::default()
        }
    }
    fn styled(row: u32, column: u32, value: Value, fmt: &str) -> CellModel {
        CellModel {
            style: Some(CellStyle {
                number_format: Some(fmt.into()),
                ..Default::default()
            }),
            ..cell(row, column, value)
        }
    }
    fn book(cells: Vec<CellModel>) -> SpreadsheetEngine {
        SpreadsheetEngine::new(
            SpreadsheetModel {
                sheets: vec![SheetModel {
                    id: "s".into(),
                    name: "Sheet".into(),
                    cells,
                    ..Default::default()
                }],
                ..Default::default()
            },
            0,
        )
        .unwrap()
    }
    fn fill(
        source: GridRange,
        destination: GridRange,
        pattern: FillPattern,
    ) -> SpreadsheetCommandBatch {
        SpreadsheetCommandBatch {
            base_revision: 0,
            commands: vec![SpreadsheetCommand::FillRange {
                source_sheet_id: "s".into(),
                destination_sheet_id: "s".into(),
                source_range: source,
                destination_range: destination,
                mode: SpreadsheetPasteMode::All,
                pattern,
            }],
        }
    }
    fn read(engine: &SpreadsheetEngine, row: u32, col: u32) -> &CellModel {
        engine.model().sheets[0]
            .cells
            .iter()
            .find(|c| c.row == row && c.column == col)
            .unwrap()
    }
    #[test]
    fn auto_detects_independent_sequences_and_translates_mixed_references() {
        let mut cells = vec![];
        for i in 0..3 {
            cells.extend([
                cell(i, 0, json!(10 - 2 * i)),
                cell(i, 1, json!([0.27, 0.28, 0.29][i as usize])),
                cell(i, 2, json!(format!("单-{:03}", 8 + i))),
                cell(i, 3, json!([1, 2, 4][i as usize])),
                CellModel {
                    row: i,
                    column: 4,
                    formula: Some(format!("=A{}+$B$1", i + 1)),
                    ..Default::default()
                },
            ]);
        }
        let mut e = book(cells);
        let before = e.model().clone();
        let change = e
            .execute(fill(area(0, 0, 2, 4), area(3, 0, 5, 4), FillPattern::Auto))
            .unwrap();
        assert_eq!(change.mutations.len(), 1);
        assert_eq!(read(&e, 3, 0).value, Some(json!(4)));
        assert_eq!(read(&e, 3, 1).value, Some(json!(0.30)));
        assert_eq!(read(&e, 4, 2).value, Some(json!("单-012")));
        assert_eq!(read(&e, 5, 3).value, Some(json!(4)));
        assert_eq!(read(&e, 5, 4).formula.as_deref(), Some("=A6+$B$1"));
        e.undo().unwrap();
        assert_eq!(e.model(), &before);
    }
    #[test]
    fn left_and_up_align_even_with_partial_cycles_and_holes() {
        for (pattern, expected) in [
            (FillPattern::Auto, vec![4, 6, 8]),
            (FillPattern::Copy, vec![12, 10, 12]),
        ] {
            let mut e = book(vec![cell(0, 3, json!(10)), cell(0, 4, json!(12))]);
            e.execute(fill(area(0, 3, 0, 4), area(0, 0, 0, 2), pattern))
                .unwrap();
            for (i, n) in expected.into_iter().chain([10, 12]).enumerate() {
                assert_eq!(read(&e, 0, i as u32).value, Some(json!(n)));
            }
        }
        let mut e = book(vec![cell(2, 0, json!("old")), cell(3, 0, json!("A"))]);
        e.execute(fill(area(3, 0, 4, 0), area(0, 0, 2, 0), FillPattern::Auto))
            .unwrap();
        assert_eq!(read(&e, 1, 0).value, Some(json!("A")));
        assert_eq!(e.model().sheets[0].cells.len(), 2);
    }
    #[test]
    fn single_date_advances_but_plain_number_and_text_codes_repeat() {
        let mut e = book(vec![
            styled(0, 0, json!(45000), "yyyy-mm-dd"),
            cell(0, 1, json!(3)),
            cell(0, 2, json!("0007")),
            cell(0, 3, json!("批次009")),
        ]);
        e.execute(fill(area(0, 0, 0, 3), area(1, 0, 3, 3), FillPattern::Auto))
            .unwrap();
        for (i, n) in [json!(45003), json!(3), json!("0007"), json!("批次012")]
            .into_iter()
            .enumerate()
        {
            assert_eq!(read(&e, 3, i as u32).value, Some(n));
        }
        assert_eq!(read(&e, 3, 0).style, read(&e, 0, 0).style);
    }
    #[test]
    fn entry_keeps_each_targets_format_and_moves_the_reference_from_its_anchor() {
        let mut e = book(vec![
            styled(0, 1, json!(20), "0.00"),
            CellModel {
                row: 1,
                column: 1,
                formula: Some("=A2+$C$1".into()),
                ..Default::default()
            },
        ]);
        e.execute(fill(area(1, 1, 1, 1), area(0, 1, 1, 2), FillPattern::Entry))
            .unwrap();
        assert_eq!(read(&e, 0, 1).formula.as_deref(), Some("=A1+$C$1"));
        assert_eq!(read(&e, 0, 2).formula.as_deref(), Some("=B1+$C$1"));
        assert_eq!(
            read(&e, 0, 1)
                .style
                .as_ref()
                .unwrap()
                .number_format
                .as_deref(),
            Some("0.00")
        );
        assert_eq!(read(&e, 0, 2).style, None);
    }
    #[test]
    fn auto_rejects_overwriting_source_or_invalid_direction_without_changes() {
        let mut e = book(vec![cell(0, 0, json!(2)), cell(1, 0, json!(3))]);
        let before = e.model().clone();
        for dest in [area(0, 0, 2, 0), area(2, 1, 3, 1), area(1, 0, 1, 1)] {
            assert!(e
                .execute(fill(area(0, 0, 1, 0), dest, FillPattern::Auto))
                .is_err());
            assert_eq!(e.model(), &before);
        }
    }
}
