//! Paste options operate on the same bounded rectangle that authorization,
//! validation, history, conflict detection and offline replay inspect.
use super::*;
use std::collections::BTreeMap;

type Prepared = (SpreadsheetClipboardCell, Option<SpreadsheetClipboardOrigin>);
type Error = SpreadsheetEngineError;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum PasteOperation {
    Add,
    Subtract,
    Multiply,
    Divide,
}

/// The clipboard origin repeats over fully expanded offsets. These dimensions
/// affect formula translation only. They never enlarge an authorized target.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PastePeriod {
    pub rows: u32,
    pub columns: u32,
}

#[derive(Debug, Default, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields, default)]
pub struct PasteOptions {
    pub skip_blanks: bool,
    /// Offsets are always in destination order. For a transposed copy,
    /// recover original addresses before translating the formula.
    pub source_transposed: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub operation: Option<PasteOperation>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub source_period: Option<PastePeriod>,
}

impl PasteOptions {
    pub(super) fn is_default(&self) -> bool {
        *self == Self::default()
    }
}

pub(super) fn prepare(
    cells: Vec<SpreadsheetClipboardCell>,
    origin: Option<SpreadsheetClipboardOrigin>,
    range: GridRange,
    mode: SpreadsheetPasteMode,
    options: PasteOptions,
    cut: bool,
) -> Result<Vec<Prepared>, Error> {
    if (cut && !options.is_default())
        || (options.operation.is_some() && mode == SpreadsheetPasteMode::Formats)
    {
        return Err(Error::InvalidMutation(
            "剪切移动或仅格式粘贴不支持此运算。".into(),
        ));
    }
    let rows = range.end_row - range.start_row + 1;
    let columns = range.end_column - range.start_column + 1;
    let period = options
        .source_period
        .unwrap_or(PastePeriod { rows, columns });
    if period.rows == 0
        || period.columns == 0
        || !rows.is_multiple_of(period.rows)
        || !columns.is_multiple_of(period.columns)
    {
        return Err(Error::InvalidMutation(
            "粘贴目标的行列数必须是源区域的整数倍。".into(),
        ));
    }
    let original = |row, column| {
        if options.source_transposed {
            (column, row)
        } else {
            (row, column)
        }
    };
    let (source_rows, source_columns) = original(period.rows, period.columns);
    if origin.is_some_and(|start| {
        start.row.checked_add(source_rows - 1).is_none()
            || start.column.checked_add(source_columns - 1).is_none()
    }) {
        return Err(Error::InvalidMutation("剪贴板源坐标溢出".into()));
    }
    Ok(cells
        .into_iter()
        .map(|cell| {
            let (row, column) = original(
                cell.row_offset % period.rows,
                cell.column_offset % period.columns,
            );
            let source = origin.map(|start| SpreadsheetClipboardOrigin {
                row: start.row + row,
                column: start.column + column,
            });
            (cell, source)
        })
        .collect())
}

pub(super) fn blank(cell: &SpreadsheetClipboardCell) -> bool {
    cell.value.is_none()
        && cell.formula.as_deref().is_none_or(|f| f.trim().is_empty())
        && cell.attrs.is_empty()
}

fn number(value: Option<&Value>, row: u32, column: u32) -> Result<f64, Error> {
    match value {
        None | Some(Value::Null) => Ok(0.0),
        Some(Value::Number(n)) => n
            .as_f64()
            .ok_or_else(|| Error::InvalidMutation("超出可计算的数值范围".into())),
        _ => Err(Error::InvalidMutation(format!(
            "{}{} 的运算涉及非数值内容，未修改任何单元格。",
            formula::column_label(column),
            row + 1
        ))),
    }
}

fn operand(
    formula: Option<&str>,
    value: Option<&Value>,
    row: u32,
    column: u32,
) -> Result<String, Error> {
    if let Some(text) = formula {
        let body = text.trim().strip_prefix('=').unwrap_or(text);
        return Ok(format!("({body})"));
    }
    let n = number(value, row, column)?;
    Ok(if n < 0.0 {
        format!("({n})")
    } else {
        n.to_string()
    })
}

// Numeric pairs stay numeric. If either operand is a formula, keep its
// expression live. Relative addresses are resolved once, before composition.
pub(super) fn arithmetic(
    before: Vec<CellModel>,
    range: GridRange,
    cells: Vec<Prepared>,
    mode: SpreadsheetPasteMode,
    operation: PasteOperation,
    skip: bool,
) -> Result<(Vec<CellModel>, Vec<CellModel>), Error> {
    let mut after: BTreeMap<_, _> = before
        .iter()
        .map(|c| ((c.row, c.column), c.clone()))
        .collect();
    let mut inputs: BTreeMap<_, _> = cells
        .into_iter()
        .map(|(c, o)| {
            (
                (
                    range.start_row + c.row_offset,
                    range.start_column + c.column_offset,
                ),
                (c, o),
            )
        })
        .collect();
    if !skip {
        // A sparse missing source is zero for arithmetic on a populated target.
        for cell in &before {
            if cell.value.is_some() || cell.formula.is_some() {
                inputs.entry((cell.row, cell.column)).or_insert_with(|| {
                    (
                        SpreadsheetClipboardCell {
                            row_offset: cell.row - range.start_row,
                            column_offset: cell.column - range.start_column,
                            value: None,
                            formula: None,
                            attrs: Map::new(),
                            style: None,
                        },
                        None,
                    )
                });
            }
        }
    }
    for ((row, column), (input, origin)) in inputs {
        if skip && blank(&input) {
            continue;
        }
        let target = after.entry((row, column)).or_insert_with(|| CellModel {
            row,
            column,
            ..Default::default()
        });
        let left = target.formula.as_deref();
        let right = input
            .formula
            .filter(|f| mode == SpreadsheetPasteMode::All && !f.trim().is_empty())
            .map(|f| match origin {
                Some(o) => translate_formula_for_copy(
                    &f,
                    i64::from(row) - i64::from(o.row),
                    i64::from(column) - i64::from(o.column),
                ),
                None => f,
            });
        let a = target.value.as_ref();
        let b = input.value.as_ref();
        let symbol = match operation {
            PasteOperation::Add => '+',
            PasteOperation::Subtract => '-',
            PasteOperation::Multiply => '*',
            PasteOperation::Divide => '/',
        };
        let literal = if left.is_none() && right.is_none() {
            let x = number(a, row, column)?;
            let y = number(b, row, column)?;
            let result = match operation {
                PasteOperation::Add => x + y,
                PasteOperation::Subtract => x - y,
                PasteOperation::Multiply => x * y,
                PasteOperation::Divide => x / y,
            };
            result.is_finite().then_some(result)
        } else {
            None
        };
        if let Some(value) = literal {
            target.value = Some(Value::from(value));
        } else {
            let lhs = operand(left, a, row, column)?;
            let rhs = operand(right.as_deref(), b, row, column)?;
            target.formula = Some(format!("={lhs}{symbol}{rhs}"));
            target.value = None;
        }
        if mode == SpreadsheetPasteMode::All {
            target.style = input.style;
        }
    }
    Ok((before, after.into_values().collect()))
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;
    fn book() -> SpreadsheetEngine {
        let cells = vec![
            CellModel {
                value: Some(json!(24)),
                attrs: Map::from_iter([("tag".into(), json!("keep"))]),
                ..Default::default()
            },
            CellModel {
                column: 1,
                formula: Some("=A1+1".into()),
                ..Default::default()
            },
            CellModel {
                column: 2,
                value: Some(json!("007")),
                ..Default::default()
            },
        ];
        SpreadsheetEngine::new(
            SpreadsheetModel {
                sheets: vec![SheetModel {
                    id: "s".into(),
                    name: "Sheet1".into(),
                    cells,
                    ..Default::default()
                }],
                ..Default::default()
            },
            0,
        )
        .unwrap()
    }
    fn paste(options: Value, cells: Value, columns: u32) -> SpreadsheetCommandBatch {
        serde_json::from_value(json!({"baseRevision":0,"commands":[{"type":"pasteRange",
         "sheetId":"s","startRow":0,"startColumn":0,"rowCount":1,"columnCount":columns,
         "sourceOrigin":{"row":0,"column":0},"cells":cells,"mode":"all","options":options}]}))
        .unwrap()
    }
    #[test]
    fn arithmetic_and_undo() {
        for (op, n, symbol) in [
            ("add", 27.0, "+"),
            ("subtract", 21.0, "-"),
            ("multiply", 72.0, "*"),
            ("divide", 8.0, "/"),
        ] {
            let mut e = book();
            let initial = e.model().clone();
            let delta = e
                .execute(paste(
                    json!({"operation":op,"sourcePeriod":{"rows":1,"columns":1}}),
                    json!([
                        {"rowOffset":0,"columnOffset":0,"value":3},
                        {"rowOffset":0,"columnOffset":1,"formula":"=B1+$C$4"}
                    ]),
                    2,
                ))
                .unwrap();
            assert_eq!(delta.mutations.len(), 1);
            let cells = &e.model().sheets[0].cells;
            assert_eq!(cells[0].value.as_ref().unwrap().as_f64(), Some(n));
            assert_eq!(cells[1].formula, Some(format!("=(A1+1){symbol}(C1+$C$4)")));
            assert_eq!(cells[0].attrs["tag"], "keep");
            e.undo().unwrap();
            assert_eq!(e.model(), &initial);
        }
    }
    #[test]
    fn skip_preserves_sparse_and_formatted_blanks_but_writes_zero() {
        let mut e = book();
        let original = e.model().clone();
        e.execute(paste(
            json!({"skipBlanks":true}),
            json!([
                {"rowOffset":0,"columnOffset":0,"style":{"numberFormat":"0.00"}},
                {"rowOffset":0,"columnOffset":2,"value":0}
            ]),
            3,
        ))
        .unwrap();
        let cells = &e.model().sheets[0].cells;
        assert_eq!(&cells[..2], &original.sheets[0].cells[..2]);
        assert_eq!(cells[2].value, Some(json!(0)));
    }
    #[test]
    fn invalid_period_text_or_format_only_rejects_entire_batch() {
        let mut e = book();
        let empty = e.model().clone();
        for options in [
            json!({"sourcePeriod":{"rows":0,"columns":1}}),
            json!({"sourcePeriod":{"rows":1,"columns":2}}),
            json!({"operation":"divide"}),
        ] {
            let cmd = paste(
                options,
                json!([{"rowOffset":0,"columnOffset":0,"value":2}]),
                3,
            );
            assert!(e.execute(cmd).is_err());
            assert_eq!(e.model(), &empty);
        }
        let mut cmd = paste(json!({"operation":"add"}), json!([]), 2);
        if let SpreadsheetCommand::PasteRange { mode, .. } = &mut cmd.commands[0] {
            *mode = SpreadsheetPasteMode::Formats
        }
        assert!(e.execute(cmd).is_err());
        assert!(!e.can_undo());
    }
    #[test]
    fn transposed_formulas_recover_original_coordinates_in_each_tile() {
        let mut engine = book();
        // Original B1 and B2 land at E4 and F4. The clipboard repeats two rows later.
        let cmd = serde_json::from_value(json!({
            "baseRevision":0,"commands":[{"type":"pasteRange","sheetId":"s","mode":"all",
            "startRow":2,"startColumn":4,"rowCount":4,"columnCount":2,
            "sourceOrigin":{"row":0,"column":0},
            "options":{"sourceTransposed":true,"sourcePeriod":{"rows":2,"columns":2}},
            "cells":[
                {"rowOffset":1,"columnOffset":0,"formula":"=A1+$B1+C$1+$D$2"},
                {"rowOffset":1,"columnOffset":1,"formula":"=A2+$B2+C$1+$D$2"},
                {"rowOffset":3,"columnOffset":0,"formula":"=A1+$B1+C$1+$D$2"}
            ]}]
        }))
        .unwrap();
        let initial = engine.model().clone();
        let change = engine.execute(cmd).unwrap();
        assert_eq!(change.mutations.len(), 1);
        let formulas: Vec<_> = engine.model().sheets[0]
            .cells
            .iter()
            .filter(|c| c.row >= 2)
            .filter_map(|c| c.formula.as_deref())
            .collect();
        assert_eq!(
            formulas,
            ["=D4+$B4+F$1+$D$2", "=E4+$B4+G$1+$D$2", "=D6+$B6+F$1+$D$2"]
        );
        engine.undo().unwrap();
        assert_eq!(engine.model(), &initial);
    }
    #[test]
    fn transpose_checks_original_extents_before_adding_offsets() {
        let mut engine = book();
        let mut cmd = paste(json!({"sourceTransposed":true}), json!([]), 2);
        if let SpreadsheetCommand::PasteRange { source_origin, .. } = &mut cmd.commands[0] {
            *source_origin = Some(SpreadsheetClipboardOrigin {
                row: u32::MAX,
                column: 0,
            });
        }
        assert!(engine.execute(cmd).is_err());
        assert!(!engine.can_undo());
    }
    #[test]
    fn divide_zero_and_skip_blanks_are_distinct() {
        let mut e = book();
        e.execute(paste(
            json!({"operation":"divide","skipBlanks":true}),
            json!([{"rowOffset":0,"columnOffset":0,"value":0}]),
            3,
        ))
        .unwrap();
        let cells = &e.model().sheets[0].cells;
        assert_eq!(cells[0].formula.as_deref(), Some("=24/0"));
        assert_eq!(cells[1].formula.as_deref(), Some("=A1+1"));
        assert_eq!(cells[2].value, Some(json!("007")));
    }
}
