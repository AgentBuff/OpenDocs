//! Canonical calculated grid projection shared by HTTP and offline WASM consumers.
use crate::{
    calculation::{calculate_targets_using, evaluate_formula_predicate, CalculationContext},
    translate_formula_for_copy, CalculatedValue, CellAddress, GridViewport, SparseGridViewport,
};
use oo_schema::SpreadsheetModel;
use serde_json::{json, Value};

pub fn project_grid(
    model: &SpreadsheetModel,
    sheet_id: &str,
    viewport: GridViewport,
) -> Result<Value, String> {
    project_grid_using(model, sheet_id, viewport, None)
}

/// Immutable per-revision projection. A new manual session (open or F9)
/// calculates the workbook once. Edits reuse only unchanged formula sources.
pub struct ManualGrid {
    model: SpreadsheetModel,
    calculation: CalculationContext,
}

impl ManualGrid {
    pub fn capture(model: SpreadsheetModel, previous: Option<&Self>) -> Result<Self, String> {
        if model.metadata.calculation_mode != oo_schema::CalculationMode::Manual {
            return Err("仅手动计算模式可保留公式结果".into());
        }
        let calculation =
            CalculationContext::capture(&model, previous.map(|grid| &grid.calculation))
                .map_err(|error| error.to_string())?;
        Ok(Self { model, calculation })
    }

    pub fn project(&self, sheet_id: &str, viewport: GridViewport) -> Result<Value, String> {
        project_grid_using(&self.model, sheet_id, viewport, Some(&self.calculation))
    }
}

pub(crate) fn project_grid_using(
    model: &SpreadsheetModel,
    sheet_id: &str,
    viewport: GridViewport,
    context: Option<&CalculationContext>,
) -> Result<Value, String> {
    if viewport.start_row >= viewport.end_row
        || viewport.start_column >= viewport.end_column
        || viewport.end_row - viewport.start_row > 1_000
        || viewport.end_column - viewport.start_column > 200
    {
        return Err("网格窗口必须是有效的半开区间，最多1000行、200列".into());
    }
    let projection = SparseGridViewport::project(model, sheet_id, viewport)
        .map_err(|error| error.to_string())?;
    let mut targets: Vec<CellAddress> = projection
        .cells
        .iter()
        .map(|cell| cell.address.clone())
        .collect();
    // A row filter applies even when the filtered column has scrolled out of
    // view. Evaluate its formulas without exposing offscreen cells in the result.
    if let Some(sheet) = model.sheets.iter().find(|sheet| sheet.id == sheet_id) {
        if let Some(filter) = &sheet.metadata.auto_filter {
            let hidden_columns: std::collections::HashSet<u32> = filter
                .columns
                .iter()
                .map(|rule| rule.column)
                .filter(|column| *column < viewport.start_column || *column >= viewport.end_column)
                .collect();
            if !hidden_columns.is_empty() {
                for cell in &sheet.cells {
                    if cell.formula.is_some()
                        && hidden_columns.contains(&cell.column)
                        && (viewport.start_row..viewport.end_row).contains(&cell.row)
                        && (filter.range.start_row..=filter.range.end_row).contains(&cell.row)
                    {
                        targets.push(CellAddress {
                            sheet_id: sheet_id.to_owned(),
                            row: cell.row,
                            column: cell.column,
                        });
                    }
                }
            }
        }
    }
    let calculated =
        calculate_targets_using(model, &targets, context).map_err(|error| error.to_string())?;
    let values: std::collections::BTreeMap<_, _> = calculated
        .values
        .iter()
        .filter(|(address, _)| {
            address.sheet_id == sheet_id && viewport.contains(address.row, address.column)
        })
        .map(|(address, value)| (format!("{}:{}", address.row, address.column), value))
        .collect();
    Ok(json!({
        "sheetId": sheet_id, "startRow": viewport.start_row, "endRow": viewport.end_row,
        "startColumn": viewport.start_column, "endColumn": viewport.end_column,
        "cells": projection.cells, "cellCount": projection.materialized_cell_count,
        "sparse": projection.is_sparse(), "values": values,
        "conditionalStyles": conditional_format_hits(model, sheet_id, &viewport, &calculated.values, context),
        "filteredOutRows": filtered_out_rows(model, sheet_id, &viewport, &calculated.values),
    }))
}

/// Evaluates `CellIs` (numeric and text) and `Formula` conditional format rules
/// over the requested viewport. `ColorScale` gradient interpolation is computed
/// continuously on the grid from the rule's value range.
fn conditional_format_hits(
    model: &oo_schema::SpreadsheetModel,
    sheet_id: &str,
    viewport: &GridViewport,
    calculated: &std::collections::BTreeMap<crate::CellAddress, crate::CalculatedValue>,
    context: Option<&CalculationContext>,
) -> std::collections::BTreeMap<String, Vec<String>> {
    let Some(sheet) = model.sheets.iter().find(|sheet| sheet.id == sheet_id) else {
        return Default::default();
    };
    if sheet.metadata.conditional_formats.is_empty() {
        return Default::default();
    }
    let mut hits: std::collections::BTreeMap<String, Vec<String>> = Default::default();
    for rule in &sheet.metadata.conditional_formats {
        match &rule.predicate {
            oo_schema::ConditionalPredicate::CellIs {
                operator,
                value: operand,
            } => {
                for (address, value) in calculated {
                    if !viewport.contains(address.row, address.column) {
                        continue;
                    }
                    if address.sheet_id != sheet_id
                        || !viewport.contains(address.row, address.column)
                        || !(address.row >= rule.range.start_row
                            && address.row <= rule.range.end_row
                            && address.column >= rule.range.start_column
                            && address.column <= rule.range.end_column)
                    {
                        continue;
                    }
                    let hit = match (value, operand.as_f64(), operand.as_str()) {
                        (CalculatedValue::Number(number), Some(rhs), _) => match operator {
                            oo_schema::ComparisonOperator::Equal => *number == rhs,
                            oo_schema::ComparisonOperator::NotEqual => *number != rhs,
                            oo_schema::ComparisonOperator::GreaterThan => *number > rhs,
                            oo_schema::ComparisonOperator::GreaterThanOrEqual => *number >= rhs,
                            oo_schema::ComparisonOperator::LessThan => *number < rhs,
                            oo_schema::ComparisonOperator::LessThanOrEqual => *number <= rhs,
                        },
                        (CalculatedValue::Text(text), _, Some(rhs)) => match operator {
                            oo_schema::ComparisonOperator::Equal => text.eq_ignore_ascii_case(rhs),
                            oo_schema::ComparisonOperator::NotEqual => {
                                !text.eq_ignore_ascii_case(rhs)
                            }
                            _ => false,
                        },
                        _ => false,
                    };
                    if hit {
                        hits.entry(format!("{}:{}", address.row, address.column))
                            .or_default()
                            .push(rule.id.clone());
                    }
                }
            }
            oo_schema::ConditionalPredicate::Formula(formula) => {
                let row_start = rule.range.start_row.max(viewport.start_row);
                let row_end = rule.range.end_row.min(viewport.end_row.saturating_sub(1));
                let col_start = rule.range.start_column.max(viewport.start_column);
                let col_end = rule
                    .range
                    .end_column
                    .min(viewport.end_column.saturating_sub(1));
                // Guard against evaluating dynamic formulas across massive unbounded ranges
                if row_end < row_start || col_end < col_start {
                    continue;
                }
                let area = (row_end - row_start + 1) as u64 * (col_end - col_start + 1) as u64;
                if area > 4000 {
                    continue;
                }
                for row in row_start..=row_end {
                    for col in col_start..=col_end {
                        let dr = row as i64 - rule.range.start_row as i64;
                        let dc = col as i64 - rule.range.start_column as i64;
                        let translated = if dr == 0 && dc == 0 {
                            formula.clone()
                        } else {
                            translate_formula_for_copy(formula, dr, dc)
                        };
                        let addr = CellAddress {
                            sheet_id: sheet_id.to_string(),
                            row,
                            column: col,
                        };
                        if evaluate_formula_predicate(model, &addr, &translated, context) {
                            hits.entry(format!("{row}:{col}"))
                                .or_default()
                                .push(rule.id.clone());
                        }
                    }
                }
            }
            oo_schema::ConditionalPredicate::ColorScale { .. } => {}
        }
    }
    hits
}

/// Rows inside the viewport whose filter predicate evaluates to false.
/// Checks materialized literal values as well as calculated formula values.
fn filtered_out_rows(
    model: &oo_schema::SpreadsheetModel,
    sheet_id: &str,
    viewport: &GridViewport,
    calculated: &std::collections::BTreeMap<crate::CellAddress, crate::CalculatedValue>,
) -> Vec<u32> {
    let Some(sheet) = model.sheets.iter().find(|sheet| sheet.id == sheet_id) else {
        return Vec::new();
    };
    let Some(filter) = sheet.metadata.auto_filter.as_ref() else {
        return Vec::new();
    };
    if filter.columns.is_empty() {
        return Vec::new();
    }
    let cell_value = |row: u32, column: u32| -> Option<Value> {
        let cell = sheet
            .cells
            .iter()
            .find(|cell| cell.row == row && cell.column == column);
        if let Some(cell) = cell {
            if cell.formula.is_some() {
                let addr = CellAddress {
                    sheet_id: sheet_id.to_string(),
                    row,
                    column,
                };
                if let Some(calc) = calculated.get(&addr) {
                    return match calc {
                        CalculatedValue::Blank => None,
                        CalculatedValue::Number(n) => {
                            serde_json::Number::from_f64(*n).map(Value::Number)
                        }
                        CalculatedValue::Text(s) => Some(Value::String(s.clone())),
                        CalculatedValue::Bool(b) => Some(Value::Bool(*b)),
                        CalculatedValue::Error { .. } => None,
                    };
                }
            }
            return cell.value.clone();
        }
        None
    };
    let mut rows = Vec::new();
    for row in viewport.start_row..viewport.end_row {
        if row < filter.range.start_row || row > filter.range.end_row {
            continue;
        }
        let excluded = filter.columns.iter().any(|column| {
            // Column value-checkbox filters keep the AutoFilter header row visible
            // so the column filter funnel remains reachable.
            if row == filter.range.start_row
                && filter.range.end_row > filter.range.start_row
                && matches!(column.predicate, oo_schema::FilterPredicate::Values(_))
            {
                return false;
            }
            match cell_value(row, column.column) {
                None => true,
                Some(ref value) => !filter_predicate_matches(&column.predicate, value),
            }
        });
        if excluded {
            rows.push(row);
        }
    }
    rows
}

fn filter_predicate_matches(
    predicate: &oo_schema::FilterPredicate,
    value: &serde_json::Value,
) -> bool {
    use oo_schema::FilterPredicate;
    // JSON distinguishes 10 from 10.0, while formula results are always f64.
    let equal = |expected: &Value| match (expected.as_f64(), value.as_f64()) {
        (Some(a), Some(b)) => a == b,
        _ => expected == value,
    };
    match predicate {
        FilterPredicate::Values(allowed) => allowed.iter().any(equal),
        FilterPredicate::Equals(expected) => equal(expected),
        FilterPredicate::Contains(needle) => value
            .as_str()
            .is_some_and(|text| text.contains(needle.as_str())),
        FilterPredicate::GreaterThan(threshold) => {
            value.as_f64().is_some_and(|number| number > *threshold)
        }
        FilterPredicate::LessThan(threshold) => {
            value.as_f64().is_some_and(|number| number < *threshold)
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::{
        CalculationMode, CellModel, ConditionalFormatRule, ConditionalPredicate, FilterColumn,
        FilterPredicate, FilterSpec, GridRange, SheetModel,
    };

    fn workbook() -> SpreadsheetModel {
        let mut model = SpreadsheetModel::default();
        model.metadata.calculation_mode = CalculationMode::Manual;
        model.sheets.push(SheetModel {
            id: "main".into(),
            name: "Main".into(),
            cells: vec![
                CellModel {
                    value: Some(json!(5)),
                    ..Default::default()
                },
                CellModel {
                    column: 1,
                    formula: Some("=A1*2".into()),
                    ..Default::default()
                },
                CellModel {
                    column: 2,
                    formula: Some("=B1+1".into()),
                    ..Default::default()
                },
                CellModel {
                    column: 3,
                    formula: Some("=1/(A1-5)".into()),
                    ..Default::default()
                },
            ],
            ..Default::default()
        });
        model.sheets.push(SheetModel {
            id: "other".into(),
            name: "Other".into(),
            cells: vec![CellModel {
                formula: Some("=Main!B1+2".into()),
                ..Default::default()
            }],
            ..Default::default()
        });
        model
    }

    fn window(start_column: u32, end_column: u32) -> GridViewport {
        GridViewport {
            start_row: 0,
            end_row: 1,
            start_column,
            end_column,
        }
    }

    #[test]
    fn manual_results_survive_edits_until_refresh_without_writing_back() {
        let mut model = workbook();
        let first = ManualGrid::capture(model.clone(), None).unwrap();
        model.sheets[0].cells[0].value = Some(json!(8));
        model.sheets[0].cells[2].formula = Some("=B1+7".into());
        let edited = ManualGrid::capture(model.clone(), Some(&first)).unwrap();
        let view = edited.project("main", window(0, 4)).unwrap();
        assert_eq!(view["values"]["0:0"]["value"], 8.0);
        assert_eq!(view["values"]["0:1"]["value"], 10.0);
        assert_eq!(view["values"]["0:2"]["value"], 17.0);
        assert_eq!(view["values"]["0:3"]["type"], "error");
        assert_eq!(
            edited.project("other", window(0, 1)).unwrap()["values"]["0:0"]["value"],
            12.0
        );
        assert_eq!(edited.model, model);
        let fresh = ManualGrid::capture(model.clone(), None).unwrap();
        let recalculated = fresh.project("main", window(0, 4)).unwrap();
        assert_eq!(recalculated["values"]["0:2"]["value"], 23.0);
        assert_eq!(recalculated["values"]["0:3"]["type"], "number");
        assert_eq!(
            fresh.project("other", window(0, 1)).unwrap()["values"]["0:0"]["value"],
            18.0
        );
        assert_eq!(
            recalculated,
            project_grid(&model, "main", window(0, 4)).unwrap()
        );
        assert_eq!(edited.project("main", window(0, 4)).unwrap(), view);
    }

    #[test]
    fn manual_and_live_filters_use_offscreen_formulas_and_numeric_equality() {
        let mut model = workbook();
        let range = GridRange {
            start_row: 0,
            end_row: 0,
            start_column: 0,
            end_column: 2,
        };
        model.sheets[0].metadata.auto_filter = Some(FilterSpec {
            range,
            columns: vec![FilterColumn {
                column: 1,
                predicate: FilterPredicate::Equals(json!(10)),
            }],
        });
        model.sheets[0]
            .metadata
            .conditional_formats
            .push(ConditionalFormatRule {
                id: "cf".into(),
                range: GridRange {
                    end_column: 0,
                    ..range
                },
                predicate: ConditionalPredicate::Formula("=B1=10".into()),
                style: Default::default(),
            });
        let first = ManualGrid::capture(model.clone(), None).unwrap();
        model.sheets[0].cells[0].value = Some(json!(8));
        let held = ManualGrid::capture(model.clone(), Some(&first)).unwrap();
        let manual = held.project("main", window(0, 1)).unwrap();
        assert_eq!(manual["filteredOutRows"], json!([]));
        assert_eq!(manual["conditionalStyles"]["0:0"], json!(["cf"]));
        assert!(manual["values"].get("0:1").is_none());
        let automatic = project_grid(&model, "main", window(0, 1)).unwrap();
        assert_eq!(automatic["filteredOutRows"], json!([0]));
        assert_eq!(automatic["conditionalStyles"], json!({}));
        assert!(filter_predicate_matches(
            &FilterPredicate::Values(vec![json!(10)]),
            &json!(10.0)
        ));
        assert!(!filter_predicate_matches(
            &FilterPredicate::Equals(json!("10")),
            &json!(10.0)
        ));
    }

    #[test]
    fn reentering_a_deleted_formula_does_not_revive_its_old_value() {
        let mut model = workbook();
        let first = ManualGrid::capture(model.clone(), None).unwrap();
        let formula = model.sheets[0].cells.remove(1);
        let deleted = ManualGrid::capture(model.clone(), Some(&first)).unwrap();
        model.sheets[0].cells[0].value = Some(json!(9));
        model.sheets[0].cells.insert(1, formula);
        let restored = ManualGrid::capture(model, Some(&deleted)).unwrap();
        assert_eq!(
            restored.project("main", window(1, 2)).unwrap()["values"]["0:1"]["value"],
            18.0
        );
    }
}
