//! Canonical calculated grid projection shared by HTTP and offline WASM consumers.
use crate::{calculate_targets_with_errors, CellAddress, GridViewport, SparseGridViewport};
use oo_schema::SpreadsheetModel;
use serde_json::{json, Value};

pub fn project_grid(
    model: &SpreadsheetModel,
    sheet_id: &str,
    viewport: GridViewport,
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
    let targets: Vec<CellAddress> = projection
        .cells
        .iter()
        .map(|cell| cell.address.clone())
        .collect();
    let calculated =
        calculate_targets_with_errors(model, &targets).map_err(|error| error.to_string())?;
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
        "conditionalStyles": conditional_format_hits(model, sheet_id, &viewport, &calculated.values),
        "filteredOutRows": filtered_out_rows(model, sheet_id, &viewport),
    }))
}

/// Evaluates `CellIs` conditional format rules against the calculated values
/// of one viewport. `Formula` and `ColorScale` predicates are skipped: they
/// need the calculator's full grammar and a color interpolation contract that
/// the projection does not own yet; a skipped rule never reports a false hit.
fn conditional_format_hits(
    model: &oo_schema::SpreadsheetModel,
    sheet_id: &str,
    viewport: &GridViewport,
    calculated: &std::collections::BTreeMap<crate::CellAddress, crate::CalculatedValue>,
) -> std::collections::BTreeMap<String, Vec<String>> {
    let Some(sheet) = model.sheets.iter().find(|sheet| sheet.id == sheet_id) else {
        return Default::default();
    };
    if sheet.metadata.conditional_formats.is_empty() {
        return Default::default();
    }
    let mut hits: std::collections::BTreeMap<String, Vec<String>> = Default::default();
    for (address, value) in calculated {
        if address.sheet_id != sheet_id || !viewport.contains(address.row, address.column) {
            continue;
        }
        let crate::CalculatedValue::Number(number) = *value else {
            continue;
        };
        for rule in &sheet.metadata.conditional_formats {
            if !(address.row >= rule.range.start_row
                && address.row <= rule.range.end_row
                && address.column >= rule.range.start_column
                && address.column <= rule.range.end_column)
            {
                continue;
            }
            let oo_schema::ConditionalPredicate::CellIs {
                operator,
                value: operand,
            } = &rule.predicate
            else {
                continue;
            };
            let Some(operand) = operand.as_f64() else {
                continue;
            };
            let hit = match operator {
                oo_schema::ComparisonOperator::Equal => number == operand,
                oo_schema::ComparisonOperator::NotEqual => number != operand,
                oo_schema::ComparisonOperator::GreaterThan => number > operand,
                oo_schema::ComparisonOperator::GreaterThanOrEqual => number >= operand,
                oo_schema::ComparisonOperator::LessThan => number < operand,
                oo_schema::ComparisonOperator::LessThanOrEqual => number <= operand,
            };
            if hit {
                hits.entry(format!("{}:{}", address.row, address.column))
                    .or_default()
                    .push(rule.id.clone());
            }
        }
    }
    hits
}

/// Rows inside the viewport whose filter predicate evaluates to false. Only
/// `Equals`/`Contains`/numeric predicates over materialized cells are judged;
/// rows without a cell in a filtered column count as not matching, so an
/// empty sheet reports every row as filtered out only when a predicate exists.
fn filtered_out_rows(
    model: &oo_schema::SpreadsheetModel,
    sheet_id: &str,
    viewport: &GridViewport,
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
    let cell_value = |row: u32, column: u32| -> Option<&serde_json::Value> {
        sheet
            .cells
            .iter()
            .find(|cell| cell.row == row && cell.column == column)
            .and_then(|cell| cell.value.as_ref())
    };
    let mut rows = Vec::new();
    for row in viewport.start_row..viewport.end_row {
        if row < filter.range.start_row || row > filter.range.end_row {
            continue;
        }
        let excluded = filter
            .columns
            .iter()
            .any(|column| match cell_value(row, column.column) {
                None => true,
                Some(value) => !filter_predicate_matches(&column.predicate, value),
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
    match predicate {
        FilterPredicate::Values(allowed) => allowed.contains(value),
        FilterPredicate::Equals(expected) => value == expected,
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
