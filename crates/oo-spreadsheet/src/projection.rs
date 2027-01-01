//! Canonical calculated grid projection shared by HTTP and offline WASM consumers.
use crate::{
    calculation::{calculate_targets_using, predicate_calculator, CalculationContext},
    translate_formula_for_copy, CalculatedValue, CellAddress, GridViewport, SparseGridViewport,
};
use oo_schema::SpreadsheetModel;
use serde_json::{json, Value};

/// Resolve only the opened cell's range-backed lists, from the same visible
/// snapshot and evaluator used for data validation. No options are persisted.
pub fn validation_options(
    model: &SpreadsheetModel,
    sheet_id: &str,
    row: u32,
    column: u32,
) -> Result<std::collections::BTreeMap<String, Vec<String>>, String> {
    let sheet = model
        .sheets
        .iter()
        .find(|s| s.id == sheet_id)
        .ok_or("工作表不存在")?;
    let mut result = std::collections::BTreeMap::new();
    let mut calculator = crate::calculation::Calculator::new(model).map_err(|e| e.to_string())?;
    for rule in &sheet.metadata.data_validations {
        if !crate::inside_range(row, column, rule.range) {
            continue;
        }
        if let oo_schema::DataValidationKind::ListRange(reference) = &rule.kind {
            let origin = CellAddress {
                sheet_id: sheet_id.to_owned(),
                row: rule.range.start_row,
                column: rule.range.start_column,
            };
            let target = CellAddress {
                sheet_id: sheet_id.to_owned(),
                row,
                column,
            };
            let items = calculator
                .list_source(&origin, &target, reference)
                .map_err(|e| e.to_string())?
                .map(|source| calculator.list_values(&source))
                .unwrap_or_default();
            result.insert(rule.id.clone(), items);
        }
    }
    Ok(result)
}

/// Preview a draft using the same evaluator as opening and submitting the list.
pub fn validation_preview(
    model: &SpreadsheetModel,
    sheet_id: &str,
    row: u32,
    column: u32,
    reference: &str,
) -> Result<Value, String> {
    if !model.sheets.iter().any(|s| s.id == sheet_id) {
        return Err("工作表不存在".into());
    }
    let mut calc = crate::calculation::Calculator::new(model).map_err(|e| e.to_string())?;
    let origin = CellAddress {
        sheet_id: sheet_id.to_owned(),
        row,
        column,
    };
    let Some(source) = calc
        .list_source(&origin, &origin, reference)
        .map_err(|_| "找不到有效来源，请检查工作表、区域或名称，并避免引用自身。".to_string())?
    else {
        return Ok(json!({"sheetName":null,"options":[]}));
    };
    let options = calc.list_values(&source);
    Ok(json!({"sheetName":calc.list_sheet_name(&source),"options":options}))
}

pub fn project_grid(
    model: &SpreadsheetModel,
    sheet_id: &str,
    viewport: GridViewport,
) -> Result<Value, String> {
    let ctx = crate::calculation::spill::local(model);
    project_grid_using(model, sheet_id, viewport, ctx.as_ref())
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
    let mut projection = SparseGridViewport::project(model, sheet_id, viewport)
        .map_err(|error| error.to_string())?;
    // Keep derived outputs sparse and viewport-local. Preserve style-only
    // cells without cloning or extending the canonical workbook.
    if let Some(ctx) = context {
        let existing = &projection.cells;
        let mut extra = Vec::new();
        for a in ctx
            .derived_cells()
            .filter(|a| a.sheet_id == sheet_id && viewport.contains(a.row, a.column))
        {
            if existing.binary_search_by(|c| c.address.cmp(a)).is_err() {
                extra.push(crate::ViewportCell {
                    address: a.clone(),
                    value: None,
                    formula: None,
                    style: None,
                    attrs: Default::default(),
                });
            }
        }
        if !extra.is_empty() {
            projection.cells.extend(extra);
            projection
                .cells
                .sort_unstable_by(|a, b| a.address.cmp(&b.address));
            projection.materialized_cell_count = projection.cells.len();
        }
    }
    let mut targets: Vec<CellAddress> = projection
        .cells
        .iter()
        .map(|cell| cell.address.clone())
        .collect();
    // A row filter applies even when the filtered column has scrolled out of
    // view. Evaluate its formulas without exposing offscreen cells in the result.
    if let Some(sheet) = model.sheets.iter().find(|sheet| sheet.id == sheet_id) {
        // Statistical rules use the complete range, including formulas
        // and spills outside this window. Never emit the offscreen values.
        let statistical: Vec<_> = sheet
            .metadata
            .conditional_formats
            .iter()
            .filter(|rule| {
                matches!(
                    rule.predicate,
                    oo_schema::ConditionalPredicate::ColorScale { .. }
                        | oo_schema::ConditionalPredicate::DataBar { .. }
                        | oo_schema::ConditionalPredicate::IconSet { .. }
                        | oo_schema::ConditionalPredicate::Top10 { .. }
                        | oo_schema::ConditionalPredicate::AboveAverage { .. }
                ) && intersects_window(rule.range, &viewport)
            })
            .map(|rule| rule.range)
            .collect();
        if !statistical.is_empty() {
            let needed = |row, col| {
                !viewport.contains(row, col)
                    && statistical
                        .iter()
                        .any(|r| crate::inside_range(row, col, *r))
            };
            for c in &sheet.cells {
                if c.formula.is_some() && needed(c.row, c.column) {
                    targets.push(CellAddress {
                        sheet_id: sheet_id.to_owned(),
                        row: c.row,
                        column: c.column,
                    });
                }
            }
            if let Some(ctx) = context {
                targets.extend(
                    ctx.derived_cells()
                        .filter(|a| a.sheet_id == sheet_id && needed(a.row, a.column))
                        .cloned(),
                );
            }
        }
        if let Some(filter) = &sheet.metadata.auto_filter {
            let hidden_columns: std::collections::HashSet<u32> = filter
                .columns
                .iter()
                .map(|rule| rule.column)
                .filter(|column| *column < viewport.start_column || *column >= viewport.end_column)
                .collect();
            if !hidden_columns.is_empty() {
                if let Some(ctx) = context {
                    targets.extend(
                        ctx.derived_cells()
                            .filter(|a| {
                                a.sheet_id == sheet_id
                                    && hidden_columns.contains(&a.column)
                                    && (viewport.start_row..viewport.end_row).contains(&a.row)
                            })
                            .cloned(),
                    );
                }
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
    let mut evaluator = None;
    let effects = conditional_format_hits(
        model,
        sheet_id,
        &viewport,
        &calculated.values,
        |a, text| {
            evaluator
                .get_or_insert_with(|| predicate_calculator(model, context))
                .as_mut()
                .is_some_and(|calc| calc.predicate(a, text))
        },
        None,
    );
    let colors = conditional_colors(model, sheet_id, &effects);
    let projected_colors: std::collections::BTreeMap<_, _> = colors
        .iter()
        .map(|(&(r, c), style)| (format!("{r}:{c}"), style))
        .collect();
    let mut result = json!({
        "sheetId": sheet_id, "startRow": viewport.start_row, "endRow": viewport.end_row,
        "startColumn": viewport.start_column, "endColumn": viewport.end_column,
        "cells": projection.cells, "cellCount": projection.materialized_cell_count,
        "sparse": projection.is_sparse(), "values": values,
        "validationWarnings": crate::validation::warnings(model, sheet_id, viewport),
        "conditionalStyles": effects.hits,
        "conditionalColors": projected_colors,
        "conditionalScaleRatios": effects.scales,
        "conditionalBars": effects.bars,
        "conditionalIcons": effects.icons,
        "filteredOutRows": filtered_out_rows(model, sheet_id, &viewport, &calculated.values,context,&colors),
    });
    if let Some(extent) = context.and_then(|ctx| ctx.extent(sheet_id)) {
        result["spillExtent"] = extent;
        if let (Some(ctx), Some(cells)) = (context, result["cells"].as_array_mut()) {
            for (data, cell) in cells.iter_mut().zip(&projection.cells) {
                if let Some(anchor) = ctx.spill_anchor(&cell.address) {
                    data["spillAnchor"] = json!({"row":anchor.row,"column":anchor.column});
                }
            }
        }
    }
    Ok(result)
}

fn intersects_window(range: oo_schema::GridRange, viewport: &GridViewport) -> bool {
    range.start_row < viewport.end_row
        && range.end_row >= viewport.start_row
        && range.start_column < viewport.end_column
        && range.end_column >= viewport.start_column
}

// Compute each range once, sorting only for inclusive percentiles.
struct VisualDistribution {
    numbers: Vec<f64>,
    sorted: bool,
    min: f64,
    max: f64,
}
impl VisualDistribution {
    fn new(
        values: impl Iterator<Item = f64>,
        points: impl IntoIterator<Item = oo_schema::ConditionalThreshold>,
    ) -> Option<Self> {
        let keep = points
            .into_iter()
            .any(|t| matches!(t, oo_schema::ConditionalThreshold::Percentile(_)));
        let mut numbers = Vec::new();
        let (mut min, mut max) = (f64::INFINITY, f64::NEG_INFINITY);
        for n in values.filter(|n| n.is_finite()) {
            min = min.min(n);
            max = max.max(n);
            if keep {
                numbers.push(n);
            }
        }
        (min <= max).then_some(Self {
            numbers,
            sorted: false,
            min,
            max,
        })
    }
    fn resolve(&mut self, point: oo_schema::ConditionalThreshold) -> f64 {
        use oo_schema::ConditionalThreshold::*;
        let lerp = |x: f64, y: f64, t: f64| x * (1. - t) + y * t;
        match point {
            Min => self.min,
            Max => self.max,
            Num(n) => n,
            Percent(p) => lerp(self.min, self.max, p / 100.),
            Percentile(p) => {
                if !self.sorted {
                    self.numbers.sort_unstable_by(f64::total_cmp);
                    self.sorted = true;
                }
                let at = p.clamp(0., 100.) / 100. * (self.numbers.len() - 1) as f64;
                lerp(
                    self.numbers[at.floor() as usize],
                    self.numbers[at.ceil() as usize],
                    at.fract(),
                )
            }
        }
    }
}

fn scale_ratio(n: f64, lo: f64, hi: f64) -> f64 {
    if n < lo {
        return 0.;
    }
    if n > hi {
        return 1.;
    }
    if lo == hi {
        return 0.5;
    }
    if (hi - lo).is_infinite() {
        return (n * 0.5 - lo * 0.5) / (hi * 0.5 - lo * 0.5);
    }
    (n - lo) / (hi - lo)
}

enum ConditionalStatistic {
    Scale(f64, f64, Option<f64>),
    Bar(f64, f64, u8, u8),
    Icons(Vec<(f64, bool)>, bool),
    Limit {
        threshold: f64,
        above: bool,
        equal: bool,
    },
}

impl ConditionalStatistic {
    fn for_values(
        predicate: &oo_schema::ConditionalPredicate,
        values: impl Iterator<Item = f64>,
    ) -> Option<Self> {
        match *predicate {
            oo_schema::ConditionalPredicate::ColorScale {
                low,
                high,
                ref middle,
                ..
            } => {
                use oo_schema::ConditionalThreshold::*;
                let mut data = VisualDistribution::new(
                    values,
                    [low, high, middle.as_ref().map(|m| m.threshold)]
                        .into_iter()
                        .flatten(),
                )?;
                let lo = data.resolve(low.unwrap_or(Min));
                let hi = data.resolve(high.unwrap_or(Max));
                let mid = middle
                    .as_ref()
                    .map(|p| data.resolve(p.threshold).clamp(lo.min(hi), hi.max(lo)));
                (lo <= hi).then_some(Self::Scale(lo, hi, mid))
            }
            oo_schema::ConditionalPredicate::DataBar {
                low,
                high,
                min_length,
                max_length,
                ..
            } => {
                let mut data = VisualDistribution::new(values, [low, high])?;
                let (lo, hi) = (data.resolve(low), data.resolve(high));
                (lo <= hi).then_some(Self::Bar(lo, hi, min_length, max_length))
            }
            oo_schema::ConditionalPredicate::IconSet {
                ref thresholds,
                reverse,
                ..
            } => {
                let mut data = VisualDistribution::new(
                    values,
                    thresholds.iter().skip(1).map(|t| t.threshold),
                )?;
                let cuts = thresholds
                    .iter()
                    .skip(1)
                    .map(|t| (data.resolve(t.threshold), t.exclusive))
                    .collect();
                Some(Self::Icons(cuts, reverse))
            }
            oo_schema::ConditionalPredicate::Top10 {
                rank,
                bottom,
                percent,
            } => {
                let mut data: Vec<_> = values.collect();
                if data.is_empty() || rank == 0 {
                    return None;
                }
                let count = if percent {
                    (data.len() * rank as usize / 100).max(1)
                } else {
                    rank as usize
                }
                .min(data.len());
                let index = if bottom {
                    count - 1
                } else {
                    data.len() - count
                };
                let (_, threshold, _) = data.select_nth_unstable_by(index, f64::total_cmp);
                Some(Self::Limit {
                    threshold: *threshold,
                    above: !bottom,
                    equal: true,
                })
            }
            oo_schema::ConditionalPredicate::AboveAverage {
                above,
                equal,
                deviations,
            } => {
                let (mut count, mut mean, mut m2) = (0.0, 0.0, 0.0);
                for value in values {
                    count += 1.0;
                    let delta = value - mean;
                    mean += delta / count;
                    m2 += delta * (value - mean);
                }
                if count == 0.0 {
                    return None;
                }
                let offset = f64::from(deviations) * (m2 / count).sqrt();
                let threshold = if above { mean + offset } else { mean - offset };
                Some(Self::Limit {
                    threshold,
                    above,
                    equal,
                })
            }
            _ => None,
        }
    }
}

#[derive(Default)]
struct ConditionalEffects {
    hits: std::collections::BTreeMap<String, Vec<String>>,
    scales: std::collections::BTreeMap<String, f64>,
    bars: std::collections::BTreeMap<String, f64>,
    icons: std::collections::BTreeMap<String, usize>,
}

fn conditional_format_hits(
    model: &oo_schema::SpreadsheetModel,
    sheet_id: &str,
    viewport: &GridViewport,
    calculated: &std::collections::BTreeMap<crate::CellAddress, crate::CalculatedValue>,
    mut predicate: impl FnMut(&CellAddress, &str) -> bool,
    occupied: Option<&[u32]>,
) -> ConditionalEffects {
    let Some(sheet) = model.sheets.iter().find(|sheet| sheet.id == sheet_id) else {
        return Default::default();
    };
    if sheet.metadata.conditional_formats.is_empty() {
        return Default::default();
    }
    let mut effects = ConditionalEffects::default();
    let mut stopped = std::collections::HashSet::new();
    for rule in &sheet.metadata.conditional_formats {
        if !intersects_window(rule.range, viewport) {
            continue;
        }
        let mut matched = Vec::new();
        let mut record = |row, col| {
            effects
                .hits
                .entry(format!("{row}:{col}"))
                .or_default()
                .push(rule.id.clone());
            if rule.stop_if_true {
                matched.push((row, col));
            }
        };
        match &rule.predicate {
            oo_schema::ConditionalPredicate::CellIs {
                operator,
                value: operand,
            } => {
                for (address, value) in calculated {
                    if stopped.contains(&(address.row, address.column))
                        || address.sheet_id != sheet_id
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
                        (CalculatedValue::Bool(value), _, _) if operand.is_boolean() => {
                            match operator {
                                oo_schema::ComparisonOperator::Equal => {
                                    operand.as_bool() == Some(*value)
                                }
                                oo_schema::ComparisonOperator::NotEqual => {
                                    operand.as_bool() != Some(*value)
                                }
                                _ => false,
                            }
                        }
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
                        record(address.row, address.column);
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
                let rows: Box<dyn Iterator<Item = u32> + '_> = match occupied {
                    Some(ids) => Box::new(
                        ids.iter()
                            .copied()
                            .filter(|r| (row_start..=row_end).contains(r)),
                    ),
                    None => Box::new(row_start..=row_end),
                };
                for row in rows {
                    for col in col_start..=col_end {
                        if stopped.contains(&(row, col)) {
                            continue;
                        }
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
                        if predicate(&addr, &translated) {
                            record(row, col);
                        }
                    }
                }
            }
            oo_schema::ConditionalPredicate::ColorScale { .. }
            | oo_schema::ConditionalPredicate::DataBar { .. }
            | oo_schema::ConditionalPredicate::IconSet { .. }
            | oo_schema::ConditionalPredicate::Top10 { .. }
            | oo_schema::ConditionalPredicate::AboveAverage { .. } => {
                let inside = |r, c| crate::inside_range(r, c, rule.range);
                // Stored numeric literals outside the projected window are
                // absent from calculated. Avoid counting any in-window value twice.
                let numbers = calculated.iter().filter_map(|(a, value)| match value {
                    CalculatedValue::Number(n)
                        if a.sheet_id == sheet_id && inside(a.row, a.column) =>
                    {
                        Some((a, *n))
                    }
                    _ => None,
                });
                let mut lookup = CellAddress {
                    sheet_id: sheet_id.to_owned(),
                    row: 0,
                    column: 0,
                };
                let literals = sheet
                    .cells
                    .iter()
                    .filter(|c| {
                        c.formula.is_none()
                            && inside(c.row, c.column)
                            && !viewport.contains(c.row, c.column)
                    })
                    .filter_map(|c| {
                        let n = c.value.as_ref()?.as_f64()?;
                        lookup.row = c.row;
                        lookup.column = c.column;
                        (!calculated.contains_key(&lookup)).then_some(n)
                    });
                let values = literals.chain(numbers.clone().map(|(_, v)| v));
                let Some(stat) = ConditionalStatistic::for_values(&rule.predicate, values) else {
                    continue;
                };
                for (a, n) in numbers {
                    if !viewport.contains(a.row, a.column) || stopped.contains(&(a.row, a.column)) {
                        continue;
                    }
                    match stat {
                        ConditionalStatistic::Scale(min, max, mid) => {
                            let ratio = match mid {
                                Some(m) if n == m => 0.5,
                                Some(m) if n < m => 0.5 * scale_ratio(n, min, m),
                                Some(m) => 0.5 + 0.5 * scale_ratio(n, m, max),
                                None => scale_ratio(n, min, max),
                            };
                            effects
                                .scales
                                .entry(format!("{}:{}", a.row, a.column))
                                .or_insert(ratio);
                        }
                        ConditionalStatistic::Bar(min, max, short, long) => {
                            let length = f64::from(short)
                                + scale_ratio(n, min, max) * (f64::from(long) - f64::from(short));
                            effects
                                .bars
                                .entry(format!("{}:{}", a.row, a.column))
                                .or_insert(length / 100.);
                        }
                        ConditionalStatistic::Icons(ref cuts, reverse) => {
                            let bucket = cuts
                                .iter()
                                .rposition(|&(cut, strict)| n > cut || (!strict && n == cut))
                                .map_or(0, |i| i + 1);
                            effects
                                .icons
                                .entry(format!("{}:{}", a.row, a.column))
                                .or_insert(if reverse { cuts.len() - bucket } else { bucket });
                        }
                        ConditionalStatistic::Limit {
                            threshold,
                            above,
                            equal,
                        } => {
                            let matches = if above { n > threshold } else { n < threshold };
                            if !(matches || (equal && n == threshold)) {
                                continue;
                            }
                        }
                    }
                    record(a.row, a.column);
                }
            }
        }
        stopped.extend(matched);
    }
    effects
}

/// Optional display colors and icons supplied to `filtered_intervals_with_styles`.
#[derive(Debug, Clone, Default, PartialEq, Eq, serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FilterCellStyle {
    pub fill_color: Option<String>,
    pub font_color: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub icon: Option<oo_schema::ConditionalIcon>,
}

pub(super) type ColorMap = std::collections::HashMap<(u32, u32), FilterCellStyle>;

impl FilterCellStyle {
    pub(super) fn manual(style: &oo_schema::CellStyle) -> Self {
        Self {
            fill_color: style.fill.as_ref().and_then(|f| f.background.clone()),
            font_color: style.font.as_ref().and_then(|f| f.color.clone()),
            icon: None,
        }
    }
    pub(super) fn overlay(&mut self, other: Self) {
        if other.icon.is_some() {
            self.icon = other.icon;
        }
        if other.fill_color.is_some() {
            self.fill_color = other.fill_color;
        }
        if other.font_color.is_some() {
            self.font_color = other.font_color;
        }
    }
}

fn scale_color(min: &str, max: &str, t: f64) -> Option<String> {
    let rgb = |s: &str| {
        let s = s.strip_prefix('#').unwrap_or(s);
        if !s.is_ascii() {
            return None;
        }
        let width = match s.len() {
            3 => 1,
            6 => 2,
            _ => return None,
        };
        let component = |i: usize| {
            u8::from_str_radix(&s[i * width..(i + 1) * width], 16)
                .ok()
                .map(|v| if width == 1 { v * 17 } else { v })
        };
        Some([component(0)?, component(1)?, component(2)?])
    };
    let (a, b) = (rgb(min)?, rgb(max)?);
    let mix = |i: usize| {
        (f64::from(a[i]) + (f64::from(b[i]) - f64::from(a[i])) * t.clamp(0., 1.)).round() as u8
    };
    Some(format!("#{:02x}{:02x}{:02x}", mix(0), mix(1), mix(2)))
}

// Resolve fill and font independently, in the already evaluated priority order.
// Bars and icons are separate layers. Selection tint and automatic text
// contrast are presentation details, never sortable colors.
fn conditional_colors(
    model: &SpreadsheetModel,
    id: &str,
    effects: &ConditionalEffects,
) -> ColorMap {
    use oo_schema::ConditionalPredicate::*;
    let mut colors = ColorMap::new();
    if effects.hits.is_empty() {
        return colors;
    }
    let Some(sheet) = model.sheets.iter().find(|s| s.id == id) else {
        return colors;
    };
    let rules: std::collections::HashMap<_, _> = sheet
        .metadata
        .conditional_formats
        .iter()
        .map(|r| (&r.id, r))
        .collect();
    for (key, hits) in &effects.hits {
        let mut style = FilterCellStyle::default();
        for hit in hits {
            let Some(rule) = rules.get(hit) else { continue };
            match &rule.predicate {
                DataBar { .. } => continue,
                IconSet { icons, .. } => {
                    if style.icon.is_none() {
                        style.icon = effects.icons.get(key).map(|i| oo_schema::ConditionalIcon {
                            icons: icons.clone(),
                            index: *i as u8,
                        });
                    }
                }
                ColorScale {
                    min, max, middle, ..
                } => {
                    if style.fill_color.is_none() {
                        if let Some(&t) = effects.scales.get(key) {
                            style.fill_color = match middle {
                                None => scale_color(min, max, t),
                                Some(mid) if t <= 0.5 => scale_color(min, &mid.color, 2. * t),
                                Some(mid) => scale_color(&mid.color, max, 2. * t - 1.),
                            };
                        }
                    }
                }
                _ => {
                    if style.fill_color.is_none() {
                        style.fill_color = rule
                            .style
                            .fill
                            .as_ref()
                            .and_then(|f| f.background.as_ref().or(f.foreground.as_ref()))
                            .cloned();
                    }
                    if style.font_color.is_none() {
                        style.font_color = rule.style.font.as_ref().and_then(|f| f.color.clone());
                    }
                }
            }
            if style.fill_color.is_some() && style.font_color.is_some() && style.icon.is_some() {
                break;
            }
        }
        if style.fill_color.is_some() || style.font_color.is_some() || style.icon.is_some() {
            if let Some((r, c)) = key
                .split_once(':')
                .and_then(|(r, c)| Some((r.parse().ok()?, c.parse().ok()?)))
            {
                colors.insert((r, c), style);
            }
        }
    }
    colors
}

pub(super) fn color_filter(c: &oo_schema::FilterColumn) -> bool {
    matches!(
        c.predicate,
        oo_schema::FilterPredicate::FillColor(_)
            | oo_schema::FilterPredicate::FontColor(_)
            | oo_schema::FilterPredicate::Icon(_)
    )
}

pub(super) fn merge_colors(styles: &mut Vec<(u32, u32, FilterCellStyle)>, mut colors: ColorMap) {
    if colors.is_empty() {
        return;
    }
    for (r, c, s) in styles.iter_mut() {
        if let Some(other) = colors.remove(&(*r, *c)) {
            s.overlay(other);
        }
    }
    styles.extend(colors.into_iter().map(|((r, c), s)| (r, c, s)));
}

// Project a single key column without recursing through the viewport filter.
// Use the caller's calculator to respect manual results and detect volatile
// dependencies, including references made by a formatting formula.
pub(super) fn column_colors(
    model: &SpreadsheetModel,
    id: &str,
    calc: &mut crate::calculation::Calculator<'_>,
    column: u32,
    start_row: u32,
    end_row: u32,
    occupied: Option<&[u32]>,
) -> ColorMap {
    let Some(sheet) = model.sheets.iter().find(|s| s.id == id) else {
        return Default::default();
    };
    let window = GridViewport {
        start_row,
        end_row,
        start_column: column,
        end_column: column + 1,
    };
    let matching: Vec<_> = sheet
        .metadata
        .conditional_formats
        .iter()
        .filter(|r| intersects_window(r.range, &window))
        .collect();
    if matching.is_empty() {
        return Default::default();
    }
    let needed = |r, c| {
        matching.iter().any(|rule| {
            crate::inside_range(r, c, rule.range)
                && match rule.predicate {
                    oo_schema::ConditionalPredicate::Formula(_) => false,
                    oo_schema::ConditionalPredicate::CellIs { .. } => window.contains(r, c),
                    _ => true,
                }
        })
    };
    let mut values = std::collections::BTreeMap::new();
    let ctx = calc.context;
    let mut resolve = |addr: CellAddress| {
        if let Ok(value) = calc.evaluate_cell(&addr) {
            values.insert(addr, value);
        }
    };
    for c in &sheet.cells {
        if (c.formula.is_some() || window.contains(c.row, c.column)) && needed(c.row, c.column) {
            resolve(CellAddress {
                sheet_id: id.to_owned(),
                row: c.row,
                column: c.column,
            });
        }
    }
    if let Some(ctx) = ctx {
        for a in ctx
            .derived_cells()
            .filter(|a| a.sheet_id == id && needed(a.row, a.column))
        {
            resolve(a.clone());
        }
    }
    let effects = conditional_format_hits(
        model,
        id,
        &window,
        &values,
        |a, text| calc.predicate(a, text),
        occupied,
    );
    conditional_colors(model, id, &effects)
}

/// Rows inside the viewport whose filter predicate evaluates to false.
/// Checks materialized literal values as well as calculated formula values.
/// Half-open runs keep a million missing cells cheap. Both the viewport and
/// private view use the same matching rules, with values from their own scope.
pub fn filtered_intervals(
    filter: &oo_schema::FilterSpec,
    cells: impl IntoIterator<Item = (u32, u32, Value)>,
) -> Vec<[u32; 2]> {
    filtered_intervals_with_styles(filter, cells, std::iter::empty())
}

/// Same as [`filtered_intervals`], plus optional cell fill/font color metadata
/// for `FillColor` and `FontColor` predicates.
pub fn filtered_intervals_with_styles(
    filter: &oo_schema::FilterSpec,
    cells: impl IntoIterator<Item = (u32, u32, Value)>,
    styles: impl IntoIterator<Item = (u32, u32, FilterCellStyle)>,
) -> Vec<[u32; 2]> {
    use oo_schema::FilterPredicate;
    use std::collections::{BTreeMap, HashMap, HashSet};
    let start = filter.range.start_row;
    let end = filter.range.end_row.saturating_add(1);
    if filter.columns.is_empty() || start >= end {
        return Vec::new();
    }
    let rules: HashMap<_, _> = filter
        .columns
        .iter()
        .map(|c| {
            let values = match &c.predicate {
                FilterPredicate::Values(values) => Some(
                    values
                        .iter()
                        .cloned()
                        .map(filter_key)
                        .collect::<HashSet<_>>(),
                ),
                _ => None,
            };
            (c.column, (&c.predicate, values))
        })
        .collect();
    let mut by_row = BTreeMap::<u32, HashMap<u32, (Value, FilterCellStyle)>>::new();
    by_row.entry(start).or_default();
    for (row, col, value) in cells {
        if (start..end).contains(&row) && rules.contains_key(&col) {
            by_row.entry(row).or_default().entry(col).or_default().0 = value;
        }
    }
    for (row, col, style) in styles {
        if (start..end).contains(&row) && rules.contains_key(&col) {
            by_row.entry(row).or_default().entry(col).or_default().1 = style;
        }
    }
    let empty_style = FilterCellStyle::default();
    let excluded = |row: u32, entries: &HashMap<u32, (Value, FilterCellStyle)>| {
        // Header row always stays visible for ALL predicates when the filter
        // spans more than one row, so condition/color filters never hide row 0
        // or the filter trigger button.
        if row == start && start < filter.range.end_row {
            return false;
        }
        rules.iter().any(|(col, (predicate, allowed))| {
            let (value, style) = entries
                .get(col)
                .map_or((&Value::Null, &empty_style), |(v, s)| (v, s));
            match allowed {
                Some(keys) => !keys.contains(&filter_key(value.clone())),
                None => !filter_predicate_matches_with_style(predicate, value, style),
            }
        })
    };
    let skip_blank = excluded(end, &HashMap::new());
    let mut runs: Vec<[u32; 2]> = vec![];
    let mut append = |from, to| {
        if from >= to {
            return;
        }
        if let Some(last) = runs.last_mut().filter(|r| r[1] == from) {
            last[1] = to;
        } else {
            runs.push([from, to]);
        }
    };
    let mut next = start;
    for (row, entries) in by_row {
        if skip_blank {
            append(next, row);
        }
        if excluded(row, &entries) {
            append(row, row + 1);
        }
        next = row + 1;
    }
    if skip_blank {
        append(next, end);
    }
    runs
}

fn filter_key(value: Value) -> Value {
    match value {
        Value::Number(ref n) => n.as_f64().map_or(value, |v| json!(v)),
        Value::String(ref s) if s.is_empty() => Value::Null,
        _ => value,
    }
}

fn filtered_out_rows(
    model: &SpreadsheetModel,
    sheet_id: &str,
    viewport: &GridViewport,
    calculated: &std::collections::BTreeMap<crate::CellAddress, crate::CalculatedValue>,
    context: Option<&CalculationContext>,
    colors: &ColorMap,
) -> Vec<u32> {
    let Some(sheet) = model.sheets.iter().find(|sheet| sheet.id == sheet_id) else {
        return vec![];
    };
    let Some(filter) = sheet
        .metadata
        .auto_filter
        .as_ref()
        .filter(|f| !f.columns.is_empty())
    else {
        return vec![];
    };
    let columns: std::collections::HashSet<_> = filter.columns.iter().map(|c| c.column).collect();
    let mut cells = Vec::new();
    let mut styles = Vec::new();
    let mut derived = std::collections::HashSet::new();
    if let Some(ctx) = context {
        for a in ctx.derived_cells().filter(|a| {
            a.sheet_id == sheet_id
                && columns.contains(&a.column)
                && (viewport.start_row..viewport.end_row).contains(&a.row)
        }) {
            if let Some(value) = calculated.get(a) {
                derived.insert((a.row, a.column));
                cells.push((
                    a.row,
                    a.column,
                    crate::export::static_value(value.clone()).unwrap_or_default(),
                ));
            }
        }
    }
    for c in sheet.cells.iter().filter(|c| {
        (viewport.start_row..viewport.end_row).contains(&c.row) && columns.contains(&c.column)
    }) {
        let value = if c.formula.is_some() {
            match calculated.get(&CellAddress {
                sheet_id: sheet_id.to_owned(),
                row: c.row,
                column: c.column,
            }) {
                Some(CalculatedValue::Number(n)) => json!(n),
                Some(CalculatedValue::Text(s)) => json!(s),
                Some(CalculatedValue::Bool(b)) => json!(b),
                _ => Value::Null,
            }
        } else {
            c.value.clone().unwrap_or_default()
        };
        if !derived.contains(&(c.row, c.column)) {
            cells.push((c.row, c.column, value));
        }
        if let Some(style) = &c.style {
            styles.push((c.row, c.column, FilterCellStyle::manual(style)));
        }
    }
    let mut effective = ColorMap::new();
    for column in filter.columns.iter().filter(|c| color_filter(c)) {
        let c = column.column;
        if (viewport.start_column..viewport.end_column).contains(&c) {
            effective.extend(
                colors
                    .iter()
                    .filter(|((_, col), _)| *col == c)
                    .map(|(&point, s)| (point, s.clone())),
            );
        } else if let Some(mut calc) = predicate_calculator(model, context) {
            effective.extend(column_colors(
                model,
                sheet_id,
                &mut calc,
                c,
                viewport.start_row,
                viewport.end_row,
                None,
            ));
        }
    }
    merge_colors(&mut styles, effective);
    filtered_intervals_with_styles(filter, cells, styles)
        .into_iter()
        .flat_map(|[from, to]| from.max(viewport.start_row)..to.min(viewport.end_row))
        .collect()
}

fn is_blank_value(value: &Value) -> bool {
    value.is_null() || value.as_str() == Some("")
}

fn text_representation(value: &Value) -> Option<std::borrow::Cow<'_, str>> {
    match value {
        Value::String(s) if !s.is_empty() => Some(std::borrow::Cow::Borrowed(s.as_str())),
        Value::Number(n) => n.as_f64().map(|v| {
            let v = if v == 0.0 { 0.0 } else { v };
            if v.fract() == 0.0 && v.abs() < 1e15 {
                std::borrow::Cow::Owned(format!("{}", v as i64))
            } else {
                std::borrow::Cow::Owned(v.to_string())
            }
        }),
        Value::Bool(b) => Some(std::borrow::Cow::Borrowed(if *b {
            "TRUE"
        } else {
            "FALSE"
        })),
        _ => None,
    }
}

fn normalize_opt_color(raw: Option<&str>) -> Option<String> {
    raw.map(crate::sort::normalized_color)
        .filter(|s| !s.is_empty())
}

#[cfg_attr(not(test), allow(dead_code))]
fn filter_predicate_matches(
    predicate: &oo_schema::FilterPredicate,
    value: &serde_json::Value,
) -> bool {
    filter_predicate_matches_with_style(predicate, value, &FilterCellStyle::default())
}

fn filter_predicate_matches_with_style(
    predicate: &oo_schema::FilterPredicate,
    value: &serde_json::Value,
    style: &FilterCellStyle,
) -> bool {
    use oo_schema::FilterPredicate;
    // JSON distinguishes 10 from 10.0, while formula results are always f64.
    let equal = |expected: &Value| {
        if is_blank_value(expected) {
            return is_blank_value(value);
        }
        match (expected.as_f64(), value.as_f64()) {
            (Some(a), Some(b)) => a == b,
            _ => expected == value,
        }
    };
    match predicate {
        FilterPredicate::Values(allowed) => allowed.iter().any(equal),
        FilterPredicate::Equals(expected) => equal(expected),
        FilterPredicate::NotEquals(expected) => !equal(expected),
        FilterPredicate::Contains(needle) => {
            if needle.is_empty() {
                !is_blank_value(value)
            } else {
                let needle_lower = needle.to_lowercase();
                text_representation(value)
                    .is_some_and(|text| text.to_lowercase().contains(&needle_lower))
            }
        }
        FilterPredicate::NotContains(needle) => {
            if needle.is_empty() {
                is_blank_value(value)
            } else {
                let needle_lower = needle.to_lowercase();
                !text_representation(value)
                    .is_some_and(|text| text.to_lowercase().contains(&needle_lower))
            }
        }
        FilterPredicate::StartsWith(prefix) => {
            let prefix_lower = prefix.to_lowercase();
            text_representation(value)
                .is_some_and(|text| text.to_lowercase().starts_with(&prefix_lower))
        }
        FilterPredicate::EndsWith(suffix) => {
            let suffix_lower = suffix.to_lowercase();
            text_representation(value)
                .is_some_and(|text| text.to_lowercase().ends_with(&suffix_lower))
        }
        FilterPredicate::GreaterThan(threshold) => {
            value.as_f64().is_some_and(|number| number > *threshold)
        }
        FilterPredicate::GreaterThanOrEqual(threshold) => {
            value.as_f64().is_some_and(|number| number >= *threshold)
        }
        FilterPredicate::LessThan(threshold) => {
            value.as_f64().is_some_and(|number| number < *threshold)
        }
        FilterPredicate::LessThanOrEqual(threshold) => {
            value.as_f64().is_some_and(|number| number <= *threshold)
        }
        FilterPredicate::Between { min, max } => {
            let (lo, hi) = if min <= max {
                (*min, *max)
            } else {
                (*max, *min)
            };
            value
                .as_f64()
                .is_some_and(|number| number >= lo && number <= hi)
        }
        FilterPredicate::IsBlank => is_blank_value(value),
        FilterPredicate::IsNotBlank => !is_blank_value(value),
        FilterPredicate::Icon(target) => style.icon.as_ref() == target.as_ref(),
        FilterPredicate::FillColor(target) => {
            normalize_opt_color(style.fill_color.as_deref())
                == normalize_opt_color(target.as_deref())
        }
        FilterPredicate::FontColor(target) => {
            normalize_opt_color(style.font_color.as_deref())
                == normalize_opt_color(target.as_deref())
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
    fn sparse_filter_intervals_keep_headers_and_distinguish_typed_values_and_blanks() {
        let mut spec = FilterSpec {
            range: GridRange {
                start_row: 3,
                end_row: 1048575,
                start_column: 0,
                end_column: 1,
            },
            columns: vec![FilterColumn {
                column: 0,
                predicate: FilterPredicate::Values(vec![json!(5)]),
            }],
        };
        let cells = vec![
            (4, 0, json!("5")),
            (5, 0, json!(5.0)),
            (6, 0, json!("")),
            (9010, 0, json!(5)),
            (9010, 1, json!(true)),
        ];
        assert_eq!(
            filtered_intervals(&spec, cells.clone()),
            vec![[4, 5], [6, 9010], [9011, 1048576]]
        );
        spec.columns.push(FilterColumn {
            column: 1,
            predicate: FilterPredicate::Values(vec![json!(true)]),
        });
        assert_eq!(
            filtered_intervals(&spec, cells.clone()),
            vec![[4, 9010], [9011, 1048576]]
        );
        spec.columns.pop();
        spec.columns[0].predicate = FilterPredicate::Values(vec![Value::Null]);
        assert_eq!(filtered_intervals(&spec, cells), vec![[4, 6], [9010, 9011]]);
    }

    #[test]
    fn statistical_rules_count_all_numeric_cells_once_and_include_boundary_ties() {
        let mut model = workbook();
        let sheet = &mut model.sheets[0];
        sheet.cells.extend([
            CellModel {
                column: 4,
                value: Some(json!(10)),
                ..Default::default()
            },
            CellModel {
                column: 5,
                value: Some(json!("900")),
                ..Default::default()
            },
            CellModel {
                column: 6,
                value: Some(json!(100)),
                ..Default::default()
            },
        ]);
        // Numeric population 5, 10, 11, 10, 100. Top 3 includes both 10s.
        let rule = |id: &str, predicate| ConditionalFormatRule {
            id: id.into(),
            stop_if_true: false,
            predicate,
            style: Default::default(),
            range: GridRange {
                end_column: 6,
                ..Default::default()
            },
        };
        sheet.metadata.conditional_formats = vec![
            rule(
                "top",
                ConditionalPredicate::Top10 {
                    rank: 3,
                    percent: false,
                    bottom: false,
                },
            ),
            rule(
                "bottom",
                ConditionalPredicate::Top10 {
                    rank: 40,
                    percent: true,
                    bottom: true,
                },
            ),
            rule(
                "lower",
                ConditionalPredicate::AboveAverage {
                    above: false,
                    equal: false,
                    deviations: 0,
                },
            ),
            rule(
                "high",
                ConditionalPredicate::AboveAverage {
                    above: true,
                    equal: false,
                    deviations: 1,
                },
            ),
        ];
        let narrow = project_grid(&model, "main", window(1, 2)).unwrap();
        let full = project_grid(&model, "main", window(0, 7)).unwrap();
        assert_eq!(
            narrow["conditionalStyles"]["0:1"],
            json!(["top", "bottom", "lower"])
        );
        assert_eq!(
            full["conditionalStyles"]["0:4"],
            narrow["conditionalStyles"]["0:1"]
        );
        assert!(full["conditionalStyles"].get("0:5").is_none());
        assert_eq!(full["conditionalStyles"]["0:6"], json!(["top", "high"]));
    }

    #[test]
    fn conditional_stops_are_per_cell_and_scales_use_offscreen_formula_extrema() {
        let mut model = workbook();
        let range = GridRange {
            end_column: 2,
            ..Default::default()
        };
        let mut rule = ConditionalFormatRule {
            id: "first".into(),
            stop_if_true: true,
            range,
            predicate: ConditionalPredicate::Formula("=A1<9".into()),
            style: Default::default(),
        };
        model.sheets[0]
            .metadata
            .conditional_formats
            .push(rule.clone());
        rule.id = "gradient".into();
        rule.stop_if_true = false;
        rule.predicate = ConditionalPredicate::ColorScale {
            min: "#000000".into(),
            max: "#ffffff".into(),
            low: None,
            high: None,
            middle: None,
        };
        model.sheets[0]
            .metadata
            .conditional_formats
            .push(rule.clone());
        rule.id = "last".into();
        rule.predicate = ConditionalPredicate::Formula("=A1>0".into());
        model.sheets[0].metadata.conditional_formats.push(rule);
        let view = project_grid(&model, "main", window(0, 2)).unwrap();
        assert_eq!(view["conditionalStyles"]["0:0"], json!(["first"]));
        assert_eq!(
            view["conditionalStyles"]["0:1"],
            json!(["gradient", "last"])
        );
        assert_eq!(view["conditionalScaleRatios"], json!({"0:1":5.0/6.0}));
        assert!(view["values"].get("0:2").is_none());
    }

    #[test]
    fn visual_thresholds_see_formulas_and_distinguish_percentiles_from_percentages() {
        let mut model = workbook();
        let range = GridRange {
            end_column: 3,
            ..Default::default()
        };
        let sheet = &mut model.sheets[0];
        let mut add = |id: &str, predicate: Value| {
            sheet
                .metadata
                .conditional_formats
                .push(ConditionalFormatRule {
                    id: id.into(),
                    range,
                    predicate: serde_json::from_value(predicate).unwrap(),
                    stop_if_true: false,
                    style: Default::default(),
                });
        };
        add(
            "scale",
            json!({"type":"colorScale","value":{"min":"#000000","max":"#ffffff",
            "middle":{"color":"#ff0000","threshold":{"type":"percentile","value":50}}}}),
        );
        add(
            "bars",
            json!({"type":"dataBar","value":{"low":{"type":"percent","value":0},"high":{"type":"percent","value":100},
            "color":"#1492cc","minLength":10,"maxLength":70,"showValue":false}}),
        );
        add(
            "icons",
            json!({"type":"iconSet","value":{"icons":"3Arrows","reverse":true,"showValue":true,"thresholds":[
            {"threshold":{"type":"percent","value":0},"exclusive":false},
            {"threshold":{"type":"num","value":10},"exclusive":true},
            {"threshold":{"type":"num","value":11},"exclusive":false}]}}),
        );
        let view = project_grid(&model, "main", window(0, 2)).unwrap();
        assert_eq!(view["conditionalScaleRatios"], json!({"0:0":0.0,"0:1":0.5}));
        assert_eq!(view["conditionalBars"], json!({"0:0":0.1,"0:1":0.6}));
        assert_eq!(view["conditionalIcons"], json!({"0:0":2,"0:1":2}));
        let view = project_grid(&model, "main", window(2, 4)).unwrap();
        assert_eq!(view["conditionalScaleRatios"], json!({"0:2":1.0}));
        assert_eq!(view["conditionalBars"], json!({"0:2":0.7}));
        assert_eq!(view["conditionalIcons"], json!({"0:2":0}));
        assert!(view["conditionalStyles"].get("0:3").is_none());
    }

    #[test]
    fn reversed_icons_filter_with_offscreen_subtotals_and_unmarked_rows() {
        let mut model = workbook();
        let sheet = &mut model.sheets[0];
        sheet.cells = [10, 50, 90, 7]
            .into_iter()
            .enumerate()
            .map(|(i, n)| CellModel {
                row: i as u32 + 1,
                value: Some(json!(n)),
                ..Default::default()
            })
            .collect();
        sheet.cells.push(CellModel {
            row: 6,
            column: 2,
            formula: Some("=SUBTOTAL(9,A2:A6)".into()),
            ..Default::default()
        });
        let shown = oo_schema::ConditionalIcon {
            icons: "3Arrows".into(),
            index: 2,
        };
        sheet.metadata.conditional_formats=vec![serde_json::from_value(json!({
            "id":"arrows","range":{"startRow":1,"endRow":3,"startColumn":0,"endColumn":0},
            "predicate":{"type":"iconSet","value":{"icons":"3Arrows","reverse":true,"showValue":false,
              "thresholds":([0,40,80].map(|n|json!({"threshold":{"type":"num","value":n},"exclusive":false})))}}
        })).unwrap()];
        sheet.metadata.auto_filter = Some(FilterSpec {
            range: GridRange {
                end_row: 5,
                ..Default::default()
            },
            columns: vec![FilterColumn {
                column: 0,
                predicate: FilterPredicate::Icon(Some(shown.clone())),
            }],
        });
        let viewport = GridViewport {
            end_row: 7,
            ..window(0, 3)
        };
        let view = project_grid(&model, "main", viewport).unwrap();
        assert_eq!(view["conditionalColors"]["1:0"]["icon"], json!(shown));
        assert_eq!(view["filteredOutRows"], json!([2, 3, 4, 5]));
        assert_eq!(view["values"]["6:2"]["value"], json!(10.));
        model.sheets[0]
            .metadata
            .auto_filter
            .as_mut()
            .unwrap()
            .columns[0]
            .predicate = FilterPredicate::Icon(None);
        let off = project_grid(
            &model,
            "main",
            GridViewport {
                start_column: 2,
                ..viewport
            },
        )
        .unwrap();
        assert_eq!(off["filteredOutRows"], json!([1, 2, 3]));
        assert_eq!(off["values"]["6:2"]["value"], json!(7.));
    }

    #[test]
    fn color_filter_and_subtotal_follow_offscreen_scale_and_font_overrides() {
        let mut model = workbook();
        let sheet = &mut model.sheets[0];
        sheet.cells = vec![
            CellModel {
                value: Some(json!("score")),
                ..Default::default()
            },
            CellModel {
                row: 1,
                value: Some(json!(0)),
                ..Default::default()
            },
            CellModel {
                row: 2,
                value: Some(json!(50)),
                ..Default::default()
            },
            CellModel {
                row: 3,
                formula: Some("=A3*2".into()),
                ..Default::default()
            },
            CellModel {
                row: 4,
                column: 2,
                formula: Some("=SUBTOTAL(9,A2:A4)".into()),
                ..Default::default()
            },
        ];
        let range = GridRange {
            start_row: 1,
            end_row: 3,
            ..Default::default()
        };
        sheet.metadata.conditional_formats = vec![
            ConditionalFormatRule {
                id: "gradient".into(),
                range,
                stop_if_true: false,
                predicate: ConditionalPredicate::ColorScale {
                    min: "#000".into(),
                    max: "#fff".into(),
                    low: None,
                    high: None,
                    middle: None,
                },
                style: Default::default(),
            },
            ConditionalFormatRule {
                id: "color".into(),
                range,
                stop_if_true: false,
                predicate: ConditionalPredicate::Formula("=A2>=50".into()),
                style: serde_json::from_value(
                    json!({"fill":{"background":"#f00"},"font":{"color":"#24A"}}),
                )
                .unwrap(),
            },
        ];
        sheet.metadata.auto_filter = Some(FilterSpec {
            range: GridRange {
                start_row: 0,
                ..range
            },
            columns: vec![FilterColumn {
                column: 0,
                predicate: FilterPredicate::FillColor(Some("#808080".into())),
            }],
        });
        let viewport = GridViewport {
            end_row: 5,
            ..window(0, 3)
        };
        let view = project_grid(&model, "main", viewport).unwrap();
        assert_eq!(
            view["conditionalColors"]["2:0"],
            json!({"fillColor":"#808080","fontColor":"#24A"})
        );
        assert_eq!(view["values"]["4:2"]["value"], json!(50.));
        assert_eq!(view["filteredOutRows"], json!([1, 3]));
        let right = GridViewport {
            start_column: 2,
            ..viewport
        };
        let off = project_grid(&model, "main", right).unwrap();
        assert_eq!(off["conditionalColors"], json!({}));
        assert_eq!(off["filteredOutRows"], json!([1, 3]));
        model.sheets[0]
            .metadata
            .auto_filter
            .as_mut()
            .unwrap()
            .columns[0]
            .predicate = FilterPredicate::FontColor(Some("#2244aa".into()));
        let off = project_grid(&model, "main", right).unwrap();
        assert_eq!(off["values"]["4:2"]["value"], json!(150.));
        assert_eq!(off["filteredOutRows"], json!([1]));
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
                stop_if_true: false,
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

    #[test]
    fn condition_and_color_filters_preserve_header_row_and_evaluate_all_predicates() {
        let range = GridRange {
            start_row: 0,
            end_row: 5,
            start_column: 0,
            end_column: 1,
        };
        let cells = vec![
            (0, 0, json!("名称")),
            (1, 0, json!("Alpha-01")),
            (2, 0, json!("Beta-02")),
            (3, 0, json!("alpha-03")),
            (4, 0, json!("")),
            // row 5 unmaterialized blank
            (0, 1, json!("金额")),
            (1, 1, json!(10)),
            (2, 1, json!(20)),
            (3, 1, json!(30)),
        ];
        let spec = |col: u32, predicate: FilterPredicate| FilterSpec {
            range,
            columns: vec![FilterColumn {
                column: col,
                predicate,
            }],
        };
        // Header row 0 must NEVER be filtered out for condition filters!
        assert_eq!(
            filtered_intervals(
                &spec(0, FilterPredicate::Contains("alpha".into())),
                cells.clone()
            ),
            vec![[2, 3], [4, 6]]
        );
        assert_eq!(
            filtered_intervals(
                &spec(0, FilterPredicate::NotContains("alpha".into())),
                cells.clone()
            ),
            vec![[1, 2], [3, 4]]
        );
        assert_eq!(
            filtered_intervals(
                &spec(0, FilterPredicate::StartsWith("be".into())),
                cells.clone()
            ),
            vec![[1, 2], [3, 6]]
        );
        assert_eq!(
            filtered_intervals(
                &spec(0, FilterPredicate::EndsWith("03".into())),
                cells.clone()
            ),
            vec![[1, 3], [4, 6]]
        );
        assert_eq!(
            filtered_intervals(&spec(0, FilterPredicate::IsBlank), cells.clone()),
            vec![[1, 4]]
        );
        assert_eq!(
            filtered_intervals(&spec(0, FilterPredicate::IsNotBlank), cells.clone()),
            vec![[4, 6]]
        );
        assert_eq!(
            filtered_intervals(
                &spec(1, FilterPredicate::NotEquals(json!(20))),
                cells.clone()
            ),
            vec![[2, 3]]
        );
        assert_eq!(
            filtered_intervals(
                &spec(1, FilterPredicate::GreaterThanOrEqual(20.0)),
                cells.clone()
            ),
            vec![[1, 2], [4, 6]]
        );
        assert_eq!(
            filtered_intervals(
                &spec(1, FilterPredicate::LessThanOrEqual(20.0)),
                cells.clone()
            ),
            vec![[3, 6]]
        );
        assert_eq!(
            filtered_intervals(
                &spec(
                    1,
                    FilterPredicate::Between {
                        min: 10.0,
                        max: 20.0
                    }
                ),
                cells.clone()
            ),
            vec![[3, 6]]
        );

        // Color filters (fill + font) normalize hex and keep header row 0 visible.
        let styles = vec![
            (
                1,
                0,
                FilterCellStyle {
                    icon: None,
                    fill_color: Some("#FFF000".into()),
                    font_color: Some("#f00".into()),
                },
            ),
            (
                4,
                0,
                FilterCellStyle {
                    icon: None,
                    fill_color: Some("#fff000".into()),
                    font_color: None,
                },
            ),
        ];
        assert_eq!(
            filtered_intervals_with_styles(
                &spec(0, FilterPredicate::FillColor(Some("#fff000".into()))),
                cells.clone(),
                styles.clone()
            ),
            vec![[2, 4], [5, 6]]
        );
        assert_eq!(
            filtered_intervals_with_styles(
                &spec(0, FilterPredicate::FillColor(None)),
                cells.clone(),
                styles.clone()
            ),
            vec![[1, 2], [4, 5]]
        );
        assert_eq!(
            filtered_intervals_with_styles(
                &spec(0, FilterPredicate::FontColor(Some("#FF0000".into()))),
                cells,
                styles
            ),
            vec![[2, 6]]
        );
    }
}
