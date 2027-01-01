//! Validate the candidate grid before commit. All cells of a paste are visible
//! to relative formulas here, and the engine rolls back the entire command on error.
use super::*;
use crate::calculation::Calculator;
use oo_schema::{DataValidationKind as Kind, DataValidationRule, ValidationOperator};
use std::collections::{BTreeMap, HashMap, HashSet};

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum UniqueKey {
    Number(u64),
    Bool(bool),
    Text(String),
}

fn canonical_number_bits(n: f64) -> u64 {
    let normalized = if n == 0.0 { 0.0 } else { n };
    normalized.to_bits()
}

fn unique_key(value: &Value) -> Option<UniqueKey> {
    match value {
        Value::Null => None,
        Value::Bool(b) => Some(UniqueKey::Bool(*b)),
        Value::Number(n) => n
            .as_f64()
            .filter(|v| v.is_finite())
            .map(|v| UniqueKey::Number(canonical_number_bits(v))),
        Value::String(s) => {
            let trimmed = s.trim();
            if trimmed.is_empty() {
                return None;
            }
            // Keep zero-padded code strings like "001" distinct from numeric 1.
            let leading_zero_code = trimmed.starts_with('0')
                && trimmed.len() > 1
                && !trimmed.starts_with("0.")
                && !trimmed.starts_with("0e")
                && !trimmed.starts_with("0E");
            if !leading_zero_code {
                if let Ok(parsed) = trimmed.parse::<f64>() {
                    if parsed.is_finite() {
                        return Some(UniqueKey::Number(canonical_number_bits(parsed)));
                    }
                }
            }
            Some(UniqueKey::Text(trimmed.to_lowercase()))
        }
        _ => None,
    }
}

fn is_blank_value(value: &Value) -> bool {
    match value {
        Value::Null => true,
        Value::String(s) => s.trim().is_empty(),
        _ => false,
    }
}

fn value_label(value: &Value) -> Option<String> {
    match value {
        Value::String(text) => Some(text.clone()),
        Value::Number(n) => n.as_f64().map(|v| {
            let v = if v == 0.0 { 0.0 } else { v };
            v.to_string()
        }),
        Value::Bool(v) => Some(v.to_string()),
        _ => None,
    }
}

fn check_operator_f64(value: f64, min: f64, max: f64, operator: ValidationOperator) -> bool {
    match operator {
        ValidationOperator::Between => value >= min && value <= max,
        ValidationOperator::NotBetween => value < min || value > max,
        ValidationOperator::Equal => value == min,
        ValidationOperator::NotEqual => value != min,
        ValidationOperator::GreaterThan => value > min,
        ValidationOperator::GreaterThanOrEqual => value >= min,
        ValidationOperator::LessThan => value < min,
        ValidationOperator::LessThanOrEqual => value <= min,
    }
}

fn operator_error_f64(label: &str, min: f64, max: f64, operator: ValidationOperator) -> String {
    match operator {
        ValidationOperator::Between => format!("{label}必须在 {min} 到 {max} 之间"),
        ValidationOperator::NotBetween => format!("{label}不能在 {min} 到 {max} 之间"),
        ValidationOperator::Equal => format!("{label}必须等于 {min}"),
        ValidationOperator::NotEqual => format!("{label}不能等于 {min}"),
        ValidationOperator::GreaterThan => format!("{label}必须大于 {min}"),
        ValidationOperator::GreaterThanOrEqual => format!("{label}必须大于或等于 {min}"),
        ValidationOperator::LessThan => format!("{label}必须小于 {min}"),
        ValidationOperator::LessThanOrEqual => format!("{label}必须小于或等于 {min}"),
    }
}

fn check_text_length(
    len: u32,
    min: Option<u32>,
    max: Option<u32>,
    operator: ValidationOperator,
) -> bool {
    match operator {
        ValidationOperator::Between => len >= min.unwrap_or(0) && len <= max.unwrap_or(u32::MAX),
        ValidationOperator::NotBetween => len < min.unwrap_or(0) || len > max.unwrap_or(u32::MAX),
        ValidationOperator::Equal => min.or(max).is_some_and(|t| len == t),
        ValidationOperator::NotEqual => min.or(max).is_some_and(|t| len != t),
        ValidationOperator::GreaterThan => min.or(max).is_some_and(|t| len > t),
        ValidationOperator::GreaterThanOrEqual => min.or(max).is_some_and(|t| len >= t),
        ValidationOperator::LessThan => min.or(max).is_some_and(|t| len < t),
        ValidationOperator::LessThanOrEqual => min.or(max).is_some_and(|t| len <= t),
    }
}

#[derive(Default)]
struct RuleEvalCache {
    list_ranges: HashMap<crate::calculation::LocalArea, Vec<String>>,
    unique_counts: HashMap<String, HashMap<UniqueKey, usize>>,
}

impl RuleEvalCache {
    fn list_choices(
        &mut self,
        calc: &mut Calculator<'_>,
        address: &CellAddress,
        rule: &DataValidationRule,
        reference: &str,
    ) -> Result<&[String], ()> {
        let origin = CellAddress {
            sheet_id: address.sheet_id.clone(),
            row: rule.range.start_row,
            column: rule.range.start_column,
        };
        let Some(source) = calc
            .list_source(&origin, address, reference)
            .map_err(|_| ())?
        else {
            return Ok(&[]);
        };
        // Two rows may select different dictionaries in one transaction.
        Ok(self
            .list_ranges
            .entry(source.clone())
            .or_insert_with(|| calc.list_values(&source)))
    }

    fn unique_count<'a>(
        &mut self,
        calculation_view: impl Fn() -> &'a SpreadsheetModel,
        calculator: &mut Option<Calculator<'a>>,
        sheet_id: &str,
        rule: &DataValidationRule,
        key: &UniqueKey,
    ) -> usize {
        if !self.unique_counts.contains_key(&rule.id) {
            let mut counts: HashMap<UniqueKey, usize> = HashMap::new();
            let view = calculation_view();
            if let Some(sheet) = view.sheets.iter().find(|s| s.id == sheet_id) {
                for cell in sheet
                    .cells
                    .iter()
                    .filter(|c| inside_range(c.row, c.column, rule.range))
                {
                    let computed;
                    let val = if cell.formula.is_some() {
                        if calculator.is_none() {
                            if let Ok(calc) = Calculator::new(view) {
                                *calculator = Some(calc);
                            }
                        }
                        if let Some(calc) = calculator.as_mut() {
                            let addr = CellAddress {
                                sheet_id: sheet_id.to_owned(),
                                row: cell.row,
                                column: cell.column,
                            };
                            computed = match calc.evaluate_cell(&addr) {
                                Ok(CalculatedValue::Number(v)) => Value::from(v),
                                Ok(CalculatedValue::Bool(v)) => Value::from(v),
                                Ok(CalculatedValue::Text(v)) => Value::from(v),
                                _ => Value::Null,
                            };
                            &computed
                        } else {
                            &Value::Null
                        }
                    } else {
                        cell.value.as_ref().unwrap_or(&Value::Null)
                    };
                    if let Some(k) = unique_key(val) {
                        *counts.entry(k).or_insert(0) += 1;
                    }
                }
            }
            self.unique_counts.insert(rule.id.clone(), counts);
        }
        self.unique_counts
            .get(&rule.id)
            .and_then(|m| m.get(key))
            .copied()
            .unwrap_or(0)
    }
}

pub(super) fn check_writes(
    model: &SpreadsheetModel,
    changes: &[SpreadsheetMutation],
    project: impl FnOnce() -> Option<SpreadsheetModel>,
) -> Result<(), SpreadsheetEngineError> {
    // Ordinary literals and static constraints never need a workbook copy.
    let projected = std::cell::LazyCell::new(project);
    let calculation_view = || projected.as_ref().unwrap_or(model);
    for change in changes {
        let (sheet_id, before, after): (&str, &[CellModel], &[CellModel]) = match change {
            SpreadsheetMutation::CellChanged {
                address,
                before,
                after,
            } => (&address.sheet_id, before.as_slice(), after.as_slice()),
            SpreadsheetMutation::RangeChanged {
                sheet_id,
                before,
                after,
                ..
            } => (sheet_id, before, after),
            SpreadsheetMutation::SheetChanged {
                sheet_id,
                before: Some(before),
                after: Some(after),
                ..
            } => (sheet_id, &before.cells, &after.cells),
            _ => continue,
        };
        let rules = &sheet_at(model, sheet_id)?.metadata.data_validations;
        if rules.is_empty() {
            continue;
        }
        let mut previous: BTreeMap<_, _> = before.iter().map(|c| ((c.row, c.column), c)).collect();
        let mut calculator = None;
        let mut cache = RuleEvalCache::default();
        for cell in after {
            let prior = previous.remove(&(cell.row, cell.column));
            if prior.is_some_and(|old| old.formula == cell.formula && old.value == cell.value) {
                continue;
            }
            check_cell(
                calculation_view,
                sheet_id,
                rules,
                cell,
                &mut calculator,
                &mut cache,
                false,
            )?;
        }
        // Sparse clipboard gaps can erase an existing value without an after-cell.
        for old in previous.into_values() {
            if old.value.is_some() || old.formula.is_some() {
                check_cell(
                    calculation_view,
                    sheet_id,
                    rules,
                    &CellModel {
                        row: old.row,
                        column: old.column,
                        ..Default::default()
                    },
                    &mut calculator,
                    &mut cache,
                    false,
                )?;
            }
        }
    }
    Ok(())
}

/// Evaluates invalid cells in the viewport across ALL data validation rules
/// (both advisory `warningOnly` rules and pre-existing invalid cells under
/// blocking rules, such as pre-existing `Unique` duplicates, so `圈释无效数据`
/// can highlight every invalid cell). Never materializes untouched blanks.
pub(super) fn warnings(
    model: &SpreadsheetModel,
    sheet_id: &str,
    viewport: GridViewport,
) -> BTreeMap<String, String> {
    let mut result = BTreeMap::new();
    let Ok(sheet) = sheet_at(model, sheet_id) else {
        return result;
    };
    let rules = &sheet.metadata.data_validations;
    if rules.is_empty() {
        return result;
    }
    let mut calculator = None;
    let mut cache = RuleEvalCache::default();
    for cell in &sheet.cells {
        if viewport.contains(cell.row, cell.column) {
            if let Err(SpreadsheetEngineError::DataValidationRejected { message, .. }) = check_cell(
                || model,
                sheet_id,
                rules,
                cell,
                &mut calculator,
                &mut cache,
                true,
            ) {
                result.insert(format!("{}:{}", cell.row, cell.column), message);
            }
        }
    }
    result
}

fn check_list_choices(
    choices: &[String],
    value: &Value,
    multiple: bool,
    rejected: &impl Fn(&str) -> SpreadsheetEngineError,
) -> Result<(), SpreadsheetEngineError> {
    let Some(label) = value_label(value) else {
        return Err(rejected("值不在允许的列表内"));
    };
    if multiple {
        let allowed: HashSet<_> = choices.iter().map(String::as_str).collect();
        let mut seen = HashSet::new();
        for item in label
            .split(oo_schema::MULTI_SELECT_SEPARATORS)
            .map(str::trim)
        {
            if !allowed.contains(item) || !seen.insert(item) {
                return Err(rejected("请选择列表中的值，每项只能选择一次"));
            }
        }
    } else if !choices.contains(&label) {
        return Err(rejected("值不在允许的列表内"));
    }
    Ok(())
}

fn check_cell<'a>(
    calculation_view: impl Fn() -> &'a SpreadsheetModel,
    sheet_id: &str,
    rules: &[DataValidationRule],
    cell: &CellModel,
    calculator: &mut Option<Calculator<'a>>,
    cache: &mut RuleEvalCache,
    include_all_for_warnings: bool,
) -> Result<(), SpreadsheetEngineError> {
    for rule in rules.iter().filter(|r| {
        (include_all_for_warnings || !r.warning_only)
            && inside_range(cell.row, cell.column, r.range)
    }) {
        let address = CellAddress {
            sheet_id: sheet_id.to_owned(),
            row: cell.row,
            column: cell.column,
        };
        let rejected = |reason: &str| SpreadsheetEngineError::DataValidationRejected {
            cell: address.clone(),
            rule_id: rule.id.clone(),
            message: rule
                .error_message
                .clone()
                .unwrap_or_else(|| reason.to_owned()),
        };
        if calculator.is_none()
            && (cell.formula.is_some()
                || matches!(rule.kind, Kind::CustomFormula(_) | Kind::ListRange(_)))
        {
            *calculator = Some(
                Calculator::new(calculation_view()).map_err(|_| rejected("无法计算验证公式"))?,
            );
        }
        let computed;
        let value = if cell.formula.is_some() {
            computed = match calculator.as_mut().unwrap().evaluate_cell(&address) {
                Ok(CalculatedValue::Blank) => Value::Null,
                Ok(CalculatedValue::Number(v)) => Value::from(v),
                Ok(CalculatedValue::Bool(v)) => Value::from(v),
                Ok(CalculatedValue::Text(v)) => Value::from(v),
                _ => return Err(rejected("公式结果错误，无法通过数据验证")),
            };
            &computed
        } else {
            cell.value.as_ref().unwrap_or(&Value::Null)
        };
        if is_blank_value(value) {
            if !rule.allow_blank {
                return Err(rejected("该单元格不允许为空"));
            }
            continue;
        }
        let number = || {
            value
                .as_f64()
                .filter(|n| n.is_finite())
                .ok_or_else(|| rejected("请输入有效数字"))
        };
        match &rule.kind {
            Kind::List(choices) => {
                check_list_choices(choices, value, rule.multiple, &rejected)?;
            }
            Kind::ListRange(reference) => {
                let choices = cache
                    .list_choices(calculator.as_mut().unwrap(), &address, rule, reference)
                    .map_err(|_| rejected("无法读取下拉引用区域"))?;
                check_list_choices(choices, value, rule.multiple, &rejected)?;
            }
            Kind::WholeNumber { min, max, operator } => {
                let n = number()?;
                if n.fract() != 0.0 {
                    return Err(rejected("必须输入整数"));
                }
                if !check_operator_f64(n, *min as f64, *max as f64, *operator) {
                    return Err(rejected(&operator_error_f64(
                        "整数",
                        *min as f64,
                        *max as f64,
                        *operator,
                    )));
                }
            }
            Kind::Decimal { min, max, operator } => {
                if !check_operator_f64(number()?, *min, *max, *operator) {
                    return Err(rejected(&operator_error_f64("数值", *min, *max, *operator)));
                }
            }
            Kind::Date {
                min_serial,
                max_serial,
                operator,
            } => {
                if !check_operator_f64(number()?, *min_serial, *max_serial, *operator) {
                    return Err(rejected("日期超出允许范围"));
                }
            }
            Kind::TextLength { min, max, operator } => {
                let text = value_label(value).unwrap_or_default();
                let len = text.chars().count() as u32;
                if !check_text_length(len, *min, *max, *operator) {
                    return Err(rejected("文本长度不符合要求"));
                }
            }
            Kind::Unique => {
                if let Some(key) = unique_key(value) {
                    let count =
                        cache.unique_count(&calculation_view, calculator, sheet_id, rule, &key);
                    if count > 1 {
                        return Err(rejected("该区域不允许录入重复项"));
                    }
                }
            }
            Kind::CustomFormula(formula) => {
                let translated = translate_formula_for_copy(
                    formula,
                    i64::from(cell.row - rule.range.start_row),
                    i64::from(cell.column - rule.range.start_column),
                );
                if !calculator
                    .as_mut()
                    .unwrap()
                    .predicate(&address, &translated)
                {
                    return Err(rejected("不符合自定义公式"));
                }
            }
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    fn setup(kind: Kind) -> SpreadsheetEngine {
        let mut sheet = SheetModel {
            id: "main".into(),
            name: "Main".into(),
            ..Default::default()
        };
        sheet.metadata.data_validations.push(DataValidationRule {
            id: "validation".into(),
            range: GridRange {
                start_row: 0,
                start_column: 1,
                end_row: 4,
                end_column: 1,
            },
            kind,
            allow_blank: false,
            multiple: false,
            warning_only: false,
            error_message: Some("请检查输入".into()),
            option_colors: BTreeMap::new(),
        });
        SpreadsheetEngine::new(
            SpreadsheetModel {
                sheets: vec![sheet],
                ..Default::default()
            },
            0,
        )
        .unwrap()
    }

    fn write(row: u32, column: u32, value: Value) -> SpreadsheetCommand {
        SpreadsheetCommand::SetCell {
            sheet_id: "main".into(),
            row,
            column,
            value: Some(value),
            formula: None,
            attrs: Map::new(),
        }
    }

    fn paste(items: Vec<(u32, u32, i32)>) -> SpreadsheetCommand {
        SpreadsheetCommand::PasteRange {
            sheet_id: "main".into(),
            start_row: 0,
            start_column: 0,
            row_count: 2,
            column_count: 2,
            cells: items
                .into_iter()
                .map(|(row_offset, column_offset, v)| SpreadsheetClipboardCell {
                    row_offset,
                    column_offset,
                    value: Some(v.into()),
                    formula: None,
                    attrs: Map::new(),
                    style: None,
                })
                .collect(),
            mode: SpreadsheetPasteMode::All,
            cut_id: None,
            options: Default::default(),
            source_origin: None,
        }
    }

    #[test]
    fn multiple_values_and_advisory_checks_do_not_disable_hard_rules() {
        let mut engine = setup(Kind::List(vec!["01".into(), "乙".into()]));
        let rules = &mut engine.model.sheets[0].metadata.data_validations;
        rules[0].multiple = true;
        let mut advisory = rules[0].clone();
        advisory.id = "advisory".into();
        advisory.warning_only = true;
        advisory.multiple = false;
        advisory.kind = Kind::CustomFormula("=B1=\"01\"".into());
        rules.insert(0, advisory);
        for value in ["01, 01", "01,", "乙、丙", "1"] {
            assert!(engine
                .execute(SpreadsheetCommandBatch {
                    base_revision: 0,
                    commands: vec![write(0, 1, json!(value))]
                })
                .is_err());
        }
        engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 0,
                commands: vec![write(0, 1, json!("01，乙")), write(1, 1, json!("01"))],
            })
            .unwrap();
        let viewport = GridViewport {
            start_row: 0,
            end_row: 4,
            start_column: 0,
            end_column: 3,
        };
        let projection = crate::projection::project_grid(engine.model(), "main", viewport).unwrap();
        assert_eq!(
            projection["validationWarnings"],
            json!({"0:1":"请检查输入"})
        );
    }

    #[test]
    fn numeric_rules_reject_non_numbers_and_rollback_prior_writes() {
        for kind in [
            Kind::Decimal {
                min: 0.,
                max: 5.,
                operator: ValidationOperator::Between,
            },
            Kind::WholeNumber {
                min: 0,
                max: 5,
                operator: ValidationOperator::Between,
            },
            Kind::Date {
                min_serial: 0.,
                max_serial: 5.,
                operator: ValidationOperator::Between,
            },
        ] {
            let mut engine = setup(kind);
            let initial = engine.model().clone();
            for value in [json!("文"), json!(true), Value::Null, json!(""), json!(6)] {
                let err = engine
                    .execute(SpreadsheetCommandBatch {
                        base_revision: 0,
                        commands: vec![write(0, 0, json!(2)), write(0, 1, value)],
                    })
                    .unwrap_err();
                assert!(
                    matches!(err,SpreadsheetEngineError::DataValidationRejected{message,..} if message=="请检查输入")
                );
                assert_eq!(engine.model(), &initial);
                assert_eq!(engine.revision(), 0);
            }
        }
    }

    #[test]
    fn formula_result_is_checked_instead_of_a_claimed_literal() {
        let mut engine = setup(Kind::WholeNumber {
            min: 0,
            max: 5,
            operator: ValidationOperator::Between,
        });
        let command = |formula: &str| SpreadsheetCommand::SetCell {
            sheet_id: "main".into(),
            row: 0,
            column: 1,
            value: Some(json!(2)),
            formula: Some(formula.into()),
            attrs: Map::new(),
        };
        engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 0,
                commands: vec![command("=2+2")],
            })
            .unwrap();
        for input in ["=3+3", "=1/0", "=1.5"] {
            assert!(engine
                .execute(SpreadsheetCommandBatch {
                    base_revision: 1,
                    commands: vec![command(input)]
                })
                .is_err());
        }
        engine.undo().unwrap();
        assert!(engine.model().sheets[0].cells.is_empty());
    }

    #[test]
    fn custom_rules_evaluate_translated_references_on_the_complete_paste() {
        let mut engine = setup(Kind::CustomFormula("=B1>$A1".into()));
        let valid = vec![(0, 0, 1), (0, 1, 2), (1, 0, 6), (1, 1, 7)];
        engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 0,
                commands: vec![paste(valid)],
            })
            .unwrap();
        let before = engine.model().clone();
        for invalid in [
            vec![(0, 0, 1), (0, 1, 3), (1, 0, 6), (1, 1, 5)],
            vec![(0, 0, 1), (0, 1, 3), (1, 0, 6)],
        ] {
            assert!(engine
                .execute(SpreadsheetCommandBatch {
                    base_revision: 1,
                    commands: vec![paste(invalid)]
                })
                .is_err());
            assert_eq!(engine.model(), &before);
        }
    }

    fn cascading_lists() -> SpreadsheetEngine {
        let mut engine = setup(Kind::ListRange("=indirect($A1)".into()));
        let named = |name: &str, col, local: bool| oo_schema::SpreadsheetNamedRange {
            name: name.into(),
            sheet_id: "dict".into(),
            scope_sheet_id: local.then(|| "main".into()),
            range: GridRange {
                start_row: 0,
                end_row: 3,
                start_column: col,
                end_column: col,
            },
        };
        engine.model.metadata.named_ranges = vec![
            named("华东", 1, false),
            named("华东", 0, true),
            named("华南", 1, false),
        ];
        engine.model.sheets.push(SheetModel {
            id: "dict".into(),
            name: "字典".into(),
            cells: vec![
                CellModel {
                    value: Some(json!("上海")),
                    ..Default::default()
                },
                CellModel {
                    column: 1,
                    value: Some(json!("广州")),
                    ..Default::default()
                },
                CellModel {
                    row: 1,
                    formula: Some("=2+3".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 2,
                    formula: Some("=1/0".into()),
                    ..Default::default()
                },
                CellModel {
                    row: 3,
                    value: Some(json!("上海")),
                    ..Default::default()
                },
            ],
            ..Default::default()
        });
        SpreadsheetEngine::new(engine.model, 0).unwrap()
    }

    #[test]
    fn named_lists_resolve_per_row_in_one_transaction_and_after_parent_changes() {
        let mut engine = cascading_lists();
        let options = |engine: &SpreadsheetEngine, row| {
            crate::projection::validation_options(engine.model(), "main", row, 1)
                .unwrap()
                .remove("validation")
                .unwrap()
        };
        assert!(options(&engine, 0).is_empty());
        let cities = |south: &str| {
            let mut command = paste(vec![(0, 0, 0), (0, 1, 0), (1, 0, 0), (1, 1, 0)]);
            let SpreadsheetCommand::PasteRange { cells, .. } = &mut command else {
                unreachable!()
            };
            for (cell, value) in cells.iter_mut().zip(["华东", "上海", "华南", south]) {
                cell.value = Some(json!(value));
            }
            command
        };
        engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 0,
                commands: vec![cities("广州")],
            })
            .unwrap();
        assert_eq!(options(&engine, 0), ["上海", "5"]);
        assert_eq!(options(&engine, 1), ["广州"]);
        let before = engine.model().clone();
        assert!(engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 1,
                commands: vec![cities("上海")],
            })
            .is_err());
        assert_eq!(&before, engine.model());
        engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 1,
                commands: vec![write(1, 0, json!("华东")), write(1, 1, json!("5"))],
            })
            .unwrap();
        assert_eq!(options(&engine, 1), ["上海", "5"]);
        engine.undo().unwrap();
        assert_eq!(options(&engine, 1), ["广州"]);
        let rule = &mut engine.model.sheets[0].metadata.data_validations[0];
        rule.kind = Kind::ListRange("=INDIRECT($A$1)".into());
        assert_eq!(options(&engine, 1), ["上海", "5"]);
    }

    #[test]
    fn named_preview_uses_visible_names_and_does_not_evaluate_parent_text() {
        let mut engine = cascading_lists();
        let preview = |engine: &SpreadsheetEngine, text: &str| {
            crate::projection::validation_preview(engine.model(), "main", 0, 1, text)
        };
        assert_eq!(
            preview(&engine, "=华东").unwrap(),
            json!({"sheetName":"字典","options":["上海","5"]})
        );
        for invalid in [
            "=INDIRECT(B1)",
            "=INDIRECT(A1:A3)",
            "=INDIRECT(A1+1)",
            "=未知名称",
            "=SUM(A1)",
        ] {
            assert!(preview(&engine, invalid).is_err(), "{invalid}");
        }
        for text in ["华东+1", "字典!A1:A4", "A1", "不存在", "=华东"] {
            engine.model.sheets[0].cells = vec![CellModel {
                value: Some(json!(text)),
                ..Default::default()
            }];
            assert_eq!(
                preview(&engine, "=INDIRECT(A1)").unwrap()["options"],
                json!([])
            );
        }
        engine.model.sheets[0].cells = vec![CellModel {
            formula: Some(r#"="华南""#.into()),
            ..Default::default()
        }];
        assert_eq!(
            preview(&engine, "=INDIRECT(A1)").unwrap()["options"],
            json!(["广州"])
        );
        engine.model.metadata.named_ranges.clear();
        assert_eq!(
            preview(&engine, "=INDIRECT(A1)").unwrap()["options"],
            json!([])
        );
    }

    #[test]
    fn list_range_text_length_operators_and_unique_validation_work_end_to_end() {
        // 1) ListRange live values (including cross-sheet + formula + blanks skipped + dedupe)
        let mut main = SheetModel {
            id: "main".into(),
            name: "Main".into(),
            ..Default::default()
        };
        main.metadata.data_validations.push(DataValidationRule {
            id: "dv-range".into(),
            range: GridRange {
                start_row: 0,
                start_column: 0,
                end_row: 5,
                end_column: 0,
            },
            kind: Kind::ListRange("=Options!A1:A5".into()),
            allow_blank: true,
            multiple: true,
            warning_only: false,
            error_message: None,
            option_colors: BTreeMap::new(),
        });
        let options = SheetModel {
            id: "options".into(),
            name: "Options".into(),
            cells: vec![
                CellModel {
                    row: 0,
                    column: 0,
                    value: Some(json!("待办")),
                    ..Default::default()
                },
                CellModel {
                    row: 2,
                    column: 0,
                    value: Some(json!("进行中")),
                    ..Default::default()
                },
                CellModel {
                    row: 3,
                    column: 0,
                    formula: Some("=\"已完成\"".into()),
                    ..Default::default()
                },
            ],
            ..Default::default()
        };
        let mut engine = SpreadsheetEngine::new(
            SpreadsheetModel {
                sheets: vec![main, options],
                ..Default::default()
            },
            0,
        )
        .unwrap();
        engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 0,
                commands: vec![write(0, 0, json!("待办, 已完成"))],
            })
            .unwrap();
        assert!(engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 1,
                commands: vec![write(1, 0, json!("未知状态"))],
            })
            .is_err());

        // 2) ValidationOperator + TextLength
        let mut op_engine = setup(Kind::WholeNumber {
            min: 10,
            max: 10,
            operator: ValidationOperator::GreaterThanOrEqual,
        });
        op_engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 0,
                commands: vec![write(0, 1, json!(10)), write(1, 1, json!(99))],
            })
            .unwrap();
        assert!(op_engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 1,
                commands: vec![write(2, 1, json!(9))],
            })
            .is_err());

        let mut len_engine = setup(Kind::TextLength {
            min: Some(2),
            max: Some(4),
            operator: ValidationOperator::Between,
        });
        len_engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 0,
                commands: vec![write(0, 1, json!("你好")), write(1, 1, json!("四个汉字"))],
            })
            .unwrap();
        for bad in [json!("一"), json!("五个汉字符")] {
            assert!(len_engine
                .execute(SpreadsheetCommandBatch {
                    base_revision: 1,
                    commands: vec![write(2, 1, bad)],
                })
                .is_err());
        }

        // 3) Unique: rejects SetCell duplicate, PasteRange internal duplicate, FillRange duplicate,
        // ignores blanks when allow_blank=true, and emits validationWarnings for pre-existing duplicates!
        let mut uniq_sheet = SheetModel {
            id: "main".into(),
            name: "Main".into(),
            cells: vec![
                // Pre-existing duplicates in B1 and B2 before rule added
                CellModel {
                    row: 0,
                    column: 1,
                    value: Some(json!("DUP")),
                    ..Default::default()
                },
                CellModel {
                    row: 1,
                    column: 1,
                    value: Some(json!(" dup ")),
                    ..Default::default()
                },
            ],
            ..Default::default()
        };
        uniq_sheet
            .metadata
            .data_validations
            .push(DataValidationRule {
                id: "dv-unique".into(),
                range: GridRange {
                    start_row: 0,
                    start_column: 1,
                    end_row: 10,
                    end_column: 1,
                },
                kind: Kind::Unique,
                allow_blank: true,
                multiple: false,
                warning_only: false,
                error_message: Some("该区域不允许录入重复项".into()),
                option_colors: BTreeMap::new(),
            });
        let mut uniq = SpreadsheetEngine::new(
            SpreadsheetModel {
                sheets: vec![uniq_sheet],
                ..Default::default()
            },
            0,
        )
        .unwrap();
        // Pre-existing duplicates appear in viewport validationWarnings for 圈释无效数据!
        let vp = GridViewport {
            start_row: 0,
            end_row: 10,
            start_column: 0,
            end_column: 3,
        };
        let proj = crate::projection::project_grid(uniq.model(), "main", vp).unwrap();
        assert_eq!(
            proj["validationWarnings"],
            json!({"0:1": "该区域不允许录入重复项", "1:1": "该区域不允许录入重复项"})
        );
        // Writing a new distinct value succeeds; blanks also succeed.
        uniq.execute(SpreadsheetCommandBatch {
            base_revision: 0,
            commands: vec![write(2, 1, json!(42)), write(3, 1, json!(""))],
        })
        .unwrap();
        // Writing trimmed numeric equivalent " 42 " is rejected!
        assert!(uniq
            .execute(SpreadsheetCommandBatch {
                base_revision: 1,
                commands: vec![write(4, 1, json!(" 42 "))],
            })
            .is_err());
        // Pasting a block with internal duplicates into empty rows is rejected and rolled back!
        let before_paste = uniq.model().clone();
        assert!(uniq
            .execute(SpreadsheetCommandBatch {
                base_revision: 1,
                commands: vec![SpreadsheetCommand::PasteRange {
                    sheet_id: "main".into(),
                    start_row: 4,
                    start_column: 1,
                    row_count: 2,
                    column_count: 1,
                    cells: vec![
                        SpreadsheetClipboardCell {
                            row_offset: 0,
                            column_offset: 0,
                            value: Some(json!("新项")),
                            formula: None,
                            attrs: Map::new(),
                            style: None,
                        },
                        SpreadsheetClipboardCell {
                            row_offset: 1,
                            column_offset: 0,
                            value: Some(json!("新项")),
                            formula: None,
                            attrs: Map::new(),
                            style: None,
                        },
                    ],
                    mode: SpreadsheetPasteMode::All,
                    cut_id: None,
                    options: Default::default(),
                    source_origin: None,
                }],
            })
            .is_err());
        assert_eq!(uniq.model(), &before_paste);
        // FillRange repeating a value down is rejected and rolled back!
        assert!(uniq
            .execute(SpreadsheetCommandBatch {
                base_revision: 1,
                commands: vec![SpreadsheetCommand::FillRange {
                    source_sheet_id: "main".into(),
                    source_range: GridRange {
                        start_row: 2,
                        start_column: 1,
                        end_row: 2,
                        end_column: 1,
                    },
                    destination_sheet_id: "main".into(),
                    destination_range: GridRange {
                        start_row: 4,
                        start_column: 1,
                        end_row: 5,
                        end_column: 1,
                    },
                    pattern: FillPattern::Copy,
                    mode: SpreadsheetPasteMode::All,
                }],
            })
            .is_err());
        assert_eq!(uniq.model(), &before_paste);
    }
}
