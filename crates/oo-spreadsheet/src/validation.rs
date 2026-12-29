//! Validate the candidate grid before commit. All cells of a paste are visible
//! to relative formulas here, and the engine rolls back the entire command on error.
use super::*;
use crate::calculation::Calculator;
use oo_schema::{DataValidationKind as Kind, DataValidationRule};

pub(super) fn check_writes(
    model: &SpreadsheetModel,
    changes: &[SpreadsheetMutation],
) -> Result<(), SpreadsheetEngineError> {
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
        let mut previous: std::collections::BTreeMap<_, _> =
            before.iter().map(|c| ((c.row, c.column), c)).collect();
        let mut calculator = None;
        for cell in after {
            let prior = previous.remove(&(cell.row, cell.column));
            if prior.is_some_and(|old| old.formula == cell.formula && old.value == cell.value) {
                continue;
            }
            check_cell(model, sheet_id, rules, cell, &mut calculator)?;
        }
        // Sparse clipboard gaps can erase an existing value without an after-cell.
        for old in previous.into_values() {
            if old.value.is_some() || old.formula.is_some() {
                check_cell(
                    model,
                    sheet_id,
                    rules,
                    &CellModel {
                        row: old.row,
                        column: old.column,
                        ..Default::default()
                    },
                    &mut calculator,
                )?;
            }
        }
    }
    Ok(())
}

fn check_cell<'a>(
    model: &'a SpreadsheetModel,
    sheet_id: &str,
    rules: &[DataValidationRule],
    cell: &CellModel,
    calculator: &mut Option<Calculator<'a>>,
) -> Result<(), SpreadsheetEngineError> {
    for rule in rules
        .iter()
        .filter(|r| inside_range(cell.row, cell.column, r.range))
    {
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
            && (cell.formula.is_some() || matches!(rule.kind, Kind::CustomFormula(_)))
        {
            *calculator = Some(Calculator::new(model).map_err(|_| rejected("无法计算验证公式"))?);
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
        if value.is_null() || value.as_str() == Some("") {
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
                let label = match value {
                    Value::String(text) => text.clone(),
                    Value::Number(n) => n.as_f64().map(|v| v.to_string()).unwrap_or_default(),
                    Value::Bool(v) => v.to_string(),
                    _ => return Err(rejected("值不在允许的列表内")),
                };
                if !choices.contains(&label) {
                    return Err(rejected("值不在允许的列表内"));
                }
            }
            Kind::WholeNumber { min, max } => {
                let n = number()?;
                if n.fract() != 0.0 {
                    return Err(rejected("必须输入整数"));
                }
                if n < *min as f64 || n > *max as f64 {
                    return Err(rejected(&format!("整数必须在 {min} 到 {max} 之间")));
                }
            }
            Kind::Decimal { min, max } => {
                if !(*min..=*max).contains(&number()?) {
                    return Err(rejected(&format!("数值必须在 {min} 到 {max} 之间")));
                }
            }
            Kind::Date {
                min_serial,
                max_serial,
            } => {
                if !(*min_serial..=*max_serial).contains(&number()?) {
                    return Err(rejected("日期超出允许范围"));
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
            error_message: Some("请检查输入".into()),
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
            source_origin: None,
        }
    }

    #[test]
    fn numeric_rules_reject_non_numbers_and_rollback_prior_writes() {
        for kind in [
            Kind::Decimal { min: 0., max: 5. },
            Kind::WholeNumber { min: 0, max: 5 },
            Kind::Date {
                min_serial: 0.,
                max_serial: 5.,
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
        let mut engine = setup(Kind::WholeNumber { min: 0, max: 5 });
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
}
