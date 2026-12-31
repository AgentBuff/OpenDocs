//! A restricted editor still needs the choices and limits for writable cells.
//! This projection is never persisted. Authorize writes against the original rules.
use super::*;
use oo_schema::{DataValidationKind, DataValidationRule};

const MAX_PARTS: usize = 8192;

impl Policy {
    pub(crate) fn validation_view(
        &self,
        model: &SpreadsheetModel,
        changes: &[oo_spreadsheet::SpreadsheetMutation],
    ) -> Option<SpreadsheetModel> {
        if !self.hidden() {
            return None;
        }
        // The first nonblank edit of an open row is attributed only at commit.
        // Keep that input in the validation candidate, never any other grant.
        let mut pending = std::collections::BTreeSet::new();
        if self.has_private() {
            use oo_spreadsheet::SpreadsheetMutation::*;
            for change in changes {
                match change {
                    CellChanged {
                        address,
                        after: Some(cell),
                        ..
                    } => {
                        pending.insert((address.sheet_id.as_str(), cell.row, cell.column));
                    }
                    RangeChanged {
                        sheet_id, after, ..
                    } => {
                        pending.extend(after.iter().map(|c| (sheet_id.as_str(), c.row, c.column)));
                    }
                    _ => {}
                }
            }
        }
        let mut visible = model.clone();
        self.mask_with_pending(&mut visible, |sheet, c| {
            pending.contains(&(sheet, c.row, c.column))
        });
        Some(visible)
    }

    pub(super) fn input_rules(
        &self,
        sheet: &str,
        rules: &[DataValidationRule],
    ) -> Vec<DataValidationRule> {
        if self.resolved_role != Some(Role::Editor) {
            return vec![];
        }
        let mut result = vec![];
        let mut bytes_left = 2 * 1024 * 1024usize;
        for rule in rules {
            // Never return formula text, range references, original IDs or free-text error messages.
            // The list variant is a literal list, not a cached range of values.
            let color_size: usize = rule
                .option_colors
                .iter()
                .map(|(k, v)| k.len() + v.len() + 16)
                .sum();
            let size = match &rule.kind {
                DataValidationKind::CustomFormula(_) | DataValidationKind::ListRange(_) => continue,
                DataValidationKind::List(items) => {
                    items.iter().map(|s| s.len() + 32).sum::<usize>()
                }
                _ => 0,
            } + color_size
                + 256;
            let mut ranges = vec![rule.range];
            for denied in self
                .rules
                .iter()
                .filter(|r| r.sheet_id == sheet && r.default_access != Access::Edit)
            {
                let Some(mask) = denied.range else {
                    return vec![];
                };
                if !overlaps(rule.range, mask) {
                    continue;
                }
                let mut out = vec![];
                for r in ranges {
                    subtract(r, mask, &mut out);
                    if out.len() > MAX_PARTS {
                        return result;
                    }
                }
                ranges = out;
            }
            for r in ranges {
                let mut parts = vec![];
                self.split_private_inputs(sheet, r, &mut parts, MAX_PARTS);
                for range in parts {
                    // Even if partitioning changes, never disclose a rule outside
                    // the resolved user's effective grants.
                    if !self.can_edit_range(sheet, range) {
                        continue;
                    }
                    if result.len() >= MAX_PARTS || bytes_left < size {
                        return result;
                    }
                    bytes_left -= size;
                    result.push(DataValidationRule {
                        id: format!("input-{}", result.len()),
                        range,
                        kind: rule.kind.clone(),
                        allow_blank: rule.allow_blank,
                        multiple: rule.multiple,
                        warning_only: rule.warning_only,
                        error_message: None,
                        option_colors: rule.option_colors.clone(),
                    });
                }
            }
        }
        result
    }
}

fn subtract(mut r: GridRange, denied: GridRange, out: &mut Vec<GridRange>) {
    if !overlaps(r, denied) {
        out.push(r);
        return;
    }
    if r.start_row < denied.start_row {
        out.push(GridRange {
            end_row: denied.start_row - 1,
            ..r
        });
        r.start_row = denied.start_row;
    }
    if r.end_row > denied.end_row {
        out.push(GridRange {
            start_row: denied.end_row + 1,
            ..r
        });
        r.end_row = denied.end_row;
    }
    if r.start_column < denied.start_column {
        out.push(GridRange {
            end_column: denied.start_column - 1,
            ..r
        });
    }
    if r.end_column > denied.end_column {
        out.push(GridRange {
            start_column: denied.end_column + 1,
            ..r
        });
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn only_static_inputs_within_the_current_grant_are_exposed() {
        let mut model: SpreadsheetModel = serde_json::from_value(json!({"sheets":[{
        "id":"s","name":"员工","cells":[],"metadata":{"dataValidations":[
            {"id":"secret-id","range":{"startRow":0,"endRow":1048575,"startColumn":0,"endColumn":2},
            "kind":{"type":"list","value":["甲","乙"]},"errorMessage":"secret-message"},
            {"id":"private","range":point(5,1),"kind":{"type":"list","value":["secret-choice"]}},
            {"id":"calc","range":point(8,0),"kind":{"type":"customFormula","value":"=secret"}},
            {"id":"header","range":point(0,0),"kind":{"type":"list","value":["secret-header"]}}
        ]}}]}))
        .unwrap();
        let mut p = Policy {
            private_columns: serde_json::from_value(
                json!([{"sheetId":"s","column":0,"wholeRow":true,"publicHeader":true,
              "assignedOnly":true,"writers":{"5":"other","7":"mine","8":"mine","9":"mine"}}]),
            )
            .unwrap(),
            rules: vec![Rule {
                sheet_id: "s".into(),
                range: Some(point(8, 1)),
                default_access: Access::View,
                members: BTreeMap::new(),
            }],
            ..Default::default()
        };
        p.resolve("mine", Role::Editor);
        let mut masked = model.clone();
        p.mask(&mut masked);
        let rules = &masked.sheets[0].metadata.data_validations;
        assert!(!serde_json::to_string(rules).unwrap().contains("secret"));
        for row in 0..=11 {
            for col in 0..=3 {
                let matching = rules
                    .iter()
                    .filter(|r| overlaps(r.range, point(row, col)))
                    .count();
                assert_eq!(
                    matching,
                    usize::from((7..=9).contains(&row) && col <= 2 && (row, col) != (8, 1))
                );
            }
        }
        p.resolve("mine", Role::Viewer);
        p.mask(&mut model);
        assert!(model.sheets[0].metadata.data_validations.is_empty());
    }
    #[test]
    fn first_writer_holes_do_not_hide_other_columns_or_leak_claimed_rows() {
        let mut p = Policy {
            private_columns: serde_json::from_value(
                json!([{"sheetId":"s","column":1,"writers":{"0":"other","1":"other","3":"mine"}}]),
            )
            .unwrap(),
            ..Default::default()
        };
        p.resolve("mine", Role::Editor);
        let rules = p.input_rules(
            "s",
            &[DataValidationRule {
                id: "r".into(),
                range: GridRange {
                    start_row: 0,
                    end_row: 5,
                    start_column: 0,
                    end_column: 2,
                },
                kind: DataValidationKind::Date {
                    min_serial: 1.,
                    max_serial: 40000.,
                    operator: oo_schema::ValidationOperator::Between,
                },
                allow_blank: true,
                multiple: false,
                warning_only: false,
                error_message: None,
                option_colors: BTreeMap::new(),
            }],
        );
        for row in 0..=5 {
            for col in 0..=2 {
                assert_eq!(
                    rules
                        .iter()
                        .filter(|r| overlaps(r.range, point(row, col)))
                        .count(),
                    usize::from(col != 1 || row >= 2)
                );
            }
        }
    }
}
