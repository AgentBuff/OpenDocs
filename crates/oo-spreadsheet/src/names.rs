//! Defined names refer to one rectangular range. Keep the original expression in
//! the workbook and bind only during calculation and dependency analysis.
use super::*;
use std::{borrow::Cow, collections::HashMap};

pub(super) fn valid_name(name: &str) -> bool {
    let mut chars = name.chars();
    if !chars.next().is_some_and(|c| c.is_alphabetic() || c == '_')
        || name.chars().count() > 255
        || !chars.all(formula::is_sheet_char)
    {
        return false;
    }
    let upper = name.to_ascii_uppercase();
    if matches!(upper.as_str(), "TRUE" | "FALSE" | "R" | "C") || upper.starts_with("_XLNM.") {
        return false;
    }
    let digits = |s: &str| s.bytes().all(|b| b.is_ascii_digit());
    if let Some((row, col)) = upper.strip_prefix('R').and_then(|t| t.split_once('C')) {
        if digits(row) && digits(col) {
            return false;
        }
    }
    let letters = name.bytes().take_while(u8::is_ascii_alphabetic).count();
    !(matches!(letters, 1..=4) && letters < name.len() && digits(&name[letters..]))
}

#[derive(Default)]
pub(super) struct Names<'a> {
    // Empty scope is workbook-wide. Sheet ids in a valid model are non-empty.
    by_scope: HashMap<&'a str, HashMap<String, &'a SpreadsheetNamedRange>>,
    sheets: HashMap<String, &'a str>,
}

impl<'a> Names<'a> {
    pub fn new(model: &'a SpreadsheetModel) -> Self {
        let mut index = Self::default();
        if model.metadata.named_ranges.is_empty() {
            return index;
        }
        for sheet in &model.sheets {
            for label in [&sheet.id, &sheet.name] {
                index
                    .sheets
                    .insert(label.trim().to_ascii_lowercase(), &sheet.id);
            }
        }
        for named in &model.metadata.named_ranges {
            if valid_name(&named.name) {
                index
                    .by_scope
                    .entry(named.scope_sheet_id.as_deref().unwrap_or_default())
                    .or_default()
                    .insert(named.name.to_ascii_lowercase(), named);
            }
        }
        index
    }

    /// An explicitly scoped cross-workbook reference must never fall back
    /// to another definition with the same spelling.
    pub(super) fn scoped(
        &self,
        scope: Option<&str>,
        name: &str,
    ) -> Option<&'a SpreadsheetNamedRange> {
        self.by_scope
            .get(scope.unwrap_or_default())?
            .get(&name.to_ascii_lowercase())
            .copied()
    }

    pub fn bind<'b>(&self, sheet: &str, formula: &'b str) -> Cow<'b, str> {
        self.rewrite(
            sheet,
            formula,
            |named| {
                let area = named.range;
                if area.end_row >= MAX_SHEET_ROWS || area.end_column >= MAX_SHEET_COLUMNS {
                    return Some("#REF!".into());
                }
                let mut s = format!(
                    "'{}'!${}${}",
                    named.sheet_id.replace('\'', "''"),
                    formula::column_label(area.start_column),
                    area.start_row + 1
                );
                if area.start_row != area.end_row || area.start_column != area.end_column {
                    s.push_str(&format!(
                        ":${}${}",
                        formula::column_label(area.end_column),
                        area.end_row + 1
                    ));
                }
                Some(s)
            },
            false,
        )
        .map_or(Cow::Borrowed(formula), Cow::Owned)
    }

    // Only match whole identifiers. Leave literals, functions, axis references,
    // absolute coordinates, external workbooks and the text inside quotes alone.
    fn rewrite(
        &self,
        sheet: &str,
        text: &str,
        replace: impl Fn(&SpreadsheetNamedRange) -> Option<String>,
        keep_scope: bool,
    ) -> Option<String> {
        if self.by_scope.is_empty() {
            return None;
        }
        let chars: Vec<char> = text.chars().collect();
        let mut out = String::new();
        let mut copied = 0;
        let mut i = 0;
        while i < chars.len() {
            if chars[i] == '"' {
                i = formula::skip_string(&chars, i);
                continue;
            }
            if chars[i] != '\'' && !formula::is_sheet_char(chars[i]) {
                i += 1;
                continue;
            }
            let start = i;
            let (prefix, word) = formula::parse_sheet_prefix(&chars, i);
            i = word;
            while i < chars.len() && formula::is_sheet_char(chars[i]) {
                i += 1;
            }
            if i == word {
                i += 1;
                continue;
            }
            if (start > 0 && matches!(chars[start - 1], '$' | ':' | ']' | '[' | '!' | '#'))
                || matches!(chars.get(i), Some('$' | ':' | ']' | '!' | '['))
                || formula::starts_call(&chars, i)
            {
                continue;
            }
            let key = chars[word..i]
                .iter()
                .collect::<String>()
                .to_ascii_lowercase();
            let local = match &prefix {
                Some(s) => self.sheets.get(&s.trim().to_ascii_lowercase()).copied(),
                None => Some(sheet),
            };
            let named = local
                .and_then(|id| self.by_scope.get(id)?.get(&key))
                .or_else(|| {
                    if prefix.is_none() {
                        self.by_scope.get("")?.get(&key)
                    } else {
                        None
                    }
                });
            let Some(replacement) = named.and_then(|n| replace(n)) else {
                continue;
            };
            let stop = if keep_scope && replacement != "#REF!" {
                word
            } else {
                start
            };
            out.extend(&chars[copied..stop]);
            out.push_str(&replacement);
            copied = i;
        }
        if copied == 0 {
            return None;
        }
        out.extend(&chars[copied..]);
        Some(out)
    }
}

// Keep the displayed cell content and tooltip untouched. Removing a name
// leaves a fixed link to the last address, even if the name is reused.
fn update_links(
    sheet: &SheetModel,
    updated: &mut Option<SheetModel>,
    matches: impl Fn(&oo_schema::NamedRangeKey) -> bool,
    next: Option<&SpreadsheetNamedRange>,
) {
    for (index, cell) in sheet.cells.iter().enumerate() {
        let Some(mut link) = cell.internal_link() else {
            continue;
        };
        if !link.named_range.as_ref().is_some_and(&matches) {
            continue;
        }
        if let Some(named) = next {
            link = named.into();
        } else {
            link.named_range = None;
        }
        updated.get_or_insert_with(|| sheet.clone()).cells[index]
            .attrs
            .insert(
                oo_schema::CELL_INTERNAL_LINK.into(),
                serde_json::json!(link),
            );
    }
}

impl SpreadsheetEngine {
    // If a structural change removes a local definition, never silently
    // fall back to a different workbook-wide range with the same spelling.
    pub(super) fn invalidate_removed_names(
        &mut self,
        remaining: &[SpreadsheetNamedRange],
        deleting_sheet: Option<&str>,
        mutations: &mut Vec<SpreadsheetMutation>,
        invalidation: &mut Invalidation,
    ) -> Result<(), SpreadsheetEngineError> {
        if self.model.metadata.named_ranges.len() == remaining.len() {
            return Ok(());
        }
        let retained: std::collections::HashSet<_> = remaining
            .iter()
            .map(|n| (n.scope_sheet_id.as_deref(), n.name.as_str()))
            .collect();
        let names = Names::new(&self.model);
        let changes: Vec<_> = self
            .model
            .sheets
            .iter()
            .filter(|sheet| Some(sheet.id.as_str()) != deleting_sheet)
            .filter_map(|sheet| {
                let mut updated = rewrite_expressions(sheet, |text| {
                    names.rewrite(
                        &sheet.id,
                        text,
                        |n| {
                            (!retained.contains(&(n.scope_sheet_id.as_deref(), n.name.as_str())))
                                .then(|| "#REF!".into())
                        },
                        true,
                    )
                });
                // The target sheet can survive deletion of the local scope.
                if let Some(id) = deleting_sheet {
                    update_links(
                        sheet,
                        &mut updated,
                        |key| key.scope_sheet_id.as_deref() == Some(id),
                        None,
                    );
                }
                updated
            })
            .collect();
        for updated in changes {
            self.emit_sheet_change(updated.id.clone(), updated, mutations, invalidation)?;
        }
        Ok(())
    }

    pub(super) fn edit_name(
        &mut self,
        original: Option<SpreadsheetNamedRange>,
        next: Option<SpreadsheetNamedRange>,
        mutations: &mut Vec<SpreadsheetMutation>,
        invalidation: &mut Invalidation,
    ) -> Result<(), SpreadsheetEngineError> {
        let invalid = |s: &str| SpreadsheetEngineError::InvalidMutation(s.into());
        let before = self.model.metadata.named_ranges.clone();
        let mut after = before.clone();
        let index = original
            .as_ref()
            .map(|old| {
                before
                    .iter()
                    .position(|n| n == old)
                    .ok_or_else(|| invalid("名称已变更或删除，请重新选择"))
            })
            .transpose()?;
        if let Some(new) = next.as_ref() {
            if !valid_name(&new.name) {
                return Err(invalid(
                    "名称须以字母、汉字或下划线开头，不能与单元格地址或保留字冲突",
                ));
            }
            if original
                .as_ref()
                .is_some_and(|old| old.scope_sheet_id != new.scope_sheet_id)
            {
                return Err(invalid("编辑名称时不能更换作用域"));
            }
            sheet_index(&self.model, &new.sheet_id)?;
            if let Some(id) = &new.scope_sheet_id {
                sheet_index(&self.model, id)?;
            }
            let r = new.range;
            if r.end_row >= MAX_SHEET_ROWS
                || r.end_column >= MAX_SHEET_COLUMNS
                || r.start_row > r.end_row
                || r.start_column > r.end_column
            {
                return Err(invalid("名称引用的区域不正确"));
            }
            if before.iter().enumerate().any(|(i, n)| {
                Some(i) != index
                    && n.scope_sheet_id == new.scope_sheet_id
                    && n.name.eq_ignore_ascii_case(&new.name)
            }) {
                return Err(invalid("此作用域已有同名区域"));
            }
            if let Some(i) = index {
                after[i] = new.clone();
            } else {
                after.push(new.clone());
            }
        } else if let Some(i) = index {
            after.remove(i);
        } else {
            return Err(invalid("缺少需要修改的名称"));
        }
        if before == after {
            return Ok(());
        }
        if let Some(old) = original.as_ref() {
            let renamed = next.as_ref().map(|n| &n.name) != Some(&old.name);
            let names = Names::new(&self.model);
            let mut changes = Vec::new();
            for sheet in &self.model.sheets {
                let mut updated = if renamed {
                    rewrite_expressions(sheet, |text| {
                        names.rewrite(
                            &sheet.id,
                            text,
                            |n| {
                                (n == old).then(|| {
                                    next.as_ref()
                                        .map_or_else(|| "#REF!".into(), |new| new.name.clone())
                                })
                            },
                            true,
                        )
                    })
                } else {
                    None
                };
                if updated.is_some()
                    && old.scope_sheet_id.is_none()
                    && next.as_ref().is_some_and(|new| {
                        names
                            .by_scope
                            .get(sheet.id.as_str())
                            .is_some_and(|scope| scope.contains_key(&new.name.to_ascii_lowercase()))
                    })
                {
                    return Err(invalid("新名称与公式所在工作表的局部名称冲突"));
                }
                update_links(
                    sheet,
                    &mut updated,
                    |key| key.name == old.name && key.scope_sheet_id == old.scope_sheet_id,
                    next.as_ref(),
                );
                if let Some(updated) = updated {
                    changes.push(updated);
                }
            }
            for updated in changes {
                self.emit_sheet_change(updated.id.clone(), updated, mutations, invalidation)?;
            }
        }
        let mutation = SpreadsheetMutation::NamedRangesChanged { before, after };
        apply_mutation(&mut self.model, &mutation)?;
        mutations.push(mutation);
        invalidation.changed_containers.push(workbook_ref());
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use SpreadsheetCommand::*;

    fn engine() -> SpreadsheetEngine {
        SpreadsheetEngine::new(
            SpreadsheetModel {
                sheets: [("s", "Data's"), ("t", "汇总")]
                    .into_iter()
                    .map(|(id, name)| SheetModel {
                        id: id.into(),
                        name: name.into(),
                        ..Default::default()
                    })
                    .collect(),
                ..Default::default()
            },
            0,
        )
        .unwrap()
    }
    fn named(name: &str, local: bool, end: u32) -> SpreadsheetNamedRange {
        SpreadsheetNamedRange {
            name: name.into(),
            sheet_id: "s".into(),
            scope_sheet_id: local.then(|| "s".into()),
            range: GridRange {
                start_row: 0,
                end_row: end,
                start_column: 0,
                end_column: 0,
            },
        }
    }
    fn define(n: &SpreadsheetNamedRange) -> SpreadsheetCommand {
        EditNamedRange {
            before: None,
            after: Some(n.clone()),
        }
    }
    fn apply(
        e: &mut SpreadsheetEngine,
        commands: Vec<SpreadsheetCommand>,
    ) -> Result<SpreadsheetChangeSet, SpreadsheetEngineError> {
        e.execute(SpreadsheetCommandBatch {
            base_revision: e.revision(),
            commands,
        })
    }
    fn set(sheet: &str, row: u32, column: u32, text: &str) -> SpreadsheetCommand {
        let formula = text.starts_with('=');
        SetCell {
            sheet_id: sheet.into(),
            row,
            column,
            value: (!formula).then(|| serde_json::json!(text.parse::<u32>().unwrap())),
            formula: formula.then(|| text.into()),
            attrs: Default::default(),
        }
    }
    fn target() -> CellAddress {
        CellAddress {
            sheet_id: "t".into(),
            row: 0,
            column: 0,
        }
    }
    fn number(e: &SpreadsheetEngine, expected: f64) {
        assert_eq!(
            calculate(e.model()).unwrap().value(&target()),
            Some(&CalculatedValue::Number(expected))
        );
    }
    #[test]
    fn bound_links_follow_exact_definition_and_detach_on_removal() {
        let mut e = engine();
        let global = named("Budget", false, 1);
        let local = named("Budget", true, 1);
        let link = |column, named: &SpreadsheetNamedRange| SetCellInternalLink {
            sheet_id: "t".into(),
            row: 0,
            column,
            target: named.into(),
            text: Some("目录".into()),
            tooltip: Some("明细".into()),
        };
        apply(
            &mut e,
            vec![
                define(&global),
                define(&local),
                link(0, &global),
                link(1, &local),
            ],
        )
        .unwrap();
        let original = e.model().clone();
        assert!(apply(&mut e, vec![link(2, &named("Budget", true, 3))]).is_err());
        assert_eq!(e.model(), &original);
        let moved = SpreadsheetNamedRange {
            sheet_id: "t".into(),
            ..named("Budget", true, 3)
        };
        let edit = |old: &SpreadsheetNamedRange, after| EditNamedRange {
            before: Some(old.clone()),
            after,
        };
        apply(&mut e, vec![edit(&local, Some(moved.clone()))]).unwrap();
        let links = |e: &SpreadsheetEngine| {
            e.model()
                .sheets
                .iter()
                .flat_map(|s| &s.cells)
                .filter_map(|c| c.internal_link())
                .collect::<Vec<_>>()
        };
        assert_eq!(links(&e), vec![(&global).into(), (&moved).into()]);
        let renamed = SpreadsheetNamedRange {
            name: "合计".into(),
            ..moved.clone()
        };
        apply(&mut e, vec![edit(&moved, Some(renamed.clone()))]).unwrap();
        assert_eq!(links(&e), vec![(&global).into(), (&renamed).into()]);
        apply(
            &mut e,
            vec![InsertRows {
                sheet_id: "t".into(),
                at: 1,
                count: 2,
            }],
        )
        .unwrap();
        assert_eq!(links(&e)[1].range.end_row, 5);
        e.undo().unwrap();
        let before_delete = e.model().clone();
        apply(
            &mut e,
            vec![edit(&renamed, None), define(&named("合计", true, 9))],
        )
        .unwrap();
        assert!(links(&e)[1].named_range.is_none());
        assert_eq!(links(&e)[1].range, renamed.range);
        assert_eq!(e.model().sheets[1].cells[1].link_tooltip(), Some("明细"));
        e.undo().unwrap();
        assert_eq!(e.model(), &before_delete);
        apply(
            &mut e,
            vec![DeleteSheet {
                sheet_id: "s".into(),
            }],
        )
        .unwrap();
        assert_eq!(links(&e).len(), 1);
        assert!(links(&e)[0].named_range.is_none());
        e.undo().unwrap();
        assert_eq!(e.model(), &before_delete);
    }

    #[test]
    fn workbook_scope_local_shadow_qualified_rename_delete_and_undo() {
        let mut e = engine();
        let all = named("销售额", false, 1);
        let local = named("销售额", true, 0);
        apply(
            &mut e,
            vec![
                define(&all),
                define(&local),
                set("s", 0, 0, "7"),
                set("s", 1, 0, "4"),
                set("s", 0, 1, "=销售额*2"),
                set("t", 0, 0, "=SUM(销售额)+'Data''s'!销售额"),
                set("t", 1, 0, "=IF(TRUE,\"销售额\",\"其他\")"),
            ],
        )
        .unwrap();
        number(&e, 18.0);
        let total = named("Total", false, 1);
        apply(
            &mut e,
            vec![EditNamedRange {
                before: Some(all.clone()),
                after: Some(total.clone()),
            }],
        )
        .unwrap();
        assert_eq!(
            e.model().sheets[1].cells[0].formula.as_deref(),
            Some("=SUM(Total)+'Data''s'!销售额")
        );
        assert_eq!(
            e.model().sheets[1].cells[1].formula.as_deref(),
            Some("=IF(TRUE,\"销售额\",\"其他\")")
        );
        assert_eq!(
            e.model().sheets[0].cells[1].formula.as_deref(),
            Some("=销售额*2")
        );
        apply(
            &mut e,
            vec![RenameSheet {
                sheet_id: "s".into(),
                name: "明 细".into(),
            }],
        )
        .unwrap();
        number(&e, 18.0);
        assert_eq!(
            e.model().sheets[1].cells[0].formula.as_deref(),
            Some("=SUM(Total)+'明 细'!销售额")
        );
        apply(
            &mut e,
            vec![EditNamedRange {
                before: Some(local),
                after: None,
            }],
        )
        .unwrap();
        assert_eq!(
            e.model().sheets[1].cells[0].formula.as_deref(),
            Some("=SUM(Total)+#REF!")
        );
        e.undo().unwrap();
        number(&e, 18.0);
        e.redo().unwrap();
        assert!(matches!(
            calculate(e.model()),
            Err(FormulaCalculationError::InvalidReference { .. })
        ));
    }
    #[test]
    fn bindings_follow_retarget_insert_and_dependency_refresh() {
        let mut e = engine();
        let all = named("Sales", false, 1);
        apply(
            &mut e,
            vec![
                define(&all),
                set("s", 0, 0, "7"),
                set("s", 1, 0, "4"),
                set("t", 0, 0, "=SUM(sAlEs)"),
            ],
        )
        .unwrap();
        number(&e, 11.0);
        let graph = FormulaDependencyIndex::from_validated_model(e.model()).unwrap();
        assert_eq!(graph.dependencies_of(&target()).len(), 2);
        let changes = apply(&mut e, vec![set("s", 1, 0, "8")]).unwrap();
        assert!(changes
            .invalidation
            .changed_entities
            .contains(&cell_ref(&target())));
        number(&e, 15.0);
        apply(
            &mut e,
            vec![InsertRows {
                sheet_id: "s".into(),
                at: 1,
                count: 1,
            }],
        )
        .unwrap();
        assert_eq!(e.model().metadata.named_ranges[0].range.end_row, 2);
        number(&e, 15.0);
        let first = named("Sales", false, 0);
        apply(
            &mut e,
            vec![EditNamedRange {
                before: Some(named("Sales", false, 2)),
                after: Some(first),
            }],
        )
        .unwrap();
        number(&e, 7.0);
        let changes = apply(&mut e, vec![set("s", 2, 0, "99")]).unwrap();
        assert!(!changes
            .invalidation
            .changed_entities
            .contains(&cell_ref(&target())));
        e.undo().unwrap();
        e.undo().unwrap();
        number(&e, 15.0);
    }
    #[test]
    fn reject_reserved_addresses_and_stale_replacements_atomically() {
        let mut e = engine();
        let all = named("Total", false, 1);
        apply(&mut e, vec![define(&all)]).unwrap();
        for invalid in [
            "a1",
            "R9C5",
            "R",
            "true",
            "销售 额",
            "x!y",
            "0x",
            "total",
            "_xlnm.Print_Area",
            "",
        ] {
            assert!(
                apply(
                    &mut e,
                    vec![set("s", 0, 0, "42"), define(&named(invalid, false, 1))]
                )
                .is_err(),
                "{invalid}"
            );
            assert!(e.model().sheets[0].cells.is_empty());
        }
        assert!(apply(
            &mut e,
            vec![EditNamedRange {
                before: Some(named("Total", false, 0)),
                after: None
            }]
        )
        .is_err());
        assert_eq!(e.revision(), 1);
    }
    #[test]
    fn removing_local_target_does_not_rebind_to_global_name() {
        let mut e = engine();
        let global = SpreadsheetNamedRange {
            sheet_id: "t".into(),
            ..named("收入", false, 0)
        };
        apply(
            &mut e,
            vec![
                define(&global),
                define(&named("收入", true, 0)),
                set("s", 0, 0, "4"),
                set("t", 0, 0, "9"),
                set("s", 1, 1, "=收入"),
            ],
        )
        .unwrap();
        apply(
            &mut e,
            vec![DeleteRows {
                sheet_id: "s".into(),
                at: 0,
                count: 1,
            }],
        )
        .unwrap();
        assert_eq!(
            e.model().sheets[0].cells[0].formula.as_deref(),
            Some("=#REF!")
        );
        assert_eq!(e.model().metadata.named_ranges, vec![global]);
        e.undo().unwrap();
        assert_eq!(
            e.model().sheets[0].cells[1].formula.as_deref(),
            Some("=收入")
        );
        assert_eq!(e.model().metadata.named_ranges.len(), 2);
    }
    #[test]
    fn calls_strings_and_axis_references_do_not_capture_names() {
        let mut e = engine();
        apply(
            &mut e,
            vec![
                define(&named("Sum", false, 0)),
                define(&named("A", false, 0)),
                set("s", 0, 0, "3"),
                set("t", 0, 0, "=SUM(Sum,A,'Data''s'!A:A)"),
            ],
        )
        .unwrap();
        number(&e, 9.0);
    }
}
