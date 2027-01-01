//! Formula previews are derived by Office. A model reply can never provide a
//! cached result or a permission grant. Review the whole proposed batch at once.
use super::*;
use oo_schema::{CalculationMode, SheetModel, SpreadsheetModel};
use oo_spreadsheet::{
    ArrayProjection, CalculatedValue, CellAddress, FormulaDependencyIndex, FormulaReview,
    SpreadsheetCommandBatch, SpreadsheetEngine,
};

fn out_of_scope() -> AppError {
    AppError::BadRequest(
        "公式及其依赖只能引用本次发送的可见单元格，请一并选中源数据和结果格".into(),
    )
}

// Walk both sides of any existing formula whose result changes. Its original inputs
// may differ from the new ones when a formula is replaced by a literal.
fn check_dependencies(
    scope: &FormulaReview<'_>,
    formulas: &HashMap<CellAddress, &str>,
    granted: &HashSet<CellAddress>,
    policy: &spreadsheet_protection::Policy,
    mut todo: Vec<CellAddress>,
    followers: &HashMap<CellAddress, CellAddress>,
) -> Result<HashSet<CellAddress>, AppError> {
    let mut edges = HashMap::<CellAddress, HashSet<CellAddress>>::new();
    let mut checked = HashSet::new();
    while let Some(pos) = todo.pop() {
        if !checked.insert(pos.clone()) {
            continue;
        }
        if !granted.contains(&pos) {
            return Err(out_of_scope());
        }
        if let Some(anchor) = followers.get(&pos) {
            edges.entry(pos).or_default().insert(anchor.clone());
            todo.push(anchor.clone());
            continue;
        }
        let Some(formula) = formulas.get(&pos) else {
            continue;
        };
        let refs = scope.references(&pos.sheet_id, formula).ok_or_else(|| {
            AppError::BadRequest(
                "请检查公式与名称，只能引用本次已发送的区域，不支持外部数据、动态引用或易变函数"
                    .into(),
            )
        })?;
        let deps = edges.entry(pos).or_default();
        for (id, area) in refs {
            if !policy.can_view_range(&id, area) {
                return Err(AppError::Forbidden);
            }
            let size = u64::from(area.end_row - area.start_row + 1)
                * u64::from(area.end_column - area.start_column + 1);
            if size > granted.len() as u64 {
                return Err(out_of_scope());
            }
            for row in area.start_row..=area.end_row {
                for col in area.start_column..=area.end_column {
                    let point = CellAddress {
                        sheet_id: id.clone(),
                        row,
                        column: col,
                    };
                    if !granted.contains(&point) {
                        return Err(out_of_scope());
                    }
                    if deps.insert(point.clone()) {
                        todo.push(point);
                    }
                }
            }
        }
    }
    // Lazy IF/IFERROR evaluation alone cannot rule out a cycle.
    while !edges.is_empty() {
        let ready: HashSet<_> = edges
            .iter()
            .filter(|(_, deps)| deps.iter().all(|p| !edges.contains_key(p)))
            .map(|(p, _)| p.clone())
            .collect();
        if ready.is_empty() {
            return Err(AppError::BadRequest(
                "公式存在循环引用，请检查目标和引用区域".into(),
            ));
        }
        edges.retain(|p, _| !ready.contains(p));
    }
    Ok(checked)
}

fn literal(value: Option<&CalculatedValue>) -> Result<Value, AppError> {
    match value {
        Some(CalculatedValue::Blank) => Ok(Value::Null),
        Some(CalculatedValue::Bool(v)) => Ok(json!(v)),
        Some(CalculatedValue::Number(v)) if v.is_finite() => Ok(json!(v)),
        Some(CalculatedValue::Text(v)) if v.len() <= MAX_REVIEW_BYTES => Ok(json!(v)),
        _ => Err(AppError::BadRequest(
            "试算出现错误或结果过长，请检查公式和数据".into(),
        )),
    }
}

// All explicit edits are roots, including replaced formulas. Ordinary formulas
// that remain in the workbook keep their references. Also seed virtual cells:
// an unchanged array anchor may have a changed follower used by a scalar.
fn scalar_candidates(
    model: &SpreadsheetModel,
    before: &ArrayProjection<'_>,
    roots: Vec<CellAddress>,
) -> Result<Vec<CellAddress>, AppError> {
    let invalid = || AppError::BadRequest("无法核对联动公式，请检查引用范围后再提交".into());
    let mut candidates =
        FormulaDependencyIndex::review_dependents(model, &roots).map_err(|_| invalid())?;
    let roots: HashSet<_> = roots.into_iter().collect();
    candidates.retain(|at| !roots.contains(at) && !before.ranges().contains_key(at));
    Ok(candidates)
}

impl Selection {
    pub(super) fn attach_results(
        &self,
        model: &SpreadsheetModel,
        sheet: &SheetModel,
        filtered: &[[u32; 2]],
        commands: &[SpreadsheetCommand],
        policy: &spreadsheet_protection::Policy,
        preview: &mut Value,
    ) -> Result<(), AppError> {
        let before = ArrayProjection::new(model);
        let previous = before.ranges();
        let mut granted = self.source_cells(model, policy, previous)?;
        if !self.sources.is_empty() {
            preview["sourceRanges"] = json!(self.sources)
        }
        let has_formula = commands.iter().any(|cmd| {
            matches!(
                cmd,
                SpreadsheetCommand::SetCell {
                    formula: Some(_),
                    ..
                }
            )
        });
        let has_existing = model
            .sheets
            .iter()
            .any(|s| s.cells.iter().any(|c| c.formula.is_some()));
        if !has_formula && !has_existing {
            return Ok(());
        }
        let empty = HashSet::new();
        let visible = self.presented.as_ref().unwrap_or(&empty);
        let scope = FormulaReview::new(model, &sheet.id).ok_or_else(out_of_scope)?;
        // Build a dependency graph of the proposed state, not the stale original
        // formula or cached value at a location that will be replaced.
        for &(row, column) in visible {
            if (self.first.0..=self.last.0).contains(&row)
                && (self.first.1..=self.last.1).contains(&column)
                && !unavailable(&sheet.metadata, filtered, (row, column))
            {
                granted.insert(CellAddress {
                    sheet_id: sheet.id.clone(),
                    row,
                    column,
                });
            }
        }
        let mut formulas = HashMap::new();
        for source in model
            .sheets
            .iter()
            .filter(|s| granted.iter().any(|g| g.sheet_id == s.id))
        {
            for c in &source.cells {
                if let Some(formula) = c.formula.as_deref() {
                    let addr = CellAddress {
                        sheet_id: source.id.clone(),
                        row: c.row,
                        column: c.column,
                    };
                    if granted.contains(&addr) {
                        formulas.insert(addr, formula);
                    }
                }
            }
        }
        let originals = formulas.clone();
        let mut output = vec![];
        let mut touched = HashSet::new();
        for (i, cmd) in commands.iter().enumerate() {
            let SpreadsheetCommand::SetCell {
                row,
                column,
                formula,
                ..
            } = cmd
            else {
                return Err(AppError::Forbidden);
            };
            touched.insert((*row, *column));
            let addr = CellAddress {
                sheet_id: sheet.id.clone(),
                row: *row,
                column: *column,
            };
            if let Some(f) = formula {
                formulas.insert(addr.clone(), f);
                output.push((i, addr));
            } else {
                formulas.remove(&addr);
            }
        }
        let checked = check_dependencies(
            &scope,
            &formulas,
            &granted,
            policy,
            output.iter().map(|(_, a)| a.clone()).collect(),
            &HashMap::new(),
        )?;
        // A projected array child is not a blank input. Replacing the anchor
        // would also change cells that were never listed in this proposal.
        if previous.iter().any(|(anchor, area)| {
            anchor.sheet_id == sheet.id
                && checked
                    .iter()
                    .filter(|a| a.sheet_id == sheet.id)
                    .map(|a| (a.row, a.column))
                    .chain(touched.iter().copied())
                    .any(|(r, c)| {
                        (area.start_row..=area.end_row).contains(&r)
                            && (area.start_column..=area.end_column).contains(&c)
                    })
        }) {
            return Err(AppError::BadRequest("请避开动态数组及其溢出区域".into()));
        }

        // Execute the same semantic commands on a detached snapshot. No preview
        // is committed, published to collaborators, or saved in the undo journal.
        let invalid =
            || AppError::BadRequest("无法计算提案，请检查公式、输入和数据验证规则".into());
        let mut engine = SpreadsheetEngine::new(model.clone(), 0).map_err(|_| invalid())?;
        engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 0,
                commands: commands.to_vec(),
            })
            .map_err(|_| invalid())?;
        let after = ArrayProjection::new(engine.model());
        let current = after.ranges();
        if previous
            .iter()
            .any(|(addr, area)| current.get(addr) != Some(area))
        {
            return Err(AppError::BadRequest(
                "修改会改变已有数组的溢出范围，请在表格中核对后再编辑".into(),
            ));
        }
        let mut targets: Vec<_> = output.iter().map(|(_, addr)| addr.clone()).collect();
        let mut children = Vec::new();
        for (anchor, area) in current {
            if previous.contains_key(anchor) {
                continue;
            }
            if !output.iter().any(|(_, addr)| addr == anchor)
                || !policy.can_edit_range(&sheet.id, *area)
            {
                return Err(AppError::Forbidden);
            }
            let count = u64::from(area.end_row - area.start_row + 1)
                * u64::from(area.end_column - area.start_column + 1);
            if count > visible.len() as u64
                || area.end_row > self.last.0
                || area.end_column > self.last.1
            {
                return Err(out_of_scope());
            }
            for row in area.start_row..=area.end_row {
                for column in area.start_column..=area.end_column {
                    let pos = (row, column);
                    if pos == (anchor.row, anchor.column) {
                        continue;
                    }
                    let child = CellAddress {
                        sheet_id: sheet.id.clone(),
                        row,
                        column,
                    };
                    // A virtual child cannot also be an input to this batch:
                    // it would introduce an implicit dependency on its anchor.
                    if !visible.contains(&pos)
                        || checked.contains(&child)
                        || touched.contains(&pos)
                        || unavailable(&sheet.metadata, filtered, pos)
                    {
                        return Err(AppError::BadRequest(
                            "溢出需要已发送的可编辑空格，不能与其他输入或引用重叠".into(),
                        ));
                    }
                    targets.push(child.clone());
                    children.push((anchor, child));
                }
            }
        }
        let changed = before.changed_anchors(&after).map_err(|_| invalid())?;
        if has_existing {
            let mut affected = vec![];
            let mut roots: Vec<_> = touched
                .iter()
                .map(|&(row, column)| CellAddress {
                    sheet_id: sheet.id.clone(),
                    row,
                    column,
                })
                .chain(children.iter().map(|(_, child)| child.clone()))
                .collect();
            let next_filtered = filtered_rows(engine.model(), sheet)?;
            for anchor in &changed {
                let area = previous[anchor];
                if anchor.sheet_id != sheet.id || !policy.can_edit_range(&sheet.id, area) {
                    return Err(AppError::Forbidden);
                }
                for row in area.start_row..=area.end_row {
                    for column in area.start_column..=area.end_column {
                        let addr = CellAddress {
                            sheet_id: sheet.id.clone(),
                            row,
                            column,
                        };
                        if !granted.contains(&addr)
                            || unavailable(&sheet.metadata, &next_filtered, (row, column))
                        {
                            return Err(AppError::BadRequest(
                                "修改会影响已有数组，请一并选中完整可见的数组和源数据".into(),
                            ));
                        }
                        roots.push(addr.clone());
                        affected.push((Some(anchor), addr));
                    }
                }
            }
            let mut scalars = scalar_candidates(model, &before, roots)?;
            let addresses: Vec<_> = affected
                .iter()
                .map(|(_, a)| a)
                .chain(&scalars)
                .cloned()
                .collect();
            // References in an inactive branch may be unaffected. Compare the
            // results in memory, then authorize both input graphs before display.
            let old = before.calculate(&addresses).map_err(|_| invalid())?;
            let new = after.calculate(&addresses).map_err(|_| invalid())?;
            scalars.retain(|at| old.value(at) != new.value(at));
            for addr in &scalars {
                let (row, column) = (addr.row, addr.column);
                let area = oo_schema::GridRange {
                    start_row: row,
                    end_row: row,
                    start_column: column,
                    end_column: column,
                };
                if addr.sheet_id != sheet.id || !policy.can_edit_range(&sheet.id, area) {
                    return Err(AppError::Forbidden);
                }
                if !granted.contains(addr)
                    || unavailable(&sheet.metadata, &next_filtered, (row, column))
                {
                    return Err(AppError::BadRequest(
                        "修改会影响已有公式，请一并选中可见的结果格和源数据".into(),
                    ));
                }
                affected.push((None, addr.clone()));
            }
            let mut review = changed.clone();
            review.extend(scalars);
            // A reference to a virtual cell reads its parent formula. This
            // edge is implicit in the sheet model and can cross another spill.
            let followers = |projection: &ArrayProjection<'_>| {
                let mut map = HashMap::new();
                for (anchor, area) in projection.ranges() {
                    if anchor.sheet_id != sheet.id {
                        continue;
                    }
                    for addr in &granted {
                        if addr.sheet_id == sheet.id
                            && addr != anchor
                            && (area.start_row..=area.end_row).contains(&addr.row)
                            && (area.start_column..=area.end_column).contains(&addr.column)
                        {
                            map.insert(addr.clone(), anchor.clone());
                        }
                    }
                }
                map
            };
            check_dependencies(
                &scope,
                &originals,
                &granted,
                policy,
                review.clone(),
                &followers(&before),
            )?;
            check_dependencies(
                &scope,
                &formulas,
                &granted,
                policy,
                review,
                &followers(&after),
            )?;
            let mut diffs = vec![];
            let mut effects = vec![];
            let mut remaining = MAX_REVIEW_BYTES;
            for (anchor, addr) in affected {
                let v = literal(old.value(&addr))?;
                let next = literal(new.value(&addr))?;
                if v != next {
                    let (list, diff) = if let Some(anchor) = anchor {
                        (
                            &mut diffs,
                            json!({"cell":addr.a1(),"anchor":anchor.a1(),"before":v,"computed":next}),
                        )
                    } else {
                        let formula = originals.get(&addr).ok_or_else(invalid)?;
                        (
                            &mut effects,
                            json!({"cell":addr.a1(),"formula":formula,"before":v,"computed":next}),
                        )
                    };
                    remaining = remaining
                        .checked_sub(diff.to_string().len())
                        .ok_or_else(invalid)?;
                    list.push(diff);
                }
            }
            if (!effects.is_empty() || !diffs.is_empty())
                && model.metadata.calculation_mode == CalculationMode::Manual
            {
                preview["manualRecalculation"] = json!(true);
            }
            if !diffs.is_empty() {
                preview["recalculated"] = json!(diffs);
            }
            if !effects.is_empty() {
                preview["formulaEffects"] = json!(effects);
            }
        }
        if targets.is_empty() {
            return Ok(());
        }
        let values = after.calculate(&targets).map_err(|_| invalid())?;
        let result = |addr: &CellAddress| literal(values.value(addr));
        let mut spills = Vec::new();
        let mut remaining = MAX_REVIEW_BYTES;
        for (anchor, child) in children {
            let value = result(&child)?;
            remaining = remaining
                .checked_sub(value.to_string().len())
                .ok_or_else(invalid)?;
            spills.push(json!({"cell":child.a1(),"anchor":anchor.a1(),"computed":value}));
        }
        if !spills.is_empty() {
            preview["spill"] = json!(spills);
        }
        for (index, addr) in output {
            let value = result(&addr)?;
            let diff = if commands.len() == 1 {
                &mut *preview
            } else {
                &mut preview["cells"][index]
            };
            diff["computed"] = value;
            if model.metadata.calculation_mode == CalculationMode::Manual {
                diff["manual"] = json!(true);
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn assess(cells: Value, edits: Value, metadata: Value) -> Result<Value, AppError> {
        let model = serde_json::from_value(json!({
            "metadata":metadata,"sheets":[{"id":"s","name":"表","cells":cells}]
        }))
        .unwrap();
        let target = Selection::capture(
            json!({
                "sheetId":"s", "reviewCells":["A1","A2","A3","B1","B3","C1","C2","C3"]
            })
            .as_object()
            .unwrap(),
            "A1:C3",
        )
        .unwrap();
        let changes: Changes = serde_json::from_value(edits).unwrap();
        Ok(target.prepare(&model, &changes, &Default::default())?.0)
    }

    #[test]
    fn calculate_batch_including_forward_references_and_do_not_accept_a_supplied_result() {
        let data =
            json!([{"row":0,"column":0,"value":100},{"row":1,"column":0,"formula":"=A1+10"}]);
        let diff = assess(
            data,
            json!({"cells":[
                {"cell":"C1","formula":"=ROUND(A3*0.15,2)"},
                {"cell":"A3","formula":"=SUM(A1:A2)"},
                {"cell":"A1","value":120}
            ]}),
            json!({"calculationMode":"manual"}),
        )
        .unwrap();
        assert_eq!(diff["cells"][0]["computed"], 37.5);
        assert_eq!(diff["cells"][1]["computed"].as_f64(), Some(250.));
        assert_eq!(diff["cells"][1]["manual"], true);
        assert!(diff["cells"][2].get("computed").is_none());
        for invalid in [
            json!({"cell":"C1","formula":"=1","value":42}),
            json!({"cell":"C1","formula":"=1","computed":42}),
        ] {
            assert!(serde_json::from_value::<Changes>(invalid).is_err());
        }
    }

    #[test]
    fn scalar_recalculation_is_transitive_sorted_and_excludes_replaced_or_unchanged_cells() {
        let cells = json!([
            {"row":0,"column":0,"value":10},
            {"row":1,"column":0,"formula":"=A1+1"},
            {"row":2,"column":0,"formula":"=SUM(A1:A2)"},
            {"row":0,"column":1,"formula":"=IF(A1>0,1,2)"},
            {"row":0,"column":2,"formula":"=A3*2"},
            {"row":1,"column":2,"formula":"=A1>15"},
            {"row":2,"column":2,"formula":"=IF(A1>15,\"新\",\"旧\")"}
        ]);
        let diff = assess(
            cells,
            json!({"cells":[
                {"cell":"A1","value":20},{"cell":"A2","formula":"=A1+2"}
            ]}),
            json!({"calculationMode":"manual"}),
        )
        .unwrap();
        assert_eq!(diff["cells"][1]["computed"], 22.0);
        assert_eq!(diff["manualRecalculation"], true);
        assert_eq!(
            diff["formulaEffects"],
            json!([
                {"cell":"C1","formula":"=A3*2","before":42.0,"computed":84.0},
                {"cell":"C2","formula":"=A1>15","before":false,"computed":true},
                {"cell":"A3","formula":"=SUM(A1:A2)","before":21.0,"computed":42.0},
                {"cell":"C3","formula":"=IF(A1>15,\"新\",\"旧\")","before":"旧","computed":"新"}
            ])
        );
    }

    #[test]
    fn scalar_recalculation_rejects_unseen_cells_old_inputs_new_errors_and_fake_effects() {
        for (cells, edit) in [
            (
                json!([{"row":1,"column":1,"formula":"=A1+1"}]),
                json!({"cell":"A1","value":2}),
            ),
            (
                json!([{"row":0,"column":1,"formula":"=IF(TRUE,A1,B2)"}]),
                json!({"cell":"A1","value":2}),
            ),
            (
                json!([{"row":0,"column":0,"formula":"=B2"},{"row":1,"column":1,"value":12},
                {"row":0,"column":2,"formula":"=A1+1"}]),
                json!({"cell":"A1","value":2}),
            ),
            (
                json!([{"row":0,"column":0,"value":1},{"row":0,"column":2,"formula":"=1/A1"}]),
                json!({"cell":"A1","value":0}),
            ),
        ] {
            assert!(assess(cells, edit, json!({})).is_err());
        }
        assert!(serde_json::from_value::<Changes>(
            json!({"cell":"A1","value":2,"formulaEffects":[]})
        )
        .is_err());
    }

    #[test]
    fn scalar_recalculation_handles_interior_range_inputs_and_bound_names() {
        let names = json!({"namedRanges":[{"name":"Sales","sheetId":"s",
            "range":{"startRow":0,"endRow":2,"startColumn":0,"endColumn":0}}]});
        for formula in [
            "=SUM(Sales)",
            "=SUM(A1:A3)",
            "=SUM(A1 : A3)",
            "=SUM((A1):(A3))",
            "=SUM('表'!A1:'表'!A3)",
        ] {
            let cells = json!([{"row":1,"column":0,"value":12},
                {"row":0,"column":1,"formula":formula}]);
            let diff = assess(cells, json!({"cell":"A2","value":13}), names.clone()).unwrap();
            assert_eq!(diff["formulaEffects"][0]["computed"], 13.0, "{formula}");
        }
    }

    #[test]
    fn scalar_recalculation_follows_existing_and_new_virtual_array_cells() {
        let old = json!([
            {"row":0,"column":0,"value":10},{"row":1,"column":0,"value":20},
            {"row":0,"column":1,"formula":"=C2*2"},
            {"row":0,"column":2,"formula":"=SORT(A1:A2)"}
        ]);
        let diff = assess(old, json!({"cell":"A2","value":30}), json!({})).unwrap();
        assert_eq!(diff["recalculated"][0]["cell"], "C2");
        assert_eq!(
            diff["formulaEffects"],
            json!([
                {"cell":"B1","formula":"=C2*2","before":40.0,"computed":60.0}
            ])
        );
        let diff = assess(
            json!([{"row":0,"column":1,"formula":"=C2+1"}]),
            json!({"cell":"C1","formula":"=SEQUENCE(2)"}),
            json!({}),
        )
        .unwrap();
        assert_eq!(diff["formulaEffects"][0]["computed"], 3.0);
    }

    #[test]
    fn arrays_preview_all_children_and_reject_unseen_or_overlapping_outputs() {
        let changes = json!({"cell":"C1","formula":"=SEQUENCE(3,1,10,2)"});
        let result = assess(json!([]), changes.clone(), json!({})).unwrap();
        assert_eq!(result["computed"].as_f64(), Some(10.));
        assert_eq!(
            result["spill"],
            json!([
                {"anchor":"C1","cell":"C2","computed":12.0},
                {"anchor":"C1","cell":"C3","computed":14.0}
            ])
        );
        for edit in [
            json!({"cell":"C2","formula":"=SEQUENCE(3)"}),
            json!({"cell":"A1","formula":"=SEQUENCE(2,2)"}),
            json!({"cells":[changes.clone(),{"cell":"A2","formula":"=IF(TRUE,1,C2)"}]}),
            json!({"cells":[changes.clone(),{"cell":"C3","value":"阻挡"}]}),
            json!({"cell":"C1","formula":"=SEQUENCE(2,1,C2)"}),
        ] {
            assert!(
                assess(json!([]), edit.clone(), json!({})).is_err(),
                "{edit}"
            );
        }
        assert!(assess(json!([{"row":1,"column":2,"value":44}]), changes, json!({})).is_err());
    }

    #[test]
    fn literal_edits_cannot_erase_or_resize_existing_arrays() {
        let cells =
            json!([{"row":0,"column":0,"value":2},{"row":0,"column":2,"formula":"=SEQUENCE(A1)"}]);
        for cell in ["A1", "C1", "C2"] {
            assert!(
                assess(cells.clone(), json!({"cell":cell,"value":3}), json!({})).is_err(),
                "{cell}"
            );
        }
        assert!(assess(cells, json!({"cell":"A2","value":3}), json!({})).is_ok());
    }

    #[test]
    fn same_shape_preview_lists_only_changed_outputs_and_preserves_the_formula() {
        let cells = json!([
            {"row":0,"column":0,"value":10},{"row":1,"column":0,"value":20},
            {"row":0,"column":2,"formula":"=SORT(A1:A2)"}
        ]);
        let diff = assess(
            cells.clone(),
            json!({"cell":"A2","value":40}),
            json!({"calculationMode":"manual"}),
        )
        .unwrap();
        assert_eq!(diff["manualRecalculation"], true);
        assert_eq!(
            diff["recalculated"],
            json!([{"anchor":"C1","cell":"C2","before":20.0,"computed":40.0}])
        );
        assert_eq!(diff["cell"], "A2");
        assert!(diff.get("spill").is_none());
        let reordered = assess(
            cells.clone(),
            json!({"cell":"A2","formula":"=A1/2"}),
            json!({}),
        )
        .unwrap();
        assert_eq!(
            reordered["recalculated"],
            json!([
                {"anchor":"C1","cell":"C1","before":10.0,"computed":5.0},
                {"anchor":"C1","cell":"C2","before":20.0,"computed":10.0}
            ])
        );
        let unrelated = assess(cells, json!({"cell":"B1","value":42}), json!({})).unwrap();
        assert!(unrelated.get("recalculated").is_none());
    }

    #[test]
    fn changed_outputs_require_complete_grants_in_both_snapshots() {
        let edit = json!({"cell":"A1","value":42});
        for cells in [
            json!([{"row":0,"column":0,"value":1},{"row":0,"column":1,"formula":"=SEQUENCE(2,1,A1)"}]),
            json!([{"row":0,"column":0,"formula":"=B2"},{"row":1,"column":1,"value":123456},
                {"row":0,"column":2,"formula":"=SEQUENCE(2,1,A1)"}]),
            json!([{"row":0,"column":0,"value":1},{"row":0,"column":2,"formula":"=SEQUENCE(2,1,IF(TRUE,A1,B2))"}]),
        ] {
            assert!(assess(cells, edit.clone(), json!({})).is_err());
        }
    }

    #[test]
    fn named_ranges_resolve_actual_inputs_before_permission_and_cycle_checks() {
        let name = |r| {
            json!({"namedRanges":[{"name":"Sales","sheetId":"s",
            "range":{"startRow":0,"endRow":r,"startColumn":0,"endColumn":0}}]})
        };
        let cells = json!([{"row":0,"column":0,"value":30},{"row":1,"column":0,"value":20}]);
        let formula = json!({"cell":"C1","formula":"=SORT(Sales)"});
        let result = assess(cells.clone(), formula.clone(), name(1)).unwrap();
        assert_eq!(result["computed"].as_f64(), Some(20.));
        assert_eq!(result["spill"][0]["computed"].as_f64(), Some(30.));
        assert!(assess(cells.clone(), formula, name(3)).is_err());
        assert!(assess(cells, json!({"cell":"A2","formula":"=SUM(Sales)"}), name(1)).is_err());
    }

    #[test]
    fn indirect_out_of_selection_dependencies_cycles_errors_and_spills_are_rejected() {
        for formula in [
            "=SUM(B1:B3)",
            "=SUM(A1:A1048576)",
            "=IF(TRUE,1,B2)",
            "=1/0",
            "=SUM(C1:C3)",
            "=IF(FALSE,C3,1)",
            "=IFERROR(INDIRECT(\"A1\"),0)",
            "=NOW()",
        ] {
            assert!(
                assess(json!([]), json!({"cell":"C3","formula":formula}), json!({})).is_err(),
                "{formula}"
            );
        }
        for existing in ["=B2", "=A4", "=IF(TRUE,1,C3)", "=Other!A2"] {
            assert!(assess(
                json!([{"row":0,"column":0,"formula":existing}]),
                json!({"cell":"C3","formula":"=A1"}),
                json!({})
            )
            .is_err());
        }
        let array = json!([{"row":0,"column":0,"formula":"=SEQUENCE(2)"}]);
        assert!(assess(
            array.clone(),
            json!({"cell":"C3","formula":"=A2"}),
            json!({})
        )
        .is_err());
        assert!(assess(array, json!({"cell":"A1","formula":"=2"}), json!({})).is_err());
    }
}
