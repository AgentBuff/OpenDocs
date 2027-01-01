//! Array results are views over the selected cells. No child is
//! written into a snapshot. Authorize and reserve the entire output before
//! exposing even one value, including when the anchor is outside the viewport.
use super::*;
use oo_schema::GridRange;
use std::collections::HashSet;
pub(super) const MAX_OUTPUT: u32 = 100_000;

#[derive(Clone, PartialEq)]
pub(super) enum Source {
    Local(CellAddress),
    Frozen(Result<CalculatedValue, FormulaCalculationError>),
}

#[derive(Default, PartialEq)]
pub(super) struct Layout {
    pub(super) ranges: BTreeMap<CellAddress, (u32, u32)>,
    pub(super) slots: BTreeMap<CellAddress, (CellAddress, Source)>,
    pub(super) blocked: HashSet<CellAddress>,
}

pub(super) fn candidate(s: &str) -> bool {
    let s = s
        .trim_start()
        .trim_start_matches('=')
        .trim_start_matches(|c: char| c == '(' || c.is_whitespace());
    s.split_once('(').is_some_and(|(name, _)| {
        arrays::supported(name.trim())
            || (arrays::guard(name.trim()) && rectangular_array_formula(s))
    }) || s
        .trim_end_matches(|c: char| c == ')' || c.is_whitespace())
        .ends_with('#')
        || s.get(..7)
            .is_some_and(|s| s.eq_ignore_ascii_case("XLOOKUP"))
}

pub(crate) fn has_candidates(model: &SpreadsheetModel) -> bool {
    model.sheets.iter().any(|sheet| {
        sheet
            .cells
            .iter()
            .any(|c| c.formula.as_deref().is_some_and(candidate))
    })
}

impl Layout {
    fn reserve(
        &mut self,
        calc: &Calculator,
        at: &CellAddress,
        width: u32,
        height: u32,
        visible: &impl Fn(&str, GridRange) -> bool,
        mut value: impl FnMut(u32) -> Source,
    ) {
        let count = width.saturating_mul(height);
        if count == 1 {
            self.ranges.insert(at.clone(), (1, 1));
            return;
        }
        let dest = GridRange {
            start_row: at.row,
            start_column: at.column,
            end_row: at.row.saturating_add(height - 1),
            end_column: at.column.saturating_add(width - 1),
        };
        let Some(sheet) = calc.model.sheets.iter().find(|s| s.id == at.sheet_id) else {
            return;
        };
        let addr = |i| CellAddress {
            sheet_id: at.sheet_id.clone(),
            row: at.row + i / width,
            column: at.column + i % width,
        };
        if count > MAX_OUTPUT
            || self.slots.len() + count as usize - 1 > MAX_OUTPUT as usize
            || dest.end_row >= crate::MAX_SHEET_ROWS
            || dest.end_column >= crate::MAX_SHEET_COLUMNS
            || !visible(&sheet.id, dest)
            || sheet.metadata.merged_ranges.iter().any(|m| {
                m.start_row <= dest.end_row
                    && at.row <= m.end_row
                    && m.start_column <= dest.end_column
                    && at.column <= m.end_column
            })
            || (1..count).any(|i| {
                let child = addr(i);
                self.slots.contains_key(&child)
                    || calc
                        .context
                        .is_some_and(|ctx| ctx.imports.spills.contains_key(&child))
                    || calc.cell_at(&child).is_some_and(|c| {
                        c.formula.is_some()
                            || c.value.as_ref().is_some_and(|v| !v.is_null())
                            || !c.attrs.is_empty()
                    })
            })
        {
            self.blocked.insert(at.clone());
            return;
        }
        self.ranges.insert(at.clone(), (width, height));
        for i in 1..count {
            self.slots.insert(addr(i), (at.clone(), value(i)));
        }
    }

    pub(super) fn place(&self, model: &mut SpreadsheetModel) {
        if self.slots.is_empty() {
            return;
        }
        for sheet in &mut model.sheets {
            let mut added = false;
            let existing: HashSet<_> = sheet.cells.iter().map(|c| (c.row, c.column)).collect();
            for a in self.slots.keys().filter(|a| a.sheet_id == sheet.id) {
                if !existing.contains(&(a.row, a.column)) {
                    sheet.cells.push(CellModel {
                        row: a.row,
                        column: a.column,
                        ..Default::default()
                    });
                    added = true;
                }
            }
            if added {
                sheet.cells.sort_by_key(|c| (c.row, c.column));
            }
        }
    }
}

impl CalculationContext {
    pub(crate) fn place_array_cells(&self, model: &mut SpreadsheetModel) {
        self.arrays.place(model);
    }

    pub(crate) fn derived_cells(&self) -> impl Iterator<Item = &CellAddress> {
        self.arrays.slots.keys().chain(self.imports.spills.keys())
    }
    pub(super) fn prepare_arrays(
        &mut self,
        model: &SpreadsheetModel,
        visible: impl Fn(&str, GridRange) -> bool,
        previous: Option<&Self>,
    ) {
        let names = crate::names::Names::new(model);
        let mut candidates = BTreeMap::new();
        for sheet in &model.sheets {
            for cell in &sheet.cells {
                let Some(formula) = cell.formula.as_deref().filter(|s| candidate(s)) else {
                    continue;
                };
                let at = CellAddress {
                    sheet_id: sheet.id.clone(),
                    row: cell.row,
                    column: cell.column,
                };
                let Ok(Expr::Function { name, args }) =
                    Parser::new(&names.bind(&sheet.id, formula)).parse(&at)
                else {
                    continue;
                };
                if arrays::returns_array(&name, &args) || name.eq_ignore_ascii_case("ANCHORARRAY") {
                    candidates.insert(at, Expr::Function { name, args });
                    continue;
                }
                if !name.eq_ignore_ascii_case("XLOOKUP") || !(3..=6).contains(&args.len()) {
                    continue;
                }
                // Equal one-dimensional ranges have no implicit followers.
                if let (Expr::Range { start: a, end: b }, Expr::Range { start: c, end: d }) =
                    (&args[1], &args[2])
                {
                    if (a.row == b.row && c.row == d.row && a.column != b.column)
                        || (a.column == b.column && c.column == d.column && a.row != b.row)
                    {
                        continue;
                    }
                }
                candidates.insert(at, Expr::Function { name, args });
            }
        }
        if candidates.is_empty() {
            return;
        }
        let mut frozen: BTreeMap<&CellAddress, Vec<(&CellAddress, &Source)>> = BTreeMap::new();
        if let Some(old) = previous {
            for (child, (parent, source)) in &old.arrays.slots {
                if self.formulas.contains_key(parent) {
                    frozen.entry(parent).or_default().push((child, source));
                }
            }
        }
        // A lookup key may itself be a virtual result, including a later
        // anchor in address order. Resolve aliases to a fixed point. Do not
        // publish partial results from oscillating or too-deep dependencies.
        for _ in 0..16 {
            let Ok(mut calc) = Calculator::new(model) else {
                return;
            };
            calc.context = Some(self);
            let mut next = Layout::default();
            for (at, expr) in &candidates {
                if self.formulas.contains_key(at) {
                    if let Some(children) = frozen.get(at) {
                        next.reserve(
                            &calc,
                            at,
                            children.last().unwrap().0.column - at.column + 1,
                            children.last().unwrap().0.row - at.row + 1,
                            &visible,
                            |i| children[i as usize - 1].1.clone(),
                        );
                    } else if previous.is_some_and(|old| old.arrays.ranges.get(at) == Some(&(1, 1)))
                    {
                        next.ranges.insert(at.clone(), (1, 1));
                    }
                    continue;
                }
                let selection = match expr {
                    Expr::Function { name, args } if name.eq_ignore_ascii_case("XLOOKUP") => {
                        calc.xlookup_selection(at, args).ok().flatten()
                    }
                    _ => calc.matrix(at, expr).ok(),
                };
                let Some(selection) = selection else { continue };
                // Only a real dynamic array has a valid one-cell # reference.
                if selection.height == 1
                    && selection.width == 1
                    && matches!(expr,Expr::Function{name,..} if name.eq_ignore_ascii_case("XLOOKUP"))
                {
                    continue;
                }
                next.reserve(
                    &calc,
                    at,
                    selection.width,
                    selection.height,
                    &visible,
                    |i| {
                        let (row, col) = (i / selection.width, i % selection.width);
                        match &selection.source {
                            MatrixSource::Local(origin) => Source::Local(CellAddress {
                                sheet_id: origin.sheet_id.clone(),
                                row: origin.row + row,
                                column: origin.column + col,
                            }),
                            MatrixSource::Computed(buffer) => Source::Frozen(buffer.get(row, col)),
                            MatrixSource::Values(values, stride) => {
                                let v = values[(row * stride + col) as usize].clone();
                                Source::Frozen(Ok(if v == CalculatedValue::Blank {
                                    CalculatedValue::Number(0.)
                                } else {
                                    v
                                }))
                            }
                        }
                    },
                );
            }
            if next == self.arrays {
                return;
            }
            self.arrays = next;
        }
        self.arrays = Layout {
            blocked: candidates.into_keys().collect(),
            ..Default::default()
        };
    }

    pub(crate) fn spill_anchor(&self, at: &CellAddress) -> Option<&CellAddress> {
        self.arrays.slots.get(at).map(|(anchor, _)| anchor)
    }
    pub(crate) fn extent(&self, sheet_id: &str) -> Option<Value> {
        let (rows, columns) = self
            .imports
            .spills
            .keys()
            .chain(self.arrays.slots.keys())
            .filter(|a| a.sheet_id == sheet_id)
            .fold((0, 0), |(r, c), a| (r.max(a.row + 1), c.max(a.column + 1)));
        (rows != 0).then(|| serde_json::json!({"rows":rows,"columns":columns}))
    }
}

pub(crate) fn local(model: &SpreadsheetModel) -> Option<CalculationContext> {
    local_visible(model, |_, _| true)
}

pub(crate) fn local_visible(
    model: &SpreadsheetModel,
    visible: impl Fn(&str, GridRange) -> bool,
) -> Option<CalculationContext> {
    if !has_candidates(model) {
        return None;
    }
    let mut ctx = CalculationContext::default();
    ctx.prepare_arrays(model, visible, None);
    (!ctx.arrays.ranges.is_empty() || !ctx.arrays.blocked.is_empty()).then_some(ctx)
}

/// Identify rectangular results before treating XLSX followers as caches.
/// A scalar error handler must never cause ordinary data to be discarded.
pub fn rectangular_array_formula(formula: &str) -> bool {
    // Workbooks may use named ranges. Their definitions are not bound yet
    // when XLSX cell metadata is read, so inspect only the outer calls.
    let mut input = formula.trim_start().trim_start_matches('=');
    loop {
        input = input.trim_start_matches(|c: char| c == '(' || c.is_whitespace());
        if let Some((name, tail)) = input.split_once('(') {
            if arrays::guard(name.trim()) {
                input = tail;
                continue;
            }
            if arrays::supported(name.trim()) {
                return true;
            }
        }
        if !input.contains('#') {
            return false;
        }
        let tokens = Lexer::new(input).tokenize();
        return matches!(
            tokens.as_slice(),
            [
                Token::Reference(_),
                Token::Spill,
                Token::End | Token::Comma | Token::RightParen,
                ..
            ]
        );
    }
}

/// XLSX dynamic array extents. Do not synthesize persisted child cells.
/// A miss or blocked output still needs a dynamic marker for a later edit.
pub fn dynamic_array_anchors(model: &SpreadsheetModel) -> BTreeMap<CellAddress, GridRange> {
    let mut result = BTreeMap::new();
    if !has_candidates(model) {
        return result;
    }
    let names = crate::names::Names::new(model);
    for sheet in &model.sheets {
        for c in &sheet.cells {
            let Some(formula) = c.formula.as_deref().filter(|s| candidate(s)) else {
                continue;
            };
            let at = CellAddress {
                sheet_id: sheet.id.clone(),
                row: c.row,
                column: c.column,
            };
            if let Ok(Expr::Function { name, args }) =
                Parser::new(&names.bind(&sheet.id, formula)).parse(&at)
            {
                if arrays::returns_array(&name, &args)
                    || name.eq_ignore_ascii_case("ANCHORARRAY")
                    || name.eq_ignore_ascii_case("XLOOKUP")
                        && matches!(args.get(2),Some(Expr::Range{start,end}) if start.row!=end.row && start.column!=end.column)
                {
                    result.insert(
                        at,
                        GridRange {
                            start_row: c.row,
                            end_row: c.row,
                            start_column: c.column,
                            end_column: c.column,
                        },
                    );
                }
            }
        }
    }
    result
}

/// A read-only projection for comparing the effects of a transaction. Build
/// the layout once per snapshot and never materialize followers in the model.
pub struct ArrayProjection<'a> {
    model: &'a SpreadsheetModel,
    context: Option<CalculationContext>,
    ranges: BTreeMap<CellAddress, GridRange>,
}

impl<'a> ArrayProjection<'a> {
    pub fn new(model: &'a SpreadsheetModel) -> Self {
        let context = local(model);
        let ranges = ranges_for_context(model, context.as_ref());
        Self {
            model,
            context,
            ranges,
        }
    }

    pub fn ranges(&self) -> &BTreeMap<CellAddress, GridRange> {
        &self.ranges
    }

    pub fn calculate(
        &self,
        targets: &[CellAddress],
    ) -> Result<CalculationResult, FormulaCalculationError> {
        calculate_targets_using(self.model, targets, self.context.as_ref())
    }

    /// Identify existing arrays that changed, including changes confined to
    /// virtual followers. Only return anchors. A caller must authorize outputs
    /// and dependencies separately before exposing any values.
    pub fn changed_anchors(
        &self,
        next: &Self,
    ) -> Result<Vec<CellAddress>, FormulaCalculationError> {
        if self.ranges.is_empty() {
            return Ok(vec![]);
        }
        let mut before = Calculator::new(self.model)?;
        before.context = self.context.as_ref();
        let mut after = Calculator::new(next.model)?;
        after.context = next.context.as_ref();
        let mut changed = vec![];
        'arrays: for (anchor, area) in &self.ranges {
            if next.ranges.get(anchor) != Some(area) {
                changed.push(anchor.clone());
                continue;
            }
            let mut at = anchor.clone();
            for row in area.start_row..=area.end_row {
                at.row = row;
                for column in area.start_column..=area.end_column {
                    at.column = column;
                    if before.evaluate_cell(&at) != after.evaluate_cell(&at) {
                        changed.push(anchor.clone());
                        continue 'arrays;
                    }
                }
            }
        }
        Ok(changed)
    }
}

pub fn dynamic_array_ranges(model: &SpreadsheetModel) -> BTreeMap<CellAddress, GridRange> {
    ranges_for_context(model, local(model).as_ref())
}

pub(crate) fn ranges_for_context(
    model: &SpreadsheetModel,
    context: Option<&CalculationContext>,
) -> BTreeMap<CellAddress, GridRange> {
    let mut result = dynamic_array_anchors(model);
    if let Some(ctx) = context {
        for (child, (parent, _)) in &ctx.arrays.slots {
            let r = result.entry(parent.clone()).or_insert(GridRange {
                start_row: parent.row,
                end_row: parent.row,
                start_column: parent.column,
                end_column: parent.column,
            });
            r.end_row = r.end_row.max(child.row);
            r.end_column = r.end_column.max(child.column);
        }
    }
    result
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{
        projection::{project_grid, ManualGrid},
        GridViewport,
    };
    use oo_schema::SheetModel;
    use serde_json::json;

    fn book(formulas: &[(u32, u32, &str)]) -> SpreadsheetModel {
        let mut sheet = SheetModel {
            id: "main".into(),
            name: "订单".into(),
            ..Default::default()
        };
        for (i, n) in [1, 10, 20, 2, 30, 40].into_iter().enumerate() {
            sheet.cells.push(CellModel {
                row: i as u32 / 3,
                column: i as u32 % 3,
                value: Some(json!(n)),
                ..Default::default()
            });
        }
        for &(row, column, f) in formulas {
            sheet.cells.push(CellModel {
                row,
                column,
                formula: Some(f.into()),
                ..Default::default()
            });
        }
        SpreadsheetModel {
            sheets: vec![sheet],
            ..Default::default()
        }
    }
    fn window() -> GridViewport {
        GridViewport::new(0, 10, 0, 10).unwrap()
    }
    fn values(m: &SpreadsheetModel) -> Value {
        project_grid(m, "main", window()).unwrap()["values"].clone()
    }

    #[test]
    fn unchanged_geometry_does_not_imply_unchanged_array_values() {
        let model = book(&[(0, 4, "=TRANSPOSE(A1:B2)"), (0, 8, "=SEQUENCE(3)")]);
        let mut next = model.clone();
        next.sheets[0].cells[4].value = Some(json!(42));
        let original = ArrayProjection::new(&model);
        let edited = ArrayProjection::new(&next);
        assert_eq!(original.ranges(), edited.ranges());
        assert!(original.changed_anchors(&original).unwrap().is_empty());
        let anchors = original.changed_anchors(&edited).unwrap();
        assert_eq!(anchors.len(), 1);
        assert_eq!(anchors[0].a1(), "E1");
        let child = CellAddress {
            sheet_id: "main".into(),
            row: 1,
            column: 5,
        };
        assert_eq!(
            edited
                .calculate(std::slice::from_ref(&child))
                .unwrap()
                .value(&child),
            Some(&CalculatedValue::Number(42.))
        );
    }

    #[test]
    fn two_axes_whole_columns_nested_lookups_and_dependents() {
        let model = book(&[
            (0, 4, "=XLOOKUP(2,A:A,B:C)"),
            (1, 4, "=XLOOKUP(10,A1:C1,A1:C2)"),
            (3, 4, "=SUM(E1:F1)+E3"),
            (4, 4, "=SUM(XLOOKUP(2,A1:A2,B1:C2))"),
            (5, 4, "=INDEX(XLOOKUP(2,A1:A2,B1:C2),1,2)"),
            (6, 4, "=XLOOKUP(20,B1:C1,XLOOKUP(2,A1:A2,B1:C2))"),
            (7, 4, "=XLOOKUP(2,A1:A2,XLOOKUP(10,B1:C1,B1:C2))"),
            (8, 4, "=COUNTIF(F:F,40)"),
            (0, 7, "=E1#"),
            (1, 7, "=SUM($E$1#)+ROWS(E2#)+COLUMNS(E1#)"),
            (2, 7, "=INDEX(H1#,1,2)"),
            (3, 7, "=SUM(A1#)"),
        ]);
        let v = values(&model);
        for (r, n) in [30., 10., 30., 100., 70., 40., 40., 30., 1.]
            .into_iter()
            .enumerate()
        {
            assert_eq!(v[format!("{r}:4")]["value"], n, "row {r}: {v}");
        }
        assert_eq!(v["0:5"]["value"], 40.);
        assert_eq!(v["0:8"]["value"], 40.);
        assert_eq!(v["1:7"]["value"], 74.);
        assert_eq!(v["2:7"]["value"], 40.);
        assert_eq!(v["3:7"]["value"]["code"], "invalidReference");
        let single = project_grid(&model, "main", GridViewport::new(0, 1, 5, 6).unwrap()).unwrap();
        assert_eq!(
            single["cells"][0]["spillAnchor"],
            json!({"row":0,"column":4})
        );
        assert_eq!(single["spillExtent"], json!({"rows":3,"columns":9}));
        let addr = CellAddress {
            sheet_id: "main".into(),
            row: 0,
            column: 5,
        };
        assert_eq!(
            calculate_targets_with_errors(&model, std::slice::from_ref(&addr))
                .unwrap()
                .values[&addr],
            CalculatedValue::Number(40.)
        );
        assert_eq!(
            calculate_with_errors(&model).unwrap().values[&addr],
            CalculatedValue::Number(40.)
        );
        assert!(crate::export::export_tsv(&model, None)
            .starts_with("1\t10\t20\t\t30\t40\t\t30\t40\r\n"));
        assert_eq!(model.sheets[0].cells.len(), 18);
    }

    #[test]
    fn offscreen_virtual_filter_uses_results_and_empty_rows() {
        use oo_schema::{FilterColumn, FilterPredicate, FilterSpec};
        let mut m = book(&[
            (1, 4, "=XLOOKUP(2,A1:A2,B1:C2)"),
            (2, 4, "=XLOOKUP(1,A1:A2,B1:C2)"),
        ]);
        m.sheets[0].metadata.auto_filter = Some(FilterSpec {
            range: GridRange {
                start_row: 0,
                end_row: 3,
                start_column: 0,
                end_column: 5,
            },
            columns: vec![FilterColumn {
                column: 5,
                predicate: FilterPredicate::Equals(json!(40)),
            }],
        });
        let grid = project_grid(&m, "main", GridViewport::new(0, 4, 0, 1).unwrap()).unwrap();
        assert_eq!(grid["filteredOutRows"], json!([2, 3]));
        assert!(grid["values"].get("1:5").is_none());
        assert_eq!(grid["cellCount"], 2);
    }

    #[test]
    fn collisions_no_match_and_errors_are_local() {
        let mut m = book(&[
            (0, 4, "=XLOOKUP(2,A1:A2,B1:C2)"),
            (0, 5, "=9"),
            (1, 4, "=XLOOKUP(7,A1:A2,B1:C2,99)"),
            (2, 4, "=XLOOKUP(2,A1:A2,B1:C2)"),
            (3, 4, "=XLOOKUP(1,A1:A2,B1:C2)"),
            (4, 4, "=IFERROR(F4,8)"),
            (5, 16383, "=XLOOKUP(1,A1:A2,B1:C2)"),
        ]);
        m.sheets[0].cells[2].formula = Some("=1/0".into());
        m.sheets[0].metadata.merged_ranges.push(GridRange {
            start_row: 2,
            end_row: 2,
            start_column: 5,
            end_column: 6,
        });
        let v = values(&m);
        assert_eq!(v["0:4"]["value"]["code"], "spill");
        assert_eq!(v["0:5"]["value"], 9.);
        assert_eq!(v["1:4"]["value"], 99.);
        assert!(v.get("1:5").is_none());
        assert_eq!(v["2:4"]["value"]["code"], "spill");
        assert_eq!(v["3:4"]["value"], 10.);
        assert_eq!(v["3:5"]["value"]["code"], "divisionByZero");
        assert_eq!(v["4:4"]["value"], 8.);
        assert_eq!(
            project_grid(&m, "main", GridViewport::new(5, 6, 16383, 16384).unwrap()).unwrap()
                ["values"]["5:16383"]["value"]["code"],
            "spill"
        );
    }

    #[test]
    fn virtual_key_out_of_order_and_frozen_manual_grid() {
        let mut m = book(&[
            (0, 4, "=XLOOKUP(F2,C1:C2,B1:C2)"),
            (1, 4, "=XLOOKUP(2,A1:A2,B1:C2)"),
            (2, 4, "=F1+F2"),
        ]);
        m.metadata.calculation_mode = oo_schema::CalculationMode::Manual;
        let grid = ManualGrid::capture(m.clone(), None).unwrap();
        m.sheets[0].cells[5].value = Some(json!(50));
        let held = ManualGrid::capture(m.clone(), Some(&grid)).unwrap();
        let v = &held.project("main", window()).unwrap()["values"];
        assert_eq!(v["0:5"]["value"], 40.);
        assert_eq!(v["2:4"]["value"], 80.);
        let fresh = ManualGrid::capture(m, None).unwrap();
        assert_eq!(
            fresh.project("main", window()).unwrap()["values"]["2:4"]["value"],
            100.
        );
    }

    #[test]
    fn imported_rectangle_can_be_mirrored_and_summed_by_anchor() {
        let source = imports::ImportPlan::default().finish(book(&[]), |_, _| true);
        let m = book(&[
            (0, 4, r#"=IMPORTRANGE("s","A1:C2")"#),
            (3, 4, "=E1#"),
            (6, 4, "=SUM(E4#)"),
            (7, 4, "=COLUMNS(E1#)"),
        ]);
        let mut plan = imports::ImportPlan::scan(&m);
        plan.bind("s", &source, |_, _| true);
        let grid = plan.finish(m, |_, _| true);
        let v = &grid.project("main", window()).unwrap()["values"];
        assert_eq!(v["4:6"]["value"], 40.);
        assert_eq!(v["6:4"]["value"], 103.);
        assert_eq!(v["7:4"]["value"], 3.);
    }

    #[test]
    fn permission_and_import_bindings_apply_to_all_lanes() {
        let source = imports::ImportPlan::default().finish(book(&[]), |_, _| true);
        let m = book(&[(
            0,
            4,
            r#"=XLOOKUP(10,IMPORTRANGE("s","A1:C1"),IMPORTRANGE("s","A1:C2"))"#,
        )]);
        for (read, write) in [(true, true), (true, false), (false, true)] {
            let mut plan = imports::ImportPlan::scan(&m);
            plan.bind("s", &source, |_, r| read || r.end_row == 0);
            let grid = plan.finish(m.clone(), |_, r| write || r.end_row == 0);
            let out = grid.project("main", window()).unwrap();
            let v = &out["values"];
            if read && write {
                assert_eq!(v["0:4"]["value"], 10.);
                assert_eq!(v["1:4"]["value"], 30.);
            } else {
                assert_eq!(
                    v["0:4"]["value"]["code"],
                    if read { "spill" } else { "invalidReference" }
                );
                assert!(v.get("1:4").is_none());
                assert!(out.get("spillExtent").is_none());
            }
        }
    }
}
