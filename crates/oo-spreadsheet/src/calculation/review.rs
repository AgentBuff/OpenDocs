//! Deterministic formula previews. Never evaluate to discover the input permissions.
use super::private_row::{inspect_inputs, local_function};
use super::{arrays, normalize_sheet, Calculator};
use crate::CellAddress;
use oo_schema::GridRange;
use oo_schema::SpreadsheetModel;

/// Return the explicit local rectangles for a proposed formula. This rejects
/// constructed addresses, spill functions and volatile calls even inside IF.
/// Callers check access and the transitive dependencies before calculating.
pub fn review_formula_inputs(formula: &str) -> Option<Vec<GridRange>> {
    Some(
        inspect(formula, None)?
            .into_iter()
            .map(|(_, area)| area)
            .collect(),
    )
}

/// Reuse the evaluator's name precedence and worksheet aliases for all proposals
/// in a batch. A name never grants access to a sheet or to any of its cells.
pub struct FormulaReview<'a> {
    calc: Calculator<'a>,
    sheet: &'a str,
}

impl<'a> FormulaReview<'a> {
    pub fn new(model: &'a SpreadsheetModel, sheet: &'a str) -> Option<Self> {
        let calc = Calculator::new(model).ok()?;
        (calc.sheets.get(&normalize_sheet(sheet))? == sheet).then_some(Self { calc, sheet })
    }

    /// Includes array functions. Callers must additionally check the projected
    /// layout and edit permissions on the complete destination rectangle.
    pub fn inputs(&self, formula: &str) -> Option<Vec<GridRange>> {
        self.references(self.sheet, formula)?
            .into_iter()
            .map(|(id, area)| (id == self.sheet).then_some(area))
            .collect()
    }

    /// Resolve each dependency relative to the formula's own worksheet. The
    /// caller must authorize every returned rectangle before evaluation.
    pub fn references(&self, sheet: &str, formula: &str) -> Option<Vec<(String, GridRange)>> {
        if self.calc.sheets.get(&normalize_sheet(sheet))? != sheet {
            return None;
        }
        inspect(formula, Some((self, sheet)))
    }
}

impl CellAddress {
    pub fn a1(&self) -> String {
        format!(
            "{}{}",
            crate::formula::column_label(self.column),
            u64::from(self.row) + 1
        )
    }
}

fn inspect(
    formula: &str,
    scope: Option<(&FormulaReview<'_>, &str)>,
) -> Option<Vec<(String, GridRange)>> {
    if !formula.starts_with('=')
        || formula.len() > 4096
        || formula.trim_end() != formula
        || formula.chars().any(char::is_control)
    {
        return None;
    }
    let bound = scope.map(|(s, sheet)| s.calc.names.bind(sheet, formula));
    let resolve = |label: Option<&str>| -> Option<String> {
        match label {
            Some(label) => scope?.0.calc.sheets.get(&normalize_sheet(label)).cloned(),
            None => Some(scope.map_or("", |(_, sheet)| sheet).to_owned()),
        }
    };
    let mut inputs = vec![];
    inspect_inputs(
        0,
        0,
        bound.as_deref().unwrap_or(formula),
        |name| {
            (local_function(name) && !matches!(name, "TODAY" | "NOW" | "XLOOKUP"))
                || (scope.is_some() && arrays::supported(name))
        },
        |first, last, area| {
            let Some(id) = resolve(first) else {
                return false;
            };
            if resolve(last).as_ref() != Some(&id) {
                return false;
            }
            inputs.push((id, area));
            true
        },
    )
    .then_some(inputs)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn scope_resolves_local_aliases_and_shadowed_names_but_rejects_foreign_dependencies() {
        let model: SpreadsheetModel = serde_json::from_value(serde_json::json!({
            "sheets":[{"id":"s","name":"订单"},{"id":"p","name":"其他"}],
            "metadata":{"namedRanges":[
                {"name":"Sales","sheetId":"p","range":{"startRow":1,"endRow":1,"startColumn":0,"endColumn":0}},
                {"name":"Sales","sheetId":"s","scopeSheetId":"s","range":{"startRow":2,"endRow":3,"startColumn":1,"endColumn":1}},
                {"name":"OtherSales","sheetId":"p","range":{"startRow":0,"endRow":0,"startColumn":0,"endColumn":0}}
            ]}
        })).unwrap();
        let scope = FormulaReview::new(&model, "s").unwrap();
        let refs = scope
            .references("s", "=IF(TRUE,OtherSales,SUM('其他'!B2:B3))")
            .unwrap();
        assert_eq!(refs.len(), 2);
        assert!(refs.iter().all(|(id, _)| id == "p"));
        assert_eq!(scope.references("p", "=A2").unwrap()[0].0, "p");
        assert!(scope.references("s", "=SUM('订单'!B2:'其他'!B3)").is_none());
        assert!(scope.references("s", "=IF(FALSE,missing!A1,0)").is_none());
        let areas = scope.inputs("=SORT(sALes)").unwrap();
        assert_eq!(areas, scope.inputs("=SUM('订单'!B3:B4)").unwrap());
        assert_eq!(
            (areas[0].start_row, areas[0].end_row, areas[0].start_column),
            (2, 3, 1)
        );
        for f in [
            "=IF(TRUE,0,OtherSales)",
            "=其他!A1",
            "=TRANSPOSE(INDIRECT(\"A1\"))",
            "=SORT(OtherSales)",
        ] {
            assert!(scope.inputs(f).is_none(), "{f}");
        }
    }

    #[test]
    fn local_bounds_include_both_branches_but_not_addresses_in_strings() {
        let mut refs = review_formula_inputs(r#"=IF(B2="Z9",SUM($C$4:B3),D5)"#).unwrap();
        refs.sort_unstable_by_key(|r| r.start_row);
        let bounds: Vec<_> = refs
            .iter()
            .map(|r| (r.start_row, r.start_column, r.end_row, r.end_column))
            .collect();
        assert_eq!(bounds, [(1, 1, 1, 1), (2, 1, 3, 2), (4, 3, 4, 3)]);
        assert_eq!(review_formula_inputs("=1+2"), Some(vec![]));
        for formula in [
            "=INDIRECT(\"B2\")",
            "=IF(TRUE,1,NOW())",
            "=SUM(A:A)",
            "=TODAY()",
            "=IF(TRUE,0,Other!A1)",
            "=B2#",
            "=SEQUENCE(3)",
            "=A1+",
            "SUM(B2:C3)",
            "==A2",
            "=XLOOKUP(1,A1:A2,B1:C2)",
            "=IFERROR(IMPORTRANGE(\"id\",\"A2\"),0)",
            "=OFFSET(B2,1,0)",
            "=SUM(B2:INDEX(B3:B4,1))",
            "=A1\n+1",
        ] {
            assert!(review_formula_inputs(formula).is_none(), "{formula}");
        }
    }
}
