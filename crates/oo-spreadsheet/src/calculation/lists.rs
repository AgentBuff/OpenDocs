//! Resolve a list against the caller's visible model. Only an INDIRECT parent
//! moves with the destination. Ordinary list rectangles are shared by all rows.
use super::*;

impl Calculator<'_> {
    pub(crate) fn list_source(
        &mut self,
        origin: &CellAddress,
        target: &CellAddress,
        reference: &str,
    ) -> Result<Option<LocalArea>, FormulaCalculationError> {
        let invalid = || FormulaCalculationError::Syntax {
            cell: target.clone(),
            message: "请引用有效区域、已定义的名称或使用 INDIRECT($A2) 联动。".into(),
        };
        let bound = self.names.bind(&target.sheet_id, reference);
        let mut expr = parse_predicate(target, &bound)?;
        if let Expr::Function { name, .. } = &expr {
            if !name.eq_ignore_ascii_case("INDIRECT") {
                return Err(invalid());
            }
            if target != origin {
                let translated = crate::translate_formula_for_copy(
                    &bound,
                    i64::from(target.row) - i64::from(origin.row),
                    i64::from(target.column) - i64::from(origin.column),
                );
                expr = parse_predicate(target, &translated)?;
            }
            let Expr::Function { args, .. } = expr else {
                return Err(invalid());
            };
            let [Expr::Reference(parent)] = args.as_slice() else {
                return Err(invalid());
            };
            let parent = self.resolve_coordinate(target, parent)?;
            if parent == *target {
                return Err(FormulaCalculationError::Syntax {
                    cell: target.clone(),
                    message: "上级单元格不能引用当前单元格。".into(),
                });
            }
            // Never interpret submitted text as a formula or arbitrary address.
            let Ok(CalculatedValue::Text(label)) = self.value_at(&parent) else {
                return Ok(None);
            };
            let key = label.trim();
            if !crate::names::valid_name(key) {
                return Ok(None);
            }
            let named = self.names.bind(&target.sheet_id, key);
            if named == key {
                return Ok(None);
            }
            expr = parse_predicate(target, &named)?;
        }
        if !matches!(expr, Expr::Reference(_) | Expr::Range { .. }) {
            return Err(invalid());
        }
        self.local_area(target, &expr).map(Some)
    }

    pub(crate) fn list_values(&mut self, source: &LocalArea) -> Vec<String> {
        let LocalArea {
            origin,
            width,
            height,
        } = source;
        let mut seen = std::collections::HashSet::new();
        let mut items = Vec::new();
        for offset in self.populated_offsets(origin, *width, *height) {
            let value = self.value_at(&CellAddress {
                sheet_id: origin.sheet_id.clone(),
                row: origin.row + (offset / u64::from(*width)) as u32,
                column: origin.column + (offset % u64::from(*width)) as u32,
            });
            let label = match value {
                Ok(CalculatedValue::Text(s)) if !s.is_empty() => s,
                Ok(CalculatedValue::Number(n)) if n.is_finite() => {
                    (if n == 0.0 { 0.0 } else { n }).to_string()
                }
                Ok(CalculatedValue::Bool(b)) => b.to_string(),
                _ => continue,
            };
            if seen.insert(label.clone()) {
                items.push(label);
            }
        }
        items
    }

    pub(crate) fn list_sheet_name(&self, source: &LocalArea) -> Option<&str> {
        self.model
            .sheets
            .iter()
            .find(|s| s.id == source.origin.sheet_id)
            .map(|s| s.name.as_str())
    }
}
