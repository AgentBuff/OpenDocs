//! Row-major logical offsets keep holes aligned across SUMIFS, lookups and
//! similar functions. Never allocate or walk a dense Excel-sized rectangle.
//! u64 offsets are necessary even when the engine runs in wasm32.
use super::*;
use std::collections::BTreeSet;

pub(super) struct Series {
    pub(super) len: u64,
    pub(super) entries: Vec<(u64, CalculatedValue)>,
}

impl Series {
    fn dense(values: Vec<CalculatedValue>) -> Self {
        Self {
            len: values.len() as u64,
            entries: values
                .into_iter()
                .enumerate()
                .map(|(i, value)| (i as u64, value))
                .collect(),
        }
    }
    pub(super) fn get(&self, offset: u64) -> Option<&CalculatedValue> {
        if offset >= self.len {
            return None;
        }
        Some(
            match self.entries.binary_search_by_key(&offset, |(i, _)| *i) {
                Ok(i) => &self.entries[i].1,
                Err(_) => &CalculatedValue::Blank,
            },
        )
    }
    pub(super) fn count(&self, predicate: impl Fn(&CalculatedValue) -> bool) -> u64 {
        let gaps = if predicate(&CalculatedValue::Blank) {
            self.len - self.entries.len() as u64
        } else {
            0
        };
        gaps + self
            .entries
            .iter()
            .filter(|(_, value)| predicate(value))
            .count() as u64
    }
    pub(super) fn count_matching(pairs: &[(Series, CalculatedValue)]) -> u64 {
        let len = pairs.iter().map(|(s, _)| s.len).min().unwrap_or(0);
        let offsets: BTreeSet<u64> = pairs
            .iter()
            .flat_map(|(s, _)| s.entries.iter().map(|(i, _)| *i).take_while(|i| *i < len))
            .collect();
        let gaps = if pairs
            .iter()
            .all(|(_, crit)| matches_criteria(&CalculatedValue::Blank, crit))
        {
            len - offsets.len() as u64
        } else {
            0
        };
        gaps + offsets
            .iter()
            .filter(|&&i| {
                pairs
                    .iter()
                    .all(|(s, crit)| s.get(i).is_some_and(|v| matches_criteria(v, crit)))
            })
            .count() as u64
    }
}

impl Calculator<'_> {
    pub(super) fn evaluate_series(
        &mut self,
        current: &CellAddress,
        expr: &Expr,
    ) -> Result<Series, FormulaCalculationError> {
        match expr {
            Expr::Function { name, args } if arrays::returns_array(name, args) => {
                let matrix = self.array_function(current, name, args)?;
                Ok(Series::dense(
                    (0..matrix.width * matrix.height)
                        .map(|i| matrix.lookup_value(self, i))
                        .collect::<Result<_, _>>()?,
                ))
            }
            Expr::Function { name, args } if name.eq_ignore_ascii_case("IMPORTRANGE") => {
                Ok(Series::dense(self.import_values(current, args)?.to_vec()))
            }
            Expr::Function { name, args } if name.eq_ignore_ascii_case("XLOOKUP") => {
                let Some(selection) = self.xlookup_selection(current, args)? else {
                    return Ok(Series::dense(vec![self.xlookup_fallback(current, args)?]));
                };
                let count = selection.width.max(selection.height);
                if count > spill::MAX_OUTPUT {
                    return Err(FormulaCalculationError::Spill {
                        cell: current.clone(),
                    });
                }
                Ok(Series::dense(
                    (0..count)
                        .map(|i| selection.lookup_value(self, i))
                        .collect::<Result<_, _>>()?,
                ))
            }
            _ if matches!(expr, Expr::Range { .. }) || expr.dynamic_reference() => {
                let matrix = self.matrix(current, expr)?;
                let MatrixSource::Local(origin) = matrix.source else {
                    unreachable!()
                };
                let width = u64::from(matrix.width);
                let len = width * u64::from(matrix.height);
                let positions = self.populated_offsets(&origin, matrix.width, matrix.height);
                let mut entries = Vec::with_capacity(positions.len());
                for i in positions {
                    let value = self.value_at(&CellAddress {
                        sheet_id: origin.sheet_id.clone(),
                        row: origin.row + (i / width) as u32,
                        column: origin.column + (i % width) as u32,
                    })?;
                    if value != CalculatedValue::Blank {
                        entries.push((i, value));
                    }
                }
                Ok(Series { len, entries })
            }
            _ => Ok(Series::dense(
                vec![self.evaluate_expression(current, expr)?],
            )),
        }
    }

    // Small ranges are cheaper to probe directly than to scan a large workbook.
    pub(super) fn populated_offsets(
        &self,
        origin: &CellAddress,
        width: u32,
        height: u32,
    ) -> Vec<u64> {
        let mut offsets = Vec::new();
        let Some(sheet) = self.model.sheets.iter().find(|s| s.id == origin.sheet_id) else {
            return offsets;
        };
        let area = u64::from(width) * u64::from(height);
        if area <= 4096 && area <= sheet.cells.len() as u64 {
            return (0..area).collect();
        }
        let mut add = |row: u32, col: u32| {
            if (origin.row..origin.row + height).contains(&row)
                && (origin.column..origin.column + width).contains(&col)
            {
                offsets.push(
                    u64::from(row - origin.row) * u64::from(width) + u64::from(col - origin.column),
                );
            }
        };
        for cell in &sheet.cells {
            add(cell.row, cell.column);
        }
        if let Some(ctx) = self.context {
            for address in ctx
                .imports
                .spills
                .keys()
                .chain(ctx.arrays.slots.keys())
                .filter(|a| a.sheet_id == origin.sheet_id)
            {
                add(address.row, address.column);
            }
        }
        offsets.sort_unstable();
        offsets.dedup();
        offsets
    }
}
