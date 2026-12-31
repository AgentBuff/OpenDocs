//! Request-local IMPORTRANGE bindings. The engine never opens URLs or decides
//! access. The caller supplies authorized snapshots and per-range visibility.
use super::*;
use crate::{MAX_SHEET_COLUMNS, MAX_SHEET_ROWS};
use oo_schema::{GridRange, OutlineAxis};
use std::collections::{BTreeSet, HashSet};

const MAX_CELLS: u32 = 10_000;
type Key = (String, String);

struct Block {
    values: Vec<CalculatedValue>,
    width: u32,
}

#[derive(Default)]
pub(super) struct Bindings {
    blocks: HashMap<Key, Block>,
    pub(super) ranges: BTreeMap<CellAddress, (u32, u32)>,
    pub(super) spills: BTreeMap<CellAddress, CalculatedValue>,
    blocked: HashSet<CellAddress>,
}

impl<'a> Calculator<'a> {
    fn import_key(&self, current: &CellAddress, args: &[Expr]) -> Option<Key> {
        // The scan and evaluation paths must compute identical keys before
        // external bindings exist. Never trust a persisted formula cache.
        fn append(
            calc: &Calculator,
            at: &CellAddress,
            arg: &Expr,
            result: &mut String,
            depth: u8,
            budget: &mut usize,
        ) -> Option<()> {
            if depth > 16 {
                return None;
            }
            *budget = budget.checked_sub(1)?;
            match arg {
                Expr::Text(s) if s.len() <= 4096 => result.push_str(s),
                Expr::Number(n) if n.is_finite() => {
                    result.push_str(&as_text(&CalculatedValue::Number(*n)))
                }
                Expr::Reference(r) => {
                    let addr = calc.resolve_reference(at, r).ok()?;
                    let cell = calc.cell_at(&addr)?;
                    if let Some(formula) = &cell.formula {
                        if formula.len() > 4096 {
                            return None;
                        }
                        let expr = Parser::new(&calc.names.bind(&addr.sheet_id, formula))
                            .parse(&addr)
                            .ok()?;
                        append(calc, &addr, &expr, result, depth + 1, budget)?;
                    } else {
                        match cell.value.as_ref()? {
                            Value::String(s) if s.len() <= 4096 => result.push_str(s),
                            Value::Number(n) => {
                                result.push_str(&as_text(&CalculatedValue::Number(n.as_f64()?)))
                            }
                            _ => return None,
                        }
                    }
                }
                Expr::Function { name, args }
                    if name.eq_ignore_ascii_case("CONCAT")
                        || name.eq_ignore_ascii_case("CONCATENATE") =>
                {
                    for child in args {
                        append(calc, at, child, result, depth + 1, budget)?;
                    }
                }
                _ => return None,
            }
            (result.len() <= 4096).then_some(())
        }
        let text = |arg: &Expr| {
            let mut out = String::new();
            append(self, current, arg, &mut out, 0, &mut 256)?;
            Some(out)
        };
        let [source, range] = args else { return None };
        let source = text(source)?;
        // A share URL is only an identifier. Never issue a network request to its host.
        let id = if let Some((_, query)) = source.split_once('?') {
            query
                .split('#')
                .next()?
                .split('&')
                .find_map(|s| s.strip_prefix("doc="))?
        } else {
            source.trim()
        };
        let range = text(range)?;
        if id.is_empty()
            || id.len() > 128
            || !id
                .bytes()
                .all(|c| c.is_ascii_alphanumeric() || c == b'-' || c == b'_')
            || range.chars().count() > 512
        {
            return None;
        }
        Some((id.to_owned(), range.trim().to_owned()))
    }
    pub(super) fn import_matrix(
        &self,
        current: &CellAddress,
        args: &[Expr],
    ) -> Result<Matrix<'a>, FormulaCalculationError> {
        let block = self.import_block(current, args)?;
        let width = block.width;
        let values = &block.values;
        Ok(Matrix {
            width,
            height: values.len() as u32 / width,
            source: MatrixSource::Values(values, width),
        })
    }

    pub(super) fn import_values(
        &self,
        current: &CellAddress,
        args: &[Expr],
    ) -> Result<&'a [CalculatedValue], FormulaCalculationError> {
        Ok(&self.import_block(current, args)?.values)
    }

    fn import_block(
        &self,
        current: &CellAddress,
        args: &[Expr],
    ) -> Result<&'a Block, FormulaCalculationError> {
        let invalid = || FormulaCalculationError::InvalidReference {
            cell: current.clone(),
        };
        self.transient_input.set(true);
        let bindings = &self.context.ok_or_else(invalid)?.imports;
        if bindings.blocked.contains(current) {
            return Err(invalid());
        }
        let key = self.import_key(current, args).ok_or_else(invalid)?;
        bindings.blocks.get(&key).ok_or_else(invalid)
    }
}

struct Request {
    key: Key,
    sheet: Option<String>,
    area: ImportArea,
    anchor: Option<CellAddress>,
}

enum ImportArea {
    Cells(GridRange),
    Rows(GridRange),
    Columns(GridRange),
    Name(String),
}

impl ImportArea {
    // Before authorization only the minimum size is known. At bind time
    // charge the actual shape, including every repeated use.
    fn reservation(&self) -> u32 {
        match self {
            Self::Cells(r) => cell_count(*r),
            Self::Rows(r) => r.end_row - r.start_row + 1,
            Self::Columns(r) => r.end_column - r.start_column + 1,
            Self::Name(_) => 1,
        }
    }
}

fn cell_count(r: GridRange) -> u32 {
    (r.end_row - r.start_row + 1).saturating_mul(r.end_column - r.start_column + 1)
}

fn parse_area(input: &str) -> Option<(Option<String>, ImportArea)> {
    let (sheet, area) = if let Some((raw, area)) = input.rsplit_once('!') {
        let name = raw.trim();
        let name = if name.starts_with('\'') {
            let quoted = name.strip_prefix('\'')?.strip_suffix('\'')?;
            let plain = quoted.replace("''", "'");
            if plain.replace('\'', "''") != quoted {
                return None;
            }
            plain
        } else {
            name.to_string()
        };
        if name.is_empty() {
            return None;
        }
        (Some(name), area)
    } else {
        (None, input)
    };
    let area = area.trim();
    if crate::names::valid_name(area) {
        return Some((sheet, ImportArea::Name(area.to_owned())));
    }
    let (start, end) = area.split_once(':').unwrap_or((area, area));
    let row = |text: &str| {
        let n = text.trim().strip_prefix('$').unwrap_or(text.trim());
        !n.is_empty() && n.bytes().all(|c| c.is_ascii_digit())
    };
    if area.contains(':') && row(start) && row(end) {
        let start_row = parse_reference(&format!("A{}", start.trim()), None)?.row;
        let end_row = parse_reference(&format!("A{}", end.trim()), None)?.row;
        return (start_row <= end_row && end_row < MAX_SHEET_ROWS).then_some((
            sheet,
            ImportArea::Rows(GridRange {
                start_row,
                end_row,
                start_column: 0,
                end_column: MAX_SHEET_COLUMNS - 1,
            }),
        ));
    }
    let column = |text: &str| {
        let col = text.trim().trim_start_matches('$');
        !col.is_empty() && col.bytes().all(|c| c.is_ascii_alphabetic())
    };
    let whole = area.contains(':') && column(start) && column(end);
    let (a, b) = if whole {
        (
            parse_reference(&format!("{}1", start.trim()), None)?,
            parse_reference(&format!("{}1048576", end.trim()), None)?,
        )
    } else {
        (
            parse_reference(start.trim(), None)?,
            parse_reference(end.trim(), None)?,
        )
    };
    if a.row > b.row || a.column > b.column || b.row >= 1_048_576 || b.column >= 16_384 {
        return None;
    }
    let range = GridRange {
        start_row: a.row,
        start_column: a.column,
        end_row: b.row,
        end_column: b.column,
    };
    Some((
        sheet,
        if whole {
            ImportArea::Columns(range)
        } else {
            ImportArea::Cells(range)
        },
    ))
}

// Sparse bounds include virtual cells produced by upstream arrays and imports.
// Inspect the requested axis only after checking access to its full span.
fn used_extent(
    source: &LinkedGrid,
    sheet: &oo_schema::SheetModel,
    axis: OutlineAxis,
) -> BTreeMap<u32, u32> {
    let mut last = BTreeMap::<u32, u32>::new();
    let mut include = |row: u32, column: u32| {
        let (key, end) = match axis {
            OutlineAxis::Row => (row, column),
            OutlineAxis::Column => (column, row),
        };
        let current = last.entry(key).or_default();
        *current = (*current).max(end);
    };
    for addr in source
        .context
        .derived_cells()
        .filter(|a| a.sheet_id == sheet.id)
    {
        include(addr.row, addr.column);
    }
    for cell in &sheet.cells {
        if cell.formula.is_some() || cell.value.as_ref().is_some_and(|v| !v.is_null()) {
            include(cell.row, cell.column);
        }
    }
    last
}

#[derive(Default)]
pub struct ImportPlan {
    requests: Vec<Request>,
    has_imports: bool,
    has_arrays: bool,
    context: CalculationContext,
    cells: u32,
    bytes: usize,
}
impl ImportPlan {
    pub fn scan(model: &SpreadsheetModel) -> Self {
        let mut plan = Self::default();
        let Ok(calc) = Calculator::new(model) else {
            return plan;
        };
        for sheet in &model.sheets {
            for cell in &sheet.cells {
                let Some(formula) = &cell.formula else {
                    continue;
                };
                plan.has_arrays |= spill::candidate(formula);
                if !formula
                    .as_bytes()
                    .windows(11)
                    .any(|s| s.eq_ignore_ascii_case(b"IMPORTRANGE"))
                {
                    continue;
                }
                let at = CellAddress {
                    sheet_id: sheet.id.clone(),
                    row: cell.row,
                    column: cell.column,
                };
                if let Ok(expr) = Parser::new(&calc.names.bind(&at.sheet_id, formula)).parse(&at) {
                    plan.visit(&calc, &at, &expr, true);
                }
            }
        }
        plan
    }

    fn visit(&mut self, calc: &Calculator, at: &CellAddress, expr: &Expr, root: bool) {
        match expr {
            Expr::Function { name, args } if name.eq_ignore_ascii_case("IMPORTRANGE") => {
                self.has_imports = true;
                let Some(key) = calc.import_key(at, args) else {
                    return;
                };
                let Some((sheet, area)) = parse_area(&key.1) else {
                    return;
                };
                let count = area.reservation();
                if self.cells.saturating_add(count) > MAX_CELLS {
                    self.context.imports.blocked.insert(at.clone());
                    return;
                }
                self.cells += count;
                self.requests.push(Request {
                    key,
                    sheet,
                    area,
                    anchor: root.then(|| at.clone()),
                });
            }
            Expr::Function { args, .. } => {
                for arg in args {
                    self.visit(calc, at, arg, false)
                }
            }
            Expr::Unary { value, .. } => self.visit(calc, at, value, false),
            Expr::Span(left, right) | Expr::Binary { left, right, .. } => {
                self.visit(calc, at, left, false);
                self.visit(calc, at, right, false);
            }
            _ => {}
        }
    }

    pub(crate) fn has_imports(&self) -> bool {
        self.has_imports
    }

    pub fn has_arrays(&self) -> bool {
        self.has_arrays
    }

    pub fn sources(&self) -> BTreeSet<String> {
        self.requests.iter().map(|r| r.key.0.clone()).collect()
    }

    pub fn bind(
        &mut self,
        id: &str,
        source: &LinkedGrid,
        visible: impl Fn(&str, GridRange) -> bool,
    ) {
        let Ok(mut calc) = Calculator::new(&source.model) else {
            return;
        };
        calc.context = Some(&source.context);
        // Count repeated uses too. A small source block may spill many times.
        let mut distinct = BTreeMap::new();
        for request in self.requests.iter().filter(|r| r.key.0 == id) {
            distinct.entry(&request.key).or_insert((request, 0usize)).1 += 1;
        }
        let mut last_rows = HashMap::new();
        let mut last_columns = HashMap::new();
        for (request, copies) in distinct.into_values() {
            let scope = match &request.sheet {
                Some(name) => {
                    let Some(s) = source
                        .model
                        .sheets
                        .iter()
                        .find(|s| s.name.eq_ignore_ascii_case(name))
                        .or_else(|| source.model.sheets.iter().find(|s| s.id == *name))
                    else {
                        continue;
                    };
                    Some(s)
                }
                None => None,
            };
            let (sheet, mut range) = match &request.area {
                ImportArea::Name(name) => {
                    let Some(named) = calc.names.scoped(scope.map(|s| s.id.as_str()), name) else {
                        continue;
                    };
                    let Some(sheet) = source.model.sheets.iter().find(|s| s.id == named.sheet_id)
                    else {
                        continue;
                    };
                    (sheet, named.range)
                }
                ImportArea::Cells(r) | ImportArea::Columns(r) | ImportArea::Rows(r) => {
                    let Some(sheet) = scope.or_else(|| source.model.sheets.first()) else {
                        continue;
                    };
                    (sheet, *r)
                }
            };
            if range.end_row >= MAX_SHEET_ROWS
                || range.end_column >= MAX_SHEET_COLUMNS
                || !visible(&sheet.id, range)
            {
                continue;
            }
            match request.area {
                ImportArea::Columns(_) => {
                    let used = last_rows
                        .entry(&sheet.id)
                        .or_insert_with(|| used_extent(source, sheet, OutlineAxis::Column));
                    range.end_row = used
                        .range(range.start_column..=range.end_column)
                        .map(|(_, row)| *row)
                        .max()
                        .unwrap_or(0);
                }
                ImportArea::Rows(_) => {
                    let used = last_columns
                        .entry(&sheet.id)
                        .or_insert_with(|| used_extent(source, sheet, OutlineAxis::Row));
                    range.end_column = used
                        .range(range.start_row..=range.end_row)
                        .map(|(_, col)| *col)
                        .max()
                        .unwrap_or(0);
                }
                _ => {}
            }
            let extra =
                (cell_count(range) - request.area.reservation()).saturating_mul(copies as u32);
            if self.cells.saturating_add(extra) > MAX_CELLS {
                continue;
            }
            self.cells += extra;
            let mut values = Vec::new();
            let mut valid = true;
            'rows: for row in range.start_row..=range.end_row {
                for column in range.start_column..=range.end_column {
                    let at = CellAddress {
                        sheet_id: sheet.id.clone(),
                        row,
                        column,
                    };
                    let Ok(value) = calc.value_at(&at) else {
                        valid = false;
                        break 'rows;
                    };
                    if let CalculatedValue::Text(text) = &value {
                        self.bytes = self.bytes.saturating_add(text.len().saturating_mul(copies));
                        if self.bytes > 4 * 1024 * 1024 {
                            return;
                        }
                    }
                    values.push(value);
                }
            }
            if valid {
                self.context.imports.blocks.insert(
                    request.key.clone(),
                    Block {
                        values,
                        width: range.end_column - range.start_column + 1,
                    },
                );
            }
        }
    }

    /// Add only empty slots to the temporary grid so ranges, offscreen
    /// lookups and number formatting see the same extent as the viewport.
    pub fn finish(
        mut self,
        mut model: SpreadsheetModel,
        visible: impl Fn(&str, GridRange) -> bool,
    ) -> LinkedGrid {
        let imports = &mut self.context.imports;
        if !imports.blocks.is_empty() {
            for sheet in &mut model.sheets {
                let mut occupied: HashSet<_> = sheet
                    .cells
                    .iter()
                    .filter(|c| {
                        c.formula.is_some()
                            || c.value.as_ref().is_some_and(|v| !v.is_null())
                            || !c.attrs.is_empty()
                    })
                    .map(|c| (c.row, c.column))
                    .collect();
                let mut slots: HashSet<_> = sheet.cells.iter().map(|c| (c.row, c.column)).collect();
                for req in &self.requests {
                    let Some(at) = req.anchor.as_ref().filter(|a| a.sheet_id == sheet.id) else {
                        continue;
                    };
                    let Some(block) = imports.blocks.get(&req.key) else {
                        continue;
                    };
                    let values = &block.values;
                    if values.len() == 1 {
                        continue;
                    }
                    let width = block.width;
                    let Some(end_row) = at.row.checked_add(values.len() as u32 / width - 1) else {
                        imports.blocked.insert(at.clone());
                        continue;
                    };
                    let Some(end_column) = at.column.checked_add(width - 1) else {
                        imports.blocked.insert(at.clone());
                        continue;
                    };
                    let dest = GridRange {
                        start_row: at.row,
                        start_column: at.column,
                        end_row,
                        end_column,
                    };
                    let positions = (at.row..=end_row)
                        .flat_map(|r| (at.column..=end_column).map(move |c| (r, c)))
                        .skip(1);
                    if end_row >= 1_048_576
                        || end_column >= 16_384
                        || !visible(&sheet.id, dest)
                        || sheet.metadata.merged_ranges.iter().any(|m| {
                            m.start_row <= end_row
                                && at.row <= m.end_row
                                && m.start_column <= end_column
                                && at.column <= m.end_column
                        })
                        || positions.clone().any(|p| occupied.contains(&p))
                    {
                        imports.blocked.insert(at.clone());
                        continue;
                    }
                    imports
                        .ranges
                        .insert(at.clone(), (width, end_row - at.row + 1));
                    for ((row, column), value) in positions.zip(&values[1..]) {
                        if slots.insert((row, column)) {
                            sheet.cells.push(CellModel {
                                row,
                                column,
                                ..Default::default()
                            });
                        }
                        occupied.insert((row, column));
                        imports.spills.insert(
                            CellAddress {
                                sheet_id: sheet.id.clone(),
                                row,
                                column,
                            },
                            value.clone(),
                        );
                    }
                }
                sheet.cells.sort_by_key(|c| (c.row, c.column));
            }
        }
        self.context.prepare_arrays(&model, visible, None);

        LinkedGrid {
            model,
            context: self.context,
        }
    }
}

/// Derived only, never persisted, serialized or shared between users.
pub struct LinkedGrid {
    model: SpreadsheetModel,
    context: CalculationContext,
}
impl LinkedGrid {
    pub fn project(&self, sheet_id: &str, viewport: crate::GridViewport) -> Result<Value, String> {
        crate::projection::project_grid_using(&self.model, sheet_id, viewport, Some(&self.context))
    }
    /// Build a one-use file projection, never a snapshot. Keep the numeric and
    /// boolean types for workbook downloads, including virtual spill cells.
    pub fn export_values(self) -> Result<SpreadsheetModel, String> {
        self.materialize(crate::export::static_value)
    }

    /// Render linked cells as plain text only for delimited and HTML exports.
    /// This consumes the ephemeral projection. Never pass it to a snapshot writer.
    pub fn export_text(
        self,
        format: &str,
        sheet: Option<&str>,
        title: &str,
    ) -> Result<String, String> {
        let model = self.materialize(|v| Some(Value::String(as_text(&v))))?;
        Ok(match format {
            "tsv" => crate::export::export_tsv(&model, sheet),
            "csv" => crate::export::export_csv(&model, sheet),
            "html" => crate::export::export_html(&model, title),
            _ => return Err("不支持此导出格式".into()),
        })
    }

    fn materialize(
        self,
        convert: impl Fn(CalculatedValue) -> Option<Value>,
    ) -> Result<SpreadsheetModel, String> {
        let mut model = self.model;
        self.context.arrays.place(&mut model);
        let mut targets = crate::export::formula_addresses(&model);
        targets.extend(self.context.derived_cells().cloned());
        let mut values = calculate_targets_using(&model, &targets, Some(&self.context))
            .map_err(|e| e.to_string())?
            .values;
        for s in &mut model.sheets {
            for c in &mut s.cells {
                let addr = CellAddress {
                    sheet_id: s.id.clone(),
                    row: c.row,
                    column: c.column,
                };
                if c.formula.is_some()
                    || self.context.imports.spills.contains_key(&addr)
                    || self.context.arrays.slots.contains_key(&addr)
                {
                    let value = values.remove(&addr).ok_or("缺少计算值")?;
                    c.formula = None;
                    c.value = convert(value);
                }
            }
        }
        Ok(model)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::GridViewport;
    use oo_schema::SheetModel;
    use serde_json::json;
    fn sheet(formulas: &[(u32, u32, &str)]) -> SpreadsheetModel {
        let cells = formulas
            .iter()
            .map(|&(row, column, s)| CellModel {
                row,
                column,
                formula: Some(s.to_string()),
                ..Default::default()
            })
            .collect();
        SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "main".into(),
                name: "O'Brien 明细".into(),
                cells,
                ..Default::default()
            }],
            ..Default::default()
        }
    }
    fn source() -> LinkedGrid {
        let mut model = sheet(&[(1, 1, "=A1*2")]);
        model.sheets[0].cells.push(CellModel {
            value: Some(json!(17)),
            ..Default::default()
        });
        ImportPlan::default().finish(model, |_, _| true)
    }
    fn project(model: SpreadsheetModel, src: bool, dst: bool) -> Value {
        let mut plan = ImportPlan::scan(&model);
        plan.bind("src", &source(), |_, _| src);
        let grid = plan.finish(model, |_, _| dst);
        grid.project("main", GridViewport::new(0, 8, 0, 8).unwrap())
            .unwrap()
    }
    #[test]
    fn editable_export_refreshes_typed_caches_but_not_linked_or_failed_results() {
        let mut model = sheet(&[
            (0, 0, "=2+3"),
            (0, 1, "=A1>4"),
            (0, 2, r#"="IMPORTRANGE""#),
            (0, 3, "=1/0"),
        ]);
        for c in &mut model.sheets[0].cells {
            c.value = Some(json!(999));
        }
        let cached = crate::export::with_formula_caches(&model).unwrap();
        let cells = &cached.sheets[0].cells;
        assert_eq!(cells[0].value, Some(json!(5)));
        assert_eq!(cells[1].value, Some(json!(true)));
        assert_eq!(cells[2].value, Some(json!("IMPORTRANGE")));
        assert_eq!(cells[3].value, None);
        assert!(cells.iter().all(|c| c.formula.is_some()));
        assert!(model.sheets[0]
            .cells
            .iter()
            .all(|c| c.value == Some(json!(999))));
        model.sheets[0].cells[0].formula = Some(r#"=importrange("src","A1:B2")"#.into());
        let linked = crate::export::with_formula_caches(&model).unwrap();
        assert!(linked.sheets[0].cells.iter().all(|c| c.value.is_none()));
    }
    #[test]
    fn static_export_keeps_blank_slots_types_and_errors_without_formula_text() {
        let model = sheet(&[
            (0, 0, r#"=IMPORTRANGE("src","A1:B2")"#),
            (2, 0, "=B2+0.5"),
            (2, 1, "=B2>1"),
            (2, 2, r#"="=1+2""#),
        ]);
        let mut plan = ImportPlan::scan(&model);
        plan.bind("src", &source(), |_, _| true);
        let frozen = plan
            .finish(model.clone(), |_, _| true)
            .export_values()
            .unwrap();
        let cells = &frozen.sheets[0].cells;
        assert!(cells.iter().all(|c| c.formula.is_none()));
        assert_eq!(
            cells.iter().map(|c| c.value.clone()).collect::<Vec<_>>(),
            vec![
                Some(json!(17)),
                None,
                None,
                Some(json!(34)),
                Some(json!(34.5)),
                Some(json!(true)),
                Some(json!("=1+2"))
            ]
        );
        let blocked = ImportPlan::scan(&model)
            .finish(model, |_, _| true)
            .export_values()
            .unwrap();
        assert_eq!(blocked.sheets[0].cells[0].value, Some(json!("#REF!")));
        assert_eq!(blocked.sheets[0].cells.len(), 4);
    }
    #[test]
    fn standalone_and_aggregate_references_share_values_and_keep_original_formulas() {
        let model = sheet(&[
            (
                0,
                0,
                r#"=importrange("https://local/?doc=src&shared=1","'O''Brien 明细'!$A$1:$B$2")"#,
            ),
            (2, 0, "=B2+1"),
            (2, 1, r#"=SUM(IMPORTRANGE("src","A1:B2"), A1)"#),
            (2, 2, r#"=COUNT(IMPORTRANGE("src","A1:B2"))"#),
        ]);
        let raw = serde_json::to_value(&model).unwrap();
        let result = project(model.clone(), true, true);
        assert_eq!(result["values"]["0:0"]["value"], 17.);
        assert_eq!(result["values"]["1:0"]["type"], "blank");
        assert_eq!(result["values"]["1:1"]["value"], 34.);
        assert_eq!(result["values"]["2:0"]["value"], 35.);
        assert_eq!(result["values"]["2:1"]["value"], 68.);
        assert_eq!(result["values"]["2:2"]["value"], 2.);
        assert_eq!(
            result["cells"][0]["formula"],
            raw["sheets"][0]["cells"][0]["formula"]
        );
        assert_eq!(serde_json::to_value(&model).unwrap(), raw);
        assert_eq!(
            crate::projection::project_grid(&model, "main", GridViewport::new(0, 1, 0, 1).unwrap())
                .unwrap()["values"]["0:0"]["value"]["code"],
            "invalidReference"
        );
    }
    #[test]
    fn hidden_ranges_and_occupied_or_merged_output_never_partial_spill() {
        let model = sheet(&[
            (0, 0, r#"=IMPORTRANGE("src","A1:B2")"#),
            (3, 0, "=IFERROR(A1,42)"),
        ]);
        let mut merged = model.clone();
        merged.sheets[0].metadata.merged_ranges.push(GridRange {
            start_row: 1,
            end_row: 1,
            start_column: 1,
            end_column: 2,
        });
        let mut occupied = model.clone();
        occupied.sheets[0].cells.push(CellModel {
            row: 1,
            column: 1,
            value: Some(json!(0)),
            ..Default::default()
        });
        for output in [
            project(merged, true, true),
            project(occupied, true, true),
            project(model.clone(), false, true),
            project(model, true, false),
        ] {
            assert_eq!(output["values"]["0:0"]["value"]["code"], "invalidReference");
            assert!(output["values"].get("1:0").is_none());
            assert_eq!(output["values"]["3:0"]["value"], 42.);
        }
    }
    #[test]
    fn lookups_and_dimensions_accept_imported_matrices() {
        let model = sheet(&[
            (0, 0, r#"=INDEX(IMPORTRANGE("src","A1:B2"),2,2)"#),
            (0, 1, r#"=VLOOKUP(17,IMPORTRANGE("src","A1:B2"),1)"#),
            (0, 2, r#"=HLOOKUP(34,IMPORTRANGE("src","A2:B3"),1)"#),
            (0, 3, r#"=ROWS(IMPORTRANGE("src","A1:C2"))"#),
            (0, 4, r#"=COLUMNS(IMPORTRANGE("src","A1:C2"))"#),
            (0, 5, r#"=XMATCH(34,IMPORTRANGE("src","B1:B2"),0,-1)"#),
            (
                0,
                6,
                r#"=XLOOKUP(30,IMPORTRANGE("src","B1:B2"),IMPORTRANGE("src","B1:B2"),,1)"#,
            ),
        ]);
        let output = project(model, true, true);
        for (i, expected) in [34., 17., 34., 2., 3., 2., 34.].iter().enumerate() {
            assert_eq!(output["values"][format!("0:{i}")]["value"], *expected);
        }
    }
    #[test]
    fn dynamic_import_keys_and_whole_columns_recheck_access_and_extent() {
        let model = sheet(&[
            (0, 0, r#"=IMPORTRANGE("s"&A5,CONCAT("A",":B"))"#),
            (4, 0, r#"=CONCATENATE("r","c")"#),
            (5, 0, r#"=SUM(IMPORTRANGE("src","$B:$B"))"#),
            (6, 0, r#"=IMPORTRANGE("src","B"&2)"#),
        ]);
        let output = project(model.clone(), true, true);
        assert_eq!(output["values"]["0:0"]["value"], 17.0);
        assert_eq!(output["values"]["1:1"]["value"], 34.0);
        assert_eq!(output["values"]["5:0"]["value"], 34.0);
        assert_eq!(output["values"]["6:0"]["value"], 34.0);
        assert_eq!(
            project(model.clone(), false, true)["values"]["0:0"]["value"]["code"],
            "invalidReference"
        );
        let mut plan = ImportPlan::scan(&model);
        plan.bind("src", &source(), |_, range| range.end_row < 1000);
        assert!(!plan
            .context
            .imports
            .blocks
            .contains_key(&("src".into(), "A:B".into())));
        let cycle = sheet(&[(0, 0, r#"=IMPORTRANGE(A2,"A1")"#), (1, 0, "=A2")]);
        assert!(ImportPlan::scan(&cycle).sources().is_empty());
    }

    #[test]
    fn whole_rows_check_full_width_and_expand_only_within_requested_rows() {
        let model = sheet(&[
            (0, 0, r#"=IMPORTRANGE("src","$1:$2")"#),
            (2, 0, r#"=COLUMNS(IMPORTRANGE("src","1:1"))"#),
            (3, 0, r#"=INDEX(IMPORTRANGE("src","2:2"),1,2)"#),
            (4, 0, r#"=SUM(IMPORTRANGE("src","1:2"))"#),
        ]);
        let data = project(model.clone(), true, true);
        assert_eq!(data["values"]["1:1"]["value"], 34.);
        assert_eq!(data["values"]["2:0"]["value"], 1.);
        assert_eq!(data["values"]["3:0"]["value"], 34.);
        assert_eq!(data["values"]["4:0"]["value"], 51.);
        let mut plan = ImportPlan::scan(&model);
        plan.bind("src", &source(), |_, range| range.end_column < 100);
        assert!(plan.context.imports.blocks.is_empty());
        let mut wide = source();
        wide.model.sheets[0].cells.push(CellModel {
            row: 0,
            column: 5000,
            value: Some(json!(5)),
            ..Default::default()
        });
        let mut plan = ImportPlan::scan(&sheet(&[(0, 0, r#"=IMPORTRANGE("src","1:2")"#)]));
        plan.bind("src", &wide, |_, _| true);
        assert!(plan.context.imports.blocks.is_empty());
    }

    #[test]
    fn named_import_uses_source_scope_exactly_and_obeys_range_and_copy_limits() {
        let mut src = source();
        src.model.sheets.push(SheetModel {
            id: "local".into(),
            name: "O'Brien".into(),
            ..Default::default()
        });
        let global = oo_schema::SpreadsheetNamedRange {
            name: "Budget".into(),
            scope_sheet_id: None,
            sheet_id: "main".into(),
            range: GridRange {
                end_row: 1,
                end_column: 1,
                ..Default::default()
            },
        };
        let local = oo_schema::SpreadsheetNamedRange {
            scope_sheet_id: Some("local".into()),
            range: GridRange {
                start_row: 1,
                start_column: 1,
                ..global.range
            },
            ..global.clone()
        };
        src.model.metadata.named_ranges = vec![global, local];
        let model = sheet(&[
            (0, 0, r#"=IMPORTRANGE("src","budget")"#),
            (2, 0, r#"=IMPORTRANGE("src","'O''Brien'!Budget")"#),
            (3, 0, r#"=IMPORTRANGE("src","main!Budget")"#),
            (4, 0, r#"=SUM(IMPORTRANGE("src","Bud"&"get"))"#),
            (5, 0, r#"=INDEX(IMPORTRANGE("src","Budget"),2,2)"#),
        ]);
        let read = |src: &LinkedGrid, restricted: bool| {
            let mut plan = ImportPlan::scan(&model);
            plan.bind("src", src, |id, r| {
                id == "main" && (!restricted || r.start_row > 0)
            });
            plan.finish(model.clone(), |_, _| true)
                .project("main", GridViewport::new(0, 8, 0, 8).unwrap())
                .unwrap()
        };
        let data = read(&src, false);
        assert_eq!(data["values"]["1:1"]["value"], 34.);
        assert_eq!(data["values"]["2:0"]["value"], 34.);
        assert_eq!(data["values"]["3:0"]["value"]["code"], "invalidReference");
        assert_eq!(data["values"]["4:0"]["value"], 51.);
        assert_eq!(data["values"]["5:0"]["value"], 34.);
        let hidden = read(&src, true);
        assert_eq!(hidden["values"]["0:0"]["value"]["code"], "invalidReference");
        assert_eq!(hidden["values"]["2:0"]["value"], 34.);
        src.model.metadata.named_ranges.pop();
        assert_eq!(
            read(&src, false)["values"]["2:0"]["value"]["code"],
            "invalidReference"
        );
        src.model.metadata.named_ranges[0].range.end_row = 2999;
        let mut plan = ImportPlan::scan(&sheet(&[
            (0, 0, r#"=SUM(IMPORTRANGE("src","Budget"))"#),
            (0, 1, r#"=SUM(IMPORTRANGE("src","Budget"))"#),
        ]));
        plan.bind("src", &src, |_, _| true);
        assert!(plan.context.imports.blocks.is_empty());
    }

    #[test]
    fn rejects_invalid_addresses_oversized_ranges_and_unbound_sources() {
        for s in [
            "A0",
            "0:1",
            "2:1",
            "1:10001",
            "1:1048577",
            "1:A",
            "A:1",
            "XFE1",
            "A1:K1000",
            "A1048577",
            "A1:B2:C3",
            "C3:A1",
            "A1:Z999999",
        ] {
            let model = sheet(&[(0, 0, &format!(r#"=IMPORTRANGE("src","{s}")"#))]);
            assert!(ImportPlan::scan(&model).sources().is_empty(), "{s}");
            assert_eq!(
                project(model, true, true)["values"]["0:0"]["value"]["code"],
                "invalidReference"
            );
        }
        let model = sheet(&[
            (0, 0, r#"=IMPORTRANGE("https://example.org","A1")"#),
            (0, 1, r#"="IMPORTRANGE(""src"",""A1"")""#),
        ]);
        assert!(ImportPlan::scan(&model).sources().is_empty());
    }
}
