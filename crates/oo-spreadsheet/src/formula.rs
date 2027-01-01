//! Spreadsheet 公式依赖图的纯查询派生索引。
//!
//! 该模块只读取 `SpreadsheetModel` 中的公式，解析常见 A1 引用并建立反向依赖关系；它
//! 不把计算结果写回 cell，也不会被序列化进 snapshot。SpreadsheetEngine 把它作为
//! 非持久化的派生缓存持有：普通单元格写入走增量 [`FormulaDependencyIndex::update`]，
//! 结构编辑/sheet 变更后整体重建，并借助 `affected_topology` 把受影响的依赖单元格
//! 汇报进 ChangeSet invalidation。虚拟 viewport 与 XLSX adapter 同样可以直接消费这个
//! 索引，而不需要在 UI 层重新扫描公式。

use std::collections::{BTreeMap, BTreeSet, HashMap, VecDeque};

use oo_schema::{ArtifactEnvelope, ArtifactPayload, SchemaValidationError, SpreadsheetModel};

use super::CellAddress;
mod axes;
mod trace;
use crate::calculation::{Calculator, LocalArea};
pub(crate) use axes::parse_axis;
pub use trace::{trace_formula, FormulaTrace, TraceArrow};

const MAX_RANGE_CELLS: u64 = 100_000;
const MAX_FORMULA_ROWS: i64 = 1_048_576;
const MAX_FORMULA_COLUMNS: i64 = 16_384;

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FormulaDependencyIndex {
    /// formula cell -> cells read by that formula.
    dependencies: BTreeMap<CellAddress, BTreeSet<CellAddress>>,
    /// source cell -> formula cells that read the source.
    dependents: BTreeMap<CellAddress, BTreeSet<CellAddress>>,
    // Never expand A:A into a million edges. Reverse queries also match
    // currently absent cells so the first write to a blank row invalidates it.
    axes: BTreeMap<CellAddress, Vec<LocalArea>>,
    // Resolved targets can change when a precedent changes without a formula edit.
    dynamic: BTreeSet<CellAddress>,
    populated: BTreeSet<CellAddress>,
}

impl FormulaDependencyIndex {
    /// Builds a derived index from an already persisted Spreadsheet snapshot.
    pub fn from_model(model: &SpreadsheetModel) -> Result<Self, FormulaDependencyError> {
        ArtifactEnvelope::new(
            "spreadsheet-formula-index",
            ArtifactPayload::Spreadsheet(model.clone()),
        )
        .validate()?;

        Self::from_validated_model(model)
    }

    /// Builds the index from a model the caller has already validated.
    ///
    /// The engine and the server projection only ever touch validated snapshots
    /// (engine commands run the final schema check; artifact loading validates
    /// persisted JSON), so they must not pay an extra whole-model clone per
    /// request just to re-validate. Callers passing an unvalidated model here
    /// bypass that contract and may observe ambiguous sheet names as ordinary
    /// parse misses instead of typed errors.
    pub fn from_validated_model(model: &SpreadsheetModel) -> Result<Self, FormulaDependencyError> {
        Self::build(model, false)
    }

    /// Reverse dependencies of a detached proposal on a validated workbook.
    /// Keep oversized ranges as rectangles so an unrelated large formula does
    /// not block an edit, including writes to previously blank inputs.
    pub fn review_dependents(
        model: &SpreadsheetModel,
        changed: &[CellAddress],
    ) -> Result<Vec<CellAddress>, FormulaDependencyError> {
        let index = Self::build(model, true)?;
        Ok(index.affected_nodes(changed).into_iter().collect())
    }

    fn build(
        model: &SpreadsheetModel,
        compact_large: bool,
    ) -> Result<Self, FormulaDependencyError> {
        let sheet_lookup = build_sheet_lookup(model)?;
        let names = crate::names::Names::new(model);
        let mut dependencies = BTreeMap::new();
        let mut axes = BTreeMap::new();
        let mut dynamic = BTreeSet::new();
        let mut tracer = DynamicTracer::new(model);
        let mut dependents: BTreeMap<CellAddress, BTreeSet<CellAddress>> = BTreeMap::new();

        for sheet in &model.sheets {
            for cell in &sheet.cells {
                let Some(formula) = cell.formula.as_deref() else {
                    continue;
                };
                let formula_address = CellAddress {
                    sheet_id: sheet.id.clone(),
                    row: cell.row,
                    column: cell.column,
                };
                let mut ranges = Vec::new();
                let formula = names.bind(&sheet.id, formula);
                let mut references =
                    match parse_references(&formula, &sheet.id, &sheet_lookup, &mut ranges) {
                        Err(FormulaDependencyError::RangeTooLarge(_)) if compact_large => {
                            ranges.clear();
                            scan_references(&formula, &sheet.id, &sheet_lookup, &mut ranges, true)?
                        }
                        result => result?,
                    };
                if tracer.extend(&formula_address, &formula, &mut references, &mut ranges) {
                    dynamic.insert(formula_address.clone());
                }
                if !ranges.is_empty() {
                    axes.insert(formula_address.clone(), ranges);
                }
                let references: BTreeSet<_> = references.into_iter().collect();
                for reference in &references {
                    dependents
                        .entry(reference.clone())
                        .or_default()
                        .insert(formula_address.clone());
                }
                // Keep formula cells with no references visible to queries and cycle traversal.
                dependencies.insert(formula_address, references);
            }
        }

        let populated = if axes.is_empty() {
            BTreeSet::new()
        } else {
            populated_cells(model)
        };
        Ok(Self {
            dependencies,
            dependents,
            axes,
            dynamic,
            populated,
        })
    }

    pub fn formula_cells(&self) -> Vec<CellAddress> {
        self.dependencies.keys().cloned().collect()
    }

    pub fn dependencies_of(&self, formula: &CellAddress) -> Vec<CellAddress> {
        let mut cells = self.dependencies.get(formula).cloned().unwrap_or_default();
        if let Some(axes) = self.axes.get(formula) {
            cells.extend(self.populated.iter().filter(|a| covers(axes, a)).cloned());
        }
        cells.into_iter().collect()
    }

    pub fn dependents_of(&self, source: &CellAddress) -> Vec<CellAddress> {
        let mut cells = self.dependents.get(source).cloned().unwrap_or_default();
        for (formula, axes) in &self.axes {
            if covers(axes, source) {
                cells.insert(formula.clone());
            }
        }
        cells.into_iter().collect()
    }

    fn affected_nodes(&self, changed: &[CellAddress]) -> BTreeSet<CellAddress> {
        let mut nodes: BTreeSet<CellAddress> = changed.iter().cloned().collect();
        let mut queue: VecDeque<_> = nodes.iter().cloned().collect();
        while let Some(source) = queue.pop_front() {
            for dependent in self.dependents_of(&source) {
                if nodes.insert(dependent.clone()) {
                    queue.push_back(dependent);
                }
            }
        }

        nodes
    }

    /// Returns changed cells and the complete reverse-dependent closure as a bounded topology.
    /// `topological_order` is `None` when the affected subgraph contains a cycle.
    pub fn affected_topology(&self, changed: &[CellAddress]) -> FormulaDependencySubgraph {
        let nodes = self.affected_nodes(changed);
        let mut edges = Vec::new();
        for source in &nodes {
            for dependent in self.dependents_of(source) {
                if nodes.contains(&dependent) {
                    edges.push(FormulaDependencyEdge {
                        source: source.clone(),
                        dependent,
                    });
                }
            }
        }
        edges.sort();
        edges.dedup();

        let topological_order = topological_order(&nodes, &edges);
        FormulaDependencySubgraph {
            nodes: nodes.into_iter().collect(),
            edges,
            cyclic: topological_order.is_none(),
            topological_order,
        }
    }

    pub fn cycles(&self) -> Vec<Vec<CellAddress>> {
        let mut graph: BTreeMap<CellAddress, BTreeSet<CellAddress>> = BTreeMap::new();
        for (formula, references) in &self.dependencies {
            graph.entry(formula.clone()).or_default();
            for reference in references {
                graph
                    .entry(formula.clone())
                    .or_default()
                    .insert(reference.clone());
                graph.entry(reference.clone()).or_default();
            }
        }

        for (formula, axes) in &self.axes {
            graph.entry(formula.clone()).or_default().extend(
                self.dependencies
                    .keys()
                    .filter(|a| covers(axes, a))
                    .cloned(),
            );
        }
        let mut index = 0;
        let mut indices = BTreeMap::new();
        let mut lowlinks = BTreeMap::new();
        let mut stack = Vec::new();
        let mut on_stack = BTreeSet::new();
        let mut components = Vec::new();
        for node in graph.keys().cloned().collect::<Vec<_>>() {
            if !indices.contains_key(&node) {
                tarjan_visit(
                    node,
                    &graph,
                    &mut index,
                    &mut indices,
                    &mut lowlinks,
                    &mut stack,
                    &mut on_stack,
                    &mut components,
                );
            }
        }

        components
            .into_iter()
            .filter(|component| {
                component.len() > 1
                    || component.first().is_some_and(|node| {
                        graph.get(node).is_some_and(|edges| edges.contains(node))
                    })
            })
            .map(|mut component| {
                component.sort();
                component
            })
            .collect()
    }

    pub fn has_cycle(&self) -> bool {
        !self.cycles().is_empty()
    }

    /// Incrementally updates only changed formula cells and returns the reverse-dependent closure
    /// that needs recalculation. Callers must include all formulas affected by a sheet rename;
    /// ordinary SetCell batches can pass the changed cell addresses directly.
    pub fn update(
        &mut self,
        model: &SpreadsheetModel,
        changed: &[CellAddress],
    ) -> Result<FormulaDependencySubgraph, FormulaDependencyError> {
        let lookup = build_sheet_lookup(model)?;
        let names = crate::names::Names::new(model);
        let tracked = !self.axes.is_empty();
        let mut changed_set: BTreeSet<_> = changed.iter().cloned().collect();
        if !self.dynamic.is_empty() {
            // Walk the old graph before removing any edges. Address text, offsets
            // and sizes can all come from other formulas in this transaction.
            changed_set.extend(
                self.affected_topology(changed)
                    .nodes
                    .into_iter()
                    .filter(|a| self.dynamic.contains(a)),
            );
        }
        let mut tracer = DynamicTracer::new(model);
        for address in &changed_set {
            self.dynamic.remove(address);
            self.axes.remove(address);
            self.populated.remove(address);
            // Only the outgoing edges of a changed cell can become stale: a
            // content change never affects which formulas read this address
            // (the incoming `dependents` edges are keyed by the address, not
            // its value). Dropping `dependents[address]` here would silently
            // sever the graph whenever a referenced constant cell is written.
            if let Some(previous) = self.dependencies.remove(address) {
                for dependency in previous {
                    if let Some(dependents) = self.dependents.get_mut(&dependency) {
                        dependents.remove(address);
                    }
                    if self
                        .dependents
                        .get(&dependency)
                        .is_some_and(BTreeSet::is_empty)
                    {
                        self.dependents.remove(&dependency);
                    }
                }
            }
        }
        for address in &changed_set {
            let Some(cell) = model
                .sheets
                .iter()
                .find(|sheet| sheet.id == address.sheet_id)
                .and_then(|sheet| {
                    sheet
                        .cells
                        .iter()
                        .find(|cell| cell.row == address.row && cell.column == address.column)
                })
            else {
                continue;
            };
            if tracked {
                self.populated.insert(address.clone());
            }
            let Some(formula) = cell.formula.as_deref() else {
                continue;
            };
            let mut ranges = Vec::new();
            let bound = names.bind(&address.sheet_id, formula);
            let mut references = parse_references(&bound, &address.sheet_id, &lookup, &mut ranges)?;
            if tracer.extend(address, &bound, &mut references, &mut ranges) {
                self.dynamic.insert(address.clone());
            }
            let references: BTreeSet<_> = references.into_iter().collect();
            for reference in &references {
                self.dependents
                    .entry(reference.clone())
                    .or_default()
                    .insert(address.clone());
            }
            if !ranges.is_empty() {
                self.axes.insert(address.clone(), ranges);
            }
            self.dependencies.insert(address.clone(), references);
        }
        if self.axes.is_empty() {
            self.populated.clear();
        } else if !tracked {
            self.populated = populated_cells(model);
        }
        Ok(self.affected_topology(changed))
    }
}

/// Which axis a structural edit shifts along (mirror of the engine's private
/// `SheetAxis` so the rewrite helpers stay independent of the engine types).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RewriteAxis {
    Row,
    Column,
}

/// The structural edit a formula rewrite should mirror.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RewriteOp {
    /// Insert `count` empty rows/columns at 0-based position `at`.
    Insert { at: u32, count: u32 },
    /// Delete the `count` rows/columns in `[at, at + count)`.
    Delete { at: u32, count: u32 },
}

/// Rewrites every A1 reference in `formula` that points at `edited_sheet_id`
/// so the coordinates follow a row/column insert or delete on that sheet.
///
/// Rules (Excel semantics):
/// - Both relative and absolute markers shift; `$` only matters when copying,
///   not when the grid itself is edited.
/// - Ranges expand when the insertion lands inside them and contract when a
///   delete only cuts part of them.
/// - References (or whole ranges) swallowed by a delete become the `#REF!`
///   error literal, matching what Excel keeps in the formula text.
///
/// Returns `None` when the formula contains no reference that needs rewriting.
/// The scanner mirrors `parse_references` exactly (quoted literals skipped,
/// function-name guards applied, unknown sheet prefixes left untouched) so a
/// rewritten formula and the dependency index can never disagree about what a
/// formula reads.
pub fn rewrite_formula_references(
    formula: &str,
    current_sheet_id: &str,
    edited_sheet_id: &str,
    sheet_lookup: &HashMap<String, String>,
    axis: RewriteAxis,
    op: RewriteOp,
) -> Option<String> {
    rewrite_in_band(
        formula,
        current_sheet_id,
        edited_sheet_id,
        sheet_lookup,
        axis,
        op,
        None,
    )
}

pub(super) fn rewrite_in_band(
    formula: &str,
    current_sheet_id: &str,
    edited_sheet_id: &str,
    sheet_lookup: &HashMap<String, String>,
    axis: RewriteAxis,
    op: RewriteOp,
    band: Option<(u32, u32)>,
) -> Option<String> {
    let chars: Vec<char> = formula.chars().collect();
    let mut out = String::with_capacity(formula.len() + 8);
    let mut changed = false;
    let mut index = 0;
    while index < chars.len() {
        if chars[index] == '"' {
            let end = skip_string(&chars, index);
            out.extend(chars[index..end].iter());
            index = end;
            continue;
        }

        let start = index;
        let (sheet_name, cell_start) = parse_sheet_prefix(&chars, index);
        if sheet_name.is_some() {
            index = cell_start;
        }
        if let Some((area, end)) = parse_axis(&chars, index)
            .filter(|_| sheet_name.is_some() || !has_identifier_before(&chars, index))
        {
            let applies = sheet_name
                .as_deref()
                .map_or(Some(current_sheet_id), |name| {
                    sheet_lookup
                        .get(&normalize_sheet_name(name))
                        .map(String::as_str)
                })
                == Some(edited_sheet_id);
            if applies && area.axis == axis && band.is_none() {
                let old: String = chars[index..end].iter().collect();
                match area.rewrite(op) {
                    Some(token) => {
                        changed |= old != token;
                        out.extend(&chars[start..index]);
                        out.push_str(&token);
                    }
                    None => {
                        out.push_str("#REF!");
                        changed = true;
                    }
                }
            } else {
                out.extend(&chars[start..end]);
            }
            index = end;
            continue;
        }
        let Some((first, mut end)) = parse_cell_ref(&chars, index) else {
            out.extend(chars[start..start + 1].iter());
            index = start + 1;
            continue;
        };
        if sheet_name.is_none() && has_identifier_before(&chars, index) {
            out.extend(chars[start..start + 1].iter());
            index = start + 1;
            continue;
        }
        if has_identifier_after(&chars, end) {
            out.extend(chars[start..start + 1].iter());
            index = start + 1;
            continue;
        }

        // Resolve the referenced sheet: an explicit prefix resolves through the
        // lookup, no prefix means the formula's own sheet.
        let resolved = sheet_name
            .as_deref()
            .and_then(|name| sheet_lookup.get(&normalize_sheet_name(name)).cloned())
            .or_else(|| {
                if sheet_name.is_none() {
                    Some(current_sheet_id.to_string())
                } else {
                    None
                }
            });

        // Range form: `ref:ref`.
        let mut range_second = None;
        if chars.get(end) == Some(&':') {
            if let Some((second, range_end)) = parse_cell_ref(&chars, end + 1) {
                if has_identifier_after(&chars, range_end) {
                    out.extend(chars[start..start + 1].iter());
                    index = start + 1;
                    continue;
                }
                range_second = Some(second);
                end = range_end;
            }
        }

        match resolved {
            Some(sheet_id) if sheet_id == edited_sheet_id => {
                let inside = |(row, col): (u32, u32)| {
                    let cross = match axis {
                        RewriteAxis::Row => col,
                        RewriteAxis::Column => row,
                    };
                    band.is_none_or(|(lo, hi)| lo <= cross && cross <= hi)
                };
                // Multi-row/column references that only partially intersect
                // a local edit keep their rectangular extent.
                let last = range_second.unwrap_or(first);
                let at = match op {
                    RewriteOp::Insert { at, .. } | RewriteOp::Delete { at, .. } => at,
                };
                let before = match axis {
                    RewriteAxis::Row => first.0.max(last.0) < at,
                    RewriteAxis::Column => first.1.max(last.1) < at,
                };
                if before || !inside(first) || !inside(last) {
                    out.extend(chars[start..end].iter());
                    index = end;
                    continue;
                }
                let token = match range_second {
                    Some(second) => {
                        rewrite_range_token(first, second, axis, op, &chars, index, end)
                    }
                    None => rewrite_coordinate(first, axis, op)
                        .filter(|&(row, col)| valid_reference(row, col))
                        .map(|point| cell_token(point, &chars, index, end))
                        .unwrap_or_else(|| "#REF!".into()),
                };
                if token != "#REF!" {
                    out.extend(chars[start..index].iter());
                }
                out.push_str(&token);
                changed = true;
                index = end;
            }
            _ => {
                // Unrelated or unresolvable reference: copy the token verbatim.
                out.extend(chars[start..end].iter());
                index = end;
            }
        }
    }
    changed.then_some(out)
}

/// Translates A1 references when a formula is copied to another cell.
/// Relative axes move by the destination delta, `$`-absolute axes stay fixed,
/// quoted string literals are ignored and explicit sheet prefixes are kept.
pub fn translate_formula_for_copy(formula: &str, row_delta: i64, column_delta: i64) -> String {
    let chars: Vec<char> = formula.chars().collect();
    let mut out = String::with_capacity(formula.len() + 8);
    let mut index = 0;
    while index < chars.len() {
        if chars[index] == '"' {
            let end = skip_string(&chars, index);
            out.extend(chars[index..end].iter());
            index = end;
            continue;
        }
        let start = index;
        let (sheet_name, cell_start) = parse_sheet_prefix(&chars, index);
        if sheet_name.is_some() {
            index = cell_start;
        }
        if let Some((area, end)) = parse_axis(&chars, index)
            .filter(|_| sheet_name.is_some() || !has_identifier_before(&chars, index))
        {
            if let Some(token) = area.translate(row_delta, column_delta) {
                out.extend(&chars[start..index]);
                out.push_str(&token);
            } else {
                out.push_str("#REF!");
            }
            index = end;
            continue;
        }
        let Some((coordinate, end)) = parse_cell_ref(&chars, index) else {
            out.push(chars[start]);
            index = start + 1;
            continue;
        };
        if (sheet_name.is_none() && has_identifier_before(&chars, index))
            || has_identifier_after(&chars, end)
        {
            out.push(chars[start]);
            index = start + 1;
            continue;
        }
        out.extend(chars[start..index].iter());
        let token = &chars[index..end];
        let column_absolute = token.first() == Some(&'$');
        let row_absolute = token.iter().skip(1).any(|character| *character == '$');
        let row = if row_absolute {
            Some(i64::from(coordinate.0))
        } else {
            i64::from(coordinate.0).checked_add(row_delta)
        };
        let column = if column_absolute {
            Some(i64::from(coordinate.1))
        } else {
            i64::from(coordinate.1).checked_add(column_delta)
        };
        match (row, column) {
            (Some(row), Some(column))
                if (0..MAX_FORMULA_ROWS).contains(&row)
                    && (0..MAX_FORMULA_COLUMNS).contains(&column) =>
            {
                out.push_str(&cell_token((row as u32, column as u32), &chars, index, end))
            }
            _ => out.push_str("#REF!"),
        }
        index = end;
    }
    out
}

/// Rewrites a `ref:ref` range token with Excel interval semantics: an insert
/// inside the range expands it, a partial delete contracts it to the surviving
/// band, and a fully swallowed range degrades to `#REF!`.
fn rewrite_range_token(
    first: (u32, u32),
    second: (u32, u32),
    axis: RewriteAxis,
    op: RewriteOp,
    original: &[char],
    token_start: usize,
    token_end: usize,
) -> String {
    let row_interval = (first.0.min(second.0), first.0.max(second.0));
    let column_interval = (first.1.min(second.1), first.1.max(second.1));
    let (new_rows, new_columns) = match axis {
        RewriteAxis::Row => (
            rewrite_interval(row_interval.0, row_interval.1, op),
            Some(column_interval),
        ),
        RewriteAxis::Column => (
            Some(row_interval),
            rewrite_interval(column_interval.0, column_interval.1, op),
        ),
    };
    let (Some(rows), Some(columns)) = (new_rows, new_columns) else {
        return "#REF!".into();
    };
    if !valid_reference(rows.1, columns.1) {
        return "#REF!".into();
    }
    let (r1, r2) = if first.0 <= second.0 {
        rows
    } else {
        (rows.1, rows.0)
    };
    let (c1, c2) = if first.1 <= second.1 {
        columns
    } else {
        (columns.1, columns.0)
    };
    // Each endpoint has its own absolute row/column markers.
    let colon = token_start
        + original[token_start..token_end]
            .iter()
            .position(|c| *c == ':')
            .expect("range separator");
    let start = cell_token((r1, c1), original, token_start, colon);
    if r1 == r2 && c1 == c2 {
        start
    } else {
        format!(
            "{}:{}",
            start,
            cell_token((r2, c2), original, colon + 1, token_end)
        )
    }
}

fn valid_reference(row: u32, column: u32) -> bool {
    i64::from(row) < MAX_FORMULA_ROWS && i64::from(column) < MAX_FORMULA_COLUMNS
}

/// Inclusive-axis interval shift for one range dimension; `None` when the
/// interval is fully swallowed by the delete band.
fn rewrite_interval(start: u32, end: u32, op: RewriteOp) -> Option<(u32, u32)> {
    match op {
        RewriteOp::Insert { at, count } => {
            let (start, end) = if start >= at {
                (start.checked_add(count)?, end.checked_add(count)?)
            } else if end >= at {
                (start, end.checked_add(count)?)
            } else {
                (start, end)
            };
            Some((start, end))
        }
        RewriteOp::Delete { at, count } => {
            let band_end = at.checked_add(count)?;
            if start >= band_end {
                Some((start - count, end - count))
            } else if end < at {
                Some((start, end))
            } else if start >= at && end < band_end {
                None
            } else if start >= at {
                // Range starts inside the band and reaches past it.
                Some((at, end - count))
            } else if end >= band_end {
                // Band strictly inside the range: contract to both sides.
                Some((start, end - count))
            } else {
                // Only the tail of the range is inside the band.
                Some((start, at.saturating_sub(1)))
            }
        }
    }
}

/// Shifts one 0-based coordinate; `None` when the coordinate lives inside the
/// deleted band.
fn rewrite_coordinate(
    coordinate: (u32, u32),
    axis: RewriteAxis,
    op: RewriteOp,
) -> Option<(u32, u32)> {
    let (row, column) = coordinate;
    let position = match axis {
        RewriteAxis::Row => row,
        RewriteAxis::Column => column,
    };
    let shifted = match op {
        RewriteOp::Insert { at, count } => {
            if position >= at {
                position.checked_add(count)?
            } else {
                position
            }
        }
        RewriteOp::Delete { at, count } => {
            if position >= at + count {
                position - count
            } else if position >= at {
                return None;
            } else {
                position
            }
        }
    };
    Some(match axis {
        RewriteAxis::Row => (shifted, column),
        RewriteAxis::Column => (row, shifted),
    })
}

/// Rebuilds one cell token, preserving `$` markers from the original slice but
/// regenerating the column letters and row digits from the new coordinate.
fn cell_token(
    coordinate: (u32, u32),
    original: &[char],
    token_start: usize,
    token_end: usize,
) -> String {
    let slice = &original[token_start..token_end];
    let column_absolute = slice.first() == Some(&'$');
    // `$` may only appear as the leading marker and before the row digits, so
    // "any $ after the first character" identifies a row-absolute marker.
    let row_absolute = slice.iter().skip(1).any(|character| *character == '$');
    let mut out = String::new();
    if column_absolute {
        out.push('$');
    }
    let (row, column) = coordinate;
    out.push_str(&column_label(column));
    if row_absolute {
        out.push('$');
    }
    out.push_str(&(row + 1).to_string());
    out
}

pub(super) fn column_label(mut column: u32) -> String {
    let mut out = String::new();
    let mut letters = Vec::new();
    loop {
        letters.push((b'A' + (column % 26) as u8) as char);
        column /= 26;
        if column == 0 {
            break;
        }
        column -= 1;
    }
    out.extend(letters.into_iter().rev());
    out
}

/// Best-effort workbook lookup for formula rewriting: sheet ids are always
/// unique keys, names only when unambiguous. A structural edit must not fail
/// because some unrelated pair of sheets shares a display name.
pub fn rewrite_sheet_lookup(model: &SpreadsheetModel) -> HashMap<String, String> {
    let mut lookup = HashMap::new();
    for sheet in &model.sheets {
        lookup.insert(normalize_sheet_name(&sheet.id), sheet.id.clone());
    }
    for sheet in &model.sheets {
        let key = normalize_sheet_name(&sheet.name);
        match lookup.get(&key) {
            Some(existing) if existing != &sheet.id => {
                lookup.remove(&key);
            }
            _ => {
                lookup.insert(key, sheet.id.clone());
            }
        }
    }
    lookup
}

#[derive(Debug, Clone, PartialEq, Eq, Hash, PartialOrd, Ord)]
pub struct FormulaDependencyEdge {
    pub source: CellAddress,
    pub dependent: CellAddress,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FormulaDependencySubgraph {
    pub nodes: Vec<CellAddress>,
    pub edges: Vec<FormulaDependencyEdge>,
    pub cyclic: bool,
    pub topological_order: Option<Vec<CellAddress>>,
}

#[derive(Debug, thiserror::Error)]
pub enum FormulaDependencyError {
    #[error("Spreadsheet schema 校验失败：{0}")]
    Schema(#[from] SchemaValidationError),
    #[error("工作表名称存在歧义：{0}")]
    AmbiguousSheetName(String),
    #[error("公式引用范围过大：{0} 个单元格，限制为 {MAX_RANGE_CELLS}")]
    RangeTooLarge(u64),
}

fn build_sheet_lookup(
    model: &SpreadsheetModel,
) -> Result<HashMap<String, String>, FormulaDependencyError> {
    let mut lookup = HashMap::new();
    for sheet in &model.sheets {
        for name in [&sheet.id, &sheet.name] {
            let key = normalize_sheet_name(name);
            if let Some(previous) = lookup.insert(key.clone(), sheet.id.clone()) {
                if previous != sheet.id {
                    return Err(FormulaDependencyError::AmbiguousSheetName(key));
                }
            }
        }
    }
    Ok(lookup)
}

fn normalize_sheet_name(name: &str) -> String {
    name.trim().to_ascii_lowercase()
}

fn populated_cells(model: &SpreadsheetModel) -> BTreeSet<CellAddress> {
    model
        .sheets
        .iter()
        .flat_map(|sheet| {
            sheet.cells.iter().map(|cell| CellAddress {
                sheet_id: sheet.id.clone(),
                row: cell.row,
                column: cell.column,
            })
        })
        .collect()
}

fn covers(axes: &[LocalArea], source: &CellAddress) -> bool {
    axes.iter().any(|area| area.contains(source))
}

/// Record only the targets the calculator actually resolves, including targets
/// whose values fail or are blank. An unselected IF branch has no current target.
struct DynamicTracer<'a> {
    model: &'a SpreadsheetModel,
    calculator: Option<Calculator<'a>>,
}

impl<'a> DynamicTracer<'a> {
    fn new(model: &'a SpreadsheetModel) -> Self {
        Self {
            model,
            calculator: None,
        }
    }

    fn extend(
        &mut self,
        address: &CellAddress,
        formula: &str,
        references: &mut Vec<CellAddress>,
        areas: &mut Vec<LocalArea>,
    ) -> bool {
        let has = |name: &[u8]| {
            formula
                .as_bytes()
                .windows(name.len())
                .any(|w| w.eq_ignore_ascii_case(name))
        };
        if !(has(b"INDIRECT") || has(b"OFFSET") || (formula.contains(':') && has(b"INDEX"))) {
            return false;
        }
        if self.calculator.is_none() {
            let Ok(mut calc) = Calculator::new(self.model) else {
                return false;
            };
            calc.reference_trace = Some(HashMap::new());
            self.calculator = Some(calc);
        }
        let calc = self.calculator.as_mut().unwrap();
        let _ = calc.evaluate_cell(address);
        if let Some(targets) = calc.reference_trace.as_ref().and_then(|t| t.get(address)) {
            for area in targets {
                if area.width == 1 && area.height == 1 {
                    references.push(area.origin.clone());
                } else if !areas.contains(area) {
                    areas.push(area.clone());
                }
            }
        }
        true
    }
}

fn parse_references(
    formula: &str,
    current_sheet: &str,
    sheet_lookup: &HashMap<String, String>,
    axes: &mut Vec<LocalArea>,
) -> Result<Vec<CellAddress>, FormulaDependencyError> {
    scan_references(formula, current_sheet, sheet_lookup, axes, false)
}

// The calculator accepts whitespace, parentheses, and a matching sheet
// qualifier on both endpoints. Read the same expression tree so the interior
// of such a range participates in recalculation and formula tracing.
fn explicit_areas(
    formula: &str,
    current_sheet: &str,
    sheet_lookup: &HashMap<String, String>,
) -> Option<Vec<LocalArea>> {
    let mut areas = vec![];
    let resolve = |name: Option<&str>| match name {
        Some(name) => sheet_lookup
            .get(&normalize_sheet_name(name))
            .map(String::as_str),
        None => Some(current_sheet),
    };
    crate::calculation::inspect_inputs(
        0,
        0,
        formula,
        |_| true,
        |first, last, range| {
            let Some(sheet) = resolve(first) else {
                return false;
            };
            if resolve(last) != Some(sheet) {
                return false;
            }
            areas.push(LocalArea {
                origin: CellAddress {
                    sheet_id: sheet.to_owned(),
                    row: range.start_row,
                    column: range.start_column,
                },
                width: range.end_column - range.start_column + 1,
                height: range.end_row - range.start_row + 1,
            });
            true
        },
    )
    .then_some(areas)
}

// The interactive tracer needs one rectangle per reference, even for
// very large ranges. The recalculation index keeps its expansion limit.
fn scan_references(
    formula: &str,
    current_sheet: &str,
    sheet_lookup: &HashMap<String, String>,
    axes: &mut Vec<LocalArea>,
    compact: bool,
) -> Result<Vec<CellAddress>, FormulaDependencyError> {
    let mut references = BTreeSet::new();
    if formula.contains(':') {
        if let Some(areas) = explicit_areas(formula, current_sheet, sheet_lookup) {
            for area in areas {
                if compact {
                    axes.push(area);
                    continue;
                }
                let count = u64::from(area.width) * u64::from(area.height);
                if count > MAX_RANGE_CELLS {
                    return Err(FormulaDependencyError::RangeTooLarge(count));
                }
                let start = area.origin;
                for row in start.row..start.row + area.height {
                    for column in start.column..start.column + area.width {
                        references.insert(CellAddress {
                            sheet_id: start.sheet_id.clone(),
                            row,
                            column,
                        });
                    }
                }
            }
            return Ok(references.into_iter().collect());
        }
    }
    // Preserve tolerant scanning for incomplete inputs, dynamic spans and
    // entire axes, which the bounded expression walk intentionally rejects.
    let chars: Vec<char> = formula.chars().collect();
    let mut index = 0;
    while index < chars.len() {
        if chars[index] == '"' {
            index = skip_string(&chars, index);
            continue;
        }

        let start = index;
        let (sheet_name, cell_start) = parse_sheet_prefix(&chars, index);
        if sheet_name.is_some() {
            index = cell_start;
        }
        if let Some((area, end)) = parse_axis(&chars, index)
            .filter(|_| sheet_name.is_some() || !has_identifier_before(&chars, index))
        {
            let id = sheet_name.as_deref().map_or(Some(current_sheet), |name| {
                sheet_lookup
                    .get(&normalize_sheet_name(name))
                    .map(String::as_str)
            });
            if let Some(id) = id {
                let ((row, column), (end_row, end_column)) = area.corners();
                axes.push(LocalArea {
                    origin: CellAddress {
                        sheet_id: id.to_owned(),
                        row,
                        column,
                    },
                    width: end_column - column + 1,
                    height: end_row - row + 1,
                });
            }
            index = end;
            continue;
        }
        let Some((first, mut end)) = parse_cell_ref(&chars, index) else {
            index = start + 1;
            continue;
        };
        if sheet_name.is_none() && has_identifier_before(&chars, index) {
            index = start + 1;
            continue;
        }
        if has_identifier_after(&chars, end) {
            index = start + 1;
            continue;
        }

        let sheet_id = sheet_name
            .as_deref()
            .and_then(|name| sheet_lookup.get(&normalize_sheet_name(name)))
            .cloned()
            .or_else(|| {
                if sheet_name.is_none() {
                    Some(current_sheet.to_string())
                } else {
                    None
                }
            });
        let Some(sheet_id) = sheet_id else {
            index = end;
            continue;
        };

        let mut cells = vec![CellAddress {
            sheet_id: sheet_id.clone(),
            row: first.0,
            column: first.1,
        }];
        if chars.get(end) == Some(&':') {
            if let Some((second, range_end)) = parse_cell_ref(&chars, end + 1) {
                let rows = first.0.abs_diff(second.0) as u64 + 1;
                let columns = first.1.abs_diff(second.1) as u64 + 1;
                if compact {
                    axes.push(LocalArea {
                        origin: CellAddress {
                            sheet_id,
                            row: first.0.min(second.0),
                            column: first.1.min(second.1),
                        },
                        width: columns as u32,
                        height: rows as u32,
                    });
                    index = range_end;
                    continue;
                }
                let count = rows.saturating_mul(columns);
                if count > MAX_RANGE_CELLS {
                    return Err(FormulaDependencyError::RangeTooLarge(count));
                }
                cells.clear();
                for row in first.0.min(second.0)..=first.0.max(second.0) {
                    for column in first.1.min(second.1)..=first.1.max(second.1) {
                        cells.push(CellAddress {
                            sheet_id: sheet_id.clone(),
                            row,
                            column,
                        });
                    }
                }
                end = range_end;
            }
        }
        references.extend(cells);
        index = end;
    }
    Ok(references.into_iter().collect())
}

pub(super) fn skip_string(chars: &[char], mut index: usize) -> usize {
    index += 1;
    while index < chars.len() {
        if chars[index] == '"' {
            if chars.get(index + 1) == Some(&'"') {
                index += 2;
            } else {
                return index + 1;
            }
        } else {
            index += 1;
        }
    }
    index
}

/// Rewrite only explicit local A1 references. A sheet name inside a string
/// (including an IMPORTRANGE parameter) belongs to the formula author.
pub(super) fn retarget_sheet(
    text: &str,
    lookup: &HashMap<String, String>,
    target: &str,
    replacement: Option<&str>,
) -> Option<String> {
    if !text.contains('!') {
        return None;
    }
    let chars: Vec<_> = text.chars().collect();
    let mut out = String::new();
    let mut copied = 0;
    let mut i = 0;
    while i < chars.len() {
        if chars[i] == '"' {
            i = skip_string(&chars, i);
            continue;
        }
        let (name, start) = parse_sheet_prefix(&chars, i);
        let Some(name) = name else {
            // Consume a whole identifier, including one that resembles A1.
            i += 1;
            while i < chars.len() && is_sheet_char(chars[i - 1]) && is_sheet_char(chars[i]) {
                i += 1;
            }
            continue;
        };
        let Some(mut end) = parse_axis(&chars, start)
            .map(|(_, end)| end)
            .or_else(|| {
                parse_cell_ref(&chars, start)
                    .map(|(_, end)| end)
                    .filter(|&end| !has_identifier_after(&chars, end))
            })
            .or_else(|| {
                let end = start
                    + chars[start..]
                        .iter()
                        .take_while(|&&c| is_sheet_char(c))
                        .count();
                (end > start
                    && crate::names::valid_name(&chars[start..end].iter().collect::<String>()))
                .then_some(end)
            })
        else {
            i = start;
            continue;
        };
        if chars.get(end) == Some(&':') {
            if let Some((_, last)) = parse_cell_ref(&chars, end + 1) {
                end = last;
            }
        }
        let external_or_identifier = (i > 0 && chars[i - 1] == ']')
            || has_identifier_after(&chars, end)
            || starts_call(&chars, end);
        if !external_or_identifier
            && lookup
                .get(&normalize_sheet_name(&name))
                .is_some_and(|id| id == target)
        {
            out.extend(&chars[copied..i]);
            if let Some(new) = replacement {
                out.push_str(new);
                out.extend(&chars[start..end]);
            } else {
                out.push_str("#REF!");
            }
            copied = end;
        }
        i = end;
    }
    if copied == 0 {
        return None;
    }
    out.extend(&chars[copied..]);
    Some(out)
}

pub(crate) fn parse_sheet_prefix(chars: &[char], index: usize) -> (Option<String>, usize) {
    if chars.get(index) == Some(&'\'') {
        let mut cursor = index + 1;
        let mut name = String::new();
        while cursor < chars.len() {
            if chars[cursor] == '\'' {
                if chars.get(cursor + 1) == Some(&'\'') {
                    name.push('\'');
                    cursor += 2;
                    continue;
                }
                if chars.get(cursor + 1) == Some(&'!') {
                    return (Some(name), cursor + 2);
                }
                return (None, index);
            }
            name.push(chars[cursor]);
            cursor += 1;
        }
        return (None, index);
    }

    let mut cursor = index;
    while cursor < chars.len() && is_sheet_char(chars[cursor]) {
        cursor += 1;
    }
    if cursor > index && chars.get(cursor) == Some(&'!') && chars.get(cursor + 1) != Some(&'=') {
        return (
            Some(chars[index..cursor].iter().collect::<String>()),
            cursor + 1,
        );
    }
    (None, index)
}

// A function name such as LOG10 is also a valid A1 address. The lexer,
// dependency index and reference rewrites must agree on which one it is.
pub(crate) fn starts_call(chars: &[char], end: usize) -> bool {
    chars[end..].iter().find(|ch| !ch.is_whitespace()) == Some(&'(')
}

fn parse_cell_ref(chars: &[char], index: usize) -> Option<((u32, u32), usize)> {
    let mut cursor = index;
    if chars.get(cursor) == Some(&'$') {
        cursor += 1;
    }
    let column_start = cursor;
    while chars
        .get(cursor)
        .is_some_and(|character| character.is_ascii_alphabetic())
    {
        cursor += 1;
    }
    let column_end = cursor;
    if column_end == column_start || column_end - column_start > 4 {
        return None;
    }
    if chars.get(cursor) == Some(&'$') {
        cursor += 1;
    }
    let row_start = cursor;
    while chars
        .get(cursor)
        .is_some_and(|character| character.is_ascii_digit())
    {
        cursor += 1;
    }
    if row_start == cursor || starts_call(chars, cursor) {
        return None;
    }
    let row = chars[row_start..cursor]
        .iter()
        .collect::<String>()
        .parse::<u32>()
        .ok()?
        .checked_sub(1)?;
    let mut column = 0u32;
    for character in &chars[column_start..column_end] {
        let character = character.to_ascii_uppercase();
        column = column
            .checked_mul(26)?
            .checked_add((character as u8 - b'A' + 1) as u32)?;
    }
    Some(((row, column.checked_sub(1)?), cursor))
}

// Keep unquoted sheet prefixes in the calculator and rewrites identical.
// Whitespace and minus separate tokens. Such sheet names require quotes.
pub(crate) fn is_sheet_char(character: char) -> bool {
    character.is_alphanumeric() || matches!(character, '_' | '.')
}

fn has_identifier_before(chars: &[char], index: usize) -> bool {
    index > 0 && is_sheet_char(chars[index - 1])
}

fn has_identifier_after(chars: &[char], index: usize) -> bool {
    chars
        .get(index)
        .is_some_and(|character| is_sheet_char(*character))
}

fn topological_order(
    nodes: &BTreeSet<CellAddress>,
    edges: &[FormulaDependencyEdge],
) -> Option<Vec<CellAddress>> {
    let mut outgoing: BTreeMap<CellAddress, BTreeSet<CellAddress>> = BTreeMap::new();
    let mut indegree: BTreeMap<CellAddress, usize> =
        nodes.iter().cloned().map(|node| (node, 0)).collect();
    for edge in edges {
        outgoing
            .entry(edge.source.clone())
            .or_default()
            .insert(edge.dependent.clone());
        *indegree.entry(edge.dependent.clone()).or_default() += 1;
    }
    let mut ready: BTreeSet<_> = indegree
        .iter()
        .filter_map(|(node, degree)| (*degree == 0).then_some(node.clone()))
        .collect();
    let mut order = Vec::with_capacity(nodes.len());
    while let Some(node) = ready.pop_first() {
        order.push(node.clone());
        for dependent in outgoing.get(&node).into_iter().flatten() {
            let degree = indegree
                .get_mut(dependent)
                .expect("edge node must have indegree");
            *degree -= 1;
            if *degree == 0 {
                ready.insert(dependent.clone());
            }
        }
    }
    (order.len() == nodes.len()).then_some(order)
}

#[allow(clippy::too_many_arguments)]
fn tarjan_visit(
    node: CellAddress,
    graph: &BTreeMap<CellAddress, BTreeSet<CellAddress>>,
    index: &mut usize,
    indices: &mut BTreeMap<CellAddress, usize>,
    lowlinks: &mut BTreeMap<CellAddress, usize>,
    stack: &mut Vec<CellAddress>,
    on_stack: &mut BTreeSet<CellAddress>,
    components: &mut Vec<Vec<CellAddress>>,
) {
    indices.insert(node.clone(), *index);
    lowlinks.insert(node.clone(), *index);
    *index += 1;
    stack.push(node.clone());
    on_stack.insert(node.clone());

    for successor in graph
        .get(&node)
        .into_iter()
        .flatten()
        .cloned()
        .collect::<Vec<_>>()
    {
        if !indices.contains_key(&successor) {
            tarjan_visit(
                successor.clone(),
                graph,
                index,
                indices,
                lowlinks,
                stack,
                on_stack,
                components,
            );
            let successor_lowlink = *lowlinks.get(&successor).expect("visited successor");
            let node_lowlink = lowlinks.get_mut(&node).expect("visited node");
            *node_lowlink = (*node_lowlink).min(successor_lowlink);
        } else if on_stack.contains(&successor) {
            let successor_index = *indices.get(&successor).expect("indexed successor");
            let node_lowlink = lowlinks.get_mut(&node).expect("visited node");
            *node_lowlink = (*node_lowlink).min(successor_index);
        }
    }

    if lowlinks.get(&node) == indices.get(&node) {
        let mut component = Vec::new();
        while let Some(member) = stack.pop() {
            on_stack.remove(&member);
            component.push(member.clone());
            if member == node {
                break;
            }
        }
        components.push(component);
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use oo_schema::{CellModel, SheetModel};

    fn cell(row: u32, column: u32, formula: &str) -> CellModel {
        CellModel {
            row,
            column,
            formula: Some(formula.into()),
            style: None,
            ..CellModel::default()
        }
    }

    fn model() -> SpreadsheetModel {
        SpreadsheetModel {
            sheets: vec![
                SheetModel {
                    id: "sheet-1".into(),
                    name: "Sheet 1".into(),
                    cells: vec![cell(0, 0, "=B1 + 'Sheet 2'!$C$3"), cell(0, 1, "=A1")],
                    ..SheetModel::default()
                },
                SheetModel {
                    id: "sheet-2".into(),
                    name: "Sheet 2".into(),
                    cells: vec![cell(2, 2, "=SUM('Sheet 1'!A1:B2)")],
                    ..SheetModel::default()
                },
            ],
            ..SpreadsheetModel::default()
        }
    }

    #[test]
    fn dynamic_targets_follow_computed_addresses_and_blank_area_writes() {
        let mut book = model();
        book.sheets[1].cells.clear();
        book.sheets[0].cells = vec![
            cell(0, 0, "=1"),
            cell(0, 1, r#"="D"&A1"#),
            cell(0, 2, "=INDIRECT(B1)"),
            cell(0, 4, "=C1*2"),
            cell(0, 5, "=SUM(OFFSET('Sheet 2'!A1,0,1,A1,2))"),
        ];
        let here = |row, column| CellAddress {
            sheet_id: "sheet-1".into(),
            row,
            column,
        };
        let other = |row, column| CellAddress {
            sheet_id: "sheet-2".into(),
            row,
            column,
        };
        let mut index = FormulaDependencyIndex::from_model(&book).unwrap();
        assert_eq!(index.dependents_of(&here(0, 3)), [here(0, 2)]);
        assert!(index.dependents_of(&other(1, 1)).is_empty());
        book.sheets[0].cells[0] = cell(0, 0, "=2");
        let graph = index.update(&book, &[here(0, 0)]).unwrap();
        assert!(graph.nodes.contains(&here(0, 4)));
        assert_eq!(index, FormulaDependencyIndex::from_model(&book).unwrap());
        assert!(index.dependents_of(&here(0, 3)).is_empty());
        assert_eq!(index.dependents_of(&here(1, 3)), [here(0, 2)]);
        assert_eq!(index.dependents_of(&other(1, 1)), [here(0, 5)]);
        book.sheets[1].cells.push(cell(1, 1, "=4"));
        let affected = index.update(&book, &[other(1, 1)]).unwrap();
        assert!(affected.nodes.contains(&here(0, 5)));
        assert!(index.dependencies_of(&here(0, 5)).contains(&other(1, 1)));
        book.sheets[0].cells[2] = cell(0, 2, r#"=INDIRECT("E1")"#);
        assert!(index.update(&book, &[here(0, 2)]).unwrap().cyclic);
        book.sheets[0].cells[2] = cell(0, 2, "=10");
        assert!(!index.update(&book, &[here(0, 2)]).unwrap().cyclic);
        assert_eq!(index, FormulaDependencyIndex::from_model(&book).unwrap());
    }

    #[test]
    fn whole_axis_dependencies_cover_new_cells_deletions_and_cycles() {
        let mut book = model();
        book.sheets[0].cells = vec![cell(0, 0, "=SUM('Sheet 2'!B:D)+SUM('Sheet 2'!4:6)")];
        book.sheets[1].cells.clear();
        let mut index = FormulaDependencyIndex::from_model(&book).unwrap();
        let formula = CellAddress {
            sheet_id: "sheet-1".into(),
            row: 0,
            column: 0,
        };
        let source = CellAddress {
            sheet_id: "sheet-2".into(),
            row: 1_048_575,
            column: 2,
        };
        assert_eq!(index.dependents_of(&source), vec![formula.clone()]);
        assert!(index.dependencies_of(&formula).is_empty());
        assert!(index
            .dependents_of(&CellAddress {
                column: 4,
                ..source.clone()
            })
            .is_empty());
        assert_eq!(
            index.dependents_of(&CellAddress {
                row: 3,
                column: 123,
                ..source.clone()
            }),
            vec![formula.clone()]
        );
        book.sheets[1]
            .cells
            .push(cell(source.row, 2, "='Sheet 1'!A1"));
        assert!(
            index
                .update(&book, std::slice::from_ref(&source))
                .unwrap()
                .cyclic
        );
        assert!(index.has_cycle());
        assert_eq!(index.dependencies_of(&formula), vec![source.clone()]);
        book.sheets[1].cells.clear();
        assert!(
            !index
                .update(&book, std::slice::from_ref(&source))
                .unwrap()
                .cyclic
        );
        assert!(!index.has_cycle());
        book.sheets[0].cells.clear();
        index.update(&book, &[formula]).unwrap();
        assert!(index.dependents_of(&source).is_empty());
    }

    #[test]
    fn whole_axis_copy_structural_changes_and_retargeting_preserve_locks_and_literals() {
        let f = "=SUM('Sheet 2'!$B:D,$2:4)+COUNTIF(A:A,\"B:D\")";
        let lookup = rewrite_sheet_lookup(&model());
        assert_eq!(
            translate_formula_for_copy(f, 1, 2),
            "=SUM('Sheet 2'!$B:F,$2:5)+COUNTIF(C:C,\"B:D\")"
        );
        assert_eq!(
            translate_formula_for_copy("=SUM(A:A)", 0, -1),
            "=SUM(#REF!)"
        );
        let insert = RewriteOp::Insert { at: 2, count: 1 };
        let rewrite =
            |axis, op| rewrite_formula_references(f, "sheet-1", "sheet-2", &lookup, axis, op);
        assert_eq!(
            rewrite(RewriteAxis::Column, insert),
            Some(f.replace("$B:D", "$B:E"))
        );
        assert_eq!(rewrite(RewriteAxis::Row, insert), None);
        assert_eq!(
            rewrite(RewriteAxis::Column, RewriteOp::Delete { at: 1, count: 3 }),
            Some(f.replace("'Sheet 2'!$B:D", "#REF!"))
        );
        assert_eq!(
            retarget_sheet(f, &lookup, "sheet-2", Some("'其他'!")),
            Some(f.replace("'Sheet 2'!", "'其他'!"))
        );
        assert_eq!(
            retarget_sheet(f, &lookup, "sheet-2", None),
            Some(f.replace("'Sheet 2'!$B:D", "#REF!"))
        );
    }

    #[test]
    fn unquoted_unicode_sheets_calculate_and_track_relative_and_absolute_references() {
        let mut book = model();
        book.sheets[0].name = "明细表".into();
        book.sheets[0].cells = vec![CellModel {
            row: 0,
            column: 1,
            value: Some(serde_json::json!(43)),
            ..Default::default()
        }];
        book.sheets[1].name = "2026汇总".into();
        book.sheets[1].cells = vec![
            cell(0, 0, "=明细表!B1+1"),
            cell(0, 1, "=2026汇总!A1-明细表!$B$1"),
            cell(0, 2, "=SUM(明细表!$A$1:B2)"),
            cell(0, 3, "=INDEX('明细表'!A1:B2,1,2)"),
            cell(0, 4, "=ISERROR(SUM(明细表!A1:2026汇总!B2))"),
        ];
        let lookup = rewrite_sheet_lookup(&book);
        let index = FormulaDependencyIndex::from_model(&book).unwrap();
        let at = |column| CellAddress {
            sheet_id: "sheet-2".into(),
            row: 0,
            column,
        };
        assert_eq!(
            index.dependencies_of(&at(0)),
            vec![CellAddress {
                sheet_id: "sheet-1".into(),
                row: 0,
                column: 1
            }]
        );
        assert_eq!(index.dependencies_of(&at(1)).len(), 2);
        let values = crate::calculate(&book).unwrap().values;
        assert_eq!(values[&at(0)], crate::CalculatedValue::Number(44.));
        assert_eq!(values[&at(1)], crate::CalculatedValue::Number(1.));
        assert_eq!(values[&at(2)], crate::CalculatedValue::Number(43.));
        assert_eq!(values[&at(3)], crate::CalculatedValue::Number(43.));
        assert_eq!(values[&at(4)], crate::CalculatedValue::Bool(true));
        assert_eq!(
            rewrite_formula_references(
                "=A1-明细表!$B$1",
                "sheet-2",
                "sheet-1",
                &lookup,
                RewriteAxis::Row,
                RewriteOp::Insert { at: 0, count: 1 }
            )
            .as_deref(),
            Some("=A1-明细表!$B$2")
        );
        assert_eq!(
            translate_formula_for_copy("=SUM(明细表!A1:B2)+明细表!$B$1", 1, 1),
            "=SUM(明细表!B2:C3)+明细表!$B$1"
        );
    }

    #[test]
    fn review_matches_large_ranges_even_when_the_input_was_empty() {
        let mut book = model();
        book.sheets[0].cells = vec![cell(0, 1, "=SUM(A1:A1000000)")];
        book.sheets[1].cells.clear();
        let at = |row, column| CellAddress {
            sheet_id: "sheet-1".into(),
            row,
            column,
        };
        let affected = |a| FormulaDependencyIndex::review_dependents(&book, &[a]).unwrap();
        assert_eq!(affected(at(500000, 0)), vec![at(0, 1), at(500000, 0)]);
        assert_eq!(affected(at(0, 2)), vec![at(0, 2)]);
    }

    #[test]
    fn interior_cells_of_spaced_and_qualified_ranges_are_tracked() {
        let mut book = model();
        book.sheets[0].cells.clear();
        let middle = CellAddress {
            sheet_id: "sheet-1".into(),
            row: 1,
            column: 1,
        };
        let total = CellAddress {
            sheet_id: "sheet-2".into(),
            row: 2,
            column: 2,
        };
        for formula in [
            "=SUM('Sheet 1'!A1 : C3)",
            "=SUM('Sheet 1'!$C$3:'Sheet 1'!$A$1)",
            "=SUM(('Sheet 1'!A1) : ('Sheet 1'!C3))",
        ] {
            book.sheets[1].cells = vec![cell(2, 2, formula)];
            let index = FormulaDependencyIndex::from_model(&book).unwrap();
            assert_eq!(index.dependencies_of(&total).len(), 9, "{formula}");
            assert_eq!(index.dependents_of(&middle), vec![total.clone()]);
            let trace = trace_formula(&book, middle.clone(), true, 1).unwrap();
            assert_eq!(trace.arrows.len(), 1);
            assert_eq!(trace.arrows[0].formula, total);
        }
    }

    #[test]
    fn parses_absolute_sheet_and_range_references() {
        let index = FormulaDependencyIndex::from_model(&model()).unwrap();
        let formula = CellAddress {
            sheet_id: "sheet-1".into(),
            row: 0,
            column: 0,
        };
        assert_eq!(
            index.dependencies_of(&formula),
            vec![
                CellAddress {
                    sheet_id: "sheet-1".into(),
                    row: 0,
                    column: 1
                },
                CellAddress {
                    sheet_id: "sheet-2".into(),
                    row: 2,
                    column: 2
                },
            ]
        );
        let range_formula = CellAddress {
            sheet_id: "sheet-2".into(),
            row: 2,
            column: 2,
        };
        assert_eq!(index.dependencies_of(&range_formula).len(), 4);
    }

    #[test]
    fn copied_formula_translates_relative_absolute_and_cross_sheet_references() {
        assert_eq!(
            translate_formula_for_copy(r#"=A1+$B1+C$1+$D$1+'Other Sheet'!E2+\"A1\""#, 2, 3,),
            r#"=D3+$B3+F$1+$D$1+'Other Sheet'!H4+\"A1\""#
        );
        assert_eq!(translate_formula_for_copy("=A1:B2", 1, 1), "=B2:C3");
        assert_eq!(translate_formula_for_copy("=A1+$B$2", -1, 0), "=#REF!+$B$2");
    }

    #[test]
    fn numeric_function_names_are_not_references_when_followed_by_parentheses() {
        let deps = parse_references(
            "=LOG10(A1)+log10 (B1)",
            "sheet-1",
            &HashMap::new(),
            &mut Vec::new(),
        )
        .unwrap();
        assert_eq!(deps.len(), 2);
        assert_eq!(
            translate_formula_for_copy("=LOG10(A1)+log10 (B$2)+LOG10", 1, 1),
            "=LOG10(B2)+log10 (C$2)+LOH11"
        );
    }

    #[test]
    fn parses_lowercase_a1_references() {
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![cell(1, 1, "=a1")],
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        let index = FormulaDependencyIndex::from_model(&model).unwrap();
        assert_eq!(
            index.dependencies_of(&CellAddress {
                sheet_id: "sheet-1".into(),
                row: 1,
                column: 1,
            }),
            vec![CellAddress {
                sheet_id: "sheet-1".into(),
                row: 0,
                column: 0,
            }]
        );
    }

    #[test]
    fn reverse_closure_returns_bounded_topology_and_order() {
        let index = FormulaDependencyIndex::from_model(&SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![cell(0, 0, "=B1")],
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        })
        .unwrap();
        let source = CellAddress {
            sheet_id: "sheet-1".into(),
            row: 0,
            column: 1,
        };
        let topology = index.affected_topology(std::slice::from_ref(&source));
        assert!(!topology.cyclic);
        assert!(topology.nodes.contains(&source));
        assert_eq!(topology.nodes.len(), 2);
        assert_eq!(topology.edges.len(), 1);
        assert!(topology.topological_order.is_some());
    }

    #[test]
    fn cycles_are_detected_without_mutating_model() {
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![cell(0, 0, "=B1"), cell(0, 1, "=A1")],
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        let index = FormulaDependencyIndex::from_model(&model).unwrap();
        assert!(index.has_cycle());
        assert_eq!(index.cycles().len(), 1);
        let topology = index.affected_topology(&[CellAddress {
            sheet_id: "sheet-1".into(),
            row: 0,
            column: 0,
        }]);
        assert!(topology.cyclic);
        assert!(topology.topological_order.is_none());
    }

    #[test]
    fn quoted_literals_and_unknown_sheet_are_not_dependencies() {
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![cell(0, 0, r#"=\"A99\" + Unknown!A1 + A2"#)],
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        let index = FormulaDependencyIndex::from_model(&model).unwrap();
        assert_eq!(
            index.dependencies_of(&CellAddress {
                sheet_id: "sheet-1".into(),
                row: 0,
                column: 0
            }),
            vec![CellAddress {
                sheet_id: "sheet-1".into(),
                row: 1,
                column: 0
            }]
        );
    }

    #[test]
    fn oversized_ranges_fail_at_derived_index_boundary() {
        let model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![cell(0, 0, "=A1:XFD100000")],
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        assert!(matches!(
            FormulaDependencyIndex::from_model(&model),
            Err(FormulaDependencyError::RangeTooLarge(_))
        ));
    }

    #[test]
    fn update_replaces_only_changed_formula_edges() {
        let mut model = SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells: vec![cell(0, 0, "=B1"), cell(0, 1, "=C1"), cell(0, 2, "=1")],
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        };
        let mut index = FormulaDependencyIndex::from_model(&model).unwrap();
        model.sheets[0].cells[0].formula = Some("=C1".into());
        let changed = CellAddress {
            sheet_id: "sheet-1".into(),
            row: 0,
            column: 0,
        };
        let affected = index
            .update(&model, std::slice::from_ref(&changed))
            .unwrap();
        assert!(affected.nodes.contains(&changed));
        assert!(index
            .dependents_of(&CellAddress {
                sheet_id: "sheet-1".into(),
                row: 0,
                column: 1
            })
            .is_empty());
        assert_eq!(
            index.dependencies_of(&changed),
            vec![CellAddress {
                sheet_id: "sheet-1".into(),
                row: 0,
                column: 2
            }]
        );
    }
}

#[cfg(test)]
mod perf_bench {
    use super::*;
    use oo_schema::{CellModel, SheetModel};
    use std::time::Instant;

    fn chain_model(n: usize) -> SpreadsheetModel {
        // A chain A1 -> A2 -> ... -> An so a single change ripples through the graph.
        let cells = (0..n)
            .map(|index| CellModel {
                row: index as u32,
                column: 0,
                formula: Some(format!("=A{}", index + 2)),
                style: None,
                ..CellModel::default()
            })
            .collect();
        SpreadsheetModel {
            sheets: vec![SheetModel {
                id: "sheet-1".into(),
                name: "Sheet 1".into(),
                cells,
                ..SheetModel::default()
            }],
            ..SpreadsheetModel::default()
        }
    }

    /// R7 budget: a 10k-node dependency graph must recompute only the affected
    /// topology on a single-node change, not degrade to a full clone/diff.
    /// Runs in the regular test suite so the budget is enforced in CI.
    #[test]
    fn perf_formula_update_recomputes_bounded_subgraph() {
        let model = chain_model(10_000);
        let built = Instant::now();
        let mut index = FormulaDependencyIndex::from_model(&model).unwrap();
        let build_ms = built.elapsed().as_secs_f64() * 1000.0;

        // Update the head of the chain; only it changes.
        let changed = CellAddress {
            sheet_id: "sheet-1".into(),
            row: 0,
            column: 0,
        };
        let started = Instant::now();
        let subgraph = index
            .update(&model, std::slice::from_ref(&changed))
            .unwrap();
        let update_ms = started.elapsed().as_secs_f64() * 1000.0;

        eprintln!(
            "perf_formula build_ms={build_ms:.3} update_ms={update_ms:.3} affected_nodes={}",
            subgraph.nodes.len()
        );
        assert!(
            update_ms < 40.0,
            "formula update took {update_ms:.3}ms for 10k nodes"
        );
        assert!(
            subgraph.nodes.len() < 10,
            "affected topology should be bounded, got {}",
            subgraph.nodes.len()
        );
    }
}

/// Convert Excel's stored spill-reference calls without changing quoted text,
/// structured references, sheet qualifiers or absolute-address markers.
pub fn translate_spill_references(formula: &str, encode: bool) -> Option<String> {
    const PREFIX: &str = "_xlfn.ANCHORARRAY(";
    if (encode && !formula.contains('#')) || (!encode && !formula.contains('_')) {
        return None;
    }
    let chars: Vec<_> = formula.chars().collect();
    let mut out = String::new();
    let (mut i, mut last, mut depth) = (0, 0, 0usize);
    while i < chars.len() {
        if chars[i] == '"' {
            i = skip_string(&chars, i);
            continue;
        }
        if chars[i] == '[' {
            depth += 1;
        }
        if chars[i] == ']' {
            depth = depth.saturating_sub(1);
        }
        if depth > 0 || has_identifier_before(&chars, i) {
            i += 1;
            continue;
        }
        let start = if encode {
            i
        } else if chars.get(i..i + PREFIX.len()).is_some_and(|s| {
            s.iter()
                .zip(PREFIX.chars())
                .all(|(c, p)| c.eq_ignore_ascii_case(&p))
        }) {
            i + PREFIX.len()
        } else {
            i += 1;
            continue;
        };
        let (_, pos) = parse_sheet_prefix(&chars, start);
        if let Some((_, end)) = parse_cell_ref(&chars, pos) {
            if chars.get(end) == Some(if encode { &'#' } else { &')' }) {
                out.extend(&chars[last..i]);
                if encode {
                    out.push_str(PREFIX)
                }
                out.extend(&chars[start..end]);
                out.push(if encode { ')' } else { '#' });
                last = end + 1;
                i = last;
                continue;
            }
        }
        i = pos.max(i + 1);
    }
    if last == 0 {
        return None;
    }
    out.extend(&chars[last..]);
    Some(out)
}
