//! Stable sort of occupied rows. Evaluate each key once from the pre-sort
//! workbook, then move whole records (including styles and inline media).
use super::*;
use std::{borrow::Cow, cmp::Ordering, collections::HashMap};

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", rename_all = "camelCase", deny_unknown_fields)]
pub enum SortCriterion {
    Values,
    Pinyin,
    Custom {
        values: Vec<String>,
    },
    // Empty string selects cells with no explicit color.
    FillColor {
        color: String,
    },
    FontColor {
        color: String,
    },
    Icon {
        icon: Option<oo_schema::ConditionalIcon>,
    },
}

fn phonetic(text: &str) -> String {
    use pinyin::ToPinyin;
    let mut result = String::with_capacity(text.len());
    for ch in text.chars() {
        if let Some(py) = ch.to_pinyin() {
            result.push_str(py.plain());
            // Compare syllables separately, e.g. 西安 before 先.
            result.push('\0');
        } else {
            result.push(ch.to_ascii_lowercase());
        }
    }
    result
}

pub(crate) fn normalized_color(raw: &str) -> String {
    let s = raw.trim().to_ascii_lowercase();
    if let Some(hex) = s.strip_prefix('#') {
        if matches!(hex.len(), 3 | 4) && hex.bytes().all(|c| c.is_ascii_hexdigit()) {
            let mut full = String::from("#");
            for c in hex.chars() {
                full.push(c);
                full.push(c);
            }
            return full;
        }
    }
    s
}

// Compile each list once. A missing cell normally sorts last, but has the
// default fill and font when testing an explicit color.
enum Rule<'a> {
    Values,
    Pinyin,
    Custom(HashMap<&'a str, usize>),
    Icon {
        target: Option<&'a oo_schema::ConditionalIcon>,
        absent: Key<'static>,
    },
    Color {
        font: bool,
        target: String,
        absent: Key<'static>,
    },
}
impl<'a> Rule<'a> {
    fn new(criterion: &'a SortCriterion) -> Result<Self, SpreadsheetEngineError> {
        use SortCriterion::*;
        let invalid =
            || SpreadsheetEngineError::InvalidMutation("请检查排序依据、颜色和自定义序列".into());
        Ok(match criterion {
            Values => Self::Values,
            Pinyin => Self::Pinyin,
            Custom { values } => {
                if values.is_empty() || values.len() > 256 {
                    return Err(invalid());
                }
                let mut ranks = HashMap::new();
                for (i, value) in values.iter().enumerate() {
                    let name = value.trim();
                    if name.is_empty()
                        || name.chars().count() > 128
                        || name.contains(['\n', '\r'])
                        || ranks.insert(name, i).is_some()
                    {
                        return Err(invalid());
                    }
                }
                Self::Custom(ranks)
            }
            Icon { icon } => {
                if icon.as_ref().is_some_and(|i| !i.valid()) {
                    return Err(invalid());
                }
                Self::Icon {
                    target: icon.as_ref(),
                    absent: Key::Bool(icon.is_some()),
                }
            }
            FillColor { color } | FontColor { color } => {
                if color.len() > 96 || color.chars().any(char::is_control) {
                    return Err(invalid());
                }
                let target = normalized_color(color);
                Self::Color {
                    font: matches!(criterion, FontColor { .. }),
                    absent: Key::Bool(!target.is_empty()),
                    target,
                }
            }
        })
    }

    fn rank<'v>(&self, value: Key<'v>) -> Key<'v> {
        match (self, value) {
            (Self::Pinyin, Key::Text(s)) => Key::Text(phonetic(&s).into()),
            (Self::Custom(ranks), value) => {
                let pos = match value {
                    Key::Text(s) => ranks.get(s.trim()),
                    Key::Number(n) => ranks.get(n.to_string().as_str()),
                    Key::Bool(b) => ranks.get(if b { "TRUE" } else { "FALSE" }),
                    Key::Other => None,
                };
                pos.map_or(Key::Other, |i| Key::Number(*i as f64))
            }
            (_, v) => v,
        }
    }
}

enum Key<'a> {
    Other,
    Number(f64),
    Text(Cow<'a, str>),
    Bool(bool),
}

fn compare(
    left: Option<&Key>,
    right: Option<&Key>,
    direction: &oo_schema::SortDirection,
) -> Ordering {
    use Key::*;
    let order = match (left, right) {
        (None, None) => return Ordering::Equal,
        (None, _) => return Ordering::Greater,
        (_, None) => return Ordering::Less,
        (Some(Other), Some(Other)) => return Ordering::Equal,
        (Some(Other), _) => return Ordering::Greater,
        (_, Some(Other)) => return Ordering::Less,
        (Some(Number(a)), Some(Number(b))) => a.partial_cmp(b).unwrap_or(Ordering::Equal),
        (Some(Text(a)), Some(Text(b))) => a.cmp(b),
        (Some(Bool(a)), Some(Bool(b))) => a.cmp(b),
        (Some(Number(_)), _) | (_, Some(Bool(_))) => Ordering::Less,
        _ => Ordering::Greater,
    };
    match direction {
        oo_schema::SortDirection::Ascending => order,
        oo_schema::SortDirection::Descending => order.reverse(),
    }
}

// Keep the original single-key wire format for existing private views.
/// Additional levels describe only the account's display order.
#[derive(Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PersonalSort {
    pub column: u32,
    pub direction: oo_schema::SortDirection,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub then_by: Vec<SortKey>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub criteria: Vec<SortCriterion>,
}

impl PersonalSort {
    fn keys(&self) -> Vec<SortKey> {
        std::iter::once(SortKey {
            column: self.column,
            direction: self.direction,
        })
        .chain(self.then_by.iter().cloned())
        .collect()
    }
    pub fn valid_for(&self, range: GridRange) -> bool {
        let keys = self.keys();
        keys.iter()
            .all(|key| (range.start_column..=range.end_column).contains(&key.column))
            && compile(&keys, &self.criteria).is_ok()
    }
    pub fn columns_mut(&mut self) -> impl Iterator<Item = &mut u32> {
        std::iter::once(&mut self.column).chain(self.then_by.iter_mut().map(|key| &mut key.column))
    }
}

fn compile<'a>(
    keys: &[SortKey],
    criteria: &'a [SortCriterion],
) -> Result<(HashMap<u32, usize>, Vec<Rule<'a>>), SpreadsheetEngineError> {
    use SpreadsheetEngineError::InvalidSortKeys;
    let mut columns = HashMap::new();
    if keys.is_empty() || keys.len() > 64 || (!criteria.is_empty() && criteria.len() != keys.len())
    {
        return Err(InvalidSortKeys);
    }
    let mut rules = Vec::with_capacity(keys.len());
    let mut colors = std::collections::HashSet::new();
    let mut icons = std::collections::HashSet::new();
    for (i, key) in keys.iter().enumerate() {
        let rule = Rule::new(criteria.get(i).unwrap_or(&SortCriterion::Values))?;
        // A column can contribute one value order and distinct color and icon priorities.
        let fresh = match &rule {
            Rule::Icon { target, .. } => icons.insert((key.column, *target)),
            Rule::Color { font, target, .. } => colors.insert((key.column, *font, target.clone())),
            _ => columns.insert(key.column, i).is_none(),
        };
        if !fresh {
            return Err(InvalidSortKeys);
        }
        rules.push(rule);
    }
    Ok((columns, rules))
}

fn sort_ids(
    rows: &mut [u32],
    keys: &[SortKey],
    rules: &[Rule],
    values: &HashMap<(u32, usize), Key>,
) {
    let compare_rows = |left: &u32, right: &u32| {
        for (i, (key, rule)) in keys.iter().zip(rules).enumerate() {
            let fallback = match rule {
                Rule::Icon { absent, .. } | Rule::Color { absent, .. } => Some(absent),
                _ => None,
            };
            let ordering = compare(
                values.get(&(*left, i)).or(fallback),
                values.get(&(*right, i)).or(fallback),
                &key.direction,
            );
            if ordering != Ordering::Equal {
                return ordering;
            }
        }
        left.cmp(right)
    };
    rows.sort_by(compare_rows);
}

/// The view supplies sparse authorized results or explicit style colors.
/// Return only original row IDs, with no changes to formulas or cell data.
pub fn personal_order(
    sort: &PersonalSort,
    mut rows: Vec<u32>,
    entries: Vec<(u32, u32, Value)>,
) -> Result<Vec<u32>, SpreadsheetEngineError> {
    let keys = sort.keys();
    let (columns, rules) = compile(&keys, &sort.criteria)?;
    let mut values = HashMap::new();
    let mut color_levels = HashMap::<u32, Vec<_>>::new();
    let mut icon_levels = HashMap::<u32, Vec<_>>::new();
    for (i, (key, rule)) in keys.iter().zip(&rules).enumerate() {
        if let Rule::Icon { target, .. } = rule {
            icon_levels
                .entry(key.column)
                .or_default()
                .push((i, *target));
        }
        if let Rule::Color { font, target, .. } = rule {
            color_levels
                .entry(key.column)
                .or_default()
                .push((i, *font, target));
        }
    }
    for (row, column, raw) in entries {
        if let Some(levels) = icon_levels.get(&column) {
            if let Some(data) = raw.get("icon").filter(|v| !v.is_null()) {
                let icon: oo_schema::ConditionalIcon = serde_json::from_value(data.clone())
                    .map_err(|_| SpreadsheetEngineError::InvalidSortKeys)?;
                if !icon.valid() {
                    return Err(SpreadsheetEngineError::InvalidSortKeys);
                }
                for &(i, target) in levels {
                    values.insert((row, i), Key::Bool(Some(&icon) != target));
                }
            }
        }
        if let Some(levels) = color_levels.get(&column) {
            for &(i, font, target) in levels {
                let color = if raw.is_object() {
                    raw.get(if font { "fontColor" } else { "fillColor" })
                        .and_then(Value::as_str)
                } else if !columns.contains_key(&column) {
                    raw.as_str()
                } else {
                    None
                };
                if let Some(color) = color {
                    values.insert((row, i), Key::Bool(normalized_color(color) != *target));
                }
            }
        }
        let Some(&i) = columns.get(&column) else {
            continue;
        };
        let key = match raw {
            Value::String(s) if !s.is_empty() => Key::Text(s.into()),
            Value::Number(n) => match n.as_f64() {
                Some(v) => Key::Number(v),
                None => continue,
            },
            Value::Bool(b) => Key::Bool(b),
            _ => continue,
        };
        values.insert((row, i), rules[i].rank(key));
    }
    sort_ids(&mut rows, &keys, &rules, &values);
    Ok(rows)
}

pub(super) fn reorder(
    sheet: &SheetModel,
    range: GridRange,
    keys: &[SortKey],
    criteria: &[SortCriterion],
    view: &SpreadsheetModel,
) -> Result<(SheetModel, RowPermutation), SpreadsheetEngineError> {
    use SpreadsheetEngineError::*;
    let (columns, rules) = compile(keys, criteria)?;
    if keys
        .iter()
        .any(|key| !(range.start_column..=range.end_column).contains(&key.column))
    {
        return Err(InvalidSortKeys);
    }
    if range.end_column >= MAX_SHEET_COLUMNS || range.end_row >= MAX_SHEET_ROWS {
        return Err(InvalidMutation("排序区域超出工作表边界".into()));
    }
    if sheet
        .metadata
        .merged_ranges
        .iter()
        .any(|&other| ranges_overlap(range, other))
    {
        return Err(InvalidMutation(
            "排序区域包含合并单元格，请先取消合并".into(),
        ));
    }
    let mut calculator = None;
    let mut values = HashMap::new();
    let mut region_rows = Vec::new();
    for cell in sheet
        .cells
        .iter()
        .filter(|c| inside_range(c.row, c.column, range))
    {
        region_rows.push(cell.row);
        let Some(&index) = columns.get(&cell.column) else {
            continue;
        };
        let rule = &rules[index];
        let value = if cell.formula.is_some() {
            let address = CellAddress {
                sheet_id: sheet.id.clone(),
                row: cell.row,
                column: cell.column,
            };
            let invalid = || SortWithFormulas(address.clone());
            if calculator.is_none() {
                calculator = Some(calculation::Calculator::new(view).map_err(|_| invalid())?);
            }
            let calc = calculator.as_mut().unwrap();
            let result = calc.evaluate_cell(&address).map_err(|_| invalid())?;
            if calc.transient_input.get() {
                return Err(invalid());
            }
            match result {
                CalculatedValue::Number(n) if n.is_finite() => Key::Number(n),
                CalculatedValue::Text(s) if s.is_empty() => continue,
                CalculatedValue::Text(s) => Key::Text(s.into()),
                CalculatedValue::Bool(b) => Key::Bool(b),
                CalculatedValue::Blank => continue,
                _ => return Err(invalid()),
            }
        } else {
            match cell.value.as_ref() {
                Some(Value::Number(n)) => Key::Number(n.as_f64().unwrap_or_default()),
                Some(Value::String(s)) if !s.is_empty() => Key::Text(s.as_str().into()),
                Some(Value::Bool(b)) => Key::Bool(*b),
                _ => continue,
            }
        };
        values.insert((cell.row, index), rule.rank(value));
    }
    // A row with only an image or file is still occupied. Floating objects
    // remain positioned over the grid independently of the table's row order.
    let inline = |m: &SheetMedia| {
        m.relationship != oo_schema::SheetMediaKind::FloatingImage
            && inside_range(m.anchor.start_row, m.anchor.start_column, range)
    };
    region_rows.extend(
        sheet
            .metadata
            .media
            .iter()
            .filter(|m| inline(m))
            .map(|m| m.anchor.start_row),
    );
    region_rows.sort_unstable();
    region_rows.dedup();
    if region_rows.len() <= 1 {
        // Nothing to permute; the caller reports NoChanges so no eventless
        // revision is created.
        return Ok((sheet.clone(), RowPermutation::new()));
    }

    if rules
        .iter()
        .any(|r| matches!(r, Rule::Color { .. } | Rule::Icon { .. }))
    {
        let visible = view
            .sheets
            .iter()
            .find(|s| s.id == sheet.id)
            .ok_or(InvalidSortKeys)?;
        let ctx = (!visible.metadata.conditional_formats.is_empty())
            .then(|| calculation::spill::local(view))
            .flatten();
        let mut calc =
            calculation::predicate_calculator(view, ctx.as_ref()).ok_or(InvalidSortKeys)?;
        let mut palettes = HashMap::new();
        for (i, (key, rule)) in keys.iter().zip(&rules).enumerate() {
            if !matches!(rule, Rule::Color { .. } | Rule::Icon { .. }) {
                continue;
            }
            let colors = palettes.entry(key.column).or_insert_with(|| {
                let mut colors = projection::ColorMap::new();
                for cell in visible
                    .cells
                    .iter()
                    .filter(|c| c.column == key.column && inside_range(c.row, c.column, range))
                {
                    if let Some(style) = cell.style.as_ref() {
                        colors.insert(
                            (cell.row, cell.column),
                            projection::FilterCellStyle::manual(style),
                        );
                    }
                }
                for (point, overrides) in projection::column_colors(
                    view,
                    &sheet.id,
                    &mut calc,
                    key.column,
                    range.start_row,
                    range.end_row + 1,
                    Some(&region_rows),
                ) {
                    colors.entry(point).or_default().overlay(overrides);
                }
                colors
            });
            if calc.transient_input.get() {
                return Err(SortWithFormulas(CellAddress {
                    sheet_id: sheet.id.clone(),
                    row: range.start_row,
                    column: key.column,
                }));
            }
            for (&(row, _), style) in colors.iter() {
                if let Rule::Icon { target, .. } = rule {
                    values.insert((row, i), Key::Bool(style.icon.as_ref() != *target));
                    continue;
                }
                let Rule::Color { font, target, .. } = rule else {
                    continue;
                };
                if let Some(raw) = if *font {
                    &style.font_color
                } else {
                    &style.fill_color
                } {
                    values.insert((row, i), Key::Bool(normalized_color(raw) != *target));
                }
            }
        }
    }
    let mut ordered = region_rows.clone();
    sort_ids(&mut ordered, keys, &rules, &values);
    // Preserve the sort's stability: `sort_by` is stable, and `ordered` is a
    // permutation of the occupied row indices.
    let mut new_row_of = RowPermutation::new();
    for (position, original_row) in ordered.iter().enumerate() {
        new_row_of.insert(*original_row, region_rows[position]);
    }
    let mut cells = sheet.cells.clone();
    for cell in &mut cells {
        if let Some(new_row) = new_row_of.get(&cell.row) {
            if inside_range(cell.row, cell.column, range) {
                if cell.row != *new_row {
                    if let Some(formula) = &mut cell.formula {
                        let delta = i64::from(*new_row) - i64::from(cell.row);
                        *formula = translate_formula_for_copy(formula, delta, 0);
                        cell.value = None;
                    }
                    cell.row = *new_row;
                }
            }
        }
    }
    cells.sort_by_key(|cell| (cell.row, cell.column));
    let mut metadata = sheet.metadata.clone();
    for item in metadata.media.iter_mut().filter(|m| inline(m)) {
        let row = new_row_of[&item.anchor.start_row];
        item.anchor.start_row = row;
        item.anchor.end_row = row;
    }
    new_row_of.retain(|from, to| from != to);
    Ok((
        SheetModel {
            id: sheet.id.clone(),
            name: sheet.name.clone(),
            cells,
            metadata,
        },
        new_row_of,
    ))
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn personal_order_uses_projected_keys_and_keeps_source_ids() {
        let rows = vec![
            (21, json!(7)),
            (7, json!("7")),
            (9, json!(null)),
            (3, json!(7)),
            (1, json!(false)),
            (6, json!("")),
        ];
        let ordered = |direction| {
            personal_order(
                &PersonalSort {
                    column: 0,
                    direction,
                    then_by: vec![],
                    criteria: vec![],
                },
                rows.iter().map(|(r, _)| *r).collect(),
                rows.iter().map(|(r, v)| (*r, 0, v.clone())).collect(),
            )
            .unwrap()
        };
        assert_eq!(ordered(Asc), [3, 21, 7, 1, 6, 9]);
        assert_eq!(ordered(Desc), [1, 7, 3, 21, 6, 9]);
    }

    #[test]
    fn personal_levels_use_the_same_rules_and_ties_as_shared_sort() {
        let spec:PersonalSort=serde_json::from_value(json!({"column":1,"direction":"ascending",
        "thenBy":[{"column":3,"direction":"ascending"},{"column":0,"direction":"ascending"},{"column":2,"direction":"descending"}],
        "criteria":[{"type":"custom","values":["高","中"]},{"type":"fillColor","color":"#f00"},{"type":"pinyin"},{"type":"values"}]})).unwrap();
        let mut entries = vec![];
        for (row, priority, color, text, num) in [
            (1, "中", "#f00", "安", 7),
            (2, "高", "", "安", 5),
            (3, "高", "#ff0000", "张", 4),
            (4, "高", "#F00", "安", 6),
            (5, "高", "#f00", "安", 8),
            (6, "高", "#f00", "安", 8),
        ] {
            entries.extend([
                (row, 0, json!(text)),
                (row, 1, json!(priority)),
                (row, 2, json!(num)),
            ]);
            if !color.is_empty() {
                entries.push((row, 3, json!(color)));
            }
        }
        assert_eq!(
            personal_order(&spec, vec![7, 6, 5, 4, 3, 2, 1], entries).unwrap(),
            [5, 6, 4, 3, 2, 1, 7]
        );
    }
    fn area(a: u32, b: u32, c: u32, d: u32) -> GridRange {
        GridRange {
            start_row: a,
            start_column: b,
            end_row: c,
            end_column: d,
        }
    }
    fn cell(row: u32, column: u32, value: Value) -> CellModel {
        CellModel {
            row,
            column,
            value: Some(value),
            ..Default::default()
        }
    }
    fn book(cells: Vec<CellModel>) -> SpreadsheetEngine {
        SpreadsheetEngine::new(
            SpreadsheetModel {
                sheets: vec![SheetModel {
                    id: "s".into(),
                    name: "Sheet".into(),
                    cells,
                    ..Default::default()
                }],
                ..Default::default()
            },
            0,
        )
        .unwrap()
    }
    fn read(engine: &SpreadsheetEngine, row: u32, col: u32) -> &CellModel {
        engine.model().sheets[0]
            .cells
            .iter()
            .find(|c| c.row == row && c.column == col)
            .unwrap()
    }
    use oo_schema::SortDirection::{Ascending as Asc, Descending as Desc};
    fn formula(row: u32, column: u32, f: &str) -> CellModel {
        CellModel {
            row,
            column,
            formula: Some(f.into()),
            ..Default::default()
        }
    }
    fn sort(range: GridRange, keys: &[(u32, oo_schema::SortDirection)]) -> SpreadsheetCommandBatch {
        SpreadsheetCommandBatch {
            base_revision: 0,
            commands: vec![SpreadsheetCommand::SortRange {
                sheet_id: "s".into(),
                range,
                criteria: vec![],
                keys: keys
                    .iter()
                    .map(|&(column, direction)| SortKey { column, direction })
                    .collect(),
            }],
        }
    }
    #[test]
    fn mixed_keys_compute_once_then_translate_moving_records() {
        let mut e = book(vec![
            cell(0, 0, json!("组")),
            cell(0, 1, json!(4)),
            cell(1, 0, json!("B")),
            cell(1, 1, json!(8)),
            formula(1, 2, "=$B2+$B$1"),
            cell(1, 4, json!("outside")),
            cell(2, 0, json!("A")),
            cell(2, 1, json!(3)),
            formula(2, 2, "=$B3+$B$1"),
            cell(3, 0, json!("A")),
            cell(3, 1, json!(9)),
            formula(3, 2, "=$B4+$B$1"),
        ]);
        let before = e.model().clone();
        let (_, permutations) = e
            .execute_with_sorts(sort(area(1, 0, 3, 2), &[(0, Asc), (2, Desc)]))
            .unwrap();
        assert_eq!(permutations, [RowPermutation::from([(1, 3), (3, 1)])]);
        assert_eq!(read(&e, 1, 1).value, Some(json!(9)));
        assert_eq!(read(&e, 3, 1).value, Some(json!(8)));
        assert_eq!(read(&e, 1, 2).formula.as_deref(), Some("=$B2+$B$1"));
        assert_eq!(read(&e, 3, 2).formula.as_deref(), Some("=$B4+$B$1"));
        assert_eq!(read(&e, 1, 4).value, Some(json!("outside")));
        e.undo().unwrap();
        assert_eq!(e.model(), &before);
        e.redo().unwrap();
        assert_eq!(read(&e, 1, 1).value, Some(json!(9)));
    }
    #[test]
    fn descending_stable_with_blanks_and_empty_rows() {
        let mut e = book(vec![
            cell(0, 1, json!("no key")),
            cell(2, 0, json!(2)),
            cell(2, 1, json!("first")),
            cell(3, 0, json!(2)),
            cell(3, 1, json!("second")),
            cell(4, 0, json!(3)),
            cell(4, 1, json!("top")),
        ]);
        e.execute(sort(area(0, 0, 4, 1), &[(0, Desc)])).unwrap();
        for (row, expected) in [(0, "top"), (2, "first"), (3, "second"), (4, "no key")] {
            assert_eq!(read(&e, row, 1).value, Some(json!(expected)));
        }
    }
    #[test]
    fn reject_nonrepeatable_keys_including_indirect_and_caught_imports() {
        for source in [
            "=TODAY()",
            "=1/0",
            r#"=IFERROR(IMPORTRANGE("book","A1"),9)"#,
        ] {
            let mut e = book(vec![
                formula(0, 0, "=B1"),
                formula(0, 1, source),
                cell(1, 0, json!(1)),
            ]);
            let before = e.model().clone();
            assert!(matches!(
                e.execute(sort(area(0, 0, 1, 1), &[(0, Asc)])),
                Err(SpreadsheetEngineError::SortWithFormulas(_))
            ));
            assert_eq!(e.model(), &before);
        }
    }
    #[test]
    fn calculations_use_writer_view_but_move_original_cells() {
        let mut e = book(vec![
            formula(0, 0, "=C1"),
            cell(0, 1, json!("first")),
            cell(0, 2, json!(1)),
            cell(1, 0, json!(5)),
        ]);
        e.execute_with_validation_view(sort(area(0, 0, 1, 1), &[(0, Asc)]), |model, _| {
            let mut visible = model.clone();
            visible.sheets[0].cells[2].value = Some(json!(9));
            Some(visible)
        })
        .unwrap();
        assert_eq!(read(&e, 1, 1).value, Some(json!("first")));
        assert_eq!(read(&e, 0, 2).value, Some(json!(1)));
        assert_eq!(read(&e, 1, 0).formula.as_deref(), Some("=C2"));
    }
    #[test]
    fn key_columns_must_be_inside_the_range_and_unique() {
        let mut e = book(vec![cell(0, 0, json!(3)), cell(1, 0, json!(1))]);
        for keys in [vec![], vec![(1, Asc)], vec![(0, Asc), (0, Desc)]] {
            assert!(matches!(
                e.execute(sort(area(0, 0, 1, 0), &keys)),
                Err(SpreadsheetEngineError::InvalidSortKeys)
            ));
        }
    }
    fn by(
        direction: oo_schema::SortDirection,
        criteria: Vec<SortCriterion>,
    ) -> SpreadsheetCommandBatch {
        let mut batch = sort(area(0, 0, 10, 1), &[(0, direction)]);
        if let SpreadsheetCommand::SortRange {
            criteria: rules, ..
        } = &mut batch.commands[0]
        {
            *rules = criteria;
        }
        batch
    }

    #[test]
    fn pinyin_syllable_boundaries_and_homophones() {
        let mut e = book(
            ["赵", "先", "西安", "李", "里", "陈"]
                .into_iter()
                .enumerate()
                .map(|(r, v)| cell(r as u32, 0, json!(v)))
                .collect(),
        );
        e.execute(by(Asc, vec![SortCriterion::Pinyin])).unwrap();
        let values: Vec<_> = (0..6).map(|r| read(&e, r, 0).value.clone()).collect();
        assert_eq!(json!(values), json!(["陈", "李", "里", "西安", "先", "赵"]));
    }

    #[test]
    fn custom_sequence_unknowns_stay_together_then_blanks_in_both_directions() {
        for (direction, order) in [(Asc, [2, 3, 1, 4, 0]), (Desc, [3, 2, 1, 4, 0])] {
            let mut e = book(vec![
                cell(0, 1, json!(0)),
                cell(1, 0, json!("B")),
                cell(1, 1, json!(1)),
                formula(2, 0, "=1+2"),
                cell(2, 1, json!(2)),
                cell(3, 0, json!(" 高 ")),
                cell(3, 1, json!(3)),
                cell(4, 0, json!("A")),
                cell(4, 1, json!(4)),
            ]);
            e.execute(by(
                direction,
                vec![SortCriterion::Custom {
                    values: vec!["3".into(), "高".into()],
                }],
            ))
            .unwrap();
            for (r, v) in order.into_iter().enumerate() {
                assert_eq!(read(&e, r as u32, 1).value, Some(json!(v)));
            }
        }
    }

    #[test]
    fn color_matches_explicit_format_on_formula_without_evaluating_and_defaults_on_missing_cells() {
        let mut styled = formula(1, 0, "=1/0");
        styled.style = Some(CellStyle {
            fill: Some(oo_schema::FillStyle {
                background: Some("#F00".into()),
                ..Default::default()
            }),
            ..Default::default()
        });
        for (direction, color) in [(Asc, "#ff0000"), (Desc, "")] {
            let mut e = book(vec![
                cell(0, 1, json!("empty")),
                styled.clone(),
                cell(1, 1, json!("red")),
                cell(2, 0, json!(3)),
            ]);
            e.execute(by(
                direction,
                vec![SortCriterion::FillColor {
                    color: color.into(),
                }],
            ))
            .unwrap();
            assert_eq!(read(&e, 0, 1).value, Some(json!("red")));
            assert_eq!(read(&e, 1, 1).value, Some(json!("empty")));
        }
    }

    #[test]
    fn different_icon_sets_and_missing_icons_have_separate_sort_priorities() {
        let make = |icons: &str, index| SortCriterion::Icon {
            icon: Some(oo_schema::ConditionalIcon {
                icons: icons.into(),
                index,
            }),
        };
        let mut sort = PersonalSort {
            column: 0,
            direction: Asc,
            then_by: vec![
                SortKey {
                    column: 0,
                    direction: Asc
                };
                2
            ],
            criteria: vec![
                make("3Arrows", 2),
                SortCriterion::Icon { icon: None },
                make("3Flags", 2),
            ],
        };
        let entries = vec![
            (1, 0, json!({"icon":{"icons":"3Flags","index":2}})),
            (2, 0, json!({"icon":{"icons":"3Arrows","index":0}})),
            (4, 0, json!({"icon":{"icons":"3Arrows","index":2}})),
        ];
        assert_eq!(
            personal_order(&sort, vec![1, 2, 3, 4, 5], entries).unwrap(),
            [4, 3, 5, 1, 2]
        );
        for invalid in [
            make("3Flags", 3),
            make("other", 1),
            make("3Arrows", 2),
            SortCriterion::Icon { icon: None },
        ] {
            sort.criteria[2] = invalid;
            assert!(!sort.valid_for(area(0, 0, 5, 0)));
        }
    }

    #[test]
    fn conditional_colors_rank_blanks_and_repeat_a_column_with_distinct_priorities() {
        let mut e = book(vec![
            cell(0, 0, json!(30)),
            cell(0, 1, json!("plain")),
            cell(1, 0, json!(70)),
            cell(1, 1, json!("yellow")),
            cell(2, 1, json!("red")),
            cell(3, 0, json!(20)),
            cell(3, 1, json!("low")),
        ]);
        let range = area(0, 0, 3, 1);
        let make = |id: &str, expr: &str, fill: &str| oo_schema::ConditionalFormatRule {
            id: id.into(),
            range: area(0, 0, 3, 0),
            stop_if_true: false,
            predicate: oo_schema::ConditionalPredicate::Formula(expr.into()),
            style: serde_json::from_value(json!({"fill":{"background":fill}})).unwrap(),
        };
        e.model.sheets[0].metadata.conditional_formats = vec![
            make("blank", "=ISBLANK(A1)", "#F00"),
            make("high", "=A1>50", "#FF0"),
        ];
        let before = e.model.clone();
        let cmd = |color: &str| SpreadsheetCommandBatch {
            base_revision: 0,
            commands: vec![SpreadsheetCommand::SortRange {
                sheet_id: "s".into(),
                range,
                keys: vec![
                    SortKey {
                        column: 0,
                        direction: Asc
                    };
                    3
                ],
                criteria: vec![
                    SortCriterion::FillColor {
                        color: "#ff0000".into(),
                    },
                    SortCriterion::FillColor {
                        color: color.into(),
                    },
                    SortCriterion::Values,
                ],
            }],
        };
        assert!(matches!(
            e.execute(cmd("#F00")),
            Err(SpreadsheetEngineError::InvalidSortKeys)
        ));
        assert_eq!(e.model, before);
        e.execute(cmd("#ffff00")).unwrap();
        for (row, name) in ["red", "yellow", "low", "plain"].into_iter().enumerate() {
            assert_eq!(read(&e, row as u32, 1).value, Some(json!(name)));
        }
        e.undo().unwrap();
        assert_eq!(e.model, before);
        e.model.sheets[0].metadata.conditional_formats[0] = make("volatile", "=TODAY()>0", "#F00");
        let mut volatile = cmd("#ff0");
        volatile.base_revision = e.revision();
        assert!(matches!(
            e.execute(volatile),
            Err(SpreadsheetEngineError::SortWithFormulas(_))
        ));
    }

    #[test]
    fn private_color_levels_share_one_column_with_values_and_survive_ties() {
        let sort:PersonalSort=serde_json::from_value(json!({"column":0,"direction":"ascending",
            "thenBy":[{"column":0,"direction":"descending"},{"column":0,"direction":"ascending"}],
            "criteria":[{"type":"fillColor","color":"#ff0"},{"type":"fontColor","color":"#234"},{"type":"values"}]})).unwrap();
        assert!(sort.valid_for(area(0, 0, 4, 0)));
        let entries = vec![
            (1, 0, json!(2)),
            (2, 0, json!(3)),
            (3, 0, json!(1)),
            (4, 0, json!(0)),
            (1, 0, json!({"fillColor":"#FFFF00","fontColor":"#223344"})),
            (2, 0, json!({"fillColor":"#ff0"})),
            (3, 0, json!({"fillColor":"#ff0"})),
        ];
        assert_eq!(
            personal_order(&sort, vec![1, 2, 3, 4], entries).unwrap(),
            [3, 2, 1, 4]
        );
    }

    #[test]
    fn criteria_wire_compatibility_and_invalid_lists() {
        let legacy = by(Asc, vec![]);
        assert!(serde_json::to_value(&legacy).unwrap()["commands"][0]
            .get("criteria")
            .is_none());
        assert_eq!(
            serde_json::from_value::<SpreadsheetCommandBatch>(
                serde_json::to_value(&legacy).unwrap()
            )
            .unwrap(),
            legacy
        );
        let mut e = book(vec![cell(0, 0, json!(3)), cell(1, 0, json!(1))]);
        let before = e.model().clone();
        for values in [
            vec![],
            vec![" ".into()],
            vec!["A".into(), " A ".into()],
            vec!["x".repeat(129)],
            (0..257).map(|v| v.to_string()).collect(),
        ] {
            assert!(e
                .execute(by(Asc, vec![SortCriterion::Custom { values }]))
                .is_err());
        }
        assert!(e
            .execute(by(Asc, vec![SortCriterion::Pinyin, SortCriterion::Values]))
            .is_err());
        assert_eq!(e.model(), &before);
    }
}
