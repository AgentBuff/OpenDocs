//! Preview and refresh use the same aggregation on the full workbook, including
//! formula cells outside the viewport. Persist the definition and result together.
mod series;
use super::*;
use oo_schema::{
    PivotAggregation, PivotFields, PivotShowAs, SheetLink, SortDirection, SpreadsheetPivot,
};
use std::collections::{BTreeMap, HashMap, HashSet};

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PivotPreview {
    pub headers: Vec<String>,
    pub records: usize,
    pub matched_records: usize,
    /// Zero-based positions within the rectangular result, including headers.
    pub subtotal_rows: Vec<usize>,
    pub subtotal_columns: Vec<usize>,
    pub fields: PivotFields,
    pub base_items: BTreeMap<u32, Vec<String>>,
    pub choices: Vec<String>,
    pub rows: Vec<Vec<Value>>,
    pub issue: Option<String>,
}

fn invalid(message: &str) -> SpreadsheetEngineError {
    SpreadsheetEngineError::InvalidMutation(message.into())
}
#[derive(Default)]
struct Stats {
    count: u32,
    numbers: u32,
    sum: f64,
    min: f64,
    max: f64,
}
impl Stats {
    // Input rows already omit blanks. Text still counts, even if it is nonnumeric.
    fn add(&mut self, number: Option<f64>) {
        self.count += 1;
        if let Some(n) = number {
            if self.numbers == 0 {
                self.min = n;
                self.max = n;
            }
            self.numbers += 1;
            self.sum += n;
            self.min = self.min.min(n);
            self.max = self.max.max(n);
        }
    }
    fn value(&self, mode: PivotAggregation) -> Value {
        use PivotAggregation::*;
        match mode {
            Count => Value::from(self.count),
            Sum => Value::from(self.sum),
            Average => Value::from(self.sum / self.numbers.max(1) as f64),
            Max => Value::from(self.max),
            Min => Value::from(self.min),
        }
    }
}
fn label(v: &CalculatedValue) -> String {
    match v {
        CalculatedValue::Blank => String::new(),
        CalculatedValue::Text(s) => s.clone(),
        CalculatedValue::Number(n) => n.to_string(),
        CalculatedValue::Bool(b) => b.to_string(),
        CalculatedValue::Error { .. } => String::new(),
    }
}
fn numeric(v: &CalculatedValue) -> Option<f64> {
    match v {
        CalculatedValue::Number(n) => Some(*n),
        CalculatedValue::Text(s) => s.trim().parse::<f64>().ok().filter(|v| v.is_finite()),
        _ => None,
    }
}
// Index each path by its parent and its actual value. Labels containing a
// separator and blank members never collide. A node's index is its source order.
#[derive(Default)]
struct Group {
    children: HashMap<String, usize>,
    bucket: Option<usize>,
}
struct Bucket {
    index: usize,
    path: Vec<String>,
    subtotal: bool,
    parent: Option<usize>,
}
impl Bucket {
    fn caption(&self, depth: usize) -> &str {
        match self.path.get(depth) {
            Some(key) if key.is_empty() => "（空白）",
            Some(key) => key,
            None if self.subtotal && depth == self.path.len() => "小计",
            None => "",
        }
    }
}
struct Axis {
    nodes: Vec<Group>,
    levels: Vec<(u32, Option<SortDirection>)>,
    subtotals: Vec<bool>,
    include_parents: bool,
    visible: usize,
    count: usize,
}
impl Axis {
    fn new(
        first: Option<u32>,
        sort: Option<SortDirection>,
        rest: &[oo_schema::PivotLevel],
        subtotals: bool,
        hidden: &[usize],
        include_parents: bool,
    ) -> Self {
        Self {
            nodes: vec![Group::default()],
            subtotals: (0..rest.len())
                .map(|depth| subtotals && !hidden.contains(&depth))
                .collect(),
            levels: first
                .map(|c| (c, sort))
                .into_iter()
                .chain(rest.iter().map(|v| (v.field, v.sort)))
                .collect(),
            include_parents,
            visible: 0,
            count: 0,
        }
    }
    fn bucket(&mut self, id: usize, visible: bool) -> usize {
        *self.nodes[id].bucket.get_or_insert_with(|| {
            self.visible += usize::from(visible);
            self.count += 1;
            self.count - 1
        })
    }
    fn indexes(&mut self, row: &HashMap<u32, CalculatedValue>, indexes: &mut Vec<usize>) {
        indexes.clear();
        let mut id = 0;
        for level in 0..self.levels.len() {
            let col = &self.levels[level].0;
            let name = row.get(col).map(label).unwrap_or_default();
            id = if let Some(&key) = self.nodes[id].children.get(&name) {
                key
            } else {
                let key = self.nodes.len();
                self.nodes[id].children.insert(name, key);
                self.nodes.push(Group::default());
                key
            };
            if let Some(&visible) = self.subtotals.get(level) {
                // Only the direct parent of a visible item needs a denominator.
                // Hidden buckets are bounded by the visible ones on each axis.
                let child_visible = self.subtotals.get(level + 1).copied().unwrap_or(true);
                if visible || (self.include_parents && child_visible) {
                    indexes.push(self.bucket(id, visible));
                }
            }
        }
        indexes.push(self.bucket(id, true));
    }
    fn ordered(&self) -> Vec<Bucket> {
        let mut leaves = Vec::with_capacity(self.visible);
        self.visit(0, None, &mut Vec::new(), &mut leaves);
        leaves
    }
    fn visit(
        &self,
        id: usize,
        parent: Option<usize>,
        path: &mut Vec<String>,
        leaves: &mut Vec<Bucket>,
    ) {
        let node = &self.nodes[id];
        if path.len() == self.levels.len() {
            leaves.push(Bucket {
                index: node.bucket.expect("indexed leaf"),
                path: path.clone(),
                subtotal: false,
                parent,
            });
            return;
        }
        let mut children: Vec<_> = node.children.iter().collect();
        let sort = self.levels[path.len()].1;
        children.sort_unstable_by(|(a, i), (b, j)| {
            let Some(direction) = sort else {
                return i.cmp(j);
            };
            let number = |s: &str| s.parse::<f64>().ok().filter(|v| v.is_finite());
            let cmp = match (number(a), number(b)) {
                (Some(x), Some(y)) => x.total_cmp(&y),
                (None, Some(_)) => std::cmp::Ordering::Greater,
                (Some(_), None) => std::cmp::Ordering::Less,
                _ => a.cmp(b),
            };
            (if direction == SortDirection::Descending {
                cmp.reverse()
            } else {
                cmp
            })
            .then_with(|| i.cmp(j))
        });
        for (key, child) in children {
            path.push(key.clone());
            self.visit(*child, node.bucket, path, leaves);
            path.pop();
        }
        // Emit a subtotal after its children, independent of their sort order.
        if !path.is_empty() && self.subtotals[path.len() - 1] {
            leaves.push(Bucket {
                index: node.bucket.expect("indexed subtotal"),
                parent,
                path: path.clone(),
                subtotal: true,
            });
        }
    }
}

fn metric(mode: PivotAggregation, show: PivotShowAs, name: &str) -> String {
    use PivotAggregation::*;
    let agg = match mode {
        Sum => "求和",
        Count => "计数",
        Average => "平均值",
        Max => "最大值",
        Min => "最小值",
    };
    let suffix = match show {
        PivotShowAs::Normal => "",
        PivotShowAs::PercentOfGrandTotal => " · 总计占比",
        PivotShowAs::PercentOfRow => " · 行占比",
        PivotShowAs::PercentOfColumn => " · 列占比",
        PivotShowAs::PercentOfParentRow => " · 父行占比",
        PivotShowAs::PercentOfParentColumn => " · 父列占比",
        PivotShowAs::Index => " · 指数",
        PivotShowAs::RunningTotal => " · 累计值",
        PivotShowAs::PercentRunningTotal => " · 累计占比",
        PivotShowAs::RankAscending => " · 升序排名",
        PivotShowAs::RankDescending => " · 降序排名",
        PivotShowAs::DifferenceFrom => " · 差异",
        PivotShowAs::PercentDifferenceFrom => " · 差异百分比",
        PivotShowAs::PercentOfBase => " · 基准项占比",
    };
    format!("{agg}({name}){suffix}")
}

pub fn preview(
    model: &SpreadsheetModel,
    source: &SheetLink,
    fields: Option<PivotFields>,
) -> Result<PivotPreview, SpreadsheetEngineError> {
    let r = source.range;
    if !oo_schema::valid_pivot_source(r) {
        return Err(invalid("请选择包含标题和数据的区域，最多 100 万个单元格"));
    }
    let sheet = sheet_at(model, &source.sheet_id)?;
    let targets: Vec<_> = sheet
        .cells
        .iter()
        .filter(|c| inside_range(c.row, c.column, r))
        .map(|c| CellAddress {
            sheet_id: sheet.id.clone(),
            row: c.row,
            column: c.column,
        })
        .collect();
    let calculated =
        calculate_targets_with_errors(model, &targets).map_err(|e| invalid(&e.to_string()))?;
    let mut data = BTreeMap::<u32, HashMap<u32, CalculatedValue>>::new();
    let mut numeric_cols = HashSet::new();
    for (addr, v) in calculated.values {
        if matches!(v, CalculatedValue::Error { .. }) {
            return Err(invalid("数据源中存在公式错误，请修正后再汇总"));
        }
        if label(&v).is_empty() {
            continue;
        }
        if addr.row > r.start_row && numeric(&v).is_some() {
            numeric_cols.insert(addr.column);
        }
        data.entry(addr.row).or_default().insert(addr.column, v);
    }
    let title = data.remove(&r.start_row).unwrap_or_default();
    let mut seen = HashSet::new();
    let mut suffixes = HashMap::<String, u32>::new();
    let headers: Vec<_> = (r.start_column..=r.end_column)
        .map(|c| {
            let text = title.get(&c).map(label).unwrap_or_default();
            let base = if text.trim().is_empty() {
                format!("列 {}", c + 1)
            } else {
                text.trim().to_owned()
            };
            let mut h = base.clone();
            let suffix = suffixes.entry(base.clone()).or_insert(1);
            while !seen.insert(h.clone()) {
                *suffix += 1;
                h = format!("{base} ({suffix})");
            }
            h
        })
        .collect();
    let f = fields.unwrap_or_else(|| {
        let value_field = numeric_cols.iter().max().copied().unwrap_or(r.end_column);
        PivotFields {
            row_field: r.start_column,
            column_field: (headers.len() >= 3 && value_field != r.start_column + 1)
                .then_some(r.start_column + 1),
            value_field,
            filter_field: None,
            filter_value: None,
            filter_header: false,
            additional_filter_values: vec![],
            row_subtotals: false,
            column_subtotals: false,
            hidden_row_subtotals: vec![],
            hidden_column_subtotals: vec![],
            show_as: Default::default(),
            base: None,
            aggregation: if numeric_cols.is_empty() {
                PivotAggregation::Count
            } else {
                PivotAggregation::Sum
            },
            row_sort: None,
            column_sort: None,
            row_label: None,
            column_label: None,
            value_label: None,
            row_levels: vec![],
            column_levels: vec![],
            additional_values: vec![],
        }
    });
    if !f.valid_for(r) {
        return Err(invalid("请检查字段范围、重复的分组或指标以及字段名称"));
    }
    let uses = |show| f.show_as == show || f.additional_values.iter().any(|v| v.show_as == show);
    let mut rows = Axis::new(
        Some(f.row_field),
        f.row_sort,
        &f.row_levels,
        f.row_subtotals,
        &f.hidden_row_subtotals,
        uses(PivotShowAs::PercentOfParentRow),
    );
    let mut cols = Axis::new(
        f.column_field,
        f.column_sort,
        &f.column_levels,
        f.column_subtotals,
        &f.hidden_column_subtotals,
        uses(PivotShowAs::PercentOfParentColumn),
    );
    let title = |c: u32| headers[(c - r.start_column) as usize].clone();
    let name = |c: u32, custom: &Option<String>| custom.clone().unwrap_or_else(|| title(c));
    let row_names: Vec<_> = std::iter::once(name(f.row_field, &f.row_label))
        .chain(f.row_levels.iter().map(|v| name(v.field, &v.label)))
        .collect();
    let col_names: Vec<_> = f
        .column_field
        .map(|c| name(c, &f.column_label))
        .into_iter()
        .chain(f.column_levels.iter().map(|v| name(v.field, &v.label)))
        .collect();
    let metric_name = |agg, show, name: &str, base: Option<&oo_schema::PivotBase>| {
        let mut text = metric(agg, show, name);
        if let Some(base) = base {
            use oo_schema::PivotItem::*;
            let axis = if base.axis == oo_schema::PivotAxis::Row {
                "行"
            } else {
                "列"
            };
            text.push_str(&format!(" · {axis} {}", title(base.field)));
            if let Some(item) = &base.item {
                text.push_str(" / ");
                text.push_str(&match item {
                    Previous => "上一项".into(),
                    Next => "下一项".into(),
                    Value(v) if v.is_empty() => "（空白）".into(),
                    Value(v) => format!("「{:.64}」", v),
                });
            }
        }
        text
    };
    let metrics: Vec<_> = std::iter::once((
        f.value_field,
        f.aggregation,
        metric_name(
            f.aggregation,
            f.show_as,
            &name(f.value_field, &f.value_label),
            f.base.as_ref(),
        ),
        f.show_as,
    ))
    .chain(f.additional_values.iter().map(|v| {
        (
            v.field,
            v.aggregation,
            metric_name(
                v.aggregation,
                v.show_as,
                &name(v.field, &v.label),
                v.base.as_ref(),
            ),
            v.show_as,
        )
    }))
    .collect();
    let n = metrics.len();
    let grouped = !col_names.is_empty();
    let height = col_names.len() + usize::from(!grouped || n > 1);
    let report_rows = 2 * usize::from(f.filter_header);
    let mut matrix = HashMap::<(usize, usize), Vec<Stats>>::new();
    let mut row_totals = Vec::new();
    let mut col_totals = Vec::new();
    let empty = || (0..n).map(|_| Stats::default()).collect::<Vec<_>>();
    let mut grand = empty();
    let mut too_large = false;
    let mut choices = Vec::new();
    let mut options = HashSet::new();
    let selected: HashSet<_> = f
        .filter_value
        .iter()
        .chain(&f.additional_filter_values)
        .collect();
    let mut matched_records = 0;
    let (mut rks, mut cks, mut values) = (Vec::new(), Vec::new(), Vec::new());
    for row in data.values() {
        let field = |c: &u32| row.get(c).unwrap_or(&CalculatedValue::Blank);
        if let Some(c) = f.filter_field {
            let key = label(field(&c));
            if options.insert(key.clone()) {
                choices.push(key.clone());
            }
            if !selected.is_empty() && !selected.contains(&key) {
                continue;
            }
        }
        matched_records += 1;
        if too_large {
            continue;
        }
        rows.indexes(row, &mut rks);
        cols.indexes(row, &mut cks);
        let width = row_names.len() + (cols.visible + usize::from(grouped)) * n;
        // Unique groups only increase. Bound memory before allocating the full matrix.
        if width > 16_384
            || (rows.visible + height + report_rows + 1) as u64 * width as u64
                > oo_schema::MAX_PIVOT_OUTPUT
        {
            too_large = true;
            continue;
        }
        row_totals.resize_with(rows.count, &empty);
        col_totals.resize_with(cols.count, &empty);
        // Count each original observation once per applicable group, including
        // intersections of row and column subtotals. Never aggregate rendered means.
        values.clear();
        for (i, (c, _, _, _)) in metrics.iter().enumerate() {
            if let Some(v) = row.get(c) {
                let number = numeric(v);
                values.push((i, number));
                grand[i].add(number);
                for &rk in &rks {
                    row_totals[rk][i].add(number);
                }
                for &ck in &cks {
                    col_totals[ck][i].add(number);
                }
            }
        }
        for &rk in &rks {
            for &ck in &cks {
                let stats = matrix.entry((rk, ck)).or_insert_with(empty);
                for &(i, number) in &values {
                    stats[i].add(number);
                }
            }
        }
    }
    let mut result = PivotPreview {
        headers,
        records: data.len(),
        matched_records,
        subtotal_rows: Vec::new(),
        subtotal_columns: Vec::new(),
        fields: f,
        choices,
        base_items: BTreeMap::new(),
        rows: vec![],
        issue: None,
    };
    if too_large || rows.count == 0 {
        result.issue = Some(
            if too_large {
                "结果超过 10 万格或工作表列数，请调整分组或筛选"
            } else if data.is_empty() {
                "所选范围没有数据，请扩大范围"
            } else {
                "没有符合筛选条件的记录"
            }
            .into(),
        );
        return Ok(result);
    }
    let columns = cols.ordered();
    for (i, column) in columns.iter().enumerate() {
        if column.subtotal {
            let first = row_names.len() + i * n;
            result.subtotal_columns.extend(first..first + n);
        }
    }
    let pad = || vec![Value::from(""); row_names.len()];
    for y in 0..height {
        let mut header = if y + 1 == height {
            row_names.iter().cloned().map(Value::from).collect()
        } else {
            pad()
        };
        if let Some(group) = col_names.get(y) {
            let last = row_names.len() - 1;
            let prefix = if y + 1 == height {
                format!("{} / ", row_names[last])
            } else {
                String::new()
            };
            let suffix = if y + 1 == height {
                format!(" · {}", metrics[0].2)
            } else {
                String::new()
            };
            header[last] = Value::from(format!("{prefix}{group}{suffix}"));
            for column in &columns {
                header.extend(std::iter::repeat_n(Value::from(column.caption(y)), n));
            }
            header.extend(std::iter::repeat_n(Value::from("总计"), n));
        } else {
            for _ in 0..columns.len() + usize::from(grouped) {
                header.extend(metrics.iter().map(|m| Value::from(m.2.as_str())));
            }
        }
        result.rows.push(header);
    }
    // Missing coordinates select the corresponding margin of the matrix.
    let zero = empty();
    let lookup = |r: Option<usize>, c: Option<usize>| match (r, c) {
        (Some(r), Some(c)) => matrix.get(&(r, c)).unwrap_or(&zero),
        (Some(r), None) => &row_totals[r],
        (None, Some(c)) => &col_totals[c],
        (None, None) => &grand,
    };
    let series_modes: Vec<_> = std::iter::once(&result.fields.base)
        .chain(result.fields.additional_values.iter().map(|v| &v.base))
        .map(Option::is_some)
        .collect();
    let append = |line: &mut Vec<Value>, row: Option<&Bucket>, col: Option<&Bucket>| {
        use PivotShowAs::*;
        let r = row.map(|b| b.index);
        let c = col.map(|b| b.index);
        let stats = lookup(r, c);
        for (i, &(_, mode, _, show)) in metrics.iter().enumerate() {
            let current = stats[i].value(mode);
            if series_modes[i] {
                let missing = if mode == PivotAggregation::Count {
                    stats[i].count == 0
                } else {
                    stats[i].numbers == 0
                };
                line.push(if missing { Value::from("") } else { current });
                continue;
            }
            if show == Normal {
                line.push(current);
                continue;
            }
            let number = |r, c| lookup(r, c)[i].value(mode).as_f64().unwrap_or(f64::NAN);
            let denominator = match show {
                PercentOfGrandTotal => number(None, None),
                PercentOfRow | Index => number(r, None),
                PercentOfColumn => number(None, c),
                PercentOfParentRow => number(row.and_then(|b| b.parent), c),
                PercentOfParentColumn => number(r, col.and_then(|b| b.parent)),
                _ => unreachable!("handled above"),
            };
            let column_total = if show == Index { number(None, c) } else { 1.0 };
            if denominator == 0.0 || column_total == 0.0 {
                line.push(Value::from("#DIV/0!"));
            } else {
                let ratio = current.as_f64().unwrap_or(f64::NAN) / denominator;
                line.push(Value::from(if show == Index {
                    ratio * (number(None, None) / column_total)
                } else {
                    ratio
                }));
            }
        }
    };
    let row_groups = rows.ordered();
    for group in &row_groups {
        if group.subtotal {
            result.subtotal_rows.push(result.rows.len());
        }
        let mut line: Vec<_> = (0..row_names.len())
            .map(|i| Value::from(group.caption(i)))
            .collect();
        for column in &columns {
            append(&mut line, Some(group), Some(column));
        }
        if grouped {
            append(&mut line, Some(group), None);
        }
        result.rows.push(line);
    }
    let mut last = pad();
    last[0] = Value::from("总计");
    for column in &columns {
        append(&mut last, None, Some(column));
    }
    if grouped {
        append(&mut last, None, None);
    }
    result.rows.push(last);
    if series_modes.contains(&true) {
        series::apply(
            &mut result,
            (&rows, &row_groups),
            (&cols, &columns),
            height,
            row_names.len(),
        )?;
    }
    // Only add the report header after the data area has been computed.
    // It is part of the footprint for protection, movement and removal.
    if let Some(c) = result
        .fields
        .filter_field
        .filter(|_| result.fields.filter_header)
    {
        let mut line = vec![Value::from(""); result.rows[0].len()];
        let spacer = line.clone();
        line[0] = Value::from(result.headers[(c - r.start_column) as usize].as_str());
        line[1] = match &result.fields.filter_value {
            None => Value::from("（全部）"),
            Some(_) if !result.fields.additional_filter_values.is_empty() => Value::from(format!(
                "已选 {} 项",
                1 + result.fields.additional_filter_values.len()
            )),
            Some(v) if v.is_empty() => Value::from("（空白）"),
            Some(v) => Value::from(v.as_str()),
        };
        result.rows.splice(0..0, [line, spacer]);
        for row in &mut result.subtotal_rows {
            *row += report_rows;
        }
    }
    if result.rows.iter().flatten().any(Value::is_null) {
        return Err(invalid("汇总结果超出数值范围"));
    }
    Ok(result)
}

pub(super) fn update(
    model: &SpreadsheetModel,
    sheet_id: &str,
    id: String,
    source: SheetLink,
    fields: PivotFields,
    row: u32,
    column: u32,
) -> Result<SheetModel, SpreadsheetEngineError> {
    let sheet = sheet_at(model, sheet_id)?;
    let view = preview(model, &source, Some(fields))?;
    if let Some(issue) = view.issue {
        return Err(invalid(&issue));
    }
    let output = GridRange {
        start_row: row,
        start_column: column,
        end_row: row.saturating_add(view.rows.len() as u32 - 1),
        end_column: column.saturating_add(view.rows[0].len() as u32 - 1),
    };
    if output.end_row >= 1_048_576 || output.end_column >= 16_384 {
        return Err(invalid("输出位置超出工作表边界"));
    }
    let previous = sheet
        .metadata
        .pivots
        .iter()
        .find(|p| p.id == id)
        .map(|p| p.output);
    if source.sheet_id == sheet_id
        && (ranges_overlap(source.range, output)
            || previous.is_some_and(|r| ranges_overlap(r, source.range)))
    {
        return Err(invalid("数据源和透视表结果不能重叠"));
    }
    let mut after = sheet.clone();
    if let Some(old) = previous {
        after.cells.retain(|c| !inside_range(c.row, c.column, old))
    }
    if after
        .cells
        .iter()
        .any(|c| inside_range(c.row, c.column, output))
        || sheet
            .metadata
            .merged_ranges
            .iter()
            .any(|r| ranges_overlap(*r, output))
        || sheet
            .metadata
            .media
            .iter()
            .any(|m| ranges_overlap(m.anchor, output))
    {
        return Err(invalid("输出区域已有内容，请选择空白位置"));
    }
    let report_rows = 2 * usize::from(view.fields.filter_header);
    let header_rows = report_rows
        + if view.fields.column_field.is_none() {
            1
        } else {
            1 + view.fields.column_levels.len()
                + usize::from(!view.fields.additional_values.is_empty())
        };
    let dimensions = 1 + view.fields.row_levels.len();
    let percent: Vec<_> = std::iter::once(view.fields.show_as)
        .chain(view.fields.additional_values.iter().map(|v| v.show_as))
        .map(PivotShowAs::is_percentage)
        .collect();
    let pivot = SpreadsheetPivot {
        id,
        source,
        fields: view.fields,
        output,
    };
    if let Some(old) = after.metadata.pivots.iter_mut().find(|p| p.id == pivot.id) {
        *old = pivot
    } else {
        after.metadata.pivots.push(pivot)
    }
    let subtotal_style = CellStyle {
        font: Some(oo_schema::FontStyle {
            bold: true,
            ..Default::default()
        }),
        fill: Some(oo_schema::FillStyle {
            foreground: None,
            background: Some("#f0f6ff".into()),
        }),
        ..Default::default()
    };
    for (y, line) in view.rows.into_iter().enumerate() {
        let subtotal = view.subtotal_rows.binary_search(&y).is_ok();
        let row = row + y as u32;
        let style = ((y < header_rows && (y >= report_rows || y == 0)) || row == output.end_row)
            .then(|| CellStyle {
                font: Some(oo_schema::FontStyle {
                    bold: true,
                    color: Some(
                        if y < header_rows {
                            "#ffffff"
                        } else {
                            "#161822"
                        }
                        .into(),
                    ),
                    ..Default::default()
                }),
                fill: Some(oo_schema::FillStyle {
                    foreground: None,
                    background: Some(
                        if y < header_rows {
                            "#4f5ee8"
                        } else {
                            "#eef1ff"
                        }
                        .into(),
                    ),
                }),
                ..Default::default()
            });
        for (x, value) in line.into_iter().enumerate() {
            let column = column + x as u32;
            let mut cell_style = style.clone().or_else(|| {
                (subtotal || view.subtotal_columns.binary_search(&x).is_ok())
                    .then(|| subtotal_style.clone())
            });
            if y >= header_rows
                && x >= dimensions
                && value.is_number()
                && percent[(x - dimensions) % percent.len()]
            {
                cell_style
                    .get_or_insert_with(CellStyle::default)
                    .number_format = Some("0.00%".into());
            }
            let cell = CellModel {
                row,
                column,
                value: Some(value),
                formula: None,
                attrs: Map::new(),
                style: cell_style,
            };
            after.cells.push(cell);
        }
    }
    after.cells.sort_by_key(|c| (c.row, c.column));
    Ok(after)
}

// Never silently replace a hand edit on the next refresh. Convert to a normal
// range explicitly before editing the result cells.
pub(super) fn check_range(
    model: &SpreadsheetModel,
    id: &str,
    range: GridRange,
) -> Result<(), SpreadsheetEngineError> {
    if sheet_at(model, id)?
        .metadata
        .pivots
        .iter()
        .any(|p| ranges_overlap(range, p.output))
    {
        return Err(invalid("无法直接修改透视表结果，请先转换为普通区域"));
    }
    Ok(())
}
pub(super) fn check_writes(
    model: &SpreadsheetModel,
    changes: &[SpreadsheetMutation],
) -> Result<(), SpreadsheetEngineError> {
    for change in changes {
        match change {
            SpreadsheetMutation::CellChanged { address: a, .. } => check_range(
                model,
                &a.sheet_id,
                GridRange {
                    start_row: a.row,
                    end_row: a.row,
                    start_column: a.column,
                    end_column: a.column,
                },
            )?,
            SpreadsheetMutation::RangeChanged {
                sheet_id, range, ..
            } => check_range(model, sheet_id, *range)?,
            _ => {}
        }
    }
    Ok(())
}

pub(super) fn remap_sources(meta: &mut SheetMetadata, id: &str, edit: StructuralEdit) -> bool {
    let mut changed = false;
    meta.pivots.retain_mut(|p| {
        if p.source.sheet_id != id || !edit.covers(p.source.range) {
            return true;
        }
        let Some(range) = edit.range(p.source.range) else {
            changed = true;
            return false;
        };
        changed |= range != p.source.range;
        p.source.range = range;
        if edit.axis == SheetAxis::Column {
            let f = &mut p.fields;
            for c in [
                Some(&mut f.row_field),
                f.column_field.as_mut(),
                Some(&mut f.value_field),
                f.filter_field.as_mut(),
            ]
            .into_iter()
            .flatten()
            .chain(
                f.row_levels
                    .iter_mut()
                    .chain(&mut f.column_levels)
                    .map(|v| &mut v.field),
            )
            .chain(f.base.iter_mut().map(|b| &mut b.field))
            .chain(f.additional_values.iter_mut().flat_map(|v| {
                std::iter::once(&mut v.field).chain(v.base.iter_mut().map(|b| &mut b.field))
            })) {
                let Some(next) = remap_position(*c, edit.op) else {
                    changed = true;
                    return false;
                };
                changed |= next != *c;
                *c = next;
            }
        }
        range.start_row < range.end_row
    });
    changed
}
pub(super) fn remap_outputs(
    meta: &mut SheetMetadata,
    edit: StructuralEdit,
) -> Result<(), SpreadsheetEngineError> {
    for p in &mut meta.pivots {
        let r = p.output;
        let (last, low, high) = match edit.axis {
            SheetAxis::Row => (r.end_row, r.start_column, r.end_column),
            SheetAxis::Column => (r.end_column, r.start_row, r.end_row),
        };
        let at = match edit.op {
            RemapOp::Delete(at, _) | RemapOp::Insert(at, _) => at,
        };
        if at > last || edit.band.is_some_and(|(a, b)| a > high || b < low) {
            continue;
        }
        let next = edit
            .range(r)
            .filter(|n| {
                edit.covers(r)
                    && n.end_row - n.start_row == r.end_row - r.start_row
                    && n.end_column - n.start_column == r.end_column - r.start_column
            })
            .ok_or_else(|| invalid("移动会拆分透视表，请先转换为普通区域"))?;
        p.output = next;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    mod series;
    use super::*;
    use serde_json::json;
    use SpreadsheetCommand::*;

    fn fixture() -> (SpreadsheetEngine, SheetLink) {
        let mut model: SpreadsheetModel = serde_json::from_value(json!({"sheets":[
            {"id":"data","name":"销售"},{"id":"out","name":"结果"}]}))
        .unwrap();
        for (row, values) in [
            json!(["区域", "品类", "销售额", "销售额"]),
            json!(["华东", "A", 100, "一"]),
            json!(["华东", "B", 200, "二"]),
            json!(["华北", "A", 150, "一"]),
        ]
        .iter()
        .enumerate()
        {
            for (column, value) in values.as_array().unwrap().iter().enumerate() {
                model.sheets[0].cells.push(
                    serde_json::from_value(json!({"row":row,"column":column,"value":value}))
                        .unwrap(),
                )
            }
        }
        let source = SheetLink {
            sheet_id: "data".into(),
            range: GridRange {
                start_row: 0,
                end_row: 3,
                start_column: 0,
                end_column: 3,
            },
        };
        (SpreadsheetEngine::new(model, 1).unwrap(), source)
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
    fn command(s: &SheetLink, fields: PivotFields) -> SpreadsheetCommand {
        UpsertPivot {
            sheet_id: "out".into(),
            pivot_id: "p".into(),
            source: s.clone(),
            fields,
            row: 1,
            column: 1,
        }
    }
    #[test]
    fn preview_resolves_duplicate_names_and_aggregates_original_rows() {
        let (e, s) = fixture();
        let view = preview(e.model(), &s, None).unwrap();
        assert_eq!(view.headers, ["区域", "品类", "销售额", "销售额 (2)"]);
        assert_eq!(
            view.rows[1],
            vec![json!("华东"), json!(100.0), json!(200.0), json!(300.0)]
        );
        assert_eq!(
            view.rows[2],
            vec![json!("华北"), json!(150.0), json!(0.0), json!(150.0)]
        );
        let mut f = view.fields;
        for (mode, expected) in [
            (PivotAggregation::Sum, 450.),
            (PivotAggregation::Count, 3.),
            (PivotAggregation::Max, 200.),
            (PivotAggregation::Min, 100.),
            (PivotAggregation::Average, 150.),
        ] {
            f.aggregation = mode;
            let view = preview(e.model(), &s, Some(f.clone())).unwrap();
            assert_eq!(view.rows[3][3].as_f64(), Some(expected));
        }
        f.filter_field = Some(3);
        f.filter_value = Some("一".into());
        f.row_sort = Some(SortDirection::Descending);
        let filtered = preview(e.model(), &s, Some(f.clone())).unwrap();
        assert_eq!(filtered.rows[1][0], "华北");
        assert_eq!(filtered.rows[3][2], 125.);
        f.filter_value = Some("none".into());
        assert!(preview(e.model(), &s, Some(f)).unwrap().issue.is_some());
    }
    #[test]
    fn nested_axes_preserve_parent_order_and_totals_use_original_observations() {
        let (mut e, s) = fixture();
        let mut fields = preview(e.model(), &s, None).unwrap().fields;
        fields.row_levels = vec![oo_schema::PivotLevel {
            field: 3,
            sort: Some(SortDirection::Descending),
            label: Some("渠道".into()),
        }];
        fields.column_levels = vec![oo_schema::PivotLevel {
            field: 0,
            sort: None,
            label: None,
        }];
        fields.additional_values = vec![
            oo_schema::PivotMeasure {
                field: 2,
                show_as: Default::default(),
                base: None,
                aggregation: PivotAggregation::Average,
                label: Some("均价".into()),
            },
            oo_schema::PivotMeasure {
                field: 1,
                show_as: Default::default(),
                base: None,
                aggregation: PivotAggregation::Count,
                label: None,
            },
        ];
        let view = preview(e.model(), &s, Some(fields.clone())).unwrap();
        assert_eq!(view.rows.len(), 7);
        assert!(view.rows.iter().all(|r| r.len() == 14));
        assert_eq!(
            &view.rows[0][2..9],
            &json!(["A", "A", "A", "A", "A", "A", "B"])
                .as_array()
                .unwrap()[..]
        );
        assert_eq!(view.rows[1][5], "华北");
        assert_eq!(view.rows[2][1], "渠道");
        assert_eq!(view.rows[2][3], "平均值(均价)");
        assert_eq!(view.rows[3][1], "二");
        assert_eq!(view.rows[4][1], "一");
        assert_eq!(view.rows[5][0], "华北");
        assert_eq!(view.rows[6][11..], [json!(450.), json!(150.), json!(3)]);
        apply(&mut e, vec![command(&s, fields.clone())]).unwrap();
        let saved = e.model().clone();
        let p = &saved.sheets[1].metadata.pivots[0];
        assert_eq!((p.output.end_row, p.output.end_column), (7, 14));
        apply(
            &mut e,
            vec![InsertColumns {
                sheet_id: "data".into(),
                at: 0,
                count: 2,
            }],
        )
        .unwrap();
        let updated = &e.model().sheets[1].metadata.pivots[0].fields;
        assert_eq!(updated.row_levels[0].field, 5);
        assert_eq!(updated.column_levels[0].field, 2);
        assert_eq!(updated.additional_values[1].field, 3);
        e.undo().unwrap();
        assert_eq!(e.model(), &saved);
        fields.column_levels.clear();
        fields.column_field = None;
        fields.row_levels.clear();
        let simple = preview(e.model(), &s, Some(fields.clone())).unwrap();
        assert_eq!(simple.rows[1][1..], [json!(300.), json!(150.), json!(2)]);
        assert_eq!(simple.rows[3][1..], [json!(450.), json!(150.), json!(3)]);
        apply(&mut e, vec![command(&s, fields.clone())]).unwrap();
        assert_eq!(e.model().sheets[1].cells.len(), 16);
        e.undo().unwrap();
        assert_eq!(e.model(), &saved);
        fields.additional_values[0].aggregation = PivotAggregation::Sum;
        assert!(apply(&mut e, vec![command(&s, fields)]).is_err());
        assert_eq!(e.model(), &saved);
    }

    #[test]
    fn multi_value_average_is_weighted_and_group_names_are_not_flattened() {
        let (e, s) = fixture();
        let mut model = e.model().clone();
        for cell in &mut model.sheets[0].cells {
            if cell.row == 3 && cell.column == 2 {
                cell.value = Some(json!(600));
            }
            if cell.row == 2 && cell.column == 0 {
                cell.value = Some(json!("华东 / 门店"));
            }
            if cell.row == 2 && cell.column == 3 {
                cell.value = Some(json!("一"));
            }
            if cell.row == 1 && cell.column == 3 {
                cell.value = Some(json!("门店 / 一"));
            }
        }
        let mut f = preview(&model, &s, None).unwrap().fields;
        f.additional_values.push(oo_schema::PivotMeasure {
            field: 2,
            show_as: Default::default(),
            base: None,
            aggregation: PivotAggregation::Average,
            label: None,
        });
        f.row_levels.push(oo_schema::PivotLevel {
            field: 3,
            sort: None,
            label: None,
        });
        let view = preview(&model, &s, Some(f)).unwrap();
        assert_eq!(view.rows.len(), 6);
        assert_eq!(view.rows[5].last(), Some(&json!(300.)));
        assert_eq!(view.rows[5][3], json!(350.));
    }

    #[test]
    fn rejects_duplicate_dimensions_and_out_of_scope_measures_before_mutation() {
        let (mut e, s) = fixture();
        let original = e.model().clone();
        let f = preview(e.model(), &s, None).unwrap().fields;
        for patch in [
            json!({"rowLevels":[{"field":0}]}),
            json!({"columnLevels":[{"field":1}]}),
            json!({"columnField":null,"columnLevels":[{"field":2}]}),
            json!({"additionalValues":[{"field":3,"label":" ","aggregation":"count"}]}),
            json!({"additionalValues":[{"field":4,"aggregation":"average"}]}),
        ] {
            let mut fields = json!(f);
            fields
                .as_object_mut()
                .unwrap()
                .extend(patch.as_object().unwrap().clone());
            let bad: PivotFields = serde_json::from_value(fields).unwrap();
            assert!(!bad.valid_for(s.range));
            assert!(apply(&mut e, vec![command(&s, bad)]).is_err());
            assert_eq!(e.model(), &original);
        }
    }

    #[test]
    fn selected_parent_subtotals_intersect_without_duplicating_detail() {
        let (mut e, s) = fixture();
        let mut f = preview(e.model(), &s, None).unwrap().fields;
        let level = |field| oo_schema::PivotLevel {
            field,
            sort: None,
            label: None,
        };
        f.row_levels = vec![level(1), level(3)];
        f.column_levels = vec![level(3), level(0)];
        f.row_subtotals = true;
        f.column_subtotals = true;
        f.hidden_row_subtotals = vec![1];
        f.hidden_column_subtotals = vec![0];
        let v = preview(e.model(), &s, Some(f.clone())).unwrap();
        assert_eq!(v.subtotal_rows, [5, 7]);
        assert_eq!(v.subtotal_columns, [5, 7]);
        assert_eq!(v.rows[5][..3], [json!("华东"), json!("小计"), json!("")]);
        assert_eq!(v.rows[5][5], json!(100.));
        assert_eq!(v.rows[5][7], json!(200.));
        assert_eq!(v.rows[5][8], json!(300.));
        assert_eq!(v.rows[8][5], json!(250.));
        assert_eq!(v.rows[8][8], json!(450.));
        apply(&mut e, vec![command(&s, f.clone())]).unwrap();
        let before = e.model().clone();
        for invalid in [vec![2], vec![0, 0], vec![0, 1]] {
            f.hidden_row_subtotals = invalid;
            assert!(apply(&mut e, vec![command(&s, f.clone())]).is_err());
            assert_eq!(e.model(), &before);
        }
        f.column_subtotals = false;
        f.hidden_row_subtotals.clear();
        assert!(!f.valid_for(s.range));
    }

    #[test]
    fn subtotal_intersections_are_weighted_and_grand_total_never_counts_them_again() {
        let (e, mut s) = fixture();
        let mut model = e.model().clone();
        let cells = &mut model.sheets[0].cells;
        cells
            .iter_mut()
            .find(|c| c.row == 3 && c.column == 3)
            .unwrap()
            .value = Some(json!("二"));
        for (column, value) in [json!("华东"), json!("A"), json!(600), json!("一")]
            .into_iter()
            .enumerate()
        {
            cells.push(
                serde_json::from_value(json!({"row":4,"column":column,"value":value})).unwrap(),
            );
        }
        s.range.end_row = 4;
        let mut e = SpreadsheetEngine::new(model, 1).unwrap();
        let mut f = preview(e.model(), &s, None).unwrap().fields;
        f.row_levels.push(oo_schema::PivotLevel {
            field: 3,
            sort: None,
            label: None,
        });
        f.column_levels = f.row_levels.clone();
        f.row_subtotals = true;
        f.column_subtotals = true;
        f.additional_values.push(oo_schema::PivotMeasure {
            field: 2,
            show_as: Default::default(),
            base: None,
            aggregation: PivotAggregation::Average,
            label: None,
        });
        let v = preview(e.model(), &s, Some(f.clone())).unwrap();
        assert_eq!(v.subtotal_rows, [5, 7]);
        assert_eq!(v.subtotal_columns, [6, 7, 10, 11]);
        assert_eq!(v.rows[5][..2], [json!("华东"), json!("小计")]);
        assert_eq!(v.rows[5][6..8], [json!(700.), json!(350.)]);
        assert_eq!(v.rows[5][12..], [json!(900.), json!(300.)]);
        assert_eq!(v.rows[8][7], json!(850. / 3.));
        assert_eq!(v.rows[8][12..], [json!(1050.), json!(262.5)]);
        apply(&mut e, vec![command(&s, f.clone())]).unwrap();
        let saved = e.model().clone();
        assert_eq!(saved.sheets[1].cells.len(), 126);
        f.row_subtotals = false;
        f.column_subtotals = false;
        apply(&mut e, vec![command(&s, f)]).unwrap();
        assert_eq!(e.model().sheets[1].cells.len(), 70);
        e.undo().unwrap();
        assert_eq!(&saved, e.model());
    }
    #[test]
    fn multiple_filters_include_empty_strings_and_keep_choices_when_no_rows_match() {
        let (e, s) = fixture();
        let mut model = e.model().clone();
        model.sheets[0]
            .cells
            .retain(|c| !(c.row == 1 && c.column == 3));
        let mut f = preview(&model, &s, None).unwrap().fields;
        f.filter_field = Some(3);
        f.filter_value = Some("二".into());
        f.additional_filter_values = vec![String::new(), "过期".into()];
        let v = preview(&model, &s, Some(f.clone())).unwrap();
        assert_eq!(v.choices, ["", "二", "一"]);
        assert_eq!((v.matched_records, v.records), (2, 3));
        assert_eq!(v.rows.last().unwrap().last(), Some(&json!(300.)));
        f.additional_filter_values = vec!["二".into()];
        assert!(preview(&model, &s, Some(f.clone())).is_err());
        f.filter_value = None;
        assert!(!f.valid_for(s.range));
        f.filter_value = Some("旧".into());
        f.additional_filter_values = vec!["无".into()];
        let v = preview(&model, &s, Some(f)).unwrap();
        assert!(v.issue.unwrap().contains("筛选"));
        assert_eq!(v.choices.len(), 3);
    }

    #[test]
    fn refresh_shrinks_results_and_preserves_history() {
        let (mut e, s) = fixture();
        let mut f = preview(e.model(), &s, None).unwrap().fields;
        apply(&mut e, vec![command(&s, f.clone())]).unwrap();
        let before = e.model().clone();
        let blocked = ClearCell {
            sheet_id: "out".into(),
            row: 1,
            column: 1,
        };
        assert!(apply(&mut e, vec![blocked.clone()]).is_err());
        assert_eq!(*e.model(), before);
        f.column_field = None;
        apply(&mut e, vec![command(&s, f)]).unwrap();
        assert_eq!(e.model().sheets[1].cells.len(), 8);
        e.undo().unwrap();
        assert_eq!(*e.model(), before);
        e.redo().unwrap();
        apply(
            &mut e,
            vec![
                DetachPivot {
                    sheet_id: "out".into(),
                    pivot_id: "p".into(),
                },
                blocked,
            ],
        )
        .unwrap();
        assert_eq!(e.model().sheets[1].cells.len(), 7);
        e.undo().unwrap();
        assert_eq!(e.model().sheets[1].metadata.pivots.len(), 1);
    }
    #[test]
    fn source_and_output_follow_structure_and_undo() {
        let (mut e, s) = fixture();
        let f = preview(e.model(), &s, None).unwrap().fields;
        apply(&mut e, vec![command(&s, f)]).unwrap();
        let before = e.model().clone();
        assert!(apply(
            &mut e,
            vec![InsertRows {
                sheet_id: "out".into(),
                at: 2,
                count: 1
            }]
        )
        .is_err());
        apply(
            &mut e,
            vec![
                InsertColumns {
                    sheet_id: "data".into(),
                    at: 1,
                    count: 2,
                },
                InsertRows {
                    sheet_id: "out".into(),
                    at: 0,
                    count: 3,
                },
            ],
        )
        .unwrap();
        let p = &e.model().sheets[1].metadata.pivots[0];
        assert_eq!(p.fields.value_field, 4);
        assert_eq!(p.source.range.end_column, 5);
        assert_eq!(p.output.start_row, 4);
        apply(
            &mut e,
            vec![DeleteSheet {
                sheet_id: "data".into(),
            }],
        )
        .unwrap();
        assert!(e.model().sheets[0].metadata.pivots.is_empty());
        assert_eq!(e.model().sheets[0].cells.len(), 16);
        e.undo().unwrap();
        e.undo().unwrap();
        assert_eq!(*e.model(), before);
    }
    #[test]
    fn blocked_placement_rolls_back_batch_and_source_bounds_are_checked() {
        let (mut e, s) = fixture();
        let before = e.model().clone();
        let mut f = preview(e.model(), &s, None).unwrap().fields;
        let occupied = SetCell {
            sheet_id: "out".into(),
            row: 2,
            column: 1,
            value: Some(json!(1)),
            formula: None,
            attrs: Map::new(),
        };
        assert!(apply(&mut e, vec![occupied, command(&s, f.clone())]).is_err());
        assert_eq!(*e.model(), before);
        f.value_field = 4;
        assert!(apply(&mut e, vec![command(&s, f)]).is_err());
        assert_eq!(e.revision(), 1);
    }
}
