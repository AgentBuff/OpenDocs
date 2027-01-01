use super::{GridRange, SchemaValidationError, SheetLink, SheetModel, SortDirection};
use serde::{Deserialize, Serialize};

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum PivotAggregation {
    Sum,
    Count,
    Average,
    Min,
    Max,
}

/// Applied after aggregation, independently for each value field.
#[derive(Clone, Copy, Default, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum PivotShowAs {
    #[default]
    Normal,
    PercentOfGrandTotal,
    PercentOfRow,
    PercentOfColumn,
    PercentOfParentRow,
    PercentOfParentColumn,
    Index,
    RunningTotal,
    PercentRunningTotal,
    RankAscending,
    RankDescending,
    DifferenceFrom,
    PercentDifferenceFrom,
    PercentOfBase,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum PivotAxis {
    Row,
    Column,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum PivotItem {
    Previous,
    Next,
    Value(String),
}

/// A stable source coordinate, independent of headings, grouping order and labels.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PivotBase {
    pub axis: PivotAxis,
    pub field: u32,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub item: Option<PivotItem>,
}

impl PivotShowAs {
    pub fn is_percentage(self) -> bool {
        use PivotShowAs::*;
        matches!(
            self,
            PercentOfGrandTotal
                | PercentOfRow
                | PercentOfColumn
                | PercentOfParentRow
                | PercentOfParentColumn
                | PercentRunningTotal
                | PercentDifferenceFrom
                | PercentOfBase
        )
    }

    fn is_normal(&self) -> bool {
        *self == Self::Normal
    }
}

/// Secondary dimensions are ordered from the outermost to the innermost group.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PivotLevel {
    pub field: u32,
    pub sort: Option<SortDirection>,
    pub label: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PivotMeasure {
    pub field: u32,
    pub aggregation: PivotAggregation,
    #[serde(default, skip_serializing_if = "PivotShowAs::is_normal")]
    pub show_as: PivotShowAs,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub base: Option<PivotBase>,
    pub label: Option<String>,
}

pub const MAX_PIVOT_FIELDS_PER_AXIS: usize = 8;

/// Fields are absolute column coordinates, never header labels. Duplicate and
/// renamed headers must not silently switch which data is summarized.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PivotFields {
    pub row_field: u32,
    pub column_field: Option<u32>,
    pub value_field: u32,
    pub filter_field: Option<u32>,
    pub filter_value: Option<String>,
    /// Include the report filter and its spacer in the protected result.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub filter_header: bool,
    /// The selected set starts with filter_value. None means all current and future values.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub additional_filter_values: Vec<String>,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub row_subtotals: bool,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub column_subtotals: bool,
    /// Zero-based parent depths omitted when the corresponding axis has subtotals.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub hidden_row_subtotals: Vec<usize>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub hidden_column_subtotals: Vec<usize>,
    pub aggregation: PivotAggregation,
    #[serde(default, skip_serializing_if = "PivotShowAs::is_normal")]
    pub show_as: PivotShowAs,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub base: Option<PivotBase>,
    pub row_sort: Option<SortDirection>,
    pub column_sort: Option<SortDirection>,
    pub row_label: Option<String>,
    pub column_label: Option<String>,
    pub value_label: Option<String>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub row_levels: Vec<PivotLevel>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub column_levels: Vec<PivotLevel>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub additional_values: Vec<PivotMeasure>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SpreadsheetPivot {
    pub id: String,
    pub source: SheetLink,
    pub fields: PivotFields,
    /// Exact materialized footprint. Only the engine computes the bottom-right cell.
    pub output: GridRange,
}

pub const MAX_PIVOT_OUTPUT: u64 = 100_000;
pub const MAX_PIVOT_SOURCE: u64 = 1_000_000;
fn valid(r: GridRange, limit: u64) -> bool {
    r.start_row <= r.end_row
        && r.start_column <= r.end_column
        && r.end_row < 1_048_576
        && r.end_column < 16_384
        && u64::from(r.end_row - r.start_row + 1) * u64::from(r.end_column - r.start_column + 1)
            <= limit
}
pub fn valid_pivot_source(r: GridRange) -> bool {
    valid(r, MAX_PIVOT_SOURCE) && r.start_row < r.end_row
}
impl PivotFields {
    pub fn valid_for(&self, r: GridRange) -> bool {
        let valid_levels = |first: Option<u32>, levels: &[PivotLevel]| {
            levels.len() < MAX_PIVOT_FIELDS_PER_AXIS
                && (first.is_some() || levels.is_empty())
                && levels.iter().enumerate().all(|(i, level)| {
                    r.contains_column(level.field)
                        && Some(level.field) != first
                        && !levels[..i].iter().any(|v| v.field == level.field)
                })
        };
        let valid_base = |show: PivotShowAs, base: &Option<PivotBase>| {
            use PivotShowAs::*;
            let item = match show {
                RunningTotal | PercentRunningTotal | RankAscending | RankDescending => false,
                DifferenceFrom | PercentDifferenceFrom | PercentOfBase => true,
                _ => return base.is_none(),
            };
            let Some(base) = base else { return false };
            let (first, rest) = match base.axis {
                PivotAxis::Row => (Some(self.row_field), &self.row_levels),
                PivotAxis::Column => (self.column_field, &self.column_levels),
            };
            item == base.item.is_some()
                && (first == Some(base.field) || rest.iter().any(|l| l.field == base.field))
        };
        let mut filters = std::collections::HashSet::new();
        let valid_subtotals = |enabled: bool, levels: &[PivotLevel], hidden: &[usize]| {
            if !enabled {
                return hidden.is_empty();
            }
            hidden.len() < levels.len()
                && hidden.iter().all(|&depth| depth < levels.len())
                && hidden.windows(2).all(|pair| pair[0] < pair[1])
        };
        valid_subtotals(
            self.row_subtotals,
            &self.row_levels,
            &self.hidden_row_subtotals,
        ) && valid_subtotals(
            self.column_subtotals,
            &self.column_levels,
            &self.hidden_column_subtotals,
        ) && (self.filter_value.is_some() || self.additional_filter_values.is_empty())
            && self.additional_filter_values.len() < MAX_PIVOT_SOURCE as usize
            && self
                .filter_value
                .iter()
                .chain(&self.additional_filter_values)
                .all(|value| filters.insert(value))
            && valid_levels(Some(self.row_field), &self.row_levels)
            && valid_levels(self.column_field, &self.column_levels)
            && valid_base(self.show_as, &self.base)
            && self.additional_values.len() < MAX_PIVOT_FIELDS_PER_AXIS
            && self.additional_values.iter().enumerate().all(|(i, v)| {
                let key = (v.field, v.aggregation, v.show_as, &v.base);
                r.contains_column(v.field)
                    && valid_base(v.show_as, &v.base)
                    && key != (self.value_field, self.aggregation, self.show_as, &self.base)
                    && !self.additional_values[..i]
                        .iter()
                        .any(|e| (e.field, e.aggregation, e.show_as, &e.base) == key)
            })
            && [
                Some(self.row_field),
                self.column_field,
                Some(self.value_field),
                self.filter_field,
            ]
            .into_iter()
            .flatten()
            .all(|c| r.contains_column(c))
            && (self.filter_field.is_some() || (self.filter_value.is_none() && !self.filter_header))
            && [&self.row_label, &self.column_label, &self.value_label]
                .into_iter()
                .chain(
                    self.row_levels
                        .iter()
                        .chain(&self.column_levels)
                        .map(|v| &v.label),
                )
                .chain(self.additional_values.iter().map(|v| &v.label))
                .flatten()
                .all(|s| !s.trim().is_empty() && s.chars().count() <= 128)
    }
}
pub(super) fn validate(
    sheet: &SheetModel,
    sheets: &[SheetModel],
) -> Result<(), SchemaValidationError> {
    let pivots = &sheet.metadata.pivots;
    if pivots.is_empty() {
        return Ok(());
    }
    super::unique_ids(pivots.iter().map(|p| p.id.as_str()), "spreadsheet pivot")?;
    let intersects = |a: GridRange, b: GridRange| {
        a.start_row <= b.end_row
            && b.start_row <= a.end_row
            && a.start_column <= b.end_column
            && b.start_column <= a.end_column
    };
    for (i, p) in pivots.iter().enumerate() {
        let r = p.source.range;
        if !valid_pivot_source(r)
            || !p.fields.valid_for(r)
            || !sheets.iter().any(|s| s.id == p.source.sheet_id)
            || !valid(p.output, MAX_PIVOT_OUTPUT)
            || p.output.start_row + 2 + 2 * u32::from(p.fields.filter_header) > p.output.end_row
            || p.output.start_column >= p.output.end_column
            || (sheet.id == p.source.sheet_id && intersects(r, p.output))
            || pivots[..i]
                .iter()
                .any(|old| intersects(p.output, old.output))
            || sheet
                .metadata
                .merged_ranges
                .iter()
                .any(|m| intersects(*m, p.output))
            || sheet
                .metadata
                .media
                .iter()
                .any(|m| intersects(m.anchor, p.output))
        {
            return Err(SchemaValidationError::InvalidValue(format!(
                "sheet {} 数据透视表字段、来源或输出区域无效",
                sheet.id
            )));
        }
    }
    Ok(())
}
