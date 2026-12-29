//! Smart sheets store each record exactly once in Grid. Row zero is the
//! exported header. Views reference fields by their physical column.
use super::{SchemaValidationError, SheetModel};
use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::collections::HashSet;

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SmartTable {
    pub version: u8,
    pub fields: Vec<SmartField>,
    pub views: Vec<SmartView>,
    pub announcement: String,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub dashboard: Vec<SmartChart>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub automations: Vec<SmartRule>,
    /// Coordinates only. Reading the content requires access to that revision.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub deleted_records: Vec<DeletedRecord>,
}

#[derive(Debug, Clone, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DeletedRecord {
    pub revision: u64,
    pub row: u32,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SmartChartKind {
    Bar,
    Column,
    Line,
    Donut,
    Metric,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SmartAggregation {
    Count,
    Sum,
    Average,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SmartChart {
    pub title: String,
    pub kind: SmartChartKind,
    pub aggregation: SmartAggregation,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub group: Option<usize>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub value: Option<usize>,
    pub wide: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SmartTrigger {
    Created,
    Updated,
    Due,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SmartRule {
    pub id: String,
    pub name: String,
    pub enabled: bool,
    pub trigger: SmartTrigger,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub column: Option<usize>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub filter: Option<usize>,
    pub equals: String,
    /// Empty selects the current workbook owner at delivery time.
    pub recipient: String,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SmartField {
    pub name: String,
    pub kind: SmartFieldKind,
    pub options: Vec<String>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SmartFieldKind {
    Text,
    Number,
    Select,
    MultiSelect,
    Member,
    Relation,
    Date,
    Checkbox,
    Image,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SmartView {
    pub name: String,
    pub kind: SmartViewKind,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub group: Option<usize>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub start: Option<usize>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub end: Option<usize>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub sort: Option<usize>,
    pub descending: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub filter: Option<usize>,
    pub query: String,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub conditions: Vec<SmartViewCondition>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub then_by: Vec<SmartViewSort>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub subgroups: Vec<usize>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SmartViewCondition {
    pub column: usize,
    pub query: String,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SmartViewSort {
    pub column: usize,
    pub descending: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SmartViewKind {
    Grid,
    Board,
    Gallery,
    Calendar,
    Gantt,
    Form,
}

fn label(value: &str) -> bool {
    !value.is_empty() && value.trim() == value && value.chars().count() <= 80
}

fn date(s: &str) -> bool {
    if s.len() != 10
        || !s.is_ascii()
        || &s[4..5] != "-"
        || &s[7..8] != "-"
        || !s
            .bytes()
            .enumerate()
            .all(|(i, b)| i == 4 || i == 7 || b.is_ascii_digit())
    {
        return false;
    }
    let year = s[..4].parse::<u32>().unwrap_or(0);
    let leap = year.is_multiple_of(4) && (!year.is_multiple_of(100) || year.is_multiple_of(400));
    let days = match &s[5..7] {
        "02" => {
            if leap {
                29
            } else {
                28
            }
        }
        "04" | "06" | "09" | "11" => 30,
        "01" | "03" | "05" | "07" | "08" | "10" | "12" => 31,
        _ => 0,
    };
    year > 0 && (1..=days).contains(&s[8..].parse::<u32>().unwrap_or(0))
}

/// Positional links are revision-pinned so a sort never silently retargets them.
/// No title or source record content is materialized in the referring workbook.
#[derive(Debug, PartialEq, Eq)]
pub struct SmartRelation<'a> {
    pub book: &'a str,
    pub revision: u64,
    pub sheet: usize,
    pub row: u32,
}

impl<'a> SmartRelation<'a> {
    pub fn parse(value: &'a str) -> Option<Self> {
        let (book, position) = value.split_once('@')?;
        if book.len() != 36
            || !book.bytes().enumerate().all(|(i, b)| {
                if matches!(i, 8 | 13 | 18 | 23) {
                    b == b'-'
                } else {
                    b.is_ascii_digit() || (b'a'..=b'f').contains(&b)
                }
            })
        {
            return None;
        }
        let mut parts = position.split(':');
        let mut number = || {
            let field = parts.next()?;
            if (field.len() > 1 && field.starts_with('0'))
                || !field.bytes().all(|b| b.is_ascii_digit())
            {
                return None;
            }
            field.parse::<u64>().ok()
        };
        let revision = number()?;
        let sheet = usize::try_from(number()?).ok()?;
        let row = u32::try_from(number()?).ok()?;
        if parts.next().is_some()
            || !(1..=9_007_199_254_740_991).contains(&revision)
            || sheet >= 65536
            || !(1..1_048_576).contains(&row)
        {
            return None;
        }
        Some(Self {
            book,
            revision,
            sheet,
            row,
        })
    }
}

impl SmartField {
    fn accepts(&self, v: &Value) -> bool {
        use SmartFieldKind::*;
        match self.kind {
            Text => v.is_string(),
            Member => v.as_str().is_some_and(|s| {
                (1..=128).contains(&s.len())
                    && s.bytes()
                        .all(|b| b.is_ascii_alphanumeric() || matches!(b, b'.' | b'-' | b'_'))
            }),
            Relation => v.as_str().and_then(SmartRelation::parse).is_some(),
            Number => v.as_f64().is_some_and(f64::is_finite),
            Checkbox => v.is_boolean(),
            Select => v
                .as_str()
                .is_some_and(|s| self.options.iter().any(|o| o == s)),
            MultiSelect => v.as_str().is_some_and(|s| {
                let mut seen = HashSet::new();
                s.split(',')
                    .all(|part| self.options.iter().any(|o| o == part) && seen.insert(part))
            }),
            Date => v.as_str().is_some_and(date),
            Image => v.as_str().is_some_and(|s| {
                s.len() <= 524311
                    && s.strip_prefix("data:image/jpeg;base64,/9j/")
                        .is_some_and(|body| {
                            !body.is_empty()
                                && body.bytes().all(|b| {
                                    b.is_ascii_alphanumeric() || matches!(b, b'/' | b'+' | b'=')
                                })
                        })
            }),
        }
    }
}

pub(super) fn validate(sheet: &SheetModel) -> Result<(), SchemaValidationError> {
    use SmartFieldKind::*;
    use SmartViewKind::*;
    let Some(table) = &sheet.metadata.smart_table else {
        return Ok(());
    };
    let err = |s: &str| SchemaValidationError::InvalidValue(format!("智能表「{}」{s}", sheet.name));
    if table.version != 1
        || !(1..=128).contains(&table.fields.len())
        || !(1..=32).contains(&table.views.len())
        || table.announcement.chars().count() > 2000
        || !sheet.metadata.merged_ranges.is_empty()
        || !sheet.metadata.pivots.is_empty()
    {
        return Err(err("版本、列数、视图数、公告或区域无效"));
    }
    let mut names = HashSet::new();
    if table.deleted_records.len() > 1000
        || table.deleted_records.iter().any(|record| {
            !(1..1_048_576).contains(&record.row)
                || !(1..=9_007_199_254_740_991).contains(&record.revision)
        })
        || table.deleted_records.iter().collect::<HashSet<_>>().len() != table.deleted_records.len()
    {
        return Err(err("记录回收站的历史位置无效或重复"));
    }
    for f in &table.fields {
        let choices = &f.options;
        if !label(&f.name)
            || !names.insert(&f.name)
            || matches!(f.kind, Select | MultiSelect) == choices.is_empty()
            || (f.kind == MultiSelect
                && choices
                    .iter()
                    .any(|opt| opt.contains([',', '，', '\n', '\r'])))
            || choices.len() > 100
            || choices.iter().any(|o| !label(o))
            || choices.iter().collect::<HashSet<_>>().len() != choices.len()
        {
            return Err(err("列名或选项为空、过长或重复"));
        }
    }
    names.clear();
    for v in &table.views {
        let date_field = |i: usize| table.fields.get(i).is_some_and(|f| f.kind == Date);
        let valid_ref = |i: usize| table.fields.get(i).is_some_and(|f| f.kind != Image);
        let mut sort_columns: HashSet<_> = v.sort.into_iter().collect();
        let mut groups: HashSet<_> = v.group.into_iter().collect();
        if v.conditions.len() > 15
            || v.conditions.iter().any(|c| {
                !valid_ref(c.column) || c.query.trim().is_empty() || c.query.chars().count() > 200
            })
            || v.then_by.len() > 15
            || (!v.then_by.is_empty() && v.sort.is_none())
            || v.then_by
                .iter()
                .any(|s| !valid_ref(s.column) || !sort_columns.insert(s.column))
            || v.subgroups.len() > 2
            || (!v.subgroups.is_empty()
                && (v.group.is_none() || !matches!(v.kind, Grid | Gallery | Board)))
            || v.subgroups
                .iter()
                .any(|&col| !valid_ref(col) || !groups.insert(col))
        {
            return Err(err("智能表的组合条件或列引用无效"));
        }
        if !label(&v.name)
            || !names.insert(&v.name)
            || v.query.chars().count() > 200
            || !v.sort.is_none_or(valid_ref)
            || !v.filter.is_none_or(valid_ref)
            || !v.group.is_none_or(valid_ref)
            || (v.kind == Board && v.group.is_none())
            || !v.start.is_none_or(date_field)
            || !v.end.is_none_or(date_field)
            || (matches!(v.kind, Gantt | Calendar) && v.start.is_none())
            || (v.kind == Gantt && v.end.is_none())
        {
            return Err(err("视图名称或关联列无效，请检查分组列和日期列"));
        }
    }
    if table.dashboard.len() > 32 || table.automations.len() > 16 {
        return Err(err("最多添加 32 个图表、16 个自动化流程"));
    }
    let ordinary = |i: usize| table.fields.get(i).is_some_and(|f| f.kind != Image);
    for chart in &table.dashboard {
        if !label(&chart.title)
            || !chart.group.is_none_or(ordinary)
            || (chart.kind == SmartChartKind::Metric) != chart.group.is_none()
            || (chart.aggregation == SmartAggregation::Count) != chart.value.is_none()
            || !chart
                .value
                .is_none_or(|i| table.fields.get(i).is_some_and(|f| f.kind == Number))
        {
            return Err(err("仪表盘名称、分类列或数值列无效"));
        }
    }
    names.clear();
    for rule in &table.automations {
        if !label(&rule.name)
            || !label(&rule.id)
            || !names.insert(&rule.id)
            || !rule.filter.is_none_or(ordinary)
            || rule.filter.is_none() != rule.equals.is_empty()
            || rule.equals.chars().count() > 200
            || rule.recipient.trim() != rule.recipient
            || rule.recipient.chars().count() > 128
            || rule.column.is_some_and(|i| i >= table.fields.len())
            || (rule.trigger == SmartTrigger::Created && rule.column.is_some())
            || (rule.trigger == SmartTrigger::Due
                && !rule.column.is_some_and(|i| table.fields[i].kind == Date))
        {
            return Err(err("自动化流程名称、触发列、条件或接收人无效"));
        }
    }
    let mut headers = 0;
    for c in &sheet.cells {
        if c.row >= 1_048_576 || c.formula.is_some() {
            return Err(err("记录超出范围或包含公式"));
        }
        let Some(value) = c.value.as_ref().filter(|v| !v.is_null()) else {
            continue;
        };
        let Some(field) = table.fields.get(c.column as usize) else {
            return Err(err("请先添加列"));
        };
        if c.row == 0 {
            if value.as_str() != Some(&field.name) {
                return Err(err("请在列设置中修改表头"));
            }
            headers += 1;
        } else if !field.accepts(value) {
            return Err(err(&format!(
                "第 {} 行「{}」内容不符合列类型",
                c.row + 1,
                field.name
            )));
        }
    }
    if headers != table.fields.len() {
        return Err(err("表头不完整"));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn member_and_relation_require_canonical_references() {
        let mut field = SmartField {
            name: "负责人".into(),
            kind: SmartFieldKind::Member,
            options: vec![],
        };
        assert!(field.accepts(&json!("design-01")));
        assert!(!field.accepts(&json!("alice,bob")));
        field.kind = SmartFieldKind::Relation;
        let book = "ef56da99-e55d-4ebd-b83a-e63213fd8209";
        assert!(field.accepts(&json!(format!("{book}@45:0:7"))));
        for position in [
            "0:0:1",
            "9:0:0",
            "1:01:1",
            "1:2:1048576",
            "2:1:3:5",
            "1:2:3#text",
            "1:2:+2",
        ] {
            assert!(!field.accepts(&json!(format!("{book}@{position}"))));
        }
    }

    #[test]
    fn board_groups_are_distinct_bounded_field_references() {
        let mut sheet = json!({
            "id":"s","name":"s","metadata":{"smartTable":{
                "version":1,"announcement":"",
                "fields":(["A","B","C","D"].map(|name|json!({"name":name,"kind":"text","options":[]}))),
                "views":[{"name":"看板","kind":"board","group":0,"subgroups":[1,2],"descending":false,"query":""}]
            }},
            "cells":(0..4).map(|column|json!({"column":column,"row":0,"value":(["A","B","C","D"][column]),"attrs":{}})).collect::<Vec<_>>()
        });
        let valid =
            |s: &serde_json::Value| validate(&serde_json::from_value(s.clone()).unwrap()).is_ok();
        assert!(valid(&sheet));
        for invalid in [json!([0]), json!([1, 1]), json!([1, 2, 3]), json!([1, 55])] {
            sheet["metadata"]["smartTable"]["views"][0]["subgroups"] = invalid;
            assert!(!valid(&sheet));
        }
    }
}
