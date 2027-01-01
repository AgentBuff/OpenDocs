//! Only the canonical workbook supplies source data. No cell text is retained
//! in a proposal, and source rectangles never participate in target selection.
use super::*;
use oo_schema::{GridRange, SpreadsheetModel};
use oo_spreadsheet::CellAddress;

#[derive(Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(super) struct Source {
    sheet_id: String,
    range: String,
    #[serde(default)]
    sheet_name: String,
}

fn invalid() -> AppError {
    AppError::BadRequest("请选择其他工作表的完整可见区域，来源不能重叠或超过发送上限".into())
}

impl Source {
    fn bounds(&self) -> Option<GridRange> {
        let a = self.range.as_str();
        let (start, end) = a.split_once(':').unwrap_or((a, a));
        let (start_row, start_column) = point(start)?;
        let (end_row, end_column) = point(end)?;
        (end_row.checked_sub(start_row)? < 16 && end_column.checked_sub(start_column)? < 11)
            .then_some(GridRange {
                start_row,
                start_column,
                end_row,
                end_column,
            })
    }
}

impl Selection {
    pub(super) fn source_cells(
        &self,
        model: &SpreadsheetModel,
        policy: &spreadsheet_protection::Policy,
        arrays: &std::collections::BTreeMap<CellAddress, GridRange>,
    ) -> Result<HashSet<CellAddress>, AppError> {
        let mut cells = HashSet::new();
        if self.sources.is_empty() {
            return Ok(cells);
        }
        if self.sources.len() > 4 || self.presented.is_none() {
            return Err(invalid());
        }
        let filtered = oo_spreadsheet::export::filtered_rows(model);
        for source in &self.sources {
            let area = source.bounds().ok_or_else(invalid)?;
            let id = &source.sheet_id;
            if id == &self.sheet {
                return Err(invalid());
            }
            let sheet = model
                .sheets
                .iter()
                .find(|s| {
                    s.id == *id
                        && s.name == source.sheet_name
                        && s.metadata.visibility == SheetVisibility::Visible
                })
                .ok_or(AppError::Forbidden)?;
            if !policy.can_view_range(id, area) {
                return Err(AppError::Forbidden);
            }
            let hidden = match filtered.get(id) {
                Some(rows) => rows.as_slice(),
                None if sheet
                    .metadata
                    .auto_filter
                    .as_ref()
                    .is_some_and(|f| !f.columns.is_empty()) =>
                {
                    return Err(invalid())
                }
                None => &[],
            };
            if arrays.iter().any(|(a, r)| {
                &a.sheet_id == id
                    && r.start_row <= area.end_row
                    && area.start_row <= r.end_row
                    && r.start_column <= area.end_column
                    && area.start_column <= r.end_column
            }) {
                return Err(invalid());
            }
            for row in area.start_row..=area.end_row {
                for column in area.start_column..=area.end_column {
                    if unavailable(&sheet.metadata, hidden, (row, column))
                        || cells.len() >= 176
                        || !cells.insert(CellAddress {
                            sheet_id: id.clone(),
                            row,
                            column,
                        })
                    {
                        return Err(invalid());
                    }
                }
            }
        }
        Ok(cells)
    }
}

pub(crate) fn prepare_sources(
    selection: &mut crate::agent_context::Selection,
    model: &SpreadsheetModel,
    policy: &spreadsheet_protection::Policy,
) -> Result<(), AppError> {
    let meta = &mut selection.metadata;
    let anchor = meta
        .get("anchor")
        .and_then(Value::as_str)
        .ok_or_else(invalid)?;
    if meta.get("range").and_then(Value::as_str) != Some(anchor) {
        return Err(invalid());
    }
    let mut target = Selection::capture(meta, anchor).ok_or_else(invalid)?;
    if target.sources.is_empty() || target.sources.len() > 4 {
        return Err(invalid());
    }
    let dest = model
        .sheets
        .iter()
        .find(|s| s.id == target.sheet && s.metadata.visibility == SheetVisibility::Visible)
        .ok_or(AppError::Forbidden)?;
    meta.insert("sheetName".into(), json!(dest.name));
    for source in &mut target.sources {
        let sheet = model
            .sheets
            .iter()
            .find(|s| s.id == source.sheet_id)
            .ok_or(AppError::Forbidden)?;
        source.sheet_name.clone_from(&sheet.name);
    }
    let grants =
        target.source_cells(model, policy, &oo_spreadsheet::dynamic_array_ranges(model))?;
    let text = selection.selection_text.get_or_insert_with(String::new);
    for source in &target.sources {
        let sheet = model
            .sheets
            .iter()
            .find(|s| s.id == source.sheet_id)
            .ok_or(AppError::Forbidden)?;
        let area = source.bounds().ok_or_else(invalid)?;
        let mut values: Map<String, Value> = grants
            .iter()
            .filter(|a| {
                a.sheet_id == sheet.id
                    && (area.start_row..=area.end_row).contains(&a.row)
                    && (area.start_column..=area.end_column).contains(&a.column)
            })
            .map(|a| (a.a1(), Value::Null))
            .collect();
        for c in sheet.cells.iter().filter(|c| {
            (area.start_row..=area.end_row).contains(&c.row)
                && (area.start_column..=area.end_column).contains(&c.column)
        }) {
            let addr = CellAddress {
                sheet_id: sheet.id.clone(),
                row: c.row,
                column: c.column,
            };
            let slot = values.get_mut(&addr.a1()).ok_or_else(invalid)?;
            *slot = c
                .formula
                .clone()
                .map(Value::String)
                .or_else(|| c.value.clone())
                .unwrap_or(Value::Null);
        }
        text.push_str("\n只读来源 ");
        text.push_str(
            &json!({"sheetName":sheet.name,"range":source.range,"cells":values}).to_string(),
        );
        if text.chars().count() > 1200 {
            return Err(invalid());
        }
    }
    meta.insert("sourceRanges".into(), json!(target.sources));
    Ok(())
}
