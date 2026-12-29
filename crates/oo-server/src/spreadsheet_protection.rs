//! Spreadsheet access is collaboration metadata. Only outgoing reads are masked.
//! Command authorization runs against the unmodified snapshot under the write lock.
use crate::{
    artifact_routes::{authorize, effective_role, load_artifact, load_canonical_artifact, Role},
    auth::CurrentUser,
    db::{self, ArtifactKind, ArtifactMeta},
    error::AppError,
    AppState,
};
use axum::{
    extract::{Path, State},
    Json,
};
use oo_schema::{ArtifactPayload, GridRange, SpreadsheetModel};
use oo_spreadsheet::{SpreadsheetCommand, SpreadsheetPasteMode};
use serde::{Deserialize, Serialize};
use std::collections::BTreeMap;
mod coordinates;
pub(crate) use coordinates::CoordinatePlan;
mod privacy;
pub use privacy::toggle;
use privacy::PrivateColumn;
pub(crate) use privacy::WriterUpdate;

#[derive(Clone, Copy, Serialize, Deserialize, PartialEq, Eq, PartialOrd, Ord)]
#[serde(rename_all = "lowercase")]
enum Access {
    Hidden,
    View,
    Edit,
}

#[derive(Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Rule {
    sheet_id: String,
    #[serde(deserialize_with = "Option::deserialize")]
    range: Option<GridRange>,
    default_access: Access,
    members: BTreeMap<String, Access>,
}

#[derive(Default, Serialize)]
pub struct Policy {
    version: i64,
    rules: Vec<Rule>,
    #[serde(
        rename = "privateColumns",
        skip_serializing_if = "Vec::is_empty",
        serialize_with = "privacy::public_columns"
    )]
    private_columns: Vec<PrivateColumn>,
    #[serde(rename = "collectionSheetId", skip_serializing_if = "Option::is_none")]
    collection_sheet_id: Option<String>,
    #[serde(skip)]
    restricted: bool,
    #[serde(skip)]
    revision: i64,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Update {
    expected_version: i64,
    expected_revision: u64,
    rules: Vec<Rule>,
}

async fn read(state: &AppState, id: &str) -> Result<Policy, AppError> {
    let row: Option<(i64, String, String, i64)> = sqlx::query_as(
        "SELECT p.version, p.rules_json, p.privacy_json, a.version FROM spreadsheet_protections p JOIN artifacts a ON a.id=p.artifact_id WHERE p.artifact_id = ?",
    )
    .bind(id)
    .fetch_optional(&state.pool)
    .await?;
    let Some((version, json, privacy, revision)) = row else {
        return Ok(Policy::default());
    };
    Ok(Policy {
        version,
        revision,
        restricted: false,
        collection_sheet_id: None,
        private_columns: serde_json::from_str(&privacy)
            .map_err(|_| AppError::Internal("隐私填写配置无效".into()))?,
        rules: serde_json::from_str(&json)
            .map_err(|_| AppError::Internal("表格保护配置无效".into()))?,
    })
}

async fn save(
    state: &AppState,
    id: &str,
    version: i64,
    rules: Vec<Rule>,
) -> Result<Policy, AppError> {
    let json =
        serde_json::to_string(&rules).map_err(|_| AppError::Internal("无法保存表格保护".into()))?;
    let result = sqlx::query(
        "INSERT INTO spreadsheet_protections(artifact_id, version, rules_json)
         VALUES (?, 1, ?) ON CONFLICT(artifact_id) DO UPDATE
         SET version = version + 1, rules_json = excluded.rules_json WHERE version = ?",
    )
    .bind(id)
    .bind(json)
    .bind(version)
    .execute(&state.pool)
    .await?;
    if result.rows_affected() != 1 {
        return Err(AppError::VersionConflict);
    }
    read(state, id).await
}

/// Owners have unrestricted access. A former exception must not silently return
/// on a later transfer back to an editor, or block the next policy edit.
pub(crate) async fn remove_owner_exception(
    conn: &mut sqlx::SqliteConnection,
    id: &str,
    member: &str,
) -> Result<(), AppError> {
    let Some(raw) = sqlx::query_scalar::<_, String>(
        "SELECT rules_json FROM spreadsheet_protections WHERE artifact_id=?",
    )
    .bind(id)
    .fetch_optional(&mut *conn)
    .await?
    else {
        return Ok(());
    };
    let mut rules: Vec<Rule> =
        serde_json::from_str(&raw).map_err(|_| AppError::Internal("表格保护配置无效".into()))?;
    let mut changed = false;
    for rule in &mut rules {
        changed |= rule.members.remove(member).is_some();
    }
    if changed {
        let json = serde_json::to_string(&rules)
            .map_err(|_| AppError::Internal("无法保存表格保护".into()))?;
        sqlx::query(
            "UPDATE spreadsheet_protections SET version=version+1,rules_json=? WHERE artifact_id=?",
        )
        .bind(json)
        .bind(id)
        .execute(conn)
        .await?;
    }
    Ok(())
}

pub(crate) async fn revoke(
    state: &AppState,
    id: &str,
    member: &str,
    remove: bool,
) -> Result<(), AppError> {
    let mut policy = read(state, id).await?;
    let mut changed = false;
    for rule in &mut policy.rules {
        if remove {
            changed |= rule.members.remove(member).is_some();
        } else if let Some(level) = rule.members.get_mut(member) {
            changed |= *level == Access::Edit;
            *level = Access::View;
        }
    }
    if changed {
        save(state, id, policy.version, policy.rules).await?;
    }
    Ok(())
}

pub async fn put(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(update): Json<Update>,
) -> Result<Json<Policy>, AppError> {
    let _guard = state.write_lock.lock().await;
    authorize(&state, &user, &id, Role::Owner).await?;
    let (_, snapshot) = load_artifact(&state, &user, &id).await?;
    let ArtifactPayload::Spreadsheet(model) = snapshot.payload else {
        return Err(AppError::BadRequest("仅表格支持保护".into()));
    };
    if update.expected_revision != snapshot.revision
        || read(&state, &id).await?.version != update.expected_version
    {
        return Err(AppError::VersionConflict);
    }
    if update.rules.len() > 256 {
        return Err(AppError::BadRequest(
            "每个工作簿最多设置 256 条保护规则".into(),
        ));
    }
    let members = db::list_collaborators(&state.pool, &id).await?;
    for (i, rule) in update.rules.iter().enumerate() {
        if !model.sheets.iter().any(|sheet| sheet.id == rule.sheet_id)
            || rule
                .range
                .is_some_and(|r| r.end_row < r.start_row || r.end_column < r.start_column)
            || rule.default_access == Access::Edit
            || update.rules[..i]
                .iter()
                .any(|r| r.sheet_id == rule.sheet_id && r.range == rule.range)
        {
            return Err(AppError::BadRequest(
                "工作表、保护范围或默认权限无效，或范围重复".into(),
            ));
        }
        for (id, access) in &rule.members {
            if *access == Access::Hidden
                || !members
                    .iter()
                    .any(|m| m.user_id == *id && (*access != Access::Edit || m.role == "editor"))
            {
                return Err(AppError::BadRequest("成员权限不能超过文件分享权限".into()));
            }
        }
    }
    Ok(Json(
        save(&state, &id, update.expected_version, update.rules).await?,
    ))
}

pub async fn get(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Json<Policy>, AppError> {
    let meta = authorize(&state, &user, &id, Role::Viewer).await?;
    if meta.kind != ArtifactKind::Spreadsheet {
        return Err(AppError::BadRequest("仅表格支持保护".into()));
    }
    let role = effective_role(&state, &user, &meta).await?;
    let mut policy = read(&state, &id).await?;
    if role != Role::Owner {
        policy.resolve(&user.id, role);
        // Masking strips pivot definitions and may remove merge geometry. Return the
        // same effective rectangles used by reads and writes, including cross-sheet
        // outputs when an entire source sheet or a private column is hidden.
        if policy.hidden()
            || policy
                .rules
                .iter()
                .any(|rule| rule.range.is_some() && rule.default_access < Access::Edit)
        {
            let (_, snapshot) = load_canonical_artifact(&state, &user, &id).await?;
            let ArtifactPayload::Spreadsheet(model) = snapshot.payload else {
                return Err(AppError::BadRequest("仅表格支持保护".into()));
            };
            policy = policy.include_merges(&model);
        }
    }
    policy.collection_sheet_id = crate::collection::result_sheet(&state, &id).await?;
    Ok(Json(policy))
}

pub(crate) async fn restrictions(
    state: &AppState,
    user: &CurrentUser,
    meta: &ArtifactMeta,
) -> Result<Policy, AppError> {
    if meta.kind != ArtifactKind::Spreadsheet {
        return Ok(Policy::default());
    }
    let mut policy = read(state, &meta.id).await?;
    if user.id == meta.owner_id {
        policy.rules.clear();
    } else {
        if policy.protected() && policy.revision != meta.version {
            return Err(AppError::VersionConflict);
        }
        policy.resolve(&user.id, effective_role(state, user, meta).await?);
    }
    Ok(policy)
}

pub(crate) async fn require_full_view(
    state: &AppState,
    user: &CurrentUser,
    meta: &ArtifactMeta,
) -> Result<(), AppError> {
    if restrictions(state, user, meta).await?.hidden() {
        return Err(AppError::Forbidden);
    }
    Ok(())
}

fn point(row: u32, column: u32) -> GridRange {
    GridRange {
        start_row: row,
        end_row: row,
        start_column: column,
        end_column: column,
    }
}
fn overlaps(a: GridRange, b: GridRange) -> bool {
    a.start_row <= b.end_row
        && b.start_row <= a.end_row
        && a.start_column <= b.end_column
        && b.start_column <= a.end_column
}
impl Policy {
    // Non-owners receive only their effective levels, never the other grants.
    fn resolve(&mut self, user: &str, role: Role) {
        self.resolve_privacy(user);
        for rule in &mut self.rules {
            rule.default_access = rule
                .members
                .get(user)
                .copied()
                .unwrap_or(rule.default_access)
                .min(if role == Role::Viewer {
                    Access::View
                } else {
                    Access::Edit
                });
            rule.members.clear();
        }
    }
    pub(crate) fn hidden(&self) -> bool {
        self.restricted
            || self
                .rules
                .iter()
                .any(|r| r.default_access == Access::Hidden)
    }
    pub(crate) fn protected(&self) -> bool {
        self.has_private() || !self.rules.is_empty()
    }
    fn allows(&self, sheet: &str, range: Option<GridRange>, required: Access) -> bool {
        self.privacy_allows(sheet, range)
            && !self.rules.iter().any(|r| {
                r.sheet_id == sheet
                    && r.default_access < required
                    && r.range.zip(range).is_none_or(|(a, b)| overlaps(a, b))
            })
    }
    pub(crate) fn can_view_range(&self, sheet: &str, range: GridRange) -> bool {
        self.allows(sheet, Some(range), Access::View)
    }
    pub(crate) fn can_edit_range(&self, sheet: &str, range: GridRange) -> bool {
        self.allows(sheet, Some(range), Access::Edit)
    }
    // Apply the strictest access of a merged rectangle to its anchor and
    // covered cells. Only the per-request, resolved policy is expanded.
    pub(crate) fn include_merges(mut self, model: &SpreadsheetModel) -> Self {
        if !self.protected() {
            return self;
        }
        self.extend_merged_rules(model);
        if self.hidden() {
            // Materialized values may depend on hidden cells on any worksheet.
            for sheet in &model.sheets {
                for p in &sheet.metadata.pivots {
                    self.rules.push(Rule {
                        sheet_id: sheet.id.clone(),
                        range: Some(p.output),
                        default_access: Access::Hidden,
                        members: BTreeMap::new(),
                    });
                }
            }
        }
        self
    }
    fn extend_merged_rules(&mut self, model: &SpreadsheetModel) {
        let mut extra = Vec::new();
        for sheet in &model.sheets {
            for &range in &sheet.metadata.merged_ranges {
                let Some(access) = self
                    .rules
                    .iter()
                    .filter(|rule| {
                        rule.sheet_id == sheet.id && rule.range.is_some_and(|r| overlaps(r, range))
                    })
                    .map(|rule| rule.default_access)
                    .min()
                    .filter(|access| *access < Access::Edit)
                else {
                    continue;
                };
                if self.rules.iter().any(|rule| {
                    rule.sheet_id == sheet.id
                        && rule.default_access <= access
                        && rule.range.is_none_or(|r| {
                            r.start_row <= range.start_row
                                && r.end_row >= range.end_row
                                && r.start_column <= range.start_column
                                && r.end_column >= range.end_column
                        })
                }) {
                    continue;
                }
                extra.push(Rule {
                    sheet_id: sheet.id.clone(),
                    range: Some(range),
                    default_access: access,
                    members: BTreeMap::new(),
                });
            }
        }
        self.rules.extend(extra);
    }
    fn link_visible(&self, attrs: &serde_json::Map<String, serde_json::Value>) -> bool {
        attrs.get(oo_schema::CELL_INTERNAL_LINK).is_none_or(|raw| {
            serde_json::from_value::<oo_schema::SheetLink>(raw.clone())
                .is_ok_and(|link| self.can_view_range(&link.sheet_id, link.range))
        })
    }
    pub(crate) fn mask(&self, model: &mut SpreadsheetModel) {
        if !self.hidden() {
            return;
        }
        model.metadata.named_ranges.clear();
        for sheet in &mut model.sheets {
            sheet.cells.retain(|c| {
                self.attributed(&sheet.id, c)
                    && self.allows(&sheet.id, Some(point(c.row, c.column)), Access::View)
            });
            // Cached results may reference a hidden cell on any worksheet.
            for c in &mut sheet.cells {
                if c.formula.is_some() {
                    c.value = None;
                    c.attrs.clear();
                } else if !self.link_visible(&c.attrs) {
                    c.attrs.remove(oo_schema::CELL_INTERNAL_LINK);
                    c.attrs.remove(oo_schema::CELL_LINK_TOOLTIP);
                }
            }
            // A saved filter or group may disclose values outside this projection.
            sheet.metadata.smart_table = None;
            sheet.metadata.pivots.clear();
            sheet.metadata.media.clear();
            if !self.allows(&sheet.id, None, Access::View) {
                sheet.metadata = Default::default();
            }
        }
    }
    pub(crate) fn check(&self, commands: &[SpreadsheetCommand]) -> Result<(), AppError> {
        use SpreadsheetCommand::*;
        if !self.protected() {
            return Ok(());
        }
        for command in commands {
            if self.has_private() {
                self.check_private(command)?;
            }
            let allowed = match command {
                SetCellInternalLink {
                    sheet_id,
                    row,
                    column,
                    target,
                    ..
                } => {
                    self.can_edit_range(sheet_id, point(*row, *column))
                        && self.can_view_range(&target.sheet_id, target.range)
                }
                SetCell {
                    sheet_id,
                    row,
                    column,
                    attrs,
                    ..
                } => {
                    self.can_edit_range(sheet_id, point(*row, *column)) && self.link_visible(attrs)
                }
                ClearCell {
                    sheet_id,
                    row,
                    column,
                }
                | SetCellLink {
                    sheet_id,
                    row,
                    column,
                    ..
                }
                | SetCellStyle {
                    sheet_id,
                    row,
                    column,
                    ..
                } => self.allows(sheet_id, Some(point(*row, *column)), Access::Edit),
                FormatRange {
                    sheet_id, range, ..
                }
                | ClearRange {
                    sheet_id, range, ..
                }
                | ReplaceRange {
                    sheet_id, range, ..
                }
                | SortRange {
                    sheet_id, range, ..
                }
                | MergeCells { sheet_id, range }
                | UnmergeCells { sheet_id, range } => {
                    self.allows(sheet_id, Some(*range), Access::Edit)
                }
                PasteRange {
                    sheet_id,
                    start_row,
                    start_column,
                    row_count,
                    column_count,
                    cells,
                    ..
                } => {
                    let range = GridRange {
                        start_row: *start_row,
                        start_column: *start_column,
                        end_row: start_row.saturating_add(row_count.saturating_sub(1)),
                        end_column: start_column.saturating_add(column_count.saturating_sub(1)),
                    };
                    self.allows(sheet_id, Some(range), Access::Edit)
                        && cells.iter().all(|c| self.link_visible(&c.attrs))
                }
                FillRange {
                    source_sheet_id,
                    source_range,
                    destination_sheet_id,
                    destination_range,
                    mode,
                } => {
                    // A value-only fill can turn a cached formula result into a literal.
                    !(self.hidden() && *mode == SpreadsheetPasteMode::Values)
                        && self.allows(source_sheet_id, Some(*source_range), Access::View)
                        && self.allows(destination_sheet_id, Some(*destination_range), Access::Edit)
                }
                // Structural edits can move protected coordinates or rewrite formulas across sheets.
                SetSheetMetadata { .. }
                | UpsertPivot { .. }
                | DetachPivot { .. }
                | UpsertMedia { .. }
                | DeleteMedia { .. }
                | ShiftCells { .. }
                | InsertRows { .. }
                | DeleteRows { .. }
                | InsertColumns { .. }
                | DeleteColumns { .. }
                | DeleteSheet { .. }
                | RenameSheet { .. }
                | SetCalculationMode { .. } => false,
                CreateSheet { id, .. } => !self.rules.iter().any(|r| r.sheet_id == *id),
                SetRowLayout { sheet_id, .. }
                | UpsertChart { sheet_id, .. }
                | DeleteChart { sheet_id, .. }
                | SetFreezePane { sheet_id, .. }
                | SetAutoFilter { sheet_id, .. }
                | UpsertFilterColumn { sheet_id, .. }
                | ClearFilterColumn { sheet_id, .. }
                | SetRowDimensions { sheet_id, .. }
                | SetColumnDimensions { sheet_id, .. }
                | UpsertConditionalFormat { sheet_id, .. }
                | DeleteConditionalFormat { sheet_id, .. }
                | UpsertDataValidation { sheet_id, .. }
                | DeleteDataValidation { sheet_id, .. } => {
                    self.allows(sheet_id, None, Access::Edit)
                }
            };
            if !allowed {
                return Err(AppError::Forbidden);
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;
    fn masked_policy() -> Policy {
        let mut policy = Policy {
            version: 1,
            rules: vec![Rule {
                sheet_id: "private".into(),
                range: Some(point(0, 0)),
                default_access: Access::Hidden,
                members: BTreeMap::from([("writer".into(), Access::Edit)]),
            }],
            ..Default::default()
        };
        policy.resolve("other", Role::Editor);
        policy
    }
    #[test]
    fn hidden_sources_mask_pivot_results_and_filters_and_block_refresh() {
        let mut model:SpreadsheetModel=serde_json::from_value(json!({"sheets":[
            {"id":"private","name":"Private","cells":[{"row":0,"column":0,"value":"secret"}]},
            {"id":"other","name":"Other","metadata":{"pivots":[{"id":"p","source":{"sheetId":"private","range":{"startRow":0,"endRow":1,"startColumn":0,"endColumn":1}},
            "fields":{"rowField":0,"valueField":1,"filterField":0,"filterValue":"secret","aggregation":"sum"},
            "output":{"startRow":0,"endRow":2,"startColumn":0,"endColumn":1}}]},
            "cells":[{"row":1,"column":1,"value":"secret"},{"row":3,"column":0,"value":"public"}]}
        ]})).unwrap();
        let policy = masked_policy().include_merges(&model);
        assert!(!policy.can_view_range("other", point(1, 1)));
        assert!(!policy.can_edit_range("other", point(2, 1)));
        assert!(policy.can_edit_range("other", point(3, 0)));
        let p = &model.sheets[1].metadata.pivots[0];
        assert!(policy
            .check(&[SpreadsheetCommand::UpsertPivot {
                sheet_id: "other".into(),
                pivot_id: p.id.clone(),
                source: p.source.clone(),
                fields: p.fields.clone(),
                row: 0,
                column: 0
            }])
            .is_err());
        policy.mask(&mut model);
        let raw = serde_json::to_string(&model).unwrap();
        assert!(!raw.contains("secret"));
        assert!(raw.contains("public"));
    }
    #[test]
    fn effective_merge_rules_keep_only_the_most_restrictive_access_without_grants() {
        let model: SpreadsheetModel = serde_json::from_value(json!({"sheets":[
            {"id":"private","name":"Private","metadata":{"mergedRanges":[
                {"startRow":0,"endRow":0,"startColumn":0,"endColumn":2}
            ]},"cells":[]}
        ]}))
        .unwrap();
        let mut policy = masked_policy();
        policy.rules[0].range = Some(point(0, 1));
        policy.rules.push(Rule {
            sheet_id: "private".into(),
            range: Some(point(0, 2)),
            default_access: Access::View,
            members: BTreeMap::new(),
        });
        policy.extend_merged_rules(&model);
        assert_eq!(policy.rules.len(), 3);
        assert_eq!(policy.version, 1);
        for column in 0..3 {
            assert!(!policy.can_view_range("private", point(0, column)));
        }
        assert!(policy.can_edit_range("private", point(1, 0)));
        assert!(policy.rules.iter().all(|r| r.members.is_empty()));
        policy.extend_merged_rules(&model);
        assert_eq!(policy.rules.len(), 3);
        let mut view = masked_policy();
        view.rules[0].default_access = Access::View;
        view.extend_merged_rules(&model);
        assert!(view.can_view_range("private", point(0, 2)));
        assert!(!view.can_edit_range("private", point(0, 2)));
    }
    #[test]
    fn internal_links_respect_partial_protection_of_merged_destinations() {
        let mut model:SpreadsheetModel=serde_json::from_value(json!({"sheets":[
            {"id":"private","name":"Private","metadata":{"mergedRanges":[{"startRow":0,"endRow":0,"startColumn":0,"endColumn":1}]},"cells":[{"row":0,"column":0,"value":"secret"}]},
            {"id":"other","name":"Other","cells":[{"row":1,"column":1,"value":"目录","attrs":{"linkTooltip":"受限明细","internalLink":{"sheetId":"private","range":point(0,0)}}}]}
        ]})).unwrap();
        let mut policy = masked_policy();
        policy.rules[0].range = Some(point(0, 1));
        let policy = policy.include_merges(&model);
        let command = SpreadsheetCommand::SetCellInternalLink {
            sheet_id: "other".into(),
            row: 1,
            column: 1,
            target: model.sheets[1].cells[0].internal_link().unwrap(),
            tooltip: None,
            text: None,
        };
        assert!(policy.check(&[command]).is_err());
        policy.mask(&mut model);
        assert!(model.sheets[0].cells.is_empty());
        assert!(model.sheets[1].cells[0].internal_link().is_none());
        assert!(!model.sheets[1].cells[0]
            .attrs
            .contains_key(oo_schema::CELL_LINK_TOOLTIP));
        assert_eq!(model.sheets[1].cells[0].value, Some(json!("目录")));
    }
    #[test]
    fn mask_drops_hidden_cells_and_cross_sheet_cached_results() {
        let mut model:SpreadsheetModel=serde_json::from_value(json!({"sheets":[
            {"id":"private","name":"Private","cells":[{"row":0,"column":0,"value":"secret"},{"row":0,"column":1,"value":"public"}]},
            {"id":"other","name":"Other","cells":[{"row":1,"column":1,"formula":"=Private!A1","value":"secret","attrs":{"cached":"secret"}}]}
        ]})).unwrap();
        let policy = masked_policy();
        policy.mask(&mut model);
        let data = serde_json::to_string(&model).unwrap();
        assert!(!data.contains("secret"));
        assert!(data.contains("public"));
        assert!(policy.rules[0].members.is_empty());
        assert!(policy
            .check(&[SpreadsheetCommand::FillRange {
                source_sheet_id: "other".into(),
                source_range: point(1, 1),
                destination_sheet_id: "other".into(),
                destination_range: point(2, 1),
                mode: SpreadsheetPasteMode::Values
            }])
            .is_err());
    }

    #[test]
    fn paste_checks_far_corner_and_fill_checks_both_ranges() {
        let mut policy = masked_policy();
        policy.rules[0].range = Some(point(1, 1));
        let paste = |rows| SpreadsheetCommand::PasteRange {
            sheet_id: "private".into(),
            start_row: 0,
            start_column: 0,
            row_count: rows,
            column_count: 2,
            cells: vec![],
            mode: SpreadsheetPasteMode::All,
            cut_id: None,
            source_origin: None,
        };
        assert!(policy.check(&[paste(1)]).is_ok());
        assert!(policy.check(&[paste(1), paste(2)]).is_err());
        let fill = |src, dst| SpreadsheetCommand::FillRange {
            source_sheet_id: "private".into(),
            source_range: point(src, 1),
            destination_sheet_id: "private".into(),
            destination_range: point(dst, 1),
            mode: SpreadsheetPasteMode::All,
        };
        assert!(policy.check(&[fill(1, 0)]).is_err());
        assert!(policy.check(&[fill(0, 1)]).is_err());
        policy.rules[0].default_access = Access::View;
        assert!(policy.check(&[fill(1, 0)]).is_ok());
        assert!(policy.check(&[fill(0, 1)]).is_err());
    }
}
