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
mod validation;
use privacy::PrivateColumn;
pub(crate) use privacy::WriterUpdate;
pub use privacy::{preview, toggle};

#[derive(Clone, Copy, Serialize, Deserialize, PartialEq, Eq, PartialOrd, Ord)]
#[serde(rename_all = "lowercase")]
enum Access {
    Hidden,
    View,
    Edit,
}

const MAX_RULES: usize = 256;

#[derive(Clone, Serialize, Deserialize)]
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
    #[serde(rename = "storageEncrypted", skip_serializing_if = "Option::is_none")]
    storage_encrypted: Option<bool>,
    #[serde(rename = "cellWriteMode", skip_serializing_if = "Option::is_none")]
    cell_write_mode: Option<&'static str>,
    #[serde(skip)]
    restricted: bool,
    #[serde(skip)]
    revision: i64,
    #[serde(skip)]
    security_version: i64,
    #[serde(skip)]
    resolved_role: Option<Role>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Update {
    expected_version: i64,
    expected_revision: u64,
    rules: Vec<Rule>,
}

pub(crate) async fn read(state: &AppState, id: &str) -> Result<Policy, AppError> {
    let row: Option<(i64, String, String, i64, i64)> = sqlx::query_as(
        "SELECT COALESCE(p.version,0), COALESCE(p.rules_json,'[]'), COALESCE(p.privacy_json,'[]'),
                a.version, COALESCE(s.version,0)
         FROM artifacts a LEFT JOIN spreadsheet_protections p ON a.id=p.artifact_id
         LEFT JOIN artifact_security s ON a.id=s.artifact_id WHERE a.id = ?",
    )
    .bind(id)
    .fetch_optional(&state.pool)
    .await?;
    let Some((version, json, privacy, revision, security_version)) = row else {
        return Ok(Policy::default());
    };
    let mut private_columns: Vec<PrivateColumn> = serde_json::from_str(&privacy)
        .map_err(|_| AppError::Internal("隐私填写配置无效".into()))?;
    if !private_columns.iter().all(PrivateColumn::valid_inputs) {
        return Err(AppError::Internal("可填写列配置无效".into()));
    }
    privacy::resolve_receipts(state, id, &mut private_columns).await?;
    Ok(Policy {
        version,
        revision,
        security_version,
        resolved_role: None,
        restricted: false,
        collection_sheet_id: None,
        storage_encrypted: None,
        cell_write_mode: None,
        private_columns,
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
    if policy.revoke_assignments(member) {
        let rules = serde_json::to_string(&policy.rules)
            .map_err(|_| AppError::Internal("无法保存表格保护".into()))?;
        let result = sqlx::query(
            "UPDATE spreadsheet_protections SET version=version+1,rules_json=?,privacy_json=? WHERE artifact_id=? AND version=?",
        )
        .bind(rules).bind(privacy::encode(&policy.private_columns)?).bind(id).bind(policy.version)
        .execute(&state.pool).await?;
        if result.rows_affected() != 1 {
            return Err(AppError::VersionConflict);
        }
    } else if changed {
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
    let _guard = state.write_lock.lock().await?;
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
    if update.rules.len() > MAX_RULES {
        return Err(AppError::BadRequest(
            "每个工作簿最多设置 256 条保护规则".into(),
        ));
    }
    let members = db::list_collaborators(&state.pool, &id).await?;
    for (i, rule) in update.rules.iter().enumerate() {
        if !model.sheets.iter().any(|sheet| sheet.id == rule.sheet_id)
            || rule.range.is_some_and(|r| {
                r.end_row < r.start_row
                    || r.end_column < r.start_column
                    || r.end_row >= 1_048_576
                    || r.end_column >= 16_384
            })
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
    if role == Role::Editor {
        policy.cell_write_mode = Some("ss-cell-v1");
    }
    policy.collection_sheet_id = crate::collection::result_sheet(&state, &id).await?;
    if role == Role::Owner {
        policy.expose_rosters();
        policy.storage_encrypted = Some(crate::storage_cipher::enabled());
    }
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
    read(state, &meta.id)
        .await?
        .for_head(state, user, meta)
        .await?
        .ok_or(AppError::VersionConflict)
}

impl Policy {
    // None means only that this protected file advanced while its snapshot
    // was being read. Never project an old workbook with newer row mappings.
    pub(crate) async fn for_head(
        mut self,
        state: &AppState,
        user: &CurrentUser,
        meta: &ArtifactMeta,
    ) -> Result<Option<Self>, AppError> {
        if user.id == meta.owner_id {
            self.rules.clear();
            self.resolved_role = Some(Role::Owner);
        } else {
            let role = effective_role(state, user, meta).await?;
            if self.protected() && self.revision != meta.version {
                if self.revision > meta.version {
                    return Ok(None);
                }
                return Err(AppError::VersionConflict);
            }
            self.resolve(&user.id, role);
        }
        Ok(Some(self))
    }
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
        self.resolved_role = Some(role);
        self.resolve_privacy(user, role);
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
    pub(crate) fn access_scope(&self) -> Option<(i64, i64, Role)> {
        Some((self.version, self.security_version, self.resolved_role?))
    }
    pub(crate) fn workbook_revision(&self) -> i64 {
        self.revision
    }
    pub(crate) fn version(&self) -> i64 {
        self.version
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
        self.privacy_allows(sheet, range, required == Access::Edit)
            && !self.rules.iter().any(|r| {
                r.sheet_id == sheet
                    && r.default_access < required
                    && r.range.zip(range).is_none_or(|(a, b)| overlaps(a, b))
            })
    }
    // Unresolved policy for a candidate who already has file access. The
    // caller passes the entire merge and excludes all private anchors.
    pub(crate) fn mention_visible(
        &self,
        user: &str,
        sheet: &str,
        range: GridRange,
        pivot: bool,
    ) -> bool {
        if pivot && self.has_private() {
            return false;
        }
        !self.rules.iter().any(|rule| {
            rule.members
                .get(user)
                .copied()
                .unwrap_or(rule.default_access)
                == Access::Hidden
                && (pivot
                    || (rule.sheet_id == sheet && rule.range.is_none_or(|r| overlaps(r, range))))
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
            serde_json::from_value::<oo_schema::CellLinkTarget>(raw.clone()).is_ok_and(|link| {
                (link.named_range.is_none() || !self.hidden())
                    && self.can_view_range(&link.sheet_id, link.range)
            })
        })
    }
    // Shared immutable heads can contain many thousands of other users' rows.
    // Filter before cloning. Always run the standard masking pass afterwards
    // so cached values, links and worksheet metadata have the same policy.
    pub(crate) fn projected_copy(&self, model: &SpreadsheetModel) -> SpreadsheetModel {
        if !self.hidden() {
            return model.clone();
        }
        let mut copy = SpreadsheetModel {
            metadata: model.metadata.clone(),
            sheets: model
                .sheets
                .iter()
                .map(|sheet| oo_schema::SheetModel {
                    id: sheet.id.clone(),
                    name: sheet.name.clone(),
                    metadata: sheet.metadata.clone(),
                    cells: sheet
                        .cells
                        .iter()
                        .filter(|c| self.visible_cell(&sheet.id, c, |_, _| false))
                        .cloned()
                        .collect(),
                })
                .collect(),
        };
        self.mask(&mut copy);
        copy
    }

    fn visible_cell(
        &self,
        sheet: &str,
        c: &oo_schema::CellModel,
        pending: impl Fn(&str, &oo_schema::CellModel) -> bool,
    ) -> bool {
        (self.attributed(sheet, c) || pending(sheet, c))
            && self.allows(sheet, Some(point(c.row, c.column)), Access::View)
    }

    pub(crate) fn mask(&self, model: &mut SpreadsheetModel) {
        self.mask_with_pending(model, |_, _| false);
    }

    fn mask_with_pending(
        &self,
        model: &mut SpreadsheetModel,
        pending: impl Fn(&str, &oo_schema::CellModel) -> bool,
    ) {
        if !self.hidden() {
            return;
        }
        model.metadata.named_ranges.clear();
        for sheet in &mut model.sheets {
            sheet
                .cells
                .retain(|c| self.visible_cell(&sheet.id, c, &pending));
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
            // Value lists can cache results of formulas referencing another, hidden sheet.
            sheet.metadata.auto_filter = None;
            sheet.metadata.row_groups.clear();
            sheet.metadata.column_groups.clear();
            sheet.metadata.smart_table = None;
            sheet.metadata.pivots.clear();
            sheet.metadata.media.clear();
            if !self.allows(&sheet.id, None, Access::View) {
                let inputs = self.input_rules(&sheet.id, &sheet.metadata.data_validations);
                sheet.metadata = Default::default();
                sheet.metadata.data_validations = inputs;
                // A blank assigned row may be beyond the default grid.
                sheet.metadata.row_count = self.assigned_extent(&sheet.id);
            }
        }
    }
    pub(crate) fn check(&self, commands: &[SpreadsheetCommand]) -> Result<(), AppError> {
        use SpreadsheetCommand::*;
        if !self.protected() {
            return Ok(());
        }
        // Permission checks and cell attribution refer to one coordinate space.
        // Never accept a cell write in the same batch as a privacy rebase.
        if self.has_private()
            && commands.iter().any(|cmd| {
                matches!(
                    cmd,
                    InsertRows { .. }
                        | DeleteRows { .. }
                        | InsertColumns { .. }
                        | DeleteColumns { .. }
                )
            })
        {
            if self.resolved_role != Some(Role::Owner) {
                return Err(AppError::Forbidden);
            }
            if commands.iter().any(|cmd| {
                !matches!(
                    cmd,
                    InsertRows { .. }
                        | DeleteRows { .. }
                        | InsertColumns { .. }
                        | DeleteColumns { .. }
                        | SetRowDimensions { .. }
                        | SetColumnDimensions { .. }
                )
            }) {
                return Err(AppError::BadRequest(
                    "隐私填写期间请分开提交行列调整和内容修改".into(),
                ));
            }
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
                        && (target.named_range.is_none() || !self.hidden())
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
                    ..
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
                | DeleteSheet { .. }
                | RenameSheet { .. }
                | EditNamedRange { .. }
                | SetCalculationMode { .. } => false,
                InsertRows { .. }
                | DeleteRows { .. }
                | InsertColumns { .. }
                | DeleteColumns { .. } => self.resolved_role == Some(Role::Owner),
                CreateSheet { id, .. } => !self.rules.iter().any(|r| r.sheet_id == *id),
                SetAutoFilter { sheet_id, .. }
                | UpsertFilterColumn { sheet_id, .. }
                | ClearFilterColumn { sheet_id, .. }
                | GroupAxis { sheet_id, .. }
                | UngroupAxis { sheet_id, .. }
                | SetAxisGroupCollapsed { sheet_id, .. }
                | SetOutlineLevel { sheet_id, .. } => {
                    !self.hidden() && self.allows(sheet_id, None, Access::Edit)
                }
                SetColumnLayout { sheet_id, .. }
                | SetRowLayout { sheet_id, .. }
                | UpsertChart { sheet_id, .. }
                | DeleteChart { sheet_id, .. }
                | SetFreezePane { sheet_id, .. }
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
    fn shared_column_layout_requires_sheet_wide_edit_access() {
        let policy = masked_policy();
        let resize = |id: &str| SpreadsheetCommand::SetColumnLayout {
            sheet_id: id.into(),
            columns: vec![oo_schema::SheetColumnLayout {
                column: 2,
                width: Some(120),
                hidden: true,
            }],
        };
        assert!(policy.check(&[resize("public")]).is_ok());
        assert!(matches!(
            policy.check(&[resize("private")]),
            Err(AppError::Forbidden)
        ));
        let mut model: SpreadsheetModel = serde_json::from_value(json!({"sheets":[
            {"id":"private","name":"Private","cells":[],"metadata":{
                "columnLayout":[{"column":2,"width":120,"hidden":true}]
            }}
        ]}))
        .unwrap();
        policy.mask(&mut model);
        assert!(model.sheets[0].metadata.column_layout.is_empty());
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
        let copy = policy.projected_copy(&model);
        assert!(serde_json::to_string(&model).unwrap().contains("secret"));
        policy.mask(&mut model);
        assert_eq!(copy, model);
        let raw = serde_json::to_string(&model).unwrap();
        assert!(!raw.contains("secret"));
        assert!(raw.contains("public"));
    }
    #[test]
    fn restricted_export_removes_native_pivot_caches_and_materialized_results() {
        use std::io::{Cursor, Read};
        let mut model: SpreadsheetModel = serde_json::from_value(json!({"sheets":[
            {"id":"private","name":"Data","cells":[
                {"row":0,"column":0,"value":"地区"},{"row":0,"column":1,"value":"金额"},
                {"row":1,"column":0,"value":"private-member"},{"row":1,"column":1,"value":735129}
            ]},
            {"id":"other","name":"Output","metadata":{"pivots":[{"id":"p",
                "source":{"sheetId":"private","range":{"startRow":0,"endRow":1,"startColumn":0,"endColumn":1}},
                "fields":{"rowField":0,"valueField":1,"aggregation":"sum"},
                "output":{"startRow":0,"endRow":2,"startColumn":0,"endColumn":1}}]},
             "cells":[{"row":0,"column":0,"value":"地区"},{"row":0,"column":1,"value":"金额"},
                {"row":1,"column":0,"value":"private-member"},{"row":1,"column":1,"value":735129},
                {"row":2,"column":0,"value":"总计"},{"row":2,"column":1,"value":735129},
                {"row":3,"column":0,"value":"public-marker"}]}
        ]})).unwrap();
        let package = |book: &SpreadsheetModel| {
            let bytes = oo_xlsx::write_xlsx(book).unwrap();
            let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
            let mut xml = String::new();
            for i in 0..zip.len() {
                zip.by_index(i).unwrap().read_to_string(&mut xml).unwrap();
            }
            xml
        };
        let full = package(&model);
        assert!(full.contains("<pivotCacheRecords") && full.contains("private-member"));
        let mut policy = masked_policy();
        policy.rules[0].range = Some(oo_schema::GridRange {
            start_row: 1,
            end_row: 1,
            start_column: 0,
            end_column: 1,
        });
        policy.include_merges(&model).mask(&mut model);
        let restricted = package(&model);
        assert!(restricted.contains("public-marker"));
        for blocked in [
            "private-member",
            "735129",
            "pivotCache",
            "pivotTable",
            "ab:pivots",
        ] {
            assert!(!restricted.contains(blocked), "{blocked}");
        }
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
    fn masked_names_are_not_exposed_through_visible_links() {
        let mut model: SpreadsheetModel = serde_json::from_value(json!({
            "metadata":{"namedRanges":[{"name":"Salary","sheetId":"other","range":point(1,1)}]},
            "sheets":[
                {"id":"private","name":"Private","cells":[]},
                {"id":"other","name":"Other","cells":[{"row":0,"column":0,"value":"目录",
                    "attrs":{"linkTooltip":"Salary","internalLink":{
                        "sheetId":"other","range":point(1,1),"namedRange":{"name":"Salary"}
                    }}}]}
            ]
        }))
        .unwrap();
        let policy = masked_policy();
        let cell = &model.sheets[1].cells[0];
        assert!(policy.can_view_range("other", point(1, 1)));
        assert!(!policy.link_visible(&cell.attrs));
        assert!(policy
            .check(&[SpreadsheetCommand::SetCellInternalLink {
                sheet_id: "other".into(),
                row: 0,
                column: 0,
                target: cell.internal_link().unwrap(),
                text: None,
                tooltip: None,
            }])
            .is_err());
        policy.mask(&mut model);
        assert!(!serde_json::to_string(&model).unwrap().contains("Salary"));
        assert_eq!(model.sheets[1].cells[0].value, Some(json!("目录")));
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
            {"id":"other","name":"Other","metadata":{"autoFilter":{"range":{"startRow":0,"endRow":3,"startColumn":1,"endColumn":1},
              "columns":[{"column":1,"predicate":{"type":"values","value":["secret"]}}]}},"cells":[{"row":1,"column":1,"formula":"=Private!A1","value":"secret","attrs":{"cached":"secret"}}]}
        ]})).unwrap();
        let policy = masked_policy();
        assert!(model.sheets[1].metadata.auto_filter.is_some());
        assert!(policy
            .check(&[SpreadsheetCommand::SetAutoFilter {
                sheet_id: "other".into(),
                range: None
            }])
            .is_err());
        policy.mask(&mut model);
        let data = serde_json::to_string(&model).unwrap();
        assert!(!data.contains("secret"));
        assert!(data.contains("public"));
        assert!(policy.rules[0].members.is_empty());
        assert!(policy
            .check(&[SpreadsheetCommand::FillRange {
                pattern: Default::default(),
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
            options: Default::default(),
            source_origin: None,
        };
        assert!(policy.check(&[paste(1)]).is_ok());
        assert!(policy.check(&[paste(1), paste(2)]).is_err());
        let fill = |src, dst| SpreadsheetCommand::FillRange {
            pattern: Default::default(),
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
