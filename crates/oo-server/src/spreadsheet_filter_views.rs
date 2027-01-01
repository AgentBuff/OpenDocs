//! Private presets. No account selector in the request and no workbook transaction.
use crate::{
    artifact_routes::load_canonical_artifact,
    auth::CurrentUser,
    error::AppError,
    spreadsheet_protection::{restrictions, CoordinatePlan},
    AppState,
};
use axum::{
    extract::{Path, Query, State},
    Json,
};
use oo_schema::{ArtifactPayload, FilterColumn, FilterPredicate, GridRange, SheetVisibility};
use serde::{Deserialize, Serialize};
use std::collections::HashSet;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Target {
    sheet_id: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Change {
    expected_revision: u64,
    action: Action,
}

#[derive(Deserialize)]
#[serde(tag = "type", rename_all = "camelCase", deny_unknown_fields)]
enum Action {
    Create {
        name: String,
        spec: PersonalSpec,
    },
    Replace {
        name: String,
        version: String,
        spec: PersonalSpec,
    },
    Rename {
        name: String,
        version: String,
        to: String,
    },
    Remove {
        name: String,
        version: String,
    },
}

#[derive(Serialize)]
pub struct Page {
    revision: u64,
    views: Vec<View>,
}

// The optional sort belongs only to a private preset. Existing JSON
// definitions without a sort keep the same shape and semantics.
#[derive(Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct PersonalSpec {
    pub(crate) range: GridRange,
    #[serde(default)]
    pub(crate) columns: Vec<FilterColumn>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub(crate) sort: Option<oo_spreadsheet::PersonalSort>,
}

#[derive(Serialize)]
struct View {
    name: String,
    version: String,
    // A removed filter column must never silently target its neighbour.
    spec: Option<PersonalSpec>,
}

fn validate_name(name: &str) -> Result<(), AppError> {
    if name.is_empty()
        || name.trim() != name
        || name.chars().count() > 60
        || name.chars().any(char::is_control)
    {
        return Err(AppError::BadRequest(
            "请输入 1 至 60 个字符的视图名称，不含首尾空格或换行".into(),
        ));
    }
    Ok(())
}

fn encode(spec: &PersonalSpec) -> Result<String, AppError> {
    let r = spec.range;
    let mut used = HashSet::new();
    let literal = |v: &serde_json::Value| !v.is_array() && !v.is_object();
    if r.start_row >= r.end_row
        || r.end_row >= 1_048_576
        || r.start_column > r.end_column
        || r.end_column >= 16_384
        || (spec.columns.is_empty() && spec.sort.is_none())
        || spec.sort.as_ref().is_some_and(|sort| !sort.valid_for(r))
        || spec.columns.iter().any(|c| {
            !(r.start_column..=r.end_column).contains(&c.column)
                || !used.insert(c.column)
                || match &c.predicate {
                    FilterPredicate::Values(values) => {
                        values.is_empty() || !values.iter().all(literal)
                    }
                    FilterPredicate::Equals(value) | FilterPredicate::NotEquals(value) => {
                        !literal(value)
                    }
                    FilterPredicate::Contains(query)
                    | FilterPredicate::NotContains(query)
                    | FilterPredicate::StartsWith(query)
                    | FilterPredicate::EndsWith(query) => query.trim().is_empty(),
                    FilterPredicate::GreaterThan(n)
                    | FilterPredicate::GreaterThanOrEqual(n)
                    | FilterPredicate::LessThan(n)
                    | FilterPredicate::LessThanOrEqual(n) => !n.is_finite(),
                    FilterPredicate::Between { min, max } => {
                        !min.is_finite() || !max.is_finite() || min > max
                    }
                    FilterPredicate::IsBlank | FilterPredicate::IsNotBlank => false,
                    FilterPredicate::Icon(icon) => icon.as_ref().is_some_and(|i| !i.valid()),
                    FilterPredicate::FillColor(color) | FilterPredicate::FontColor(color) => color
                        .as_deref()
                        .is_some_and(|raw| raw.len() > 96 || raw.chars().any(char::is_control)),
                }
        })
    {
        return Err(AppError::BadRequest(
            "请选择包含表头和数据的区域，并设置有效的筛选条件".into(),
        ));
    }
    let raw =
        serde_json::to_string(spec).map_err(|_| AppError::BadRequest("筛选条件无效".into()))?;
    if raw.len() > 65536 {
        return Err(AppError::BadRequest(
            "筛选条件超过 64 KiB，请减少选项".into(),
        ));
    }
    Ok(raw)
}

pub async fn get(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Query(target): Query<Target>,
) -> Result<Json<Page>, AppError> {
    handle(&state, &user, &id, &target.sheet_id, None).await
}
pub async fn change(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Query(target): Query<Target>,
    Json(change): Json<Change>,
) -> Result<Json<Page>, AppError> {
    handle(&state, &user, &id, &target.sheet_id, Some(change)).await
}

async fn handle(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    sheet: &str,
    change: Option<Change>,
) -> Result<Json<Page>, AppError> {
    // Serialize access changes, named-view edits and the coordinate journal with the same head.
    let _guard = state.write_lock.lock().await?;
    let (meta, snapshot) = load_canonical_artifact(state, user, id).await?;
    let ArtifactPayload::Spreadsheet(model) = snapshot.payload else {
        return Err(AppError::BadRequest("仅在线表格可保存筛选视图".into()));
    };
    crate::artifact_security::require_copy(state, user, &meta).await?;
    let policy = restrictions(state, user, &meta).await?;
    if policy.hidden() || policy.has_private() {
        return Err(AppError::Forbidden);
    }
    if !model
        .sheets
        .iter()
        .any(|s| s.id == sheet && s.metadata.visibility == SheetVisibility::Visible)
    {
        return Err(AppError::NotFound("工作表不可用".into()));
    }
    let revision = snapshot.revision;
    // A deferred name lookup followed by a write cannot wait for a competing
    // SQLite writer to finish. Reserve the write before reading the names.
    let mut tx = if change.is_some() {
        state.pool.begin_with("BEGIN IMMEDIATE").await?
    } else {
        state.pool.begin().await?
    };
    macro_rules! scoped {
        ($q:expr) => {
            $q.bind(id).bind(&user.tenant_id).bind(&user.id).bind(sheet)
        };
    }
    if let Some(Change {
        expected_revision,
        action,
    }) = change
    {
        if expected_revision != revision {
            return Err(AppError::VersionConflict);
        }
        let names:Vec<String>=scoped!(sqlx::query_scalar("SELECT name FROM spreadsheet_filter_views WHERE artifact_id=? AND tenant_id=? AND user_id=? AND sheet_id=?"))
            .fetch_all(&mut *tx).await?;
        let check_new = |name: &str| {
            validate_name(name)?;
            if names.iter().any(|n| n == name) {
                return Err(AppError::VersionConflict);
            }
            Ok(())
        };
        let next = uuid::Uuid::new_v4().to_string();
        let result=match action {
            Action::Create{name,spec}=>{
                check_new(&name)?;
                if names.len()>=20{return Err(AppError::BadRequest("每张工作表最多保存 20 个个人视图".into()))}
                scoped!(sqlx::query("INSERT INTO spreadsheet_filter_views(artifact_id,tenant_id,user_id,sheet_id,name,version,saved_revision,spec_json) VALUES(?,?,?,?,?,?,?,?)"))
                    .bind(name).bind(next).bind(meta.version).bind(encode(&spec)?).execute(&mut *tx).await?
            }
            Action::Replace{name,version,spec}=>{
                scoped!(sqlx::query("UPDATE spreadsheet_filter_views SET version=?5, saved_revision=?6, spec_json=?7 WHERE artifact_id=?1 AND tenant_id=?2 AND user_id=?3 AND sheet_id=?4 AND name=?8 AND version=?9"))
                    .bind(next).bind(meta.version).bind(encode(&spec)?).bind(name).bind(version).execute(&mut *tx).await?
            }
            Action::Rename{name,version,to}=>{
                check_new(&to)?;
                scoped!(sqlx::query("UPDATE spreadsheet_filter_views SET name=?5, version=?6 WHERE artifact_id=?1 AND tenant_id=?2 AND user_id=?3 AND sheet_id=?4 AND name=?7 AND version=?8"))
                    .bind(to).bind(next).bind(name).bind(version).execute(&mut *tx).await?
            }
            Action::Remove{name,version}=>{
                scoped!(sqlx::query("DELETE FROM spreadsheet_filter_views WHERE artifact_id=? AND tenant_id=? AND user_id=? AND sheet_id=? AND name=? AND version=?"))
                    .bind(name).bind(version).execute(&mut *tx).await?
            }
        };
        if result.rows_affected() != 1 {
            return Err(AppError::VersionConflict);
        }
    }
    let rows:Vec<(String,String,i64,String)>=scoped!(sqlx::query_as("SELECT name,version,saved_revision,spec_json FROM spreadsheet_filter_views WHERE artifact_id=? AND tenant_id=? AND user_id=? AND sheet_id=? ORDER BY name"))
        .fetch_all(&mut *tx).await?;
    let mut presets = vec![];
    for (name, version, start, raw) in rows {
        let spec = serde_json::from_str(&raw)
            .map_err(|_| AppError::Internal("无法读取个人筛选条件".into()))?;
        presets.push((
            start,
            View {
                name,
                version,
                spec: Some(spec),
            },
        ));
    }
    if let Some(start) = presets
        .iter()
        .map(|v| v.0)
        .min()
        .filter(|start| *start < meta.version)
    {
        let changes:Vec<(i64,String)>=sqlx::query_as("SELECT version,edits_json FROM spreadsheet_axis_changes WHERE artifact_id=? AND version>? AND version<=? ORDER BY version")
            .bind(id).bind(start).bind(meta.version).fetch_all(&mut *tx).await?;
        CoordinatePlan::map_filters(
            sheet,
            changes,
            presets.iter_mut().map(|(at, v)| (*at, &mut v.spec)),
        )?;
    }
    tx.commit().await?;
    Ok(Json(Page {
        revision,
        views: presets.into_iter().map(|(_, v)| v).collect(),
    }))
}
