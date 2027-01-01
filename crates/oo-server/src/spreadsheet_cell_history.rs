//! Fixed-address input history, derived only from validated, committed snapshots.
//! Formatting, stored formula results, links and adjacent cells are not returned.
use crate::{
    artifact_routes::{authorize, Role},
    auth::CurrentUser,
    db::{self, ArtifactMeta, ArtifactSnapshot},
    document_support::{
        read_registered_snapshot, revision_action, revision_author, RevisionAction,
    },
    error::AppError,
    spreadsheet_protection::require_full_view,
    AppState,
};
use axum::{
    extract::{Path, Query, State},
    Json,
};
use chrono::{DateTime, Utc};
use oo_schema::{ArtifactKind, ArtifactPayload};
use serde::{Deserialize, Serialize};
use serde_json::Value;

const PAGE: i64 = 20;
const READ_BUDGET: i64 = 12 * 1024 * 1024;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Target {
    sheet_id: String,
    row: u32,
    column: u32,
    expected_revision: i64,
    through: Option<i64>,
}

#[derive(PartialEq, Clone, Serialize)]
#[serde(tag = "type", content = "value", rename_all = "camelCase")]
enum Input {
    Blank,
    Literal(Value),
    Formula(String),
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Change {
    version: i64,
    author_id: Option<String>,
    created_at: DateTime<Utc>,
    action: RevisionAction,
    before: Option<Input>,
    after: Input,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Page {
    revision: i64,
    next_through: Option<i64>,
    changes: Vec<Change>,
}

async fn check_access(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    revision: i64,
) -> Result<ArtifactMeta, AppError> {
    let meta = authorize(state, user, id, Role::Editor).await?;
    if meta.kind != ArtifactKind::Spreadsheet {
        return Err(AppError::BadRequest("仅在线表格支持单元格编辑记录".into()));
    }
    require_full_view(state, user, &meta).await?;
    if meta.version != revision {
        return Err(AppError::VersionConflict);
    }
    Ok(meta)
}

async fn read_input(
    state: &AppState,
    id: &str,
    snapshot: &ArtifactSnapshot,
    target: &Target,
) -> Result<Option<Input>, AppError> {
    let artifact = read_registered_snapshot(state, id, snapshot)
        .await?
        .artifact;
    let ArtifactPayload::Spreadsheet(book) = artifact.payload else {
        return Err(AppError::Internal("历史版本不是表格".into()));
    };
    let Some(sheet) = book.sheets.iter().find(|s| s.id == target.sheet_id) else {
        return Ok(None);
    };
    let cell = sheet
        .cells
        .iter()
        .find(|c| c.row == target.row && c.column == target.column);
    let formula = cell.and_then(|c| c.formula.as_ref());
    let value = cell.and_then(|c| c.value.as_ref());
    Ok(Some(match (formula, value) {
        (Some(f), _) => Input::Formula(f.clone()),
        (_, Some(v)) if !v.is_null() => Input::Literal(v.clone()),
        _ => Input::Blank,
    }))
}

pub async fn get(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Query(target): Query<Target>,
) -> Result<Json<Page>, AppError> {
    let revision = target.expected_revision;
    let through = target.through.unwrap_or(revision);
    if through < 1
        || through > revision
        || target.sheet_id.is_empty()
        || target.row >= 1_048_576
        || target.column >= 16_384
    {
        return Err(AppError::BadRequest("工作表、版本或单元格地址无效".into()));
    }
    let meta = check_access(&state, &user, &id, revision).await?;
    let window = db::snapshot_window(&state.pool, &id, through, PAGE + 1).await?;
    let Some(head) = window.first().filter(|v| v.version == through) else {
        return Err(AppError::NotFound("历史版本不存在".into()));
    };
    let mut page = Page {
        revision,
        changes: vec![],
        next_through: None,
    };
    let mut after = read_input(&state, &id, head, &target).await?;
    if after.is_none() && through == revision {
        return Err(AppError::NotFound("工作表不存在".into()));
    }
    let mut budget = READ_BUDGET;
    for (i, newer) in window.iter().enumerate() {
        // Overlap the last snapshot with the next page. Always compare at
        // least one pair, even when a single workbook exceeds the budget.
        if i > 0 && (i as i64 >= PAGE || budget <= 0) {
            page.next_through = Some(newer.version);
            break;
        }
        let older = window.get(i + 1);
        let previous = if let Some(older) = older {
            let info = db::get_blob_integrity(&state.pool, &older.snapshot_key)
                .await?
                .ok_or_else(|| AppError::Internal("缺少历史版本完整性记录".into()))?;
            if i > 0 && info.size > budget {
                page.next_through = Some(newer.version);
                break;
            }
            budget = budget.saturating_sub(info.size);
            read_input(&state, &id, older, &target).await?
        } else {
            None
        };
        // A gap in retained revisions is not proof of a particular author's edit.
        let adjacent = older.is_some_and(|s| s.version == newer.version - 1);
        if let Some(value) = after {
            let before = if adjacent { previous.as_ref() } else { None };
            if before.map_or(value != Input::Blank, |prior| *prior != value) {
                let known = adjacent || newer.version == 1;
                page.changes.push(Change {
                    version: newer.version,
                    created_at: newer.created_at,
                    action: if known {
                        revision_action(newer.origin.as_deref(), newer.version, newer.restored_from)
                    } else {
                        RevisionAction::Unknown
                    },
                    author_id: if known {
                        revision_author(newer.author_id.clone(), newer.version, &meta.owner_id)
                    } else {
                        None
                    },
                    before: before.cloned(),
                    after: value,
                });
            }
        }
        after = previous;
    }
    // Never hold the global write lock while opening older snapshots.
    let _guard = state.write_lock.lock().await?;
    check_access(&state, &user, &id, revision).await?;
    Ok(Json(page))
}
