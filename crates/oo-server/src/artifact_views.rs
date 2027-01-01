//! Opt-in access statistics. A visit is an explicit client report after the
//! artifact was rendered, never inferred from snapshot/presence/preview reads.
use crate::{
    artifact_routes::{authorize, Role},
    auth::CurrentUser,
    error::AppError,
    AppState,
};
use axum::{
    extract::{Path, Query, State},
    http::StatusCode,
    Json,
};
use chrono::{DateTime, Utc};
use serde::{Deserialize, Serialize};

const PAGE_SIZE: usize = 20;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct Settings {
    enabled: bool,
    expected_version: i64,
}

pub(crate) async fn set_enabled(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(settings): Json<Settings>,
) -> Result<StatusCode, AppError> {
    let _guard = state.write_lock.lock().await?;
    authorize(&state, &user, &id, Role::Owner).await?;
    let applied = if settings.expected_version == 0 {
        sqlx::query(
            "INSERT INTO artifact_view_settings (artifact_id, enabled, version) VALUES (?, ?, 1)
                     ON CONFLICT (artifact_id) DO NOTHING",
        )
        .bind(&id)
        .bind(settings.enabled)
        .execute(&state.pool)
        .await?
    } else {
        sqlx::query(
            "UPDATE artifact_view_settings SET enabled=?, version=version+1
                     WHERE artifact_id=? AND version=?",
        )
        .bind(settings.enabled)
        .bind(&id)
        .bind(settings.expected_version)
        .execute(&state.pool)
        .await?
    };
    if applied.rows_affected() != 1 {
        return Err(AppError::VersionConflict);
    }
    Ok(StatusCode::NO_CONTENT)
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct Visit {
    visit_id: String,
}

pub(crate) async fn record(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(visit): Json<Visit>,
) -> Result<StatusCode, AppError> {
    let token = uuid::Uuid::parse_str(&visit.visit_id)
        .map_err(|_| AppError::BadRequest("浏览标识无效".into()))?;
    let _guard = state.write_lock.lock().await?;
    authorize(&state, &user, &id, Role::Viewer).await?;
    sqlx::query(
        "INSERT INTO artifact_views (artifact_id, viewer_id, visit_id, viewed_at)
         SELECT artifact_id, ?, ?, ? FROM artifact_view_settings
          WHERE artifact_id=? AND enabled=1
         ON CONFLICT (artifact_id, viewer_id, visit_id) DO NOTHING",
    )
    .bind(&user.id)
    .bind(token.to_string())
    .bind(Utc::now())
    .bind(&id)
    .execute(&state.pool)
    .await?;
    Ok(StatusCode::NO_CONTENT)
}

#[derive(Deserialize)]
pub(crate) struct Page {
    before: Option<i64>,
}

#[derive(Serialize, sqlx::FromRow)]
#[serde(rename_all = "camelCase")]
struct Entry {
    id: i64,
    viewer_id: String,
    viewed_at: DateTime<Utc>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct ViewLog {
    enabled: bool,
    version: i64,
    total: i64,
    viewers: i64,
    entries: Vec<Entry>,
    next_cursor: Option<i64>,
}

pub(crate) async fn list(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Query(page): Query<Page>,
) -> Result<Json<ViewLog>, AppError> {
    authorize(&state, &user, &id, Role::Owner).await?;
    let mut tx = state.pool.begin().await?;
    let (enabled, version): (bool, i64) =
        sqlx::query_as("SELECT enabled, version FROM artifact_view_settings WHERE artifact_id=?")
            .bind(&id)
            .fetch_optional(&mut *tx)
            .await?
            .unwrap_or_default();
    let (total, viewers) = sqlx::query_as(
        "SELECT COUNT(*), COUNT(DISTINCT viewer_id) FROM artifact_views WHERE artifact_id=?",
    )
    .bind(&id)
    .fetch_one(&mut *tx)
    .await?;
    let mut entries: Vec<Entry> = sqlx::query_as(
        "SELECT id, viewer_id, viewed_at FROM artifact_views
          WHERE artifact_id=? AND id<? ORDER BY id DESC LIMIT ?",
    )
    .bind(&id)
    .bind(page.before.unwrap_or(i64::MAX))
    .bind(PAGE_SIZE as i64 + 1)
    .fetch_all(&mut *tx)
    .await?;
    tx.commit().await?;
    let next_cursor = (entries.len() > PAGE_SIZE).then(|| entries[PAGE_SIZE - 1].id);
    entries.truncate(PAGE_SIZE);
    Ok(Json(ViewLog {
        enabled,
        version,
        total,
        viewers,
        entries,
        next_cursor,
    }))
}

pub(crate) async fn clear(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<StatusCode, AppError> {
    let _guard = state.write_lock.lock().await?;
    authorize(&state, &user, &id, Role::Owner).await?;
    sqlx::query("DELETE FROM artifact_views WHERE artifact_id=?")
        .bind(&id)
        .execute(&state.pool)
        .await?;
    Ok(StatusCode::NO_CONTENT)
}
