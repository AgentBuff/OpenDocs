//! Private workspace directories. No folder operation writes an artifact snapshot,
//! grants a collaborator access, or deletes the contents of a folder.
use crate::{auth::CurrentUser, error::AppError, AppState};
use axum::{
    extract::{Path, Query, State},
    http::{header, StatusCode},
    response::{IntoResponse, Response},
    Json,
};
use serde::{Deserialize, Serialize};
use sqlx::{Sqlite, SqliteConnection};

#[derive(Serialize, sqlx::FromRow)]
#[serde(rename_all = "camelCase")]
struct Folder {
    id: String,
    parent_id: Option<String>,
    name: String,
    version: i64,
}

#[derive(Serialize, sqlx::FromRow)]
#[serde(rename_all = "camelCase")]
struct Placement {
    artifact_id: String,
    folder_id: String,
}

#[derive(Serialize)]
struct Directory {
    artifacts: Vec<crate::db::ArtifactMeta>,
    folders: Vec<Folder>,
    placements: Vec<Placement>,
}

pub async fn list(State(state): State<AppState>, user: CurrentUser) -> Result<Response, AppError> {
    let mut tx = state.pool.begin().await?;
    // Directory membership and file metadata must describe the same committed state.
    let artifacts = crate::db::list_artifacts(&mut *tx, &user.tenant_id, &user.id).await?;
    let folders = sqlx::query_as(
        "SELECT id, parent_id, name, version FROM artifact_folders WHERE tenant_id = ? AND owner_id = ? ORDER BY name COLLATE NOCASE, id",
    ).bind(&user.tenant_id).bind(&user.id).fetch_all(&mut *tx).await?;
    let placements = sqlx::query_as(
        "SELECT l.artifact_id, l.folder_id FROM artifact_locations l
         JOIN artifacts a ON a.id = l.artifact_id JOIN artifact_folders f ON f.id = l.folder_id
         WHERE a.tenant_id = ? AND a.owner_id = ? AND f.tenant_id = a.tenant_id AND f.owner_id = a.owner_id ORDER BY l.artifact_id",
    )
    .bind(&user.tenant_id)
    .bind(&user.id)
    .fetch_all(&mut *tx)
    .await?;
    tx.commit().await?;
    Ok((
        [(header::CACHE_CONTROL, "private, no-store")],
        Json(Directory {
            artifacts,
            folders,
            placements,
        }),
    )
        .into_response())
}

fn missing() -> AppError {
    AppError::NotFound("文件夹不存在或无权访问".into())
}

pub(crate) fn validate_name(input: &str) -> Result<&str, AppError> {
    let name = input.trim();
    if matches!(name, "" | "." | "..")
        || name.chars().count() > 128
        || name
            .chars()
            .any(|c| c.is_control() || matches!(c, '/' | '\\'))
    {
        return Err(AppError::BadRequest(
            "请输入 1 至 128 个字符的文件夹名称，不能包含路径分隔符或控制字符".into(),
        ));
    }
    Ok(name)
}

pub(crate) fn folder_error(error: sqlx::Error) -> AppError {
    if error
        .as_database_error()
        .is_some_and(|e| e.is_unique_violation())
    {
        return AppError::BadRequest("目标位置已有同名文件夹，请先重命名".into());
    }
    error.into()
}

async fn get(
    conn: &mut SqliteConnection,
    owner: &CurrentUser,
    id: &str,
) -> Result<Folder, AppError> {
    sqlx::query_as(
        "SELECT id, parent_id, name, version FROM artifact_folders WHERE tenant_id = ? AND owner_id = ? AND id = ?",
    )
    .bind(&owner.tenant_id)
    .bind(&owner.id)
    .bind(id)
    .fetch_optional(conn)
    .await?
    .ok_or_else(missing)
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Create {
    parent_id: Option<String>,
    name: String,
}

pub async fn create(
    State(state): State<AppState>,
    user: CurrentUser,
    Json(input): Json<Create>,
) -> Result<Response, AppError> {
    let name = validate_name(&input.name)?;
    let mut tx = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    if let Some(parent) = &input.parent_id {
        get(&mut tx, &user, parent).await?;
    }
    let folder: Folder = sqlx::query_as("INSERT INTO artifact_folders (id, tenant_id, owner_id, parent_id, name) VALUES (?, ?, ?, ?, ?) RETURNING id, parent_id, name, version")
        .bind(uuid::Uuid::new_v4().to_string()).bind(user.tenant_id).bind(user.id).bind(input.parent_id).bind(name)
        .fetch_one(&mut *tx).await.map_err(folder_error)?;
    tx.commit().await?;
    Ok((StatusCode::CREATED, Json(folder)).into_response())
}

#[derive(Deserialize)]
#[serde(
    tag = "op",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
pub enum Edit {
    Rename {
        version: i64,
        name: String,
    },
    Move {
        version: i64,
        #[serde(deserialize_with = "Option::deserialize")]
        parent_id: Option<String>,
    },
}

pub async fn edit(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(edit): Json<Edit>,
) -> Result<StatusCode, AppError> {
    // Serialize the ancestor walk with the write, including moves from another session.
    let mut tx = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    let current = get(&mut tx, &user, &id).await?;
    let (version, name, parent) = match edit {
        Edit::Rename { version, name } => {
            (version, validate_name(&name)?.to_owned(), current.parent_id)
        }
        Edit::Move { version, parent_id } => {
            let mut cursor = parent_id.clone();
            while let Some(next) = cursor {
                if next == id {
                    return Err(AppError::BadRequest("不能移入自身或子文件夹".into()));
                }
                cursor = get(&mut tx, &user, &next).await?.parent_id;
            }
            (version, current.name, parent_id)
        }
    };
    if version != current.version {
        return Err(AppError::VersionConflict);
    }
    sqlx::query(
        "UPDATE artifact_folders SET name = ?, parent_id = ?, version = version + 1 WHERE id = ?",
    )
    .bind(name)
    .bind(parent)
    .bind(id)
    .execute(&mut *tx)
    .await
    .map_err(folder_error)?;
    tx.commit().await?;
    Ok(StatusCode::NO_CONTENT)
}

#[derive(Deserialize)]
pub struct Expected {
    version: i64,
}

pub async fn remove(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Query(expected): Query<Expected>,
) -> Result<StatusCode, AppError> {
    let mut tx = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    let current = get(&mut tx, &user, &id).await?;
    if expected.version != current.version {
        return Err(AppError::VersionConflict);
    }
    // Dissolve the container. A sibling-name collision rolls back the entire operation.
    if let Some(parent) = &current.parent_id {
        sqlx::query("UPDATE artifact_locations SET folder_id = ? WHERE folder_id = ?")
            .bind(parent)
            .bind(&id)
            .execute(&mut *tx)
            .await?;
    } else {
        sqlx::query("DELETE FROM artifact_locations WHERE folder_id = ?")
            .bind(&id)
            .execute(&mut *tx)
            .await?;
    }
    sqlx::query("DELETE FROM artifact_folders WHERE id = ?")
        .bind(&id)
        .execute(&mut *tx)
        .await?;
    sqlx::query("UPDATE artifact_folders SET parent_id = ?, version = version + 1 WHERE parent_id = ? AND owner_id = ? AND tenant_id = ?")
        .bind(current.parent_id).bind(id).bind(user.id).bind(user.tenant_id).execute(&mut *tx).await.map_err(folder_error)?;
    tx.commit().await?;
    Ok(StatusCode::NO_CONTENT)
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub struct MoveFile {
    #[serde(deserialize_with = "Option::deserialize")]
    from: Option<String>,
    #[serde(deserialize_with = "Option::deserialize")]
    to: Option<String>,
}

pub(crate) async fn place(
    tx: &mut sqlx::Transaction<'_, Sqlite>,
    owner: &CurrentUser,
    artifact: &str,
    folder: &str,
) -> Result<(), AppError> {
    get(tx, owner, folder).await?;
    sqlx::query("INSERT INTO artifact_locations (artifact_id, folder_id) VALUES (?, ?) ON CONFLICT(artifact_id) DO UPDATE SET folder_id = excluded.folder_id")
        .bind(artifact).bind(folder).execute(&mut **tx).await?;
    Ok(())
}

pub async fn move_file(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(input): Json<MoveFile>,
) -> Result<StatusCode, AppError> {
    let mut tx = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    let location: Option<String> = sqlx::query_scalar("SELECT l.folder_id FROM artifacts a LEFT JOIN artifact_locations l ON l.artifact_id = a.id WHERE a.id = ? AND a.tenant_id = ? AND a.owner_id = ?")
        .bind(&id).bind(&user.tenant_id).bind(&user.id).fetch_optional(&mut *tx).await?.ok_or_else(|| AppError::NotFound("文件不存在或无权移动".into()))?;
    if location != input.from {
        return Err(AppError::VersionConflict);
    }
    if let Some(target) = input.to {
        place(&mut tx, &user, &id, &target).await?;
    } else {
        sqlx::query("DELETE FROM artifact_locations WHERE artifact_id = ?")
            .bind(id)
            .execute(&mut *tx)
            .await?;
    }
    tx.commit().await?;
    Ok(StatusCode::NO_CONTENT)
}
