//! Shared workspaces are collaboration metadata. A space owns references, never
//! the underlying artifacts. All content access goes through effective_role.
use crate::{artifact_folders::validate_name, auth::CurrentUser, error::AppError, AppState};
use axum::{
    extract::{Path, State},
    http::{header, StatusCode},
    response::{IntoResponse, Response},
    Json,
};
use serde::{Deserialize, Serialize};
use sqlx::{FromRow, SqliteConnection};
use uuid::Uuid;

#[derive(Serialize, FromRow)]
#[serde(rename_all = "camelCase")]
struct Space {
    id: String,
    name: String,
    owner_id: String,
    watermark: bool,
    version: i64,
    role: String,
}
#[derive(Serialize, FromRow)]
#[serde(rename_all = "camelCase")]
struct Member {
    space_id: String,
    user_id: String,
    role: String,
}
#[derive(Serialize, FromRow)]
#[serde(rename_all = "camelCase")]
struct Folder {
    space_id: String,
    id: String,
    parent_id: Option<String>,
    name: String,
    read_only: bool,
    locked: bool,
}
#[derive(Serialize, FromRow)]
#[serde(rename_all = "camelCase")]
struct File {
    space_id: String,
    folder_id: Option<String>,
    id: String,
    title: String,
    kind: String,
    owner_id: String,
    role: String,
    updated_at: String,
}
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Listing {
    user_id: String,
    spaces: Vec<Space>,
    members: Vec<Member>,
    folders: Vec<Folder>,
    files: Vec<File>,
}

pub async fn list(State(state): State<AppState>, user: CurrentUser) -> Result<Response, AppError> {
    let mut tx = state.pool.begin().await?;
    let spaces = sqlx::query_as(
        "SELECT s.id,s.name,s.owner_id,s.version,s.watermark,u.role FROM artifact_spaces s
      JOIN artifact_space_users u ON s.id=u.space_id WHERE u.user_id=? AND s.tenant_id=? ORDER BY s.name,s.id",
    )
    .bind(&user.id)
    .bind(&user.tenant_id)
    .fetch_all(&mut *tx)
    .await?;
    let members = sqlx::query_as(
        "SELECT m.space_id,m.user_id,m.role FROM artifact_space_members m
      JOIN artifact_spaces s ON s.id=m.space_id WHERE s.owner_id=? AND s.tenant_id=? ORDER BY m.user_id",
    )
    .bind(&user.id)
    .bind(&user.tenant_id)
    .fetch_all(&mut *tx)
    .await?;
    let folders = sqlx::query_as(
        "SELECT t.* FROM artifact_space_tree t
      JOIN artifact_space_users u ON u.space_id=t.space_id JOIN artifact_spaces s ON s.id=t.space_id WHERE u.user_id=? AND s.tenant_id=? ORDER BY t.name,t.id",
    )
    .bind(&user.id)
    .bind(&user.tenant_id)
    .fetch_all(&mut *tx)
    .await?;
    let files = sqlx::query_as(
        "SELECT f.space_id,f.folder_id,a.id,a.title,a.kind,a.owner_id,a.updated_at,
      CASE WHEN a.owner_id=?1 THEN 'owner' ELSE c.role END AS role
      FROM artifact_space_files f JOIN artifact_space_users u ON f.space_id=u.space_id
      JOIN artifacts a ON a.id=f.artifact_id
      JOIN artifact_spaces s ON s.id=f.space_id AND s.tenant_id=a.tenant_id
      JOIN artifact_effective_collaborators c ON a.id=c.artifact_id AND c.user_id=?1
      WHERE u.user_id=?1 AND a.tenant_id=?2 ORDER BY a.updated_at DESC,a.id",
    )
    .bind(&user.id)
    .bind(&user.tenant_id)
    .fetch_all(&mut *tx)
    .await?;
    tx.commit().await?;
    Ok((
        [(header::CACHE_CONTROL, "private, no-store")],
        Json(Listing {
            user_id: user.id,
            spaces,
            members,
            folders,
            files,
        }),
    )
        .into_response())
}

#[derive(Deserialize)]
pub struct Create {
    name: String,
}
pub async fn create(
    State(state): State<AppState>,
    user: CurrentUser,
    Json(input): Json<Create>,
) -> Result<Response, AppError> {
    let name = validate_name(&input.name)?;
    let id = Uuid::new_v4().to_string();
    sqlx::query("INSERT INTO artifact_spaces(id,name,owner_id,tenant_id) VALUES(?,?,?,?)")
        .bind(&id)
        .bind(name)
        .bind(&user.id)
        .bind(&user.tenant_id)
        .execute(&state.pool)
        .await?;
    Ok((StatusCode::CREATED, Json(serde_json::json!({"id":id}))).into_response())
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Change {
    version: i64,
    action: Action,
}

#[derive(Deserialize)]
#[serde(
    tag = "op",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
enum Action {
    Rename {
        name: String,
    },
    SetMember {
        user_id: String,
        role: String,
    },
    RemoveMember {
        user_id: String,
    },
    Transfer {
        user_id: String,
    },
    SetWatermark {
        enabled: bool,
    },
    Leave,
    Dissolve,
    CreateFolder {
        parent_id: Option<String>,
        name: String,
    },
    RenameFolder {
        folder_id: String,
        name: String,
    },
    SetReadOnly {
        folder_id: String,
        read_only: bool,
    },
    RemoveFolder {
        folder_id: String,
    },
    AddFile {
        artifact_id: String,
        folder_id: Option<String>,
    },
    MoveFile {
        artifact_id: String,
        #[serde(deserialize_with = "Option::deserialize")]
        folder_id: Option<String>,
    },
    RemoveFile {
        artifact_id: String,
    },
}

fn missing() -> AppError {
    AppError::NotFound("共享空间或所选内容不存在".into())
}
fn bad(message: &str) -> AppError {
    AppError::BadRequest(message.into())
}
fn require(ok: bool) -> Result<(), AppError> {
    if ok {
        Ok(())
    } else {
        Err(AppError::Forbidden)
    }
}
async fn access(
    conn: &mut SqliteConnection,
    id: &str,
    user: &CurrentUser,
) -> Result<Space, AppError> {
    sqlx::query_as(
        "SELECT s.id,s.name,s.owner_id,s.version,s.watermark,u.role FROM artifact_spaces s
       JOIN artifact_space_users u ON s.id=u.space_id WHERE s.id=? AND u.user_id=? AND s.tenant_id=?",
    )
    .bind(id)
    .bind(&user.id)
    .bind(&user.tenant_id)
    .fetch_optional(conn)
    .await?
    .ok_or_else(missing)
}

async fn writable(
    conn: &mut SqliteConnection,
    space: &Space,
    folder: Option<&str>,
) -> Result<(), AppError> {
    require(space.role != "viewer")?;
    if let Some(folder) = folder {
        let locked: bool =
            sqlx::query_scalar("SELECT locked FROM artifact_space_tree WHERE space_id=? AND id=?")
                .bind(&space.id)
                .bind(folder)
                .fetch_optional(conn)
                .await?
                .ok_or_else(missing)?;
        require(!locked || space.role == "owner")?;
    }
    Ok(())
}

async fn add(
    conn: &mut SqliteConnection,
    space: &Space,
    user: &CurrentUser,
    artifact: &str,
    folder: Option<&str>,
) -> Result<(), AppError> {
    writable(conn, space, folder).await?;
    let owned: bool = sqlx::query_scalar(
        "SELECT EXISTS(SELECT 1 FROM artifacts WHERE id=? AND owner_id=? AND tenant_id=?)",
    )
    .bind(artifact)
    .bind(&user.id)
    .bind(&user.tenant_id)
    .fetch_one(&mut *conn)
    .await?;
    require(owned)?;
    let result = sqlx::query(
        "INSERT INTO artifact_space_files(space_id,artifact_id,folder_id) VALUES(?,?,?)
       ON CONFLICT(space_id,artifact_id) DO NOTHING",
    )
    .bind(&space.id)
    .bind(artifact)
    .bind(folder)
    .execute(conn)
    .await?;
    if result.rows_affected() == 0 {
        return Err(bad("文件已在此空间中"));
    }
    Ok(())
}

/// Called inside the same transaction that inserts revision 1. A revoked editor
/// or missing destination must not leave a new artifact in the owner's root.
pub(crate) async fn place(
    conn: &mut SqliteConnection,
    user: &CurrentUser,
    artifact: &str,
    id: &str,
    folder: Option<&str>,
) -> Result<(), AppError> {
    let space = access(conn, id, user).await?;
    add(conn, &space, user, artifact, folder).await?;
    bump(conn, id).await
}

async fn bump(conn: &mut SqliteConnection, id: &str) -> Result<(), AppError> {
    sqlx::query("UPDATE artifact_spaces SET version=version+1 WHERE id=?")
        .bind(id)
        .execute(conn)
        .await?;
    Ok(())
}
async fn drop_member(conn: &mut SqliteConnection, id: &str, user: &str) -> Result<(), AppError> {
    let result = sqlx::query("DELETE FROM artifact_space_members WHERE space_id=? AND user_id=?")
        .bind(id)
        .bind(user)
        .execute(conn)
        .await?;
    if result.rows_affected() == 0 {
        return Err(missing());
    }
    Ok(())
}

async fn revoke(conn: &mut SqliteConnection, id: &str, user: &str) -> Result<(), AppError> {
    drop_member(conn, id, user).await?;
    sqlx::query("DELETE FROM artifact_space_files WHERE space_id=? AND artifact_id IN (SELECT id FROM artifacts WHERE owner_id=?)")
        .bind(id).bind(user).execute(conn).await?;
    Ok(())
}

pub async fn change(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    headers: axum::http::HeaderMap,
    Json(change): Json<Change>,
) -> Result<StatusCode, AppError> {
    // Removal must still work for departed or disabled recipients.
    if let Action::SetMember { user_id, .. } | Action::Transfer { user_id } = &change.action {
        state
            .oidc
            .require_recipient(&headers, &user, user_id)
            .await?;
    }
    let _guard = state.write_lock.lock().await?;
    let mut tx = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    let space = access(&mut tx, &id, &user).await?;
    let owner = space.role == "owner";
    if space.version != change.version {
        return Err(AppError::VersionConflict);
    }
    match change.action {
        Action::SetWatermark { enabled } => {
            require(owner)?;
            sqlx::query("UPDATE artifact_spaces SET watermark=? WHERE id=?")
                .bind(enabled)
                .bind(&id)
                .execute(&mut *tx)
                .await?;
        }
        Action::Rename { name } => {
            require(owner)?;
            sqlx::query("UPDATE artifact_spaces SET name=? WHERE id=?")
                .bind(validate_name(&name)?)
                .bind(&id)
                .execute(&mut *tx)
                .await?;
        }
        Action::SetMember { user_id, role } => {
            require(owner)?;
            if user_id == user.id
                || user_id.trim() != user_id
                || user_id.is_empty()
                || user_id.len() > 128
                || !user_id.bytes().all(|c| (32..=126).contains(&c))
                || !matches!(role.as_str(), "editor" | "viewer")
            {
                return Err(bad("请使用有效的非所有者账号和权限"));
            }
            sqlx::query(
                "INSERT INTO artifact_space_members(space_id,user_id,role) VALUES(?,?,?)
               ON CONFLICT(space_id,user_id) DO UPDATE SET role=excluded.role",
            )
            .bind(&id)
            .bind(user_id)
            .bind(role)
            .execute(&mut *tx)
            .await?;
        }
        Action::RemoveMember { user_id } => {
            require(owner)?;
            revoke(&mut tx, &id, &user_id).await?;
        }
        Action::Transfer { user_id } => {
            require(owner)?;
            drop_member(&mut tx, &id, &user_id).await?;
            sqlx::query("UPDATE artifact_spaces SET owner_id=? WHERE id=?")
                .bind(&user_id)
                .bind(&id)
                .execute(&mut *tx)
                .await?;
            sqlx::query(
                "INSERT INTO artifact_space_members(space_id,user_id,role) VALUES(?,?,'editor')",
            )
            .bind(&id)
            .bind(&user.id)
            .execute(&mut *tx)
            .await?;
        }
        Action::Leave => {
            if owner {
                return Err(bad("请先转让空间所有权"));
            }
            revoke(&mut tx, &id, &user.id).await?;
        }
        Action::Dissolve => {
            require(owner)?;
            sqlx::query("DELETE FROM artifact_spaces WHERE id=?")
                .bind(&id)
                .execute(&mut *tx)
                .await?;
        }
        Action::CreateFolder { parent_id, name } => {
            writable(&mut tx, &space, parent_id.as_deref()).await?;
            sqlx::query(
                "INSERT INTO artifact_space_folders(space_id,id,parent_id,name) VALUES(?,?,?,?)",
            )
            .bind(&id)
            .bind(Uuid::new_v4().to_string())
            .bind(parent_id)
            .bind(validate_name(&name)?)
            .execute(&mut *tx)
            .await
            .map_err(crate::artifact_folders::folder_error)?;
        }
        Action::RenameFolder { folder_id, name } => {
            require(owner)?;
            let result =
                sqlx::query("UPDATE artifact_space_folders SET name=? WHERE space_id=? AND id=?")
                    .bind(validate_name(&name)?)
                    .bind(&id)
                    .bind(folder_id)
                    .execute(&mut *tx)
                    .await
                    .map_err(crate::artifact_folders::folder_error)?;
            if result.rows_affected() == 0 {
                return Err(missing());
            }
        }
        Action::SetReadOnly {
            folder_id,
            read_only,
        } => {
            require(owner)?;
            let result = sqlx::query(
                "UPDATE artifact_space_folders SET read_only=? WHERE space_id=? AND id=?",
            )
            .bind(read_only)
            .bind(&id)
            .bind(folder_id)
            .execute(&mut *tx)
            .await?;
            if result.rows_affected() == 0 {
                return Err(missing());
            }
        }
        Action::RemoveFolder { folder_id } => {
            require(owner)?;
            let result =
                sqlx::query("DELETE FROM artifact_space_folders WHERE space_id=? AND id=?")
                    .bind(&id)
                    .bind(folder_id)
                    .execute(&mut *tx)
                    .await
                    .map_err(|e| {
                        if e.as_database_error()
                            .is_some_and(|e| e.is_foreign_key_violation())
                        {
                            bad("仅可删除空文件夹")
                        } else {
                            e.into()
                        }
                    })?;
            if result.rows_affected() == 0 {
                return Err(missing());
            }
        }
        Action::AddFile {
            artifact_id,
            folder_id,
        } => {
            add(&mut tx, &space, &user, &artifact_id, folder_id.as_deref()).await?;
        }
        Action::MoveFile {
            artifact_id,
            folder_id,
        } => {
            require(owner)?;
            writable(&mut tx, &space, folder_id.as_deref()).await?;
            let result = sqlx::query(
                "UPDATE artifact_space_files SET folder_id=? WHERE space_id=? AND artifact_id=?",
            )
            .bind(folder_id)
            .bind(&id)
            .bind(artifact_id)
            .execute(&mut *tx)
            .await?;
            if result.rows_affected() == 0 {
                return Err(missing());
            }
        }
        Action::RemoveFile { artifact_id } => {
            let result = sqlx::query(
                "DELETE FROM artifact_space_files WHERE space_id=? AND artifact_id=?
               AND (? OR EXISTS(SELECT 1 FROM artifacts WHERE id=? AND owner_id=?))",
            )
            .bind(&id)
            .bind(&artifact_id)
            .bind(owner)
            .bind(&artifact_id)
            .bind(&user.id)
            .execute(&mut *tx)
            .await?;
            require(result.rows_affected() == 1)?;
        }
    }
    bump(&mut tx, &id).await?;
    tx.commit().await?;
    Ok(StatusCode::NO_CONTENT)
}
