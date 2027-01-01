//! File ownership is independent of immutable content revisions. Preview and
//! commit derive the same decision from the current ACL and space memberships.
use axum::{
    extract::{Path, Query, State},
    http::{header, HeaderMap, StatusCode},
    response::{IntoResponse, Response},
    Json,
};
use serde::{Deserialize, Serialize};
use sqlx::{FromRow, SqliteConnection};

use crate::{auth::CurrentUser, error::AppError, request_context, AppState};

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Target {
    user_id: String,
}

#[derive(Serialize, Deserialize, FromRow, PartialEq)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Space {
    id: String,
    name: String,
    retained: bool,
}

#[derive(Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct External {
    from: String,
    to: String,
    #[serde(default)]
    approved: bool,
    #[serde(default)]
    pending: bool,
}
#[derive(Serialize, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Preview {
    artifact_id: String,
    owner_id: String,
    user_id: String,
    title: String,
    revision: i64,
    generation: i64,
    grant_created_at: String,
    role: String,
    spaces: Vec<Space>,
    document_protected: bool,
    spreadsheet_protected: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    external: Option<External>,
}

async fn preview(
    conn: &mut SqliteConnection,
    id: &str,
    owner: &str,
    target: &str,
) -> Result<Preview, AppError> {
    let (actual, title, revision): (String, String, i64) =
        sqlx::query_as("SELECT owner_id,title,version FROM artifacts WHERE id=?")
            .bind(id)
            .fetch_optional(&mut *conn)
            .await?
            .ok_or_else(|| AppError::NotFound("文件不存在".into()))?;
    if actual != owner {
        return Err(AppError::Forbidden);
    }
    if target == owner || target.trim().is_empty() {
        return Err(AppError::BadRequest("请选择其他文件成员".into()));
    }
    let (role, grant_created_at): (String, String) = sqlx::query_as(
        "SELECT role,created_at FROM artifact_collaborators WHERE artifact_id=? AND user_id=?",
    )
    .bind(id)
    .bind(target)
    .fetch_optional(&mut *conn)
    .await?
    .ok_or_else(|| AppError::BadRequest("请先将接收人添加为文件成员".into()))?;
    // Do not hand an organization's scoped grants to an unrelated principal.
    let orgs: (Option<String>, Option<String>) = sqlx::query_as(
        "SELECT (SELECT organization_id FROM organization_directory WHERE user_id=?),
                (SELECT organization_id FROM organization_directory WHERE user_id=?)",
    )
    .bind(owner)
    .bind(target)
    .fetch_one(&mut *conn)
    .await?;
    let external = match orgs {
        (from, to) if from == to => None,
        (Some(from), Some(to)) => {
            if !sqlx::query_scalar::<_,bool>("SELECT EXISTS(SELECT 1 FROM organization_directory d
            JOIN artifact_collaborators c ON c.user_id=d.user_id AND c.artifact_id=? AND c.role='editor'
            WHERE d.organization_id=? AND d.transfer_approver=1 AND d.user_id<>?)")
                .bind(id).bind(&from).bind(owner).fetch_one(&mut *conn).await? {
                return Err(AppError::BadRequest("跨组织转交需本组织审批人以直接编辑成员身份参与".into()))
            }
            Some(External {
                from,
                to,
                approved: false,
                pending: false,
            })
        }
        _ => return Err(AppError::BadRequest("无法核对组织归属，不允许转交".into())),
    };
    let generation = sqlx::query_scalar(
        "SELECT COALESCE(MAX(generation),0) FROM artifact_ownership_transfers WHERE artifact_id=?",
    )
    .bind(id)
    .fetch_one(&mut *conn)
    .await?;
    let spaces = sqlx::query_as(
        "SELECT s.id,s.name,EXISTS(SELECT 1 FROM artifact_space_users u
         WHERE u.space_id=s.id AND u.user_id=?) AS retained
         FROM artifact_space_files f JOIN artifact_spaces s ON s.id=f.space_id
         JOIN artifacts a ON a.id=f.artifact_id AND a.tenant_id=s.tenant_id
         WHERE f.artifact_id=? ORDER BY s.id",
    )
    .bind(target)
    .bind(id)
    .fetch_all(&mut *conn)
    .await?;
    if sqlx::query_scalar::<_,bool>("SELECT EXISTS(SELECT 1 FROM spreadsheet_protections WHERE artifact_id=? AND json_array_length(privacy_json)>0)").bind(id).fetch_one(&mut *conn).await? {
        return Err(AppError::BadRequest("隐私填写期间不能转交所有权".into()));
    }
    let (document_protected,spreadsheet_protected):(bool,bool)=sqlx::query_as(
        "SELECT EXISTS(SELECT 1 FROM document_protection WHERE artifact_id=? AND mode<>'off'),
         EXISTS(SELECT 1 FROM spreadsheet_protections WHERE artifact_id=? AND json_array_length(rules_json)>0)")
        .bind(id).bind(id).fetch_one(conn).await?;
    Ok(Preview {
        artifact_id: id.into(),
        owner_id: owner.into(),
        user_id: target.into(),
        title,
        revision,
        generation,
        role,
        grant_created_at,
        spaces,
        document_protected,
        spreadsheet_protected,
        external,
    })
}

pub async fn get(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    headers: HeaderMap,
    Query(target): Query<Target>,
) -> Result<Response, AppError> {
    state
        .oidc
        .require_recipient(&headers, &user, &target.user_id)
        .await?;
    let mut tx = state.pool.begin().await?;
    let plan = checked_plan(&mut tx, &id, &user.id, &target.user_id).await?;
    tx.commit().await?;
    Ok(([(header::CACHE_CONTROL, "private, no-store")], Json(plan)).into_response())
}

pub async fn put(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    headers: HeaderMap,
    Json(plan): Json<Preview>,
) -> Result<StatusCode, AppError> {
    let key = request_context::transaction_id(&headers)?;
    if key.len() > 128
        || plan.artifact_id != id
        || plan.revision <= 0
        || request_context::if_match(&headers)? != plan.revision as u64
    {
        return Err(AppError::BadRequest(
            "文件、版本号或转交请求标识不匹配".into(),
        ));
    }
    if plan.owner_id != user.id {
        return Err(AppError::Forbidden);
    }
    state
        .oidc
        .require_recipient(&headers, &user, &plan.user_id)
        .await?;
    let _guard = state.write_lock.lock().await?;
    let mut tx = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    // An acknowledged transfer removes the caller's ownership. Check exact
    // transaction replays first without exposing the current owner's metadata.
    let replay: Option<(String, i64, i64)> = sqlx::query_as(
        "SELECT new_owner,revision,generation FROM artifact_ownership_transfers
         WHERE artifact_id=? AND previous_owner=? AND transaction_id=?",
    )
    .bind(&id)
    .bind(&user.id)
    .bind(&key)
    .fetch_optional(&mut *tx)
    .await?;
    if let Some((target, revision, generation)) = replay {
        if target != plan.user_id || revision != plan.revision || generation - 1 != plan.generation
        {
            return Err(AppError::VersionConflict);
        }
        return Ok(StatusCode::NO_CONTENT);
    }
    if checked_plan(&mut tx, &id, &user.id, &plan.user_id).await? != plan {
        return Err(AppError::VersionConflict);
    }
    if let Some(external) = &plan.external {
        if !external.approved {
            return Err(AppError::Forbidden);
        }
        sqlx::query("DELETE FROM artifact_organization_grants WHERE artifact_id=?")
            .bind(&id)
            .execute(&mut *tx)
            .await?;
    }
    sqlx::query("DELETE FROM ownership_requests WHERE artifact_id=?")
        .bind(&id)
        .execute(&mut *tx)
        .await?;
    let now = chrono::Utc::now().to_rfc3339();
    let target = &plan.user_id;
    sqlx::query(
        "INSERT INTO artifact_ownership_transfers
        (artifact_id,generation,previous_owner,new_owner,revision,transaction_id,created_at)
        VALUES (?,?,?,?,?,?,?)",
    )
    .bind(&id)
    .bind(plan.generation + 1)
    .bind(&user.id)
    .bind(target)
    .bind(plan.revision)
    .bind(key)
    .bind(&now)
    .execute(&mut *tx)
    .await?;
    // The new owner must never inherit a reference to a private folder or a star.
    sqlx::query("DELETE FROM artifact_locations WHERE artifact_id=?")
        .bind(&id)
        .execute(&mut *tx)
        .await?;
    for space in &plan.spaces {
        if !space.retained {
            sqlx::query("DELETE FROM artifact_space_files WHERE artifact_id=? AND space_id=?")
                .bind(&id)
                .bind(&space.id)
                .execute(&mut *tx)
                .await?;
        }
        sqlx::query("UPDATE artifact_spaces SET version=version+1 WHERE id=?")
            .bind(&space.id)
            .execute(&mut *tx)
            .await?;
    }
    crate::spreadsheet_protection::remove_owner_exception(&mut tx, &id, target).await?;
    sqlx::query("DELETE FROM artifact_collaborators WHERE artifact_id=? AND user_id=?")
        .bind(&id)
        .bind(target)
        .execute(&mut *tx)
        .await?;
    sqlx::query(
        "DELETE FROM artifact_notifications WHERE artifact_id=? AND recipient=? AND event='share'",
    )
    .bind(&id)
    .bind(&user.id)
    .execute(&mut *tx)
    .await?;
    sqlx::query("UPDATE artifacts SET owner_id=?,starred=0 WHERE id=?")
        .bind(target)
        .bind(&id)
        .execute(&mut *tx)
        .await?;
    sqlx::query("INSERT INTO artifact_collaborators(artifact_id,user_id,role,created_at) VALUES (?,?,'editor',?)")
        .bind(&id).bind(&user.id).bind(&now).execute(&mut *tx).await?;
    sqlx::query("INSERT INTO artifact_notifications(recipient,artifact_id,event,created_at,grant_actor) VALUES (?,?,'share',?,?)")
        .bind(target).bind(&id).bind(&now).bind(&user.id).execute(&mut *tx).await?;
    tx.commit().await?;
    Ok(StatusCode::NO_CONTENT)
}

fn serialized(plan: &Preview) -> Result<String, AppError> {
    serde_json::to_string(plan).map_err(|_| AppError::Internal("无法生成转交确认".into()))
}

// Reviewers must have both a deployment-assigned duty and current direct edit
// access. A scope grant alone must not reveal a pending external transfer.
async fn reviewer(
    conn: &mut SqliteConnection,
    id: &str,
    who: &str,
) -> Result<Option<String>, AppError> {
    Ok(sqlx::query_scalar("SELECT c.created_at FROM artifacts a
        JOIN organization_directory o ON o.user_id=a.owner_id
        JOIN organization_directory d ON d.organization_id=o.organization_id
        JOIN artifact_collaborators c ON c.artifact_id=a.id AND c.user_id=d.user_id
        WHERE a.id=? AND d.user_id=? AND d.user_id<>a.owner_id AND d.transfer_approver=1 AND c.role='editor'")
        .bind(id).bind(who).fetch_optional(conn).await?)
}

#[derive(FromRow)]
struct RequestRow {
    request_id: String,
    plan: String,
    approved_by: Option<String>,
    approver_grant: Option<String>,
}
async fn current(conn: &mut SqliteConnection, id: &str) -> Result<Option<RequestRow>, AppError> {
    Ok(sqlx::query_as("SELECT request_id,plan,approved_by,approver_grant FROM ownership_requests WHERE artifact_id=? AND expires_at>unixepoch()")
        .bind(id).fetch_optional(conn).await?)
}

async fn checked_plan(
    conn: &mut SqliteConnection,
    id: &str,
    owner: &str,
    target: &str,
) -> Result<Preview, AppError> {
    let mut plan = preview(conn, id, owner, target).await?;
    if plan.external.is_none() {
        return Ok(plan);
    }
    if let Some(row) = current(conn, id).await? {
        if serialized(&plan)? == row.plan {
            if let Some(ext) = &mut plan.external {
                if let Some(who) = row.approved_by {
                    ext.approved = row.approver_grant.is_some()
                        && reviewer(conn, id, &who).await? == row.approver_grant;
                } else {
                    ext.pending = true;
                }
            }
        }
    }
    Ok(plan)
}

pub async fn request(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    headers: HeaderMap,
    Json(plan): Json<Preview>,
) -> Result<StatusCode, AppError> {
    state
        .oidc
        .require_recipient(&headers, &user, &plan.user_id)
        .await?;
    let _guard = state.write_lock.lock().await?;
    let mut tx = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    if plan.external.is_none() || plan.owner_id != user.id {
        return Err(AppError::Forbidden);
    }
    if preview(&mut tx, &id, &user.id, &plan.user_id).await? != plan {
        return Err(AppError::VersionConflict);
    }
    let value = serialized(&plan)?;
    if let Some(existing) = current(&mut tx, &id).await? {
        if existing.plan == value && existing.approved_by.is_none() {
            return Ok(StatusCode::NO_CONTENT);
        }
    }
    sqlx::query(
        "INSERT OR REPLACE INTO ownership_requests(artifact_id,request_id,plan,expires_at)
          VALUES (?,?,?,unixepoch()+86400)",
    )
    .bind(id)
    .bind(uuid::Uuid::new_v4().to_string())
    .bind(value)
    .execute(&mut *tx)
    .await?;
    tx.commit().await?;
    Ok(StatusCode::NO_CONTENT)
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Pending {
    request_id: String,
    owner_id: String,
    user_id: String,
    to: String,
    revision: i64,
}

async fn reviewable(
    conn: &mut SqliteConnection,
    id: &str,
    who: &str,
) -> Result<Option<(Pending, String)>, AppError> {
    let Some(grant) = reviewer(conn, id, who).await? else {
        return Ok(None);
    };
    let Some(row) = current(conn, id).await? else {
        return Ok(None);
    };
    if row.approved_by.is_some() {
        return Ok(None);
    }
    let plan: Preview = serde_json::from_str(&row.plan).map_err(|_| AppError::VersionConflict)?;
    if preview(conn, id, &plan.owner_id, &plan.user_id).await? != plan {
        return Err(AppError::VersionConflict);
    }
    let external = plan.external.ok_or(AppError::Forbidden)?;
    Ok(Some((
        Pending {
            request_id: row.request_id,
            owner_id: plan.owner_id,
            user_id: plan.user_id,
            to: external.to,
            revision: plan.revision,
        },
        grant,
    )))
}
pub async fn pending(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Response, AppError> {
    let mut tx = state.pool.begin().await?;
    let item = reviewable(&mut tx, &id, &user.id).await?.map(|x| x.0);
    tx.commit().await?;
    Ok(([(header::CACHE_CONTROL, "private, no-store")], Json(item)).into_response())
}
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Decision {
    request_id: String,
    approve: bool,
}

pub async fn decide(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(decision): Json<Decision>,
) -> Result<StatusCode, AppError> {
    let _guard = state.write_lock.lock().await?;
    let mut tx = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    let (review, grant) = reviewable(&mut tx, &id, &user.id)
        .await?
        .ok_or(AppError::Forbidden)?;
    if review.request_id != decision.request_id {
        return Err(AppError::VersionConflict);
    }
    if decision.approve {
        sqlx::query(
            "UPDATE ownership_requests SET approved_by=?,approver_grant=? WHERE request_id=?",
        )
        .bind(user.id)
        .bind(grant)
        .bind(decision.request_id)
        .execute(&mut *tx)
        .await?;
    } else {
        sqlx::query("DELETE FROM ownership_requests WHERE request_id=?")
            .bind(decision.request_id)
            .execute(&mut *tx)
            .await?;
    }
    tx.commit().await?;
    Ok(StatusCode::NO_CONTENT)
}
