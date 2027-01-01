//! Deployment-owned directory. An artifact grant stores a stable scope identifier,
//! never a copy of the current department roster.
use crate::{
    artifact_routes::{authorize, Role},
    auth::CurrentUser,
    db::COLLABORATOR_ROLES,
    error::AppError,
    AppState,
};
use axum::{
    extract::{Path, State},
    http::{header, StatusCode},
    response::{IntoResponse, Response},
    Json,
};
use serde::{Deserialize, Serialize};
use sqlx::{FromRow, SqlitePool};
use std::collections::{HashMap, HashSet};

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Entry {
    user_id: String,
    display_name: String,
    organization_id: String,
    organization_name: String,
    department_id: String,
    department_name: String,
    #[serde(default)]
    ancestors: Vec<Department>,
    #[serde(default)]
    transfer_approver: bool,
}
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Department {
    id: String,
    name: String,
}

impl Entry {
    fn path(&self) -> impl Iterator<Item = (&str, &str)> {
        self.ancestors
            .iter()
            .map(|v| (v.id.as_str(), v.name.as_str()))
            .chain(std::iter::once((
                self.department_id.as_str(),
                self.department_name.as_str(),
            )))
    }
}

fn invalid_directory() -> AppError {
    AppError::BadRequest("组织目录格式无效，请检查用户 ID、名称与部门归属".into())
}

/// Called at startup or under the server write lock on directory refresh.
/// Supplying [] explicitly decommissions a directory and its scoped grants.
pub async fn configure(pool: &SqlitePool, bytes: Option<&[u8]>) -> Result<(), AppError> {
    if bytes.is_none()
        && sqlx::query_scalar::<_, bool>(
            "SELECT EXISTS(SELECT 1 FROM artifact_organization_grants)",
        )
        .fetch_one(pool)
        .await?
    {
        return Err(AppError::BadRequest(
            "已有组织授权，请设置 OO_DIRECTORY_FILE。明确停用时提供内容为 [] 的文件".into(),
        ));
    }
    let entries: Vec<Entry> =
        serde_json::from_slice(bytes.unwrap_or(b"[]")).map_err(|_| invalid_directory())?;
    let mut users = HashSet::new();
    let mut names = HashMap::new();
    let mut parents = HashMap::new();
    for e in &entries {
        for value in [
            &e.user_id,
            &e.organization_id,
            &e.department_id,
            &e.display_name,
            &e.organization_name,
            &e.department_name,
        ] {
            if value.trim() != value
                || value.is_empty()
                || value.len() > 128
                || value.chars().any(char::is_control)
            {
                return Err(invalid_directory());
            }
        }
        if !users.insert(&e.user_id)
            || e.user_id.contains('/')
            || matches!(e.user_id.as_str(), "." | "..")
        {
            return Err(invalid_directory());
        }
        if e.ancestors.len() > 15 {
            return Err(invalid_directory());
        }
        let mut seen = HashSet::new();
        let mut parent = None;
        for (dept, name) in e.path() {
            if [dept, name].iter().any(|v| {
                v.is_empty() || v.len() > 128 || v.trim() != *v || v.chars().any(char::is_control)
            }) || !seen.insert(dept)
                || parents
                    .insert((&e.organization_id, dept), parent)
                    .is_some_and(|existing| existing != parent)
            {
                return Err(invalid_directory());
            }
            parent = Some(dept);
        }
        for (dept, name) in std::iter::once(("", e.organization_name.as_str())).chain(e.path()) {
            if names
                .insert((&e.organization_id, dept), name)
                .is_some_and(|old| old != name)
            {
                return Err(invalid_directory());
            }
        }
    }
    let mut tx = pool.begin().await?;
    sqlx::query("DELETE FROM organization_memberships")
        .execute(&mut *tx)
        .await?;
    sqlx::query("DELETE FROM organization_directory")
        .execute(&mut *tx)
        .await?;
    for e in entries {
        sqlx::query("INSERT INTO organization_directory(user_id,display_name,organization_id,organization_name,department_id,department_name,transfer_approver) VALUES (?,?,?,?,?,?,?)")
        .bind(&e.user_id).bind(&e.display_name).bind(&e.organization_id).bind(&e.organization_name)
        .bind(&e.department_id).bind(&e.department_name).bind(e.transfer_approver).execute(&mut *tx).await?;
        let mut parent: Option<&str> = None;
        for (dept, name) in e.path() {
            sqlx::query("INSERT INTO organization_memberships(user_id,organization_id,department_id,department_name,parent_id) VALUES (?,?,?,?,?)")
            .bind(&e.user_id).bind(&e.organization_id).bind(dept).bind(name).bind(parent).execute(&mut *tx).await?;
            parent = Some(dept);
        }
    }
    // Retire missing scopes so reusing a department ID cannot resurrect access.
    sqlx::query(
        "DELETE FROM artifact_organization_grants AS g WHERE NOT EXISTS (
        SELECT 1 FROM artifacts a JOIN organization_directory o ON o.user_id=a.owner_id
        WHERE a.id=g.artifact_id AND o.organization_id=g.organization_id)
        OR (g.department_id<>'' AND NOT EXISTS(SELECT 1 FROM organization_memberships d
        WHERE d.organization_id=g.organization_id AND d.department_id=g.department_id))",
    )
    .execute(&mut *tx)
    .await?;
    // An approval must not revive when a departed reviewer later rejoins.
    sqlx::query("DELETE FROM ownership_requests AS r WHERE NOT EXISTS (
        SELECT 1 FROM organization_directory o JOIN organization_directory t
        WHERE o.user_id=json_extract(r.plan,'$.ownerId') AND o.organization_id=json_extract(r.plan,'$.external.from')
        AND t.user_id=json_extract(r.plan,'$.userId') AND t.organization_id=json_extract(r.plan,'$.external.to')
        AND (r.approved_by IS NULL OR EXISTS (SELECT 1 FROM organization_directory x
            WHERE x.user_id=r.approved_by AND x.transfer_approver=1 AND x.organization_id=o.organization_id)))")
        .execute(&mut *tx).await?;
    tx.commit().await?;
    Ok(())
}

#[derive(Serialize, FromRow)]
#[serde(rename_all = "camelCase")]
struct Scope {
    id: String,
    name: String,
    role: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    parent_id: Option<String>,
}
#[derive(Serialize, FromRow)]
#[serde(rename_all = "camelCase")]
struct Member {
    user_id: String,
    display_name: String,
    department_id: Option<String>,
}
#[derive(Serialize)]
struct Directory {
    organization: Option<Scope>,
    departments: Vec<Scope>,
    members: Vec<Member>,
}

pub async fn get(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    headers: axum::http::HeaderMap,
) -> Result<Response, AppError> {
    authorize(&state, &user, &id, Role::Owner).await?;
    let core = state.oidc.active_members(&headers, &user).await?;
    let mut tx = state.pool.begin().await?;
    if !sqlx::query_scalar::<_, bool>(
        "SELECT EXISTS(SELECT 1 FROM artifacts WHERE id=? AND owner_id=? AND tenant_id=?)",
    )
    .bind(&id)
    .bind(&user.id)
    .bind(&user.tenant_id)
    .fetch_one(&mut *tx)
    .await?
    {
        return Err(AppError::Forbidden);
    }
    let organization: Option<Scope> = sqlx::query_as(
        "SELECT d.organization_id id,d.organization_name name,g.role,NULL parent_id
        FROM organization_directory d LEFT JOIN artifact_organization_grants g
        ON g.artifact_id=? AND g.organization_id=d.organization_id AND g.department_id=''
        WHERE d.user_id=?",
    )
    .bind(&id)
    .bind(&user.id)
    .fetch_optional(&mut *tx)
    .await?;
    let (departments, members) = if let Some(org) = &organization {
        let departments=sqlx::query_as("SELECT DISTINCT d.department_id id,d.department_name name,g.role,d.parent_id
            FROM organization_memberships d LEFT JOIN artifact_organization_grants g
            ON g.artifact_id=? AND g.organization_id=d.organization_id AND g.department_id=d.department_id
            WHERE d.organization_id=? ORDER BY name,id").bind(&id).bind(&org.id).fetch_all(&mut *tx).await?;
        let mut members: Vec<Member> = sqlx::query_as(
            "SELECT user_id,display_name,department_id FROM organization_directory
            WHERE organization_id=? AND user_id<>? ORDER BY display_name,user_id",
        )
        .bind(&org.id)
        .bind(&user.id)
        .fetch_all(&mut *tx)
        .await?;
        if let Some(core) = core {
            let active: HashSet<_> = core.into_iter().map(|m| m.user_id).collect();
            members.retain(|m| active.contains(&m.user_id));
        }
        (departments, members)
    } else if let Some(core) = core {
        let members = core
            .into_iter()
            .filter(|m| m.user_id != user.id)
            .map(|m| Member {
                display_name: m.display_name(),
                user_id: m.user_id,
                department_id: None,
            })
            .collect();
        (vec![], members)
    } else {
        // Only explicit grants made by the current owner can populate recent contacts.
        let members=sqlx::query_as("SELECT c.user_id,c.user_id display_name,NULL department_id
            FROM artifact_collaborators c JOIN artifacts a ON a.id=c.artifact_id
            WHERE a.owner_id=? AND a.tenant_id=? GROUP BY c.user_id ORDER BY MAX(c.created_at) DESC,c.user_id LIMIT 100")
            .bind(&user.id).bind(&user.tenant_id).fetch_all(&mut *tx).await?;
        (vec![], members)
    };
    tx.commit().await?;
    Ok((
        [(header::CACHE_CONTROL, "private, no-store")],
        Json(Directory {
            organization,
            departments,
            members,
        }),
    )
        .into_response())
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Update {
    organization_id: String,
    // Explicit empty string for organization, never infer wider scope from missing fields.
    department_id: String,
    expected_role: String,
    role: String,
}

pub async fn put(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(change): Json<Update>,
) -> Result<StatusCode, AppError> {
    let _guard = state.write_lock.lock().await?;
    authorize(&state, &user, &id, Role::Owner).await?;
    for role in [&change.expected_role, &change.role] {
        if role != "none" && !COLLABORATOR_ROLES.contains(&role.as_str()) {
            return Err(AppError::BadRequest("组织权限无效".into()));
        }
    }
    // Reserve the writer before reading the expected role. Upgrading a deferred
    // SQLite read transaction can fail immediately when another writer is active.
    let mut tx = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    let valid:bool=sqlx::query_scalar("SELECT EXISTS(SELECT 1 FROM organization_directory o
        WHERE o.user_id=?1 AND o.organization_id=?2 AND EXISTS(SELECT 1 FROM artifacts WHERE id=?4 AND owner_id=?1) AND (?3='' OR EXISTS (
            SELECT 1 FROM organization_memberships d WHERE d.organization_id=?2 AND d.department_id=?3)))")
        .bind(&user.id).bind(&change.organization_id).bind(&change.department_id).bind(&id).fetch_one(&mut *tx).await?;
    if !valid {
        return Err(AppError::Forbidden);
    }
    let current: Option<String> = sqlx::query_scalar(
        "SELECT role FROM artifact_organization_grants
        WHERE artifact_id=? AND organization_id=? AND department_id=?",
    )
    .bind(&id)
    .bind(&change.organization_id)
    .bind(&change.department_id)
    .fetch_optional(&mut *tx)
    .await?;
    if current.as_deref().unwrap_or("none") != change.expected_role {
        return Err(AppError::VersionConflict);
    }
    if change.role == "none" {
        sqlx::query("DELETE FROM artifact_organization_grants WHERE artifact_id=? AND organization_id=? AND department_id=?")
        .bind(&id).bind(&change.organization_id).bind(&change.department_id).execute(&mut *tx).await?;
    } else {
        sqlx::query("INSERT INTO artifact_organization_grants(artifact_id,organization_id,department_id,role)
        VALUES (?,?,?,?) ON CONFLICT(artifact_id,organization_id,department_id) DO UPDATE SET role=excluded.role")
        .bind(&id).bind(&change.organization_id).bind(&change.department_id).bind(&change.role).execute(&mut *tx).await?;
    }
    tx.commit().await?;
    Ok(StatusCode::NO_CONTENT)
}
