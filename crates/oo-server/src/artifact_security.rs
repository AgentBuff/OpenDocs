//! Sharing policy is collaboration metadata. It never grants write access to content.
use crate::{
    artifact_routes::{authorize, effective_role, Role},
    auth::CurrentUser,
    db::ArtifactMeta,
    error::AppError,
    AppState,
};
use axum::{
    extract::{Path, State},
    http::header,
    response::{IntoResponse, Response},
    Json,
};
use serde::{Deserialize, Serialize};
use sqlx::FromRow;

#[derive(Serialize, Deserialize, FromRow, PartialEq)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Policy {
    pub(crate) version: i64,
    pub allow_copy: bool,
    pub allow_comments: bool,
    pub watermark: bool,
    pub(crate) caption: String,
    opacity: i64,
    font_size: i64,
    angle: i64,
    color: String,
}

impl Default for Policy {
    fn default() -> Self {
        Self {
            version: 0,
            allow_copy: true,
            allow_comments: false,
            watermark: false,
            caption: String::new(),
            opacity: 16,
            font_size: 16,
            angle: -24,
            color: "gray".into(),
        }
    }
}

impl Policy {
    pub(crate) fn for_access(self, role: Role) -> Self {
        if !self.watermark && role != Role::Owner {
            // A disabled watermark may still have a private draft caption.
            Self {
                version: self.version,
                allow_copy: self.allow_copy,
                allow_comments: self.allow_comments,
                ..Self::default()
            }
        } else {
            self
        }
    }

    fn validate(&self) -> Result<(), AppError> {
        if !(0..9_007_199_254_740_991).contains(&self.version)
            || self.caption.trim() != self.caption
            || self.caption.chars().count() > 32
            || self.caption.chars().any(|c| {
                c.is_control() || matches!(c, '\u{2028}'..='\u{202e}' | '\u{2066}'..='\u{2069}')
            })
            || !(8..=35).contains(&self.opacity)
            || !(12..=26).contains(&self.font_size)
            || !matches!(self.angle, -45 | -24 | 0)
            || !matches!(self.color.as_str(), "gray" | "blue" | "red")
        {
            return Err(AppError::BadRequest("不支持的安全设置或水印样式".into()));
        }
        Ok(())
    }
}

pub(crate) async fn read(state: &AppState, id: &str) -> Result<Policy, AppError> {
    Ok(
        sqlx::query_as("SELECT * FROM artifact_security WHERE artifact_id=?")
            .bind(id)
            .fetch_optional(&state.pool)
            .await?
            .unwrap_or_default(),
    )
}

pub(crate) async fn can_comment(
    state: &AppState,
    user: &CurrentUser,
    meta: &ArtifactMeta,
) -> Result<bool, AppError> {
    Ok(effective_role(state, user, meta).await? >= Role::Editor
        || read(state, &meta.id).await?.allow_comments)
}

pub(crate) async fn require_copy(
    state: &AppState,
    user: &CurrentUser,
    meta: &ArtifactMeta,
) -> Result<(), AppError> {
    if effective_role(state, user, meta).await? == Role::Viewer
        && !read(state, &meta.id).await?.allow_copy
    {
        return Err(AppError::Forbidden);
    }
    Ok(())
}

fn response(policy: Policy) -> Response {
    ([(header::CACHE_CONTROL, "private, no-store")], Json(policy)).into_response()
}

pub async fn get(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Response, AppError> {
    authorize(&state, &user, &id, Role::Owner).await?;
    Ok(response(read(&state, &id).await?))
}

pub async fn put(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(mut plan): Json<Policy>,
) -> Result<Response, AppError> {
    let _guard = state.write_lock.lock().await?;
    authorize(&state, &user, &id, Role::Owner).await?;
    plan.validate()?;
    let mut tx = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    let (owner, version): (String, i64) = sqlx::query_as(
        "SELECT a.owner_id, COALESCE(s.version,0)
        FROM artifacts a LEFT JOIN artifact_security s ON a.id=s.artifact_id WHERE a.id=?",
    )
    .bind(&id)
    .fetch_one(&mut *tx)
    .await?;
    if owner != user.id {
        return Err(AppError::Forbidden);
    }
    if version != plan.version {
        return Err(AppError::VersionConflict);
    }
    plan.version += 1;
    sqlx::query("INSERT INTO artifact_security(artifact_id,version,allow_copy,allow_comments,watermark,caption,opacity,font_size,angle,color)
        VALUES(?,?,?,?,?,?,?,?,?,?) ON CONFLICT(artifact_id) DO UPDATE SET
        version=excluded.version, allow_copy=excluded.allow_copy, allow_comments=excluded.allow_comments,
        watermark=excluded.watermark,caption=excluded.caption,opacity=excluded.opacity,
        font_size=excluded.font_size,angle=excluded.angle,color=excluded.color")
        .bind(id).bind(plan.version).bind(plan.allow_copy).bind(plan.allow_comments).bind(plan.watermark)
        .bind(&plan.caption).bind(plan.opacity).bind(plan.font_size).bind(plan.angle).bind(&plan.color)
        .execute(&mut *tx).await?;
    tx.commit().await?;
    Ok(response(plan))
}

pub(crate) async fn marked(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    role: Role,
    security: &Policy,
) -> Result<bool, AppError> {
    Ok(state.enforce_watermark || role != Role::Owner && (security.watermark || sqlx::query_scalar::<_,bool>(
        "SELECT EXISTS(SELECT 1 FROM artifact_space_files f JOIN artifact_spaces s ON s.id=f.space_id
         JOIN artifact_space_users u ON u.space_id=s.id WHERE f.artifact_id=? AND u.user_id=? AND s.tenant_id=? AND s.watermark=1)"
    ).bind(id).bind(&user.id).bind(&user.tenant_id).fetch_one(&state.pool).await?))
}
