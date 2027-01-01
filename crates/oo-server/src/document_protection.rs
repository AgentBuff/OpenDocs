//! Document editing policy lives alongside collaborator permissions. Neither
//! snapshots nor the transaction/event logs contain passwords or policy state.
use crate::{
    artifact_routes::{authorize, load_artifact, Role},
    auth::CurrentUser,
    db::{ArtifactKind, ArtifactMeta},
    error::AppError,
    AppState,
};
use argon2::{
    password_hash::{PasswordHash, PasswordHasher, PasswordVerifier, SaltString},
    Argon2,
};
use axum::{
    extract::{Path, State},
    Json,
};
use oo_document::DocumentCommand;
use oo_schema::{ArtifactPayload, BlockData, DocumentBlock, DocumentBlockKind, DocumentModel};
use rand_core::OsRng;
use serde::{Deserialize, Serialize};
use std::collections::HashMap;
use tokio::sync::Semaphore;

#[derive(Clone, Copy, Default, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub(crate) enum Mode {
    #[default]
    Off,
    ReadOnly,
    ControlsOnly,
    CommentsOnly,
    SuggestionsOnly,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Grant {
    user_id: String,
    block_id: String,
}

#[derive(Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct Policy {
    version: i64,
    pub(crate) mode: Mode,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    editable_blocks: Vec<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct Update {
    expected_version: i64,
    expected_revision: u64,
    mode: Mode,
    password: String,
    #[serde(default)]
    grants: Vec<Grant>,
}

pub(crate) async fn read(state: &AppState, id: &str) -> Result<Policy, AppError> {
    let row: Option<(i64, String)> =
        sqlx::query_as("SELECT version, mode FROM document_protection WHERE artifact_id = ?")
            .bind(id)
            .fetch_optional(&state.pool)
            .await?;
    let Some((version, mode)) = row else {
        return Ok(Policy::default());
    };
    let mode = match mode.as_str() {
        "off" => Mode::Off,
        "readOnly" => Mode::ReadOnly,
        "controlsOnly" => Mode::ControlsOnly,
        "commentsOnly" => Mode::CommentsOnly,
        "suggestionsOnly" => Mode::SuggestionsOnly,
        _ => return Err(AppError::Internal("文档保护配置无效".into())),
    };
    Ok(Policy {
        version,
        mode,
        editable_blocks: vec![],
    })
}

pub(crate) async fn for_user(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
) -> Result<Policy, AppError> {
    let mut policy = read(state, id).await?;
    if policy.mode == Mode::ReadOnly {
        policy.editable_blocks=sqlx::query_scalar("SELECT g.block_id FROM document_edit_grants g
           JOIN artifact_collaborators c USING(artifact_id,user_id)
           JOIN document_protection p USING(artifact_id)
           WHERE g.artifact_id=? AND g.user_id=? AND c.role='editor' AND p.version=? ORDER BY g.block_id")
           .bind(id).bind(&user.id).bind(policy.version).fetch_all(&state.pool).await?;
    }
    Ok(policy)
}

fn ensure_document(meta: &ArtifactMeta) -> Result<(), AppError> {
    if meta.kind != ArtifactKind::Document {
        return Err(AppError::BadRequest("仅在线文档支持文档保护".into()));
    }
    Ok(())
}

pub(crate) async fn get(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Json<Policy>, AppError> {
    ensure_document(&authorize(&state, &user, &id, Role::Viewer).await?)?;
    Ok(Json(for_user(&state, &user, &id).await?))
}

// Bound memory use and keep password verification off the async executor and
// out of the global write lock. Recheck the optimistic version after hashing.
async fn password_change(
    password: String,
    saved: Option<String>,
) -> Result<Option<String>, AppError> {
    static WORKERS: Semaphore = Semaphore::const_new(2);
    let permit = WORKERS
        .acquire()
        .await
        .map_err(|_| AppError::Internal("密码服务不可用".into()))?;
    tokio::task::spawn_blocking(move || {
        let _permit = permit;
        let internal = || AppError::Internal("文档保护密码处理失败".into());
        let hasher = Argon2::default();
        if let Some(encoded) = saved {
            let hash = PasswordHash::new(&encoded).map_err(|_| internal())?;
            hasher
                .verify_password(password.as_bytes(), &hash)
                .map_err(|_| AppError::BadRequest("保护密码不正确".into()))?;
            Ok(None)
        } else {
            let salt = SaltString::generate(&mut OsRng);
            let hash = hasher
                .hash_password(password.as_bytes(), &salt)
                .map_err(|_| internal())?;
            Ok(Some(hash.to_string()))
        }
    })
    .await
    .map_err(|_| AppError::Internal("密码服务不可用".into()))?
}

pub(crate) async fn put(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Json(update): Json<Update>,
) -> Result<Json<Policy>, AppError> {
    let meta = authorize(&state, &user, &id, Role::Owner).await?;
    ensure_document(&meta)?;
    let policy = read(&state, &id).await?;
    if policy.version != update.expected_version || meta.version as u64 != update.expected_revision
    {
        return Err(AppError::VersionConflict);
    }
    if update.password.trim().is_empty() || update.password.chars().count() > 128 {
        return Err(AppError::BadRequest(
            "请输入 1 到 128 个字符的保护密码".into(),
        ));
    }
    let saved = match (policy.mode, update.mode) {
        (Mode::Off, Mode::Off) => return Err(AppError::BadRequest("文档未开启保护".into())),
        (Mode::Off, _) => None,
        (_, Mode::Off) => {
            let encoded = sqlx::query_scalar::<_, String>(
                "SELECT password_hash FROM document_protection
                 WHERE artifact_id=? AND version=? AND password_hash IS NOT NULL",
            )
            .bind(&id)
            .bind(policy.version)
            .fetch_optional(&state.pool)
            .await?
            .ok_or(AppError::VersionConflict)?;
            Some(encoded)
        }
        _ => return Err(AppError::BadRequest("请先解除当前保护".into())),
    };
    let hash = password_change(update.password, saved).await?;
    let _guard = state.write_lock.lock().await?;
    let current = authorize(&state, &user, &id, Role::Owner).await?;
    if current.version != meta.version || read(&state, &id).await?.version != policy.version {
        return Err(AppError::VersionConflict);
    }
    if update.mode == Mode::ControlsOnly {
        let (_, snapshot) = load_artifact(&state, &user, &id).await?;
        let ArtifactPayload::Document(model) = snapshot.payload else {
            return Err(AppError::Forbidden);
        };
        if !model.blocks.iter().any(|block| prompt(block).is_some()) {
            return Err(AppError::BadRequest("请先在插入栏添加格式文本控件".into()));
        }
    }
    let mode = match update.mode {
        Mode::Off => "off",
        Mode::ReadOnly => "readOnly",
        Mode::ControlsOnly => "controlsOnly",
        Mode::CommentsOnly => "commentsOnly",
        Mode::SuggestionsOnly => "suggestionsOnly",
    };
    if !update.grants.is_empty() {
        if update.mode != Mode::ReadOnly || update.grants.len() > 500 {
            return Err(AppError::BadRequest(
                "只读模式最多可设置 500 个段落授权".into(),
            ));
        }
        let (_, snapshot) = load_artifact(&state, &user, &id).await?;
        let ArtifactPayload::Document(model) = snapshot.payload else {
            return Err(AppError::Forbidden);
        };
        let ids: std::collections::HashSet<_> = model
            .blocks
            .iter()
            .filter(|b| {
                matches!(
                    b.kind,
                    DocumentBlockKind::Paragraph | DocumentBlockKind::Heading { .. }
                ) && b.content.is_some()
            })
            .map(|b| b.id.as_str())
            .collect();
        if update
            .grants
            .iter()
            .any(|g| !ids.contains(g.block_id.as_str()))
        {
            return Err(AppError::BadRequest(
                "仅允许开放已有的标题或正文段落".into(),
            ));
        }
    }
    let mut tx = state.pool.begin_with("BEGIN IMMEDIATE").await?;
    let changed = sqlx::query(
        "INSERT INTO document_protection(artifact_id,version,mode,password_hash)
         SELECT id,1,?,? FROM artifacts WHERE id=? AND version=? AND owner_id=?
         ON CONFLICT(artifact_id) DO UPDATE SET version=version+1,
         mode=excluded.mode,password_hash=excluded.password_hash WHERE version=?",
    )
    .bind(mode)
    .bind(hash)
    .bind(&id)
    .bind(meta.version)
    .bind(&user.id)
    .bind(policy.version)
    .execute(&mut *tx)
    .await?;
    if changed.rows_affected() != 1 {
        return Err(AppError::VersionConflict);
    }
    sqlx::query("DELETE FROM document_edit_grants WHERE artifact_id=?")
        .bind(&id)
        .execute(&mut *tx)
        .await?;
    for grant in update.grants {
        let result=sqlx::query("INSERT OR IGNORE INTO document_edit_grants(artifact_id,user_id,block_id)
           SELECT artifact_id,user_id,? FROM artifact_collaborators WHERE artifact_id=? AND user_id=? AND role='editor'")
           .bind(grant.block_id).bind(&id).bind(grant.user_id).execute(&mut *tx).await?;
        if result.rows_affected() != 1 {
            return Err(AppError::BadRequest(
                "段落授权必须使用直接编辑成员，不能重复".into(),
            ));
        }
    }
    tx.commit().await?;
    Ok(Json(Policy {
        editable_blocks: vec![],
        mode: update.mode,
        version: policy.version + 1,
    }))
}

fn prompt(block: &DocumentBlock) -> Option<&serde_json::Map<String, serde_json::Value>> {
    let DocumentBlockKind::Extension { type_id } = &block.kind else {
        return None;
    };
    let BlockData::Extension(ext) = &block.data else {
        return None;
    };
    let raw = ext.raw.as_object()?;
    (type_id == "oo.control"
        && ext.type_id == *type_id
        && raw.get("controlKind")?.as_str()? == "prompt"
        && raw.get("value")?.is_string())
    .then_some(raw)
}

impl Policy {
    pub(crate) fn version(&self) -> i64 {
        self.version
    }

    pub(crate) fn require_unprotected(&self) -> Result<(), AppError> {
        if self.mode == Mode::Off {
            Ok(())
        } else {
            Err(AppError::DocumentProtected)
        }
    }

    pub(crate) fn authorize_commands(
        &self,
        model: &DocumentModel,
        commands: &[DocumentCommand],
    ) -> Result<(), AppError> {
        if self.mode == Mode::Off {
            return Ok(());
        }
        if self.mode==Mode::ReadOnly && !commands.is_empty() && commands.iter().all(|c|
            matches!(c, DocumentCommand::ReplaceBlockText{block_id,..} if self.editable_blocks.contains(block_id))) {
            return Ok(());
        }
        if self.mode != Mode::ControlsOnly || commands.is_empty() {
            return Err(AppError::DocumentProtected);
        }
        let controls: HashMap<_, _> = model
            .blocks
            .iter()
            .filter_map(|b| prompt(b).map(|r| (b.id.as_str(), r)))
            .collect();
        for command in commands {
            let DocumentCommand::SetExtensionData { block_id, data } = command else {
                return Err(AppError::DocumentProtected);
            };
            let before = controls
                .get(block_id.as_str())
                .ok_or(AppError::DocumentProtected)?;
            let after = data.raw.as_object().ok_or(AppError::DocumentProtected)?;
            // The text and its validated presentation can change. Preserve
            // opaque extension fields exactly, including their presence.
            let fixed = |key: &str| !matches!(key, "value" | "promptRunsV1");
            if data.type_id != "oo.control"
                || !after.get("value").is_some_and(|v| v.is_string())
                || data.prompt_formatting().is_err()
                || after
                    .keys()
                    .any(|key| fixed(key) && !before.contains_key(key))
                || before
                    .iter()
                    .any(|(key, v)| fixed(key) && after.get(key) != Some(v))
            {
                return Err(AppError::DocumentProtected);
            }
        }
        Ok(())
    }
}
