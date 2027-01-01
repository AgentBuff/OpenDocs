//! Short-lived Office selections. Only an opaque, single-use handle crosses the browser URL.
//! Memory only by default. The optional SQLCipher cache is separate from Office
//! backups and stores a digest in place of the redeemable ticket.
pub(crate) mod shared;
use shared::Shared;
pub(crate) mod proposals;
use crate::{
    artifact_routes::{authorize, Role},
    artifact_security,
    auth::{AuthenticatedActor, CurrentUser},
    db::ArtifactKind,
    error::AppError,
    spreadsheet_protection, AppState,
};
use axum::{
    extract::{Path, State},
    Extension, Json,
};
use serde::{Deserialize, Serialize};
use serde_json::{Map, Value};
use std::{
    collections::HashMap,
    sync::Arc,
    time::{Duration, Instant},
};
use tokio::sync::Mutex;
use uuid::Uuid;

const TTL: Duration = Duration::from_secs(300);
const MAX_PENDING: usize = 256;
const MAX_PER_USER: usize = 8;

#[derive(Serialize, Deserialize)]
#[serde(deny_unknown_fields, rename_all = "camelCase")]
pub(crate) struct Selection {
    title: String,
    selection_text: Option<String>,
    prompt: Option<String>,
    metadata: Map<String, Value>,
}

#[derive(Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub(crate) struct Ticket {
    reference: String,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct Resolved {
    #[serde(skip_serializing_if = "Option::is_none")]
    request_id: Option<String>,
    tenant_id: String,
    #[serde(flatten)]
    selection: Selection,
}

fn now() -> i64 {
    chrono::Utc::now().timestamp_millis()
}

#[derive(Clone, Serialize, Deserialize)]
struct Deadline {
    until: i64,
    #[serde(skip)]
    local: Option<Instant>,
}
impl Deadline {
    fn new(ttl: Duration) -> Self {
        Self {
            until: now() + ttl.as_millis() as i64,
            local: Some(Instant::now() + ttl),
        }
    }
    fn live(&self) -> bool {
        self.until > now() && self.local.is_none_or(|end| end > Instant::now())
    }
}

#[derive(PartialEq, Clone, Serialize, Deserialize)]
struct Scope {
    revision: i64,
    protection: i64,
    security: i64,
    role: Role,
    kind: String,
}

#[derive(Serialize, Deserialize)]
struct Pending {
    tenant: String,
    user: String,
    artifact: String,
    expires: Deadline,
    scope: Scope,
    selection: Selection,
}

#[derive(Default, Clone)]
pub(crate) struct Inbox(Arc<Mutex<HashMap<Uuid, Pending>>>, Option<Shared>);

impl Inbox {
    pub(crate) fn new(shared: Option<Shared>) -> Self {
        Self(Default::default(), shared)
    }
    async fn insert(&self, pending: Pending) -> Result<Ticket, AppError> {
        let reference = Uuid::new_v4();
        if let Some(db) = &self.1 {
            if !db
                .insert(&crate::store::checksum(reference.as_bytes()), &pending)
                .await?
            {
                return Err(AppError::BadRequest("待发送选区过多，请稍后重试".into()));
            }
            return Ok(Ticket {
                reference: reference.to_string(),
            });
        }
        let mut entries = self.0.lock().await;
        entries.retain(|_, item| item.expires.live());
        if entries.len() >= MAX_PENDING
            || entries
                .values()
                .filter(|p| p.user == pending.user && p.tenant == pending.tenant)
                .count()
                >= MAX_PER_USER
        {
            return Err(AppError::BadRequest("待发送选区过多，请稍后重试".into()));
        }
        entries.insert(reference, pending);
        let inbox = Arc::downgrade(&self.0);
        tokio::spawn(async move {
            tokio::time::sleep(TTL).await;
            if let Some(inbox) = inbox.upgrade() {
                inbox.lock().await.remove(&reference);
            }
        });
        Ok(Ticket {
            reference: reference.to_string(),
        })
    }

    async fn take(&self, reference: Uuid, tenant: &str, user: &str) -> Result<Pending, AppError> {
        if let Some(db) = &self.1 {
            return db
                .take(&crate::store::checksum(reference.as_bytes()), tenant, user)
                .await;
        }
        let mut entries = self.0.lock().await;
        if !entries
            .get(&reference)
            .is_some_and(|p| p.tenant == tenant && p.user == user)
        {
            return Err(AppError::Forbidden);
        }
        entries
            .remove(&reference)
            .filter(|p| p.expires.live())
            .ok_or(AppError::Forbidden)
    }
}

// The OIDC middleware already requires Office entitlement and live Core membership.
// The gateway's service actor must never redeem a person's Studio selection.
fn principal(actor: &AuthenticatedActor) -> Result<CurrentUser, AppError> {
    if !actor.apps.iter().any(|v| v == "studio") {
        return Err(AppError::Forbidden);
    }
    Ok(actor.into())
}

async fn scope(state: &AppState, user: &CurrentUser, id: &str) -> Result<Scope, AppError> {
    let meta = authorize(state, user, id, Role::Viewer).await?;
    let security = artifact_security::read(state, id).await?;
    if state.enforce_watermark || !security.allow_copy {
        return Err(AppError::Forbidden);
    }
    let policy = spreadsheet_protection::restrictions(state, user, &meta).await?;
    if policy.has_private() || policy.hidden() {
        return Err(AppError::Forbidden);
    }
    let kind = match meta.kind {
        ArtifactKind::Spreadsheet => "sheet",
        ArtifactKind::Document => "doc",
        ArtifactKind::Presentation => "deck",
        ArtifactKind::Mindmap => "mindmap",
        ArtifactKind::Whiteboard => "whiteboard",
    };
    Ok(Scope {
        revision: meta.version,
        role: crate::artifact_routes::effective_role(state, user, &meta).await?,
        kind: kind.into(),
        protection: if kind == "doc" {
            crate::document_protection::read(state, id).await?.version()
        } else {
            policy.version()
        },
        security: security.version,
    })
}

// A deleted artifact can never be redeemed or reviewed again. Release its
// selection text and proposal slots immediately, without affecting other files.
pub(crate) async fn delete_artifact(
    state: State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    Extension(inbox): Extension<Inbox>,
    Extension(offers): Extension<proposals::Offers>,
) -> Result<axum::http::StatusCode, AppError> {
    let status = crate::artifact_routes::delete(state, user, Path(id.clone())).await?;
    if let Some(db) = &inbox.1 {
        // The file was already deleted. Reauthorization prevents access
        // even if the cache must wait for the next expiration sweep.
        if db.forget(&id).await.is_err() {
            tracing::warn!("已删除文件，Studio 临时记录等待过期清理");
        }
    } else {
        inbox.0.lock().await.retain(|_, p| p.artifact != id);
        offers.forget(&id).await;
    }
    Ok(status)
}

pub(crate) async fn issue(
    State(state): State<AppState>,
    Extension(inbox): Extension<Inbox>,
    Extension(actor): Extension<AuthenticatedActor>,
    Path(id): Path<String>,
    Json(mut selection): Json<Selection>,
) -> Result<Json<Ticket>, AppError> {
    let user = principal(&actor)?;
    let _guard = state.write_lock.lock().await?;
    let scope = scope(&state, &user, &id).await?;
    if selection.metadata.get("artifactId").and_then(Value::as_str) != Some(id.as_str())
        || selection.metadata.get("format").and_then(Value::as_str) != Some(scope.kind.as_str())
        || selection.title.trim().is_empty()
        || selection
            .selection_text
            .as_ref()
            .is_some_and(|s| s.chars().count() > 1200)
    {
        return Err(AppError::BadRequest("选区信息无效，请重新选择".into()));
    }
    if selection.metadata.get("revision").and_then(Value::as_i64) != Some(scope.revision) {
        return Err(AppError::VersionConflict);
    }
    if selection.metadata.contains_key("sourceRanges") {
        if scope.kind != "sheet" {
            return Err(AppError::Forbidden);
        }
        let (meta, snapshot) =
            crate::artifact_routes::load_canonical_artifact(&state, &user, &id).await?;
        if meta.version != scope.revision {
            return Err(AppError::VersionConflict);
        }
        let oo_schema::ArtifactPayload::Spreadsheet(model) = snapshot.payload else {
            return Err(AppError::Forbidden);
        };
        let policy = spreadsheet_protection::restrictions(&state, &user, &meta).await?;
        proposals::prepare_sources(&mut selection, &model, &policy)?;
    }
    inbox
        .insert(Pending {
            tenant: user.tenant_id,
            user: user.id,
            artifact: id,
            expires: Deadline::new(TTL),
            scope,
            selection,
        })
        .await
        .map(Json)
}

pub(crate) async fn consume(
    State(state): State<AppState>,
    Extension(inbox): Extension<Inbox>,
    Extension(actor): Extension<AuthenticatedActor>,
    Extension(offers): Extension<proposals::Offers>,
    Json(ticket): Json<Ticket>,
) -> Result<Json<Resolved>, AppError> {
    let user = principal(&actor)?;
    // Burn before checking access, including on revocation or a changed revision.
    let item = inbox
        .take(
            Uuid::parse_str(&ticket.reference).map_err(|_| AppError::Forbidden)?,
            &user.tenant_id,
            &user.id,
        )
        .await?;
    let _guard = state.write_lock.lock().await?;
    let current = scope(&state, &user, &item.artifact).await?;
    if !item.expires.live() || current != item.scope {
        return Err(AppError::VersionConflict);
    }
    let request_id = offers.reserve(&item).await?;
    Ok(Json(Resolved {
        request_id,
        tenant_id: user.tenant_code.unwrap_or(user.tenant_id),
        selection: item.selection,
    }))
}

#[cfg(test)]
mod tests {
    use super::*;

    pub(super) fn pending(expires: Deadline) -> Pending {
        Pending {
            tenant: "org".into(),
            user: "alice".into(),
            artifact: "book".into(),
            expires,
            scope: Scope {
                revision: 1,
                protection: 0,
                security: 0,
                role: Role::Editor,
                kind: "sheet".into(),
            },
            selection: Selection {
                title: "book".into(),
                selection_text: Some("B2".into()),
                prompt: None,
                metadata: Map::new(),
            },
        }
    }

    #[tokio::test]
    async fn bound_to_principal_expires_and_can_be_consumed_only_once() {
        let inbox = Inbox::default();
        let issue = |expires| inbox.insert(pending(expires));
        let expired = Uuid::parse_str(
            &issue(Deadline::new(Duration::ZERO))
                .await
                .unwrap()
                .reference,
        )
        .unwrap();
        assert!(inbox.take(expired, "org", "alice").await.is_err());
        let fresh = Uuid::parse_str(&issue(Deadline::new(TTL)).await.unwrap().reference).unwrap();
        assert!(inbox.take(fresh, "other", "alice").await.is_err());
        assert!(inbox.take(fresh, "org", "bob").await.is_err());
        let (a, b) = tokio::join!(
            inbox.take(fresh, "org", "alice"),
            inbox.take(fresh, "org", "alice")
        );
        assert_ne!(a.is_ok(), b.is_ok());
        assert!(inbox.take(fresh, "org", "alice").await.is_err());
    }
}
